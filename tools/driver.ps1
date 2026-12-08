param(
    [Parameter(Mandatory=$true)][string]$Source,
    [Parameter(Mandatory=$true)][string]$Output,
    [string]$Backup = ''
)
$ErrorActionPreference = 'Stop'
$Here = $PSScriptRoot
$Log = Join-Path $Here 'run.log'
# 日志用 Unicode(UTF-16LE) 写入，HTA 端用 TristateTrue 读取，中文不会乱码
Set-Content -LiteralPath $Log -Value ('==== RUN ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ====') -Encoding Unicode

function W([string]$m) {
    $line = '[' + (Get-Date -Format 'HH:mm:ss') + '] ' + $m
    Add-Content -LiteralPath $Log -Value $line -Encoding Unicode
}
function Fail([string]$m) {
    W ('*** ERROR: ' + $m)
    throw $m
}

# ---------- 环境检查 ----------
if (-not (Test-Path -LiteralPath $Source -PathType Leaf)) {
    Fail ('源文件不存在: ' + $Source)
}
$py = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $py) {
    Fail '未找到 python'
}

# ---------- 自动备份到桌面 ----------
# 若指定了 Backup，先把原件原封不动复制一份到桌面（备份文件不参与转换）。
# 这样即使转换出问题，桌面上也始终有一份 untouched 的备份。
if ($Backup -ne '') {
    $bdir = Split-Path -Parent $Backup
    if (-not (Test-Path -LiteralPath $bdir)) {
        New-Item -ItemType Directory -Path $bdir -Force | Out-Null
    }
    Copy-Item -LiteralPath $Source -Destination $Backup -Force
    W ('桌面备份: ' + $Backup)
}

# 只动副本：从原件复制到工作区临时路径处理，避免桌面预览面板占用导致 Word COM 卡死
$work = Join-Path $env:TEMP ('MTConvert_' + [guid]::NewGuid().ToString('N').Substring(0,8))
New-Item -ItemType Directory -Path $work -Force | Out-Null
$workDoc = Join-Path $work 'MathType.docx'
Copy-Item -LiteralPath $Source -Destination $workDoc -Force
W ('工作副本: ' + $workDoc)

# ---------- 独立进程：弹窗应答 ----------
$stopFlag = Join-Path $Here 'stop.flag'
Remove-Item -LiteralPath $stopFlag -Force -ErrorAction SilentlyContinue
$clicker = Join-Path $Here 'dialog_clicker.py'
$clickerProc = Start-Process -FilePath $py -ArgumentList ('"' + $clicker + '"') -WindowStyle Hidden -PassThru
W ('弹窗应答进程已启动 PID=' + $clickerProc.Id)

$w = $null
$doc = $null
try {
    # ---------- 可见 Word 实例 ----------
    $w = New-Object -ComObject Word.Application
    $w.Visible = $true
    $w.DisplayAlerts = 0
    W 'Word 实例已启动'

    # 确认 MathType 加载项已启用（先查模板 AddIns，再查 COMAddIns，最后按路径加载 dotm）
    $mt = $null
    foreach ($a in @($w.AddIns)) {
        if ($a.Name -like '*MathType*') {
            $mt = $a
            break
        }
    }
    if ($null -eq $mt) {
        foreach ($ca in @($w.COMAddIns)) {
            if ($ca.ProgId -like '*MathType*' -or $ca.Description -like '*MathType*') {
                try {
                    $ca.Connect = $true
                } catch {
                }
                W ('COMAddIn: ' + $ca.ProgId + ' Connect=' + $ca.Connect)
            }
        }
    }
    if ($null -eq $mt) {
        $roots = @(
            ($env:APPDATA + '\Microsoft\Word\STARTUP'),
            ('C:\Program Files (x86)\MathType\Office Support'),
            ('C:\Program Files\MathType\Office Support')
        )
        foreach ($root in $roots) {
            if (Test-Path -LiteralPath $root) {
                $hits = Get-ChildItem -LiteralPath $root -Recurse -Filter 'MathType Commands 2016.dotm' -ErrorAction SilentlyContinue
                if ($hits) {
                    foreach ($h in $hits) {
                        try {
                            $mt = $w.AddIns.Add($h.FullName, $true)
                        } catch {
                            $mt = $null
                        }
                        if ($null -ne $mt) {
                            break
                        }
                    }
                }
            }
            if ($null -ne $mt) {
                break
            }
        }
    }
    if ($null -ne $mt) {
        try {
            if (-not $mt.Installed) {
                $mt.Installed = $true
            }
        } catch {
        }
        try {
            W ('加载项: ' + $mt.Name + ' Installed=' + $mt.Installed)
        } catch {
        }
    } else {
        W '警告: 未在 AddIns 中找到 MathType 模板，仍尝试调用宏（若宏不存在会全部失败）'
    }

    $macro = 'MathTypeCommands.UILib.MTCommand_TeXToggle'

    # ---------- 辅助函数 ----------
    function Count-Delims($d) {
        $t = $d.Content.Text
        return ([regex]::Matches($t, '\$').Count)
    }

    # 用 Word Find 迭代定位字面 $。关键：Find.Execute() 成功后会自行把 Range 收缩到
    # 命中的字符；要找下一个就把 Range 折叠到 End 再 Execute。全程不手工构造
    # Range(start,end)，也不做 +/- 算术 —— 文档里有 OLE 对象时字符位置会与真实
    # Range 错位，手工算术会导致“数值超出范围”。
    # 返回命中的 Range 对象（含真实 Start/End），未找到返回 $null。
    function Next-Dollar($range) {
        $r = $range.Duplicate
        $r.Collapse(0)   # wdCollapseEnd = 0，折叠到末尾，从当前位置继续找
        $f = $r.Find
        $f.ClearFormatting()
        $f.Text = '$'
        $f.Forward = $true
        $f.Wrap = 0
        $f.MatchWildcards = $false
        $f.MatchCase = $true
        $f.Format = $false
        if ($f.Execute()) {
            return $r
        }
        return $null
    }

    # 找文档里第一对 $...$：从文档头开始 Find 两个连续的 $。
    # 用真实 Range 对象取中间文本，不靠整数下标。
    # 若两者跨段落，说明第一个 $ 落单，返回 Orphan 让主循环删掉它。
    function Find-Formula($d) {
        $r0 = $d.Content.Duplicate
        $r0.Collapse(1)   # wdCollapseStart = 1
        $a = Next-Dollar $r0
        if ($null -eq $a) {
            return $null
        }
        $b = Next-Dollar $a
        if ($null -eq $b) {
            return @{ OrphanRange = $a }
        }
        # 取两个 $ 之间的文本：用 Duplicate + SetRange 由真实坐标计算，而非 Content.Text 下标
        $mid = $a.Duplicate
        $mid.SetRange($a.End, $b.Start)
        $between = $mid.Text
        if ($between.IndexOf("`r") -ge 0) {
            return @{ OrphanRange = $a }
        }
        # 整段公式 Range：从 a.Start 到 b.End
        $full = $a.Duplicate
        $full.SetRange($a.Start, $b.End)
        return @{
            Start     = $a.Start
            End       = $b.End
            Range     = $full
            MidRange  = $mid
            Text      = $full.Text
        }
    }

    function To-PlainText([string]$s) {
        $s = $s -replace '\\times', '×'
        $s = $s -replace '\\%', '%'
        $s = $s -replace '\\pm', '±'
        $s = $s -replace '\\mathrm\{([^}]*)\}', '$1'
        $s = $s -replace '\\left|\\right', ''
        $s = $s -replace '\\quad|\\;|\\,', ' '
        $s = $s -replace '\\([A-Za-z]+)', '$1'
        $s = $s -replace '[{}]', ''
        return $s.Trim()
    }

    function Inspect-Docx([string]$path) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $z = [System.IO.Compression.ZipFile]::OpenRead($path)
        try {
            $e = $z.GetEntry('word/document.xml')
            $sr = New-Object System.IO.StreamReader($e.Open())
            $xml = $sr.ReadToEnd()
            $sr.Close()
            $textOnly = [regex]::Replace($xml, '<[^>]+>', '')
            $emb = @($z.Entries | Where-Object { $_.FullName -like 'word/embeddings/*' })
            $mtef = 0
            foreach ($b in $emb) {
                $s = $b.Open()
                $ms = New-Object System.IO.MemoryStream
                $s.CopyTo($ms)
                $bytes = $ms.ToArray()
                $s.Close()
                $ms.Close()
                $txt = [Text.Encoding]::Unicode.GetString($bytes)
                if ($txt.Contains('Equation Native')) {
                    $mtef++
                }
            }
            return @{
                Objects  = ([regex]::Matches($xml, '<w:object')).Count
                Emb      = $emb.Count
                Mtef     = $mtef
                Dollars  = ([regex]::Matches($textOnly, '\$')).Count
                Drawings = ([regex]::Matches($xml, '<w:drawing')).Count
                Picts    = ([regex]::Matches($xml, '<w:pict')).Count
                Chars    = $textOnly.Length
            }
        } finally {
            $z.Dispose()
        }
    }

    $doc = $w.Documents.Open($workDoc, $false, $false)
    $doc.Activate()
    W ('已打开文档，初始 InlineShapes=' + $doc.InlineShapes.Count)

    # ---------- 预处理 1：$$...$$ -> $...$ ----------
    # 从头扫描所有 $，遇到紧邻的两个 $$ 就删掉后一个，使 $$E=mc^2$$ 变成 $E=mc^2$。
    # 全部用 Find 迭代 + Range 对象；删掉一个后立即重扫，避免整数位置在 OLE 文档中错位。
    $guard = 0
    while ($guard -lt 500) {
        $guard++
        $cursor = $doc.Content.Duplicate
        $cursor.Collapse(1)
        $a = Next-Dollar $cursor
        if ($null -eq $a) {
            break
        }
        $b = Next-Dollar $a
        if ($null -eq $b) {
            break
        }
        if ($b.Start -eq ($a.Start + 1)) {
            # 紧邻的 $$：删掉后一个 $，然后重扫
            $b.Text = ''
        } else {
            # 从 b 之后继续扫描本轮（仍用 Range 迭代，不做整数跳转）
            $found = $false
            $cur = $b.Duplicate
            while ($null -ne $cur) {
                $nxt = Next-Dollar $cur
                if ($null -eq $nxt) {
                    break
                }
                if ($nxt.Start -eq ($cur.Start + 1)) {
                    $nxt.Text = ''
                    $found = $true
                    break
                }
                $cur = $nxt
            }
            if (-not $found) {
                break
            }
        }
    }
    if ($guard -ge 500) {
        W '警告: $$ 归并达到上限，可能仍有残留'
    }
    W ('预处理后 $ 数量=' + (Count-Delims $doc))

    # ---------- 主循环 ----------
    $done = 0
    $degraded = 0
    $failed = 0
    $n = 0
    while ($n -lt 500) {
        $n++
        $m = Find-Formula $doc
        if ($null -eq $m) {
            W '没有更多 $...$ 定界符'
            break
        }
        if ($m.ContainsKey('OrphanRange')) {
            $or = $m.OrphanRange
            $or.Text = ''
            W ('清理落单的 $ @' + $or.Start)
            continue
        }
        $raw = $m.Text
        if ($raw.Length -lt 2) {
            break
        }
        $inner = $raw.Substring(1, $raw.Length - 2)
        $inner = $inner -replace "`r", ''
        $inner = $inner.Trim()

        # 会挂起宏的表达式（尾随 \times / \%）→ 视觉等价纯文本
        if ($inner -match '\\times' -or $inner -match '\\%') {
            $plain = To-PlainText $inner
            $m.Range.Text = $plain
            $degraded++
            W ('降级为纯文本 #' + $n + ': ' + $plain)
            continue
        }

        # \tag{n} 剥出，转换为右对齐编号文字
        $tagNo = ''
        $tm = [regex]::Match($inner, '\\tag\{([^}]*)\}')
        if ($tm.Success) {
            $tagNo = $tm.Groups[1].Value
            $inner = [regex]::Replace($inner, '\\tag\{[^}]*\}', '').Trim()
        }

        # 纯数字 → \mathrm{}
        if ($inner -match '^[0-9.,]+$') {
            $inner = '\mathrm{' + $inner + '}'
        }
        # 绝对值 |C| → \left|C\right|
        $inner = [regex]::Replace($inner, '\|([A-Za-z0-9]+)\|', '\left|$1\right|')

        $before = $doc.InlineShapes.Count
        # 用真实 Range 对象替换文本，替换后 Range 会自动收缩到新文本上
        $target = $m.Range
        $target.Text = '$' + $inner + '$'
        # 替换后 target 现在覆盖新写入的 $...$，直接选中它（不做整数加减）
        $target.Select()

        $ok = $false
        $retry = 0
        while ($retry -lt 3 -and -not $ok) {
            $retry++
            try {
                $w.Run($macro)
                $k = 0
                while ($k -lt 30) {
                    Start-Sleep -Milliseconds 150
                    if ($doc.InlineShapes.Count -gt $before) {
                        $ok = $true
                        break
                    }
                    $k++
                }
            } catch {
                Start-Sleep -Milliseconds 600
            }
        }

        if (-not $ok) {
            $plain = To-PlainText $inner
            $target.Text = $plain
            $failed++
            W ('转换失败，已改为纯文本 #' + $n + ': ' + $inner)
            continue
        }

        $done++
        if ($tagNo -ne '') {
            try {
                # 用当前 Selection 定位刚插入的公式对象：Selection 由 Word 维护，
                # 不依赖整数坐标。折叠到末尾后插入右对齐编号段。
                $sel = $doc.Application.Selection
                $sel.Collapse(0)
                $sel.InsertParagraphAfter()
                $sel.ParagraphFormat.Alignment = 2
                $sel.InsertAfter('(' + $tagNo + ')')
            } catch {
                W ('编号插入失败 #' + $n + ': ' + $_.Exception.Message)
            }
        }

        if ($done % 20 -eq 0) {
            try {
                $doc.Save()
            } catch {
            }
            W ('进度 done=' + $done + ' objs=' + $doc.InlineShapes.Count + ' 剩余$=' + (Count-Delims $doc))
        }
    }

    try {
        $doc.Save()
    } catch {
    }
    W ('转换完成: 成功=' + $done + ' 降级=' + $degraded + ' 失败=' + $failed)
    W ('InlineShapes=' + $doc.InlineShapes.Count + ' 剩余$=' + (Count-Delims $doc))

    # 关闭文档释放文件锁，再做解包验证
    try {
        $doc.Close()
    } catch {
    }
    $doc = $null

    # ---------- 验证 ----------
    $beforeInfo = Inspect-Docx $Source
    $afterInfo = Inspect-Docx $workDoc
    W ('验证[源]  object=' + $beforeInfo.Objects + ' emb=' + $beforeInfo.Emb + ' $=' + $beforeInfo.Dollars + ' 图=' + ($beforeInfo.Drawings + $beforeInfo.Picts) + ' 字符=' + $beforeInfo.Chars)
    W ('验证[果]  object=' + $afterInfo.Objects + ' emb=' + $afterInfo.Emb + ' MTEF=' + $afterInfo.Mtef + ' $=' + $afterInfo.Dollars + ' 图=' + ($afterInfo.Drawings + $afterInfo.Picts) + ' 字符=' + $afterInfo.Chars)
    if ($afterInfo.Dollars -gt 0) {
        W '警告: 仍有残留 $，请检查上述失败项'
    }
    if (($afterInfo.Drawings + $afterInfo.Picts) -lt ($beforeInfo.Drawings + $beforeInfo.Picts)) {
        W '警告: 图片引用数量减少'
    }

    # ---------- 拷回目标 ----------
    $dir = Split-Path -Parent $Output
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    Copy-Item -LiteralPath $workDoc -Destination $Output -Force
    W ('已输出: ' + $Output)

} catch {
    W ('*** 运行异常: ' + $_.Exception.Message)
} finally {
    if ($null -ne $doc) {
        try {
            $doc.Close()
        } catch {
        }
    }
    if ($null -ne $w) {
        try {
            $w.Quit()
        } catch {
        }
    }
    Set-Content -LiteralPath $stopFlag -Value '1' -Encoding ASCII
    Start-Sleep -Milliseconds 500
    try {
        Stop-Process -Id $clickerProc.Id -Force -ErrorAction Stop
    } catch {
    }
    W '==== DONE ===='
}
