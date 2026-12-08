# LaTeX → MathType 一键转换

把 Word 文档里的 `$...$` LaTeX 文本，批量转换成**可双击编辑的 MathType 公式对象**（`Equation.DSMT4` OLE），不是 Word 原生公式（OMML）。

> Batch-convert `$...$` LaTeX text inside a Word `.docx` into real, double-click-editable MathType equation objects (OLE `Equation.DSMT4`) — not Word-native OMML.

![Platform](https://img.shields.io/badge/platform-Windows-blue)
![License](https://img.shields.io/badge/license-MIT-green)

## 为什么需要它

论文写作里经常遇到这种事：公式先以 LaTeX 文本形态躺在 Word 里（从 LaTeX 稿、AI 草稿或笔记里粘过来的 `$...$`），而投稿、送审或导师批改又要求公式是 MathType 里能双击打开、逐个编辑的对象。手动一条条选中、切换 TeX，一篇论文几百个公式能点到手抽筋。

这个工具把这件事变成一次双击：选一个 docx，剩下的全自动。

## 和同类工具的区别

市面上的同类方案大多是给程序员或 AI 智能体用的脚本/插件，或者转出来的是 Word 原生公式。这个工具是给「只想把论文转好」的人做的：

- **双击就能用**：独立 GUI，不依赖任何 AI agent 框架，不用敲命令行
- **老版本 MathType 就能跑**：6.9 以上即可，走 Word 宏的「切换 TeX」路线，不要求 MathType 7 的 SDK 完整安装
- **行内公式随处可转**：正文里任意位置的 `$...$` 都能识别，不要求「一段一个占位符」
- **绝不生成 OMML**：转不了的公式降级为视觉等价纯文本并写入日志，不会偷偷换成 Word 原生公式
- **原件零风险**：转换前自动备份原件到桌面，只在副本上操作，转完自动解包验证并报告对象数与残留 `$`

## 快速开始

1. 双击 `一键转换.hta`
2. 点，挑一个含 `$...$` 公式的 docx
3. 点，等日志出现 `==== DONE ====`

原件自动备份到桌面，结果另存为桌面上的 `<原名>_已转MathType.docx`，**原件始终不动**。

运行中会弹出一个可见的 Word 窗口，请不要操作鼠标键盘——程序需要模拟点击 MathType 的「转换以显示样式」弹窗。

## 效果

| 指标 | 转换前 | 转换后 |
|---|---|---|
| 公式形式 | `$...$` 纯文本 | MathType OLE 对象（可双击编辑） |
| `Equation.DSMT4` 对象 | 0 | N（每个公式一个） |
| OMML 原生公式 | — | 0 |
| 残留 `$` | N | 0 |

## 环境要求

- Windows + Microsoft Word（已测试 Office 2016 / Word 16）
- **MathType 6.9 或更新版本**，安装后 Word 里能加载 `MathType Commands 2016.dotm`
- Python 3.x（在 PATH 里，命令行能跑 `python`）

> 依赖的是 MathType 自己的切换 TeX 命令 `MathTypeCommands.UILib.MTCommand_TeXToggle`（对应界面上的「切换 TeX」/ Alt+\），比模拟按键可靠。

## 转换规则

| 输入 | 处理 |
|---|---|
| `$...$` | 转成 MathType OLE 对象 |
| `$$...$$` | 先统一成 `$...$` 再转 |
| `$0.88$`、`$4$` 等纯数字 | 包成 `\mathrm{}` 再转，避免 MathType 拒转 |
| `$\|C\|$`、`$\|K\|$` 绝对值 | 改成 `\left\|C\right\|` 再转 |
| `$E=mc^2\tag{3}$` | 剥掉 `\tag`，编号转成公式下方的右对齐文字 `(3)` |
| `$0.5\times$`、`$\pm0.41\%$` | 尾随 `\times` / `\%` 会让宏挂起，降级为视觉等价纯文本（0.5× / ±0.41%） |
| 转换失败的公式 | 降级为纯文本并记录到日志，不留残留 `$` |

## 验证

每 20 条保存一次，结束后自动解包 docx 检查：

- `<w:object>` 和 `word/embeddings/*` 数量
- MTEF 数据：UTF-16LE 编码的 `Equation Native`
- `Equation.DSMT4` ProgID，确认是 MathType 而非 OMML（`<m:oMath>` 必须为 0）
- 残留 `$` 数量、图片引用数量、正文字符数

## 目录结构

```
一键转换.hta 入口界面（HTA，双击运行）
tools/
driver.ps1 主流程：Word COM + 宏转换 + 解包验证
dialog_clicker.py 独立进程，自动点掉 MathType 样式弹窗
使用说明.txt
```

## 为什么要做成 HTA

普通 `.html` 在浏览器沙箱里碰不到本机 Word COM。HTA（HTML Application）双击即可运行，既能用 HTML 做界面，又能调用 COM 和启动独立进程。

## 实现要点 / 踩过的坑

- **定位公式用 Word 的 Find，不用字符串下标**。文档里一旦有 OLE 对象，`Content.Text` 的字符位置和真实 `Range` 会错位，用 `IndexOf()` 或整数加减会选错位置甚至越界。全流程用 `Range` 对象迭代（`Duplicate` + `Collapse` + `Find.Execute`），不做整数算术。
- **`$[!$]@$` 通配符不可用**：Word 的通配符 `@` 贪婪且会跨段落，会把相邻公式的 `$` 错配。改用查找单个字面 `$` 再配对。
- **弹窗必须用独立进程点**：调 `w.Run(...)` 时主线程阻塞在宏里，同进程点不了。那个弹窗是 VBA UserForm（`ThunderDFrame`），按钮自绘无 HWND，UIA / `BM_CLICK` / `SendKeys` 都无效，只能按窗口相对坐标模拟鼠标点击。
- **区分两种弹窗**：遇到「将公式转换为 Office Math」（`NetUIHWND`，生成 OMML）时按 ESC 关闭，不点确认，也不重转单个公式，否则会残留源码文本。
- **PowerShell 5.1 的中文脚本必须存成 UTF-8 with BOM**，否则解析报假的语法错误。
- **Word COM 的 `Quit(0)` / `Close(0)`** 在 PS 5.1 下因 ref 参数报错，要用无参数形式。
- **保存后 Word 仍锁文件**，解包验证前要先 `Close()` 文档。

## 已知限制

- 只处理 `.docx`，不支持 `.doc`
- 转换期间 Word 窗口可见且需要模拟点击，请勿操作鼠标键盘

## License

MIT，见 [LICENSE](LICENSE)。
