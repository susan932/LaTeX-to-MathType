# -*- coding: utf-8 -*-
"""独立常驻进程：应答 MathType 转换弹窗。

1) 标题含「转换以显示样式」的 VBA UserForm(ThunderDFrame)：按钮自绘无句柄，
   用窗口相对坐标点击「创建内嵌样式公式」（x=50%, y=47%）。
2) 若弹出「将公式转换为 Office Math」(NetUIHWND)：不点确认，只发 ESC 关闭，
   避免生成 OMML 或残留源码文本。
3) driver 写 stop.flag 后自行退出。
"""
import ctypes
import os
import time
from ctypes import wintypes

u = ctypes.windll.user32
EP = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

MOUSEEVENTF_LEFTDOWN = 0x0002
MOUSEEVENTF_LEFTUP = 0x0004
VK_ESCAPE = 0x1B
KEYEVENTF_KEYUP = 0x0002

HERE = os.path.dirname(os.path.abspath(__file__))
LOG = os.path.join(HERE, "clicker.log")
STOP = os.path.join(HERE, "stop.flag")

# 若相对坐标点不中，可在这里改（0~1）。也可设 ABS_CLICK=(x,y) 用屏幕绝对坐标覆盖。
X_RATIO, Y_RATIO = 0.50, 0.47
ABS_CLICK = None          # 例如 (960, 508)
TIMEOUT_SEC = 7200


def log(msg):
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(time.strftime("[%H:%M:%S] ") + msg + "\n")


def txt(h):
    b = ctypes.create_unicode_buffer(1024)
    u.GetWindowTextW(h, b, 1024)
    return b.value


def cls(h):
    b = ctypes.create_unicode_buffer(256)
    u.GetWindowClassNameW(h, b, 256) if hasattr(u, "GetWindowClassNameW") else u.GetClassNameW(h, b, 256)
    return b.value


def find_windows(pred):
    found = []

    def cb(h, _):
        if u.IsWindowVisible(h) and pred(txt(h), cls(h)):
            found.append(h)
        return True

    u.EnumWindows(EP(cb), 0)
    return found


def find_style_dialog():
    return find_windows(lambda t, c: ("转换以显示样式" in t) or ("display style" in t.lower()))


def find_office_math_dialog():
    def pred(t, c):
        if c != "NetUIHWND":
            return False
        return ("office math" in t.lower()) or ("office 公式" in t) or ("公式转换" in t) or ("转换为" in t and "公式" in t)
    return find_windows(pred)


def click(x, y):
    u.SetCursorPos(x, y)
    time.sleep(0.08)
    u.mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
    time.sleep(0.05)
    u.mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)


def press_esc():
    u.keybd_event(VK_ESCAPE, 0, 0, 0)
    time.sleep(0.05)
    u.keybd_event(VK_ESCAPE, 0, KEYEVENTF_KEYUP, 0)


def main():
    log("=== CLICKER START ===")
    end = time.time() + TIMEOUT_SEC
    handled = set()
    while time.time() < end:
        if os.path.exists(STOP):
            log("stop.flag detected, exit")
            break

        for h in find_style_dialog():
            r = wintypes.RECT()
            u.GetWindowRect(h, ctypes.byref(r))
            w = r.right - r.left
            ht = r.bottom - r.top
            if ABS_CLICK:
                cx, cy = ABS_CLICK
            else:
                cx = r.left + int(w * X_RATIO)
                cy = r.top + int(ht * Y_RATIO)
            log("STYLE hwnd=%s rect=(%d,%d,%d,%d) click=(%d,%d)" % (hex(h), r.left, r.top, r.right, r.bottom, cx, cy))
            u.SetForegroundWindow(h)
            time.sleep(0.12)
            click(cx, cy)
            time.sleep(0.4)
            handled.discard(h)

        for h in find_office_math_dialog():
            if h in handled:
                continue
            log("OFFICE-MATH dialog detected (title=%r) -> ESC, no click" % txt(h))
            u.SetForegroundWindow(h)
            time.sleep(0.1)
            press_esc()
            time.sleep(0.3)
            handled.add(h)

        time.sleep(0.15)
    log("=== CLICKER END ===")


if __name__ == "__main__":
    main()
