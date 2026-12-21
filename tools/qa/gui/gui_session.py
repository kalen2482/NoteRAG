# -*- coding: utf-8 -*-
"""NoteRAG GUI 深度测试会话助手（tools/qa 测试资产，零第三方依赖）。

统一处理：DPI 感知、每次调用实时读取窗口矩形、按窗口内相对坐标点击、
hover 预热（WebView2 需要）、截屏存档。避免窗口被贴靠逻辑移动后坐标失效。

命令行：
  python gui_session.py state                 打印当前窗口矩形
  python gui_session.py shot <name> [target]  截 side / onenote / screen
  python gui_session.py click <fx> <fy> [target]   fx,fy 为 0~1 相对比例
  python gui_session.py dclick <fx> <fy> [target]
  python gui_session.py key <ctrl+a|enter|esc|...> [target]
  python gui_session.py text <文字>
  python gui_session.py wheel <次数> [target]  负次数=向下
"""
import ctypes
import ctypes.wintypes as wt
import os
import sys
import time

ctypes.windll.user32.SetProcessDPIAware()
u = ctypes.windll.user32
OUT = r"D:\NoteRAG\tools\qa\gui_test_1.0"
VK = {
    "enter": 0x0D, "esc": 0x1B, "tab": 0x09, "space": 0x20,
    "ctrl": 0x11, "shift": 0x10, "alt": 0x12,
    "a": 0x41, "c": 0x43, "v": 0x56, "m": 0x4D, "z": 0x5A,
    "down": 0x28, "up": 0x26, "left": 0x25, "right": 0x27,
    "home": 0x24, "end": 0x23, "delete": 0x2E,
}


def rect(target):
    h = u.FindWindowW(None, "NoteRAG") if target == "side" else None
    if h is None:
        # OneNote 窗口标题含 " - OneNote"
        found = []

        @ctypes.WINFUNCTYPE(ctypes.c_bool, wt.HWND, wt.LPARAM)
        def cb(hw, l):
            if u.IsWindowVisible(hw):
                n = ctypes.create_unicode_buffer(256)
                u.GetWindowTextW(hw, n, 256)
                if "OneNote" in n.value and "NoteRAG" not in n.value:
                    r = wt.RECT()
                    u.GetWindowRect(hw, ctypes.byref(r))
                    found.append((hw, (r.left, r.top, r.right, r.bottom)))
            return True

        u.EnumWindows(cb, 0)
        if not found:
            raise RuntimeError("OneNote window not found")
        h, r = max(found, key=lambda x: (x[1][2] - x[1][0]) * (x[1][3] - x[1][1]))
        return h, r
    r = wt.RECT()
    u.GetWindowRect(h, ctypes.byref(r))
    return h, (r.left, r.top, r.right, r.bottom)


def shot(name, target="side"):
    from PIL import ImageGrab
    h, (l, t, rr, b) = rect(target)
    img = ImageGrab.grab(bbox=(l, t, rr, b))
    path = os.path.join(OUT, name)
    img.save(path)
    print("shot", name, img.size, (l, t, rr, b))
    return img


def click_rel(fx, fy, target="side", double=False):
    h, (l, t, rr, b) = rect(target)
    x, y = int(l + (rr - l) * fx), int(t + (b - t) * fy)
    u.SetCursorPos(x, y)
    time.sleep(0.3)
    u.mouse_event(0x0001, 1, 0, 0, 0)   # hover 预热
    time.sleep(0.1)
    u.mouse_event(0x0001, 0xFFFFFFFF, 0, 0, 0)  # -1 回来
    time.sleep(0.15)
    for _ in range(2 if double else 1):
        u.mouse_event(0x0002, 0, 0, 0, 0)
        time.sleep(0.1)
        u.mouse_event(0x0004, 0, 0, 0, 0)
        time.sleep(0.1)
    print("click", target, (x, y), "rel", (fx, fy))
    return x, y


def key(name, target="side"):
    h, _ = rect(target)
    parts = name.lower().split("+")
    vks = [VK[p] for p in parts]
    for v in vks:
        u.keybd_event(v, 0, 0, 0)
        time.sleep(0.03)
    for v in reversed(vks):
        u.keybd_event(v, 0, 0x0002, 0)
    print("key", name)


def type_text(s):
    for ch in s:
        u.keybd_event(0, ord(ch), 0x0004, 0)
        u.keybd_event(0, ord(ch), 0x0004 | 0x0002, 0)
        time.sleep(0.01)
    print("typed", len(s), "chars")


def wheel(n, target="side"):
    h, (l, t, rr, b) = rect(target)
    u.SetCursorPos(l + (rr - l) // 2, t + (b - t) // 2)
    time.sleep(0.2)
    for _ in range(abs(n)):
        u.mouse_event(0x0800, 0, 0, -120 if n > 0 else 120, 0)
        time.sleep(0.1)
    print("wheel", n)


def main():
    cmd = sys.argv[1]
    if cmd == "state":
        for t in ("side", "onenote", "screen"):
            try:
                h, r = rect(t)
                print(t, r)
            except Exception as e:
                print(t, "ERR", e)
    elif cmd == "shot":
        shot(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else "side")
    elif cmd == "click":
        click_rel(float(sys.argv[2]), float(sys.argv[3]),
                  sys.argv[4] if len(sys.argv) > 4 else "side")
    elif cmd == "dclick":
        click_rel(float(sys.argv[2]), float(sys.argv[3]),
                  sys.argv[4] if len(sys.argv) > 4 else "side", double=True)
    elif cmd == "key":
        key(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else "side")
    elif cmd == "text":
        type_text(sys.argv[2])
    elif cmd == "wheel":
        wheel(int(sys.argv[2]), sys.argv[3] if len(sys.argv) > 3 else "side")
    else:
        raise ValueError(cmd)


if __name__ == "__main__":
    main()
