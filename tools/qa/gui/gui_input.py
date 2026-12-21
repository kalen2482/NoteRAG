# -*- coding: utf-8 -*-
"""NoteRAG GUI 测试输入/截屏助手（tools/qa 测试资产）。

零第三方依赖：键鼠用 ctypes SendInput，截屏用 PIL.ImageGrab。
用法：
  python gui_input.py shot  <输出路径>              # 全屏截图
  python gui_input.py click <x> <y>                 # 左键单击
  python gui_input.py dclick <x> <y>                # 双击
  python gui_input.py key <VK码或名称>              # 单键（enter/esc/tab/ctrl+v 等）
  python gui_input.py paste                         # 粘贴（Ctrl+V），文本先用 PowerShell Set-Clipboard 放入
"""
import ctypes
import sys
import time

ctypes.windll.user32.SetProcessDPIAware()   # 统一物理像素坐标系（截图/鼠标一致）

user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32

VK = {
    "enter": 0x0D, "esc": 0x1B, "tab": 0x09, "space": 0x20,
    "ctrl": 0x11, "shift": 0x10, "alt": 0x12, "v": 0x56, "c": 0x43,
    "down": 0x28, "up": 0x26, "left": 0x25, "right": 0x27,
    "home": 0x24, "end": 0x23, "pageup": 0x21, "pagedown": 0x22,
    "a": 0x41, "s": 0x53, "d": 0x44, "w": 0x57, "f": 0x46, "r": 0x52, "t": 0x54,
}

MOUSEEVENTF_MOVE = 0x0001
MOUSEEVENTF_LEFTDOWN = 0x0002
MOUSEEVENTF_LEFTUP = 0x0004
MOUSEEVENTF_ABSOLUTE = 0x8000
KEYEVENTF_KEYUP = 0x0002
KEYEVENTF_UNICODE = 0x0004


def click(x, y, double=False):
    user32.SetCursorPos(int(x), int(y))
    time.sleep(0.05)
    for _ in range(2 if double else 1):
        user32.mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
        user32.mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
        time.sleep(0.05)


def key_down(vk):
    user32.keybd_event(vk, 0, 0, 0)


def key_up(vk):
    user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)


def tap(name):
    vk = VK.get(name.lower())
    if vk is None:
        raise ValueError("unknown key: %s" % name)
    key_down(vk)
    time.sleep(0.03)
    key_up(vk)


def combo(names):
    vks = [VK[n.lower()] for n in names]
    for v in vks:
        key_down(v)
    time.sleep(0.03)
    for v in reversed(vks):
        key_up(v)


def shot(path):
    from PIL import ImageGrab
    img = ImageGrab.grab(all_screens=True)
    img.save(path)
    print("saved", path, img.size)


def type_text(s):
    """UNICODE 直打：绕过剪贴板，适合中文。"""
    for ch in s:
        rep = KEYEVENTF_UNICODE | KEYEVENTF_KEYUP if False else 0
        # down
        user32.keybd_event(0, ord(ch), KEYEVENTF_UNICODE, 0)
        user32.keybd_event(0, ord(ch), KEYEVENTF_UNICODE | KEYEVENTF_KEYUP, 0)
        time.sleep(0.01)


def main():
    cmd = sys.argv[1]
    if cmd == "shot":
        shot(sys.argv[2])
    elif cmd == "click":
        click(float(sys.argv[2]), float(sys.argv[3]))
    elif cmd == "dclick":
        click(float(sys.argv[2]), float(sys.argv[3]), double=True)
    elif cmd == "key":
        if "+" in sys.argv[2]:
            combo(sys.argv[2].split("+"))
        else:
            tap(sys.argv[2])
    elif cmd == "text":
        type_text(sys.argv[2])
    elif cmd == "paste":
        combo(["ctrl", "v"])
    else:
        raise ValueError("unknown cmd")


if __name__ == "__main__":
    main()
