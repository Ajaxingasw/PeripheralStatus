# -*- coding: utf-8 -*-
"""外设中心：设备管理界面。

分两层：
- Painter 只负责把一帧画面画成 PIL 位图，同时输出命中区域（不依赖 Tk），
  因此可以在命令行里 `--shot` 直接出图核对版式；
- Center 负责 Tk 窗口、鼠标事件与刷新节奏。

深色主题、圆角卡片、环形电量条全部自绘，不引入任何第三方 UI 框架。
"""
import os
import threading
import time

from PIL import Image, ImageDraw, ImageFont

import tray_status as core

# ---- 配色 --------------------------------------------------------------- #
BG = (11, 14, 19)
PANEL = (21, 26, 34)
PANEL_HI = (28, 35, 46)
PANEL_SEL = (33, 43, 58)
STROKE = (38, 47, 61)
TEXT = (232, 237, 245)
MUTED = (140, 152, 170)
DIM = (94, 105, 122)
ACCENT = (76, 141, 255)
ACCENT_DIM = (38, 74, 138)
CHIP = (36, 45, 58)
WHITE = (255, 255, 255)

W, H = 1080, 680
PAD = 24
LIST_X, LIST_Y, LIST_W, CARD_H, CARD_GAP = 24, 112, 320, 104, 12
DETAIL_X = LIST_X + LIST_W + 20
DETAIL_Y = LIST_Y
DETAIL_W = W - DETAIL_X - PAD
DETAIL_H = 336
ACTION_Y = 470
FOOTER_Y = H - 56

_FONT_CACHE = {}


def font(size, bold=False):
    """中文界面字体：微软雅黑粗/常规两档，进程内缓存复用。"""
    key = (size, bold)
    cached = _FONT_CACHE.get(key)
    if cached is not None:
        return cached
    names = ((r"C:\Windows\Fonts\msyhbd.ttc", r"C:\Windows\Fonts\msyh.ttc")
             if bold else
             (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyhbd.ttc"))
    found = None
    for path in names:
        if os.path.exists(path):
            try:
                found = ImageFont.truetype(path, size)
                break
            except Exception:
                found = None
    _FONT_CACHE[key] = found or core.load_cjk_font(size)
    return _FONT_CACHE[key]


def text(draw, xy, value, size, color, bold=False, anchor="la"):
    draw.text(xy, str(value), font=font(size, bold), fill=color + (255,), anchor=anchor)


def round_rect(draw, box, radius, fill=None, outline=None, width=1):
    draw.rounded_rectangle(box, radius=radius,
                           fill=(fill + (255,)) if fill else None,
                           outline=(outline + (255,)) if outline else None,
                           width=width)


def battery_tone(pct):
    """与托盘一致的配色：0-20 红、20-50 黄、50-100 绿、无数据灰。"""
    if pct is None:
        return core.LEVEL_NONE
    if pct <= 20:
        return core.LEVEL_RED
    if pct <= 50:
        return core.LEVEL_YELLOW
    return core.LEVEL_GREEN


def glyph(kind, size=44, color=TEXT):
    """设备矢量图（不含连接方式与电量），4 倍超采样后降采样。"""
    ss = 4
    canvas = size * ss
    img = Image.new("RGBA", (canvas, canvas), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    u = canvas / 32.0
    box = (1.5 * u, 1.5 * u, 30.5 * u, 30.5 * u)
    width = max(2, int(round(canvas * 0.055)))
    ink = color + (255,)
    if kind == "mouse":
        core.draw_mouse(d, box, ink, width, 3)
    elif kind == "keyboard":
        core.draw_keyboard(d, box, ink, width, 3)
    else:
        core.draw_headset(d, box, ink, width, 3)
    return img.resize((size, size), Image.LANCZOS)


def ellipsis(value, size, max_width, bold=True):
    f = font(size, bold)
    if f.getlength(value) <= max_width:
        return value
    out = value
    while out and f.getlength(out + "…") > max_width:
        out = out[:-1]
    return out + "…"


class Painter(object):
    """一帧画面的绘制与命中区计算。"""

    def __init__(self, data, selected, hover=None, editing=False, drag_value=None,
                 view="devices", settings=None):
        self.data = data or {}
        self.selected = selected
        self.hover = hover
        self.editing = editing
        self.drag_value = drag_value
        self.view = view
        self.settings = settings or core.get_settings()
        self.hits = []
        self.slider_span = (0, 1)
        self.frame = None

    # ---- 入口 ----------------------------------------------------------- #
    def render(self):
        img = Image.new("RGBA", (W, H), BG + (255,))
        self.frame = img
        d = ImageDraw.Draw(img)
        self.hits = []
        self._header(d)
        if self.view == "settings":
            self._settings(d)
        else:
            self._list(d)
            self._detail(d)
        self._footer(d)
        return img, self.hits

    def device(self, kind):
        info = self.data.get(kind)
        return info if isinstance(info, dict) else {}

    # ---- 区块 ----------------------------------------------------------- #
    def _header(self, d):
        text(d, (PAD, 24), "外设中心", 24, TEXT, True)
        text(d, (PAD, 58), "Peripheral Center · 电量与连接状态", 12, MUTED)

        # 顶部页签：设备 / 设置
        for index, (key, label) in enumerate((("devices", "设备"),
                                              ("settings", "设置"))):
            box = (188 + index * 84, 26, 188 + index * 84 + 76, 56)
            active = self.view == key
            hovered = self.hover == "view:" + key
            round_rect(d, box, 15,
                       fill=ACCENT if active else (PANEL_HI if hovered else PANEL),
                       outline=ACCENT if active else (ACCENT_DIM if hovered else STROKE))
            text(d, ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0), label,
                 13, WHITE if active else MUTED, True, "mm")
            self.hits.append((box, "view:" + key))

        stamp = (self.data.get("updated_at") or "--").split(" ")[-1]
        text(d, (W - PAD - 58, 34), "更新于 " + stamp, 12, MUTED, anchor="ra")

        box = (W - PAD - 40, 20, W - PAD, 60)
        active = self.hover == "refresh"
        round_rect(d, box, 20, fill=PANEL_HI if active else PANEL,
                   outline=ACCENT if active else STROKE)
        cx, cy, r = (box[0] + box[2]) / 2.0, 40, 9
        d.arc((cx - r, cy - r, cx + r, cy + r), start=40, end=320,
              fill=ACCENT + (255,), width=2)
        d.polygon([(cx + r - 1, cy - r + 2), (cx + r + 4, cy - r + 6),
                   (cx + r - 6, cy - r + 8)], fill=ACCENT + (255,))
        self.hits.append((box, "refresh"))

    def _list(self, d):
        detected = sum(1 for k in core.KINDS if self.device(k).get("detected"))
        shown = sum(1 for k in core.KINDS if core.in_tray(self.device(k)))
        text(d, (LIST_X + 2, 82), "我的设备", 13, MUTED)
        text(d, (LIST_X + LIST_W - 2, 82),
             "托盘 {} 台 · 已连接 {}/{}".format(shown, detected, len(core.KINDS)),
             12, DIM, anchor="ra")

        y = LIST_Y
        for kind in core.KINDS:
            info = self.device(kind)
            online = bool(info.get("detected"))
            selected = kind == self.selected
            box = (LIST_X, y, LIST_X + LIST_W, y + CARD_H)
            if selected:
                round_rect(d, box, 14, fill=PANEL_SEL, outline=ACCENT)
            else:
                round_rect(d, box, 14, fill=PANEL if online else (16, 20, 26),
                           outline=ACCENT_DIM if self.hover == "sel:" + kind else STROKE)

            self.frame.paste(glyph(kind, 40, TEXT if online else DIM),
                             (LIST_X + 18, y + 20), glyph(kind, 40,
                                                          TEXT if online else DIM))

            name = info.get("label") if online else core.KIND_LABEL[kind] + " · 未连接"
            text(d, (LIST_X + 74, y + 20), ellipsis(name, 15, LIST_W - 74 - 20),
                 15, TEXT if online else MUTED, True)

            if online:
                label = core.CONN_LABEL.get(info.get("conn"), "未知")
                self._chip(d, LIST_X + 74, y + 50, label,
                           ACCENT if info.get("conn") != "wired" else DIM)
                pct = info.get("pct")
                if pct is None:
                    text(d, (LIST_X + LIST_W - 18, y + 50), "--", 16, DIM, True, "ra")
                else:
                    tone = battery_tone(pct)
                    text(d, (LIST_X + LIST_W - 18, y + 48), "{}%".format(pct),
                         18, tone, True, "ra")
                    bar = (LIST_X + 18, y + CARD_H - 18, LIST_X + LIST_W - 18,
                           y + CARD_H - 14)
                    round_rect(d, bar, 2, fill=(30, 37, 48))
                    span = int((bar[2] - bar[0]) * pct / 100.0)
                    round_rect(d, (bar[0], bar[1], bar[0] + max(3, span), bar[3]),
                               2, fill=tone)
            else:
                self._chip(d, LIST_X + 74, y + 50, "未连接", DIM)

            self.hits.append((box, "sel:" + kind))
            y += CARD_H + CARD_GAP

    def _detail(self, d):
        kind = self.selected
        info = self.device(kind)
        online = bool(info.get("detected"))
        card = (DETAIL_X, DETAIL_Y, DETAIL_X + DETAIL_W, DETAIL_Y + DETAIL_H)
        round_rect(d, card, 16, fill=PANEL, outline=STROKE)

        icon = glyph(kind, 30, TEXT if online else DIM)
        self.frame.paste(icon, (DETAIL_X + 24, DETAIL_Y + 22), icon)

        title = info.get("label") if online else core.KIND_LABEL[kind] + " 未连接"
        text(d, (DETAIL_X + 66, DETAIL_Y + 20), title, 19, TEXT if online else MUTED, True)
        sub = "{} · {}".format(core.KIND_LABEL[kind],
                               core.CONN_LABEL.get(info.get("conn"), "未检测"))
        if online and info.get("vid"):
            sub += " · VID_{} PID_{}".format(info.get("vid"), info.get("pid"))
        text(d, (DETAIL_X + 66, DETAIL_Y + 50), sub, 12, MUTED)

        # 电量环
        cx, cy, size = DETAIL_X + 128, DETAIL_Y + 186, 168
        pct = info.get("pct") if online else None
        tone = battery_tone(pct)
        d.ellipse((cx - size / 2, cy - size / 2, cx + size / 2, cy + size / 2),
                  outline=(30, 37, 48, 255), width=14)
        if pct is not None:
            d.arc((cx - size / 2, cy - size / 2, cx + size / 2, cy + size / 2),
                  start=-90, end=-90 + max(4, int(pct * 3.6)),
                  fill=tone + (255,), width=14)
        text(d, (cx, cy - 14), "{}%".format(pct) if pct is not None else "--",
             40, tone if pct is not None else DIM, True, "mm")
        text(d, (cx, cy + 28), "当前电量" if pct is not None else "无电量 · 不占托盘",
             12, MUTED, anchor="mm")

        # 右侧信息
        rows = [("连接方式", core.CONN_LABEL.get(info.get("conn"), "未检测")),
                ("电量来源", info.get("source") or "—"),
                ("状态", info.get("state") or ("在线" if online else "未检测到设备"))]
        rx, ry = DETAIL_X + 262, DETAIL_Y + 84
        for label, value in rows:
            text(d, (rx, ry), label, 12, DIM)
            text(d, (rx, ry + 17), ellipsis(str(value), 13, DETAIL_W - 300), 13, TEXT)
            ry += 48

        text(d, (rx, ry + 6), "连接方式（手动覆盖）", 12, DIM)
        for index, (value, label) in enumerate(core.CONN_CHOICES[1:]):
            bx = rx + index * 84
            chip = (bx, ry + 28, bx + 76, ry + 60)
            active = info.get("conn") == value
            hovered = self.hover == "conn:" + value
            round_rect(d, chip, 16, fill=ACCENT if active else (
                PANEL_HI if hovered else CHIP),
                outline=ACCENT if active else (STROKE if not hovered else ACCENT_DIM))
            text(d, ((chip[0] + chip[2]) / 2.0, (chip[1] + chip[3]) / 2.0), label,
                 12, WHITE if active else MUTED, anchor="mm")
            self.hits.append((chip, "conn:" + value))

        # 操作区
        if self.editing:
            self._editor(d, pct)
            return
        if not online:
            text(d, (DETAIL_X, ACTION_Y + 14),
                 "接上设备或插入 2.4G 接收器后，这里和托盘会自动出现。", 12, DIM)
        else:
            self._button(d, (DETAIL_X, ACTION_Y, DETAIL_X + 136, ACTION_Y + 44),
                         "手动设置电量", True, "edit")
            self._button(d, (DETAIL_X + 152, ACTION_Y, DETAIL_X + 276,
                             ACTION_Y + 44), "重新读取", False, "refresh")
            source = info.get("source")
            if source:
                text(d, (DETAIL_X + 296, ACTION_Y + 15), "数据来源：" + source, 12, DIM)

        self._note(d, info, online)

    def _note(self, d, info, online):
        """底部说明卡：解释这台设备的电量到底是怎么来的，避免「为什么是手动」的疑问。"""
        card = (DETAIL_X, 524, W - PAD, 600)
        round_rect(d, card, 16, fill=PANEL, outline=STROKE)
        text(d, (DETAIL_X + 20, 538), "读取说明", 12, MUTED)

        pct = info.get("pct")
        source = info.get("source") or ""
        if not online:
            lines = ["设备当前不在线，托盘里也不会占用位置。",
                     "接入后自动识别品牌、连接方式与电量通道。"]
        elif "手动" in source:
            lines = ["该接收器不向系统转发电量，当前显示的是手动设置值。",
                     "设备识别与连接状态仍为实时读取；换用标准 HID 电量固件后会自动切回自动。"]
        elif pct is None:
            lines = ["没有检测到标准电量通道（HID Battery Strength），可手动设置一个值。",
                     "键盘有线连接时通常不提供电量，属正常现象。"]
        else:
            lines = ["电量来自系统标准通道，无需手动干预。",
                     "托盘图标每 30 秒随刷新结果更新。"]
        for index, line in enumerate(lines):
            text(d, (DETAIL_X + 20, 558 + index * 22),
                 ellipsis(line, 12, DETAIL_W - 40, False), 12, DIM)

    def _editor(self, d, pct):
        value = self.drag_value if self.drag_value is not None else (pct or 0)
        box = (DETAIL_X, ACTION_Y - 10, DETAIL_X + DETAIL_W, ACTION_Y + 116)
        round_rect(d, box, 16, fill=PANEL_HI, outline=ACCENT_DIM)
        text(d, (DETAIL_X + 20, ACTION_Y + 4), "手动设置电量", 13, TEXT, True)
        text(d, (DETAIL_X + DETAIL_W - 20, ACTION_Y + 2), "{}%".format(value),
             18, battery_tone(value), True, "ra")
        text(d, (DETAIL_X + 20, ACTION_Y + 26),
             "接收器不转发电量时用它兜底；改回自动会立刻重新读取。", 11, DIM)

        x0, x1 = DETAIL_X + 20, DETAIL_X + DETAIL_W - 120
        y = ACTION_Y + 54
        self.slider_span = (x0, x1)
        round_rect(d, (x0, y - 3, x1, y + 3), 3, fill=(34, 42, 56))
        span = int((x1 - x0) * value / 100.0)
        round_rect(d, (x0, y - 3, x0 + max(3, span), y + 3), 3, fill=battery_tone(value))
        knob = x0 + span
        d.ellipse((knob - 9, y - 9, knob + 9, y + 9), fill=WHITE + (255,))
        d.ellipse((knob - 5, y - 5, knob + 5, y + 5), fill=battery_tone(value) + (255,))
        self.hits.append(((x0 - 8, y - 16, x1 + 8, y + 16), "slider"))

        self._button(d, (DETAIL_X + 20, y + 20, DETAIL_X + 104, y + 54),
                     "保存", True, "save")
        self._button(d, (DETAIL_X + 114, y + 20, DETAIL_X + 198, y + 54),
                     "取消", False, "cancel")
        self._button(d, (DETAIL_X + 208, y + 20, DETAIL_X + 320, y + 54),
                     "改为自动", False, "auto")

    def _settings(self, d):
        """设置页：托盘图标、显示规则、开机自启、刷新节奏。"""
        s = self.settings
        card = (PAD, 96, W - PAD, 316)
        round_rect(d, card, 16, fill=PANEL, outline=STROKE)
        text(d, (PAD + 24, 112), "通知区与启动", 14, TEXT, True)
        text(d, (PAD + 24, 136), "改动立即生效，不需要重启程序。", 11, DIM)

        rows = (
            ("show_icons", "在通知区显示设备图标",
             "关闭后只留一枚程序入口图标，单击它仍能回到这里", s["show_icons"]),
            ("only_battery", "仅显示有电量的设备",
             "关闭后，在位的设备即使读不到电量也会占一个图标", s["only_battery"]),
            ("autostart", "开机自动启动",
             "登录 Windows 后静默进入托盘，不弹窗、不打扰", core.is_autostart()),
        )
        for index, (key, title, sub, on) in enumerate(rows):
            y = 166 + index * 50
            text(d, (PAD + 24, y), title, 13, TEXT)
            text(d, (PAD + 24, y + 19), sub, 11, DIM)
            self._switch(d, W - PAD - 24 - 52, y - 2, on, "toggle:" + key)

        card = (PAD, 332, W - PAD, 460)
        round_rect(d, card, 16, fill=PANEL, outline=STROKE)
        text(d, (PAD + 24, 348), "自动刷新", 14, TEXT, True)
        text(d, (PAD + 24, 372), "电量与连接状态的更新节奏；插拔设备后会立刻刷新一次。",
             11, DIM)
        for index, sec in enumerate(core.REFRESH_CHOICES):
            bx = PAD + 24 + index * 112
            chip = (bx, 394, bx + 100, 430)
            active = sec == s["refresh_seconds"]
            hovered = self.hover == "interval:{}".format(sec)
            round_rect(d, chip, 18, fill=ACCENT if active else (
                PANEL_HI if hovered else CHIP),
                outline=ACCENT if active else (STROKE if not hovered else ACCENT_DIM))
            text(d, ((chip[0] + chip[2]) / 2.0, (chip[1] + chip[3]) / 2.0),
                 "{} 秒".format(sec), 12, WHITE if active else MUTED, True, "mm")
            self.hits.append((chip, "interval:{}".format(sec)))

        card = (PAD, 476, W - PAD, 600)
        round_rect(d, card, 16, fill=PANEL, outline=STROKE)
        text(d, (PAD + 24, 492), "关于快捷方式", 14, TEXT, True)
        lines = ("桌面与开始菜单的快捷方式会直接打开本界面；单击托盘图标同样进入这里。",
                 "开机自启是静默启动，只进托盘不弹窗——两条路径互不干扰。",
                 "关闭「显示设备图标」后托盘仍保留一枚程序图标，单击即可回来重新开启。")
        for index, line in enumerate(lines):
            text(d, (PAD + 24, 520 + index * 24),
                 ellipsis(line, 12, W - PAD * 2 - 48, False), 12, DIM)

    def _switch(self, d, x, y, on, action):
        """胶囊开关：开=蓝底白钮靠右，关=深灰底白钮靠左。"""
        w, h = 52, 28
        box = (x, y, x + w, y + h)
        hovered = self.hover == action
        round_rect(d, box, h / 2.0, fill=ACCENT if on else (44, 52, 66),
                   outline=ACCENT if on else (ACCENT_DIM if hovered else STROKE))
        r = 10
        cx = x + w - r - 4 if on else x + r + 4
        cy = y + h / 2.0
        d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=WHITE + (255,))
        self.hits.append((box, action))

    def _footer(self, d):
        d.line((PAD, FOOTER_Y - 14, W - PAD, FOOTER_Y - 14), fill=STROKE + (255,))
        detected = sum(1 for k in core.KINDS if self.device(k).get("detected"))
        text(d, (PAD, FOOTER_Y),
             "已连接 {} 台 · 每 {} 秒自动刷新 · 免驱动本地读取".format(
                 detected, self.settings["refresh_seconds"]),
             12, DIM)

        if self.view == "settings":
            text(d, (W - PAD, FOOTER_Y), "设置保存在程序目录的 settings.json",
                 12, DIM, anchor="ra")
            return

        box = (W - PAD - 112, FOOTER_Y - 8, W - PAD, FOOTER_Y + 22)
        on = core.is_autostart()
        hovered = self.hover == "autostart"
        round_rect(d, box, 15, fill=PANEL_HI if hovered else PANEL,
                   outline=ACCENT_DIM if hovered else STROKE)
        text(d, ((box[0] + box[2]) / 2.0, FOOTER_Y + 7),
             "开机自启：" + ("开" if on else "关"), 12, ACCENT if on else MUTED,
             anchor="mm")
        self.hits.append((box, "autostart"))

    # ---- 组件 ----------------------------------------------------------- #
    def _button(self, d, box, label, primary=False, action=None):
        hovered = self.hover == action
        if primary:
            fill, outline, color = (ACCENT if hovered else ACCENT_DIM), ACCENT, WHITE
        else:
            fill = PANEL_HI if hovered else CHIP
            outline = ACCENT_DIM if hovered else STROKE
            color = TEXT
        round_rect(d, box, 14, fill=fill, outline=outline)
        text(d, ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0), label, 13,
             color, True, "mm")
        if action:
            self.hits.append((box, action))

    def _chip(self, d, x, y, label, color):
        w = 26 + int(font(12).getlength(label))
        box = (x, y, x + w, y + 24)
        round_rect(d, box, 12, fill=CHIP)
        d.ellipse((x + 8, y + 9, x + 14, y + 15), fill=color + (255,))
        text(d, (x + 19, y + 4), label, 12, MUTED)
        return box


class Center(object):
    """Tk 窗口：把 Painter 画好的位图贴到 Canvas，处理事件与刷新。"""

    def __init__(self, state):
        import tkinter as tk
        from PIL import ImageTk
        self.tk = tk
        self.ImageTk = ImageTk
        self.state = state
        self.root = tk.Tk()
        self.root.title("外设中心 · Peripheral Center")
        self.root.geometry("{}x{}".format(W, H))
        self.root.resizable(False, False)
        self.root.configure(bg="#%02x%02x%02x" % BG)
        self.canvas = tk.Canvas(self.root, width=W, height=H, highlightthickness=0,
                                bd=0, bg="#%02x%02x%02x" % BG)
        self.canvas.pack(fill="both", expand=True)

        self.selected = "mouse"
        self.view = "devices"
        self.hover = None
        self.editing = False
        self.drag_value = None
        self.painter = Painter({}, self.selected, view=self.view)
        self.photo = None
        self.image_id = self.canvas.create_image(0, 0, anchor="nw")
        self.last_seen = None

        self.root.protocol("WM_DELETE_WINDOW", self.hide)
        self.canvas.bind("<Button-1>", self._on_click)
        self.canvas.bind("<ButtonRelease-1>", self._on_release)
        self.canvas.bind("<Motion>", self._on_motion)
        self.canvas.bind("<Leave>", lambda e: self._set_hover(None))
        self.tick()

    # ---- 窗口 ----------------------------------------------------------- #
    def show(self, view=None):
        if view in ("devices", "settings"):
            self.view = view
        self.root.deiconify()
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.after(400, lambda: self.root.attributes("-topmost", False))
        try:
            self.root.focus_force()
        except Exception:
            pass
        self.render()
        core.start_refresh(force=True)

    def hide(self):
        self.root.withdraw()

    def data(self):
        data = self.state.get("data") or {}
        # 尚未完成首次采集时先给一份占位数据，避免空白窗口
        return data if data.get("mouse") else {}

    # ---- 事件 ----------------------------------------------------------- #
    def _hit(self, x, y):
        for (x0, y0, x1, y1), action in reversed(self.painter.hits):
            if x0 <= x <= x1 and y0 <= y <= y1:
                return action
        return None

    def _on_motion(self, event):
        if self.drag_value is not None:
            self._slide(event.x)
            return
        self._set_hover(self._hit(event.x, event.y))

    def _on_click(self, event):
        action = self._hit(event.x, event.y)
        if not action:
            return
        if action == "slider":
            self._slide(event.x)
        elif action.startswith("view:"):
            self.view = action.split(":", 1)[1]
            self.editing = False
            self.drag_value = None
            self.render()
        elif action.startswith("toggle:"):
            self._toggle(action.split(":", 1)[1])
        elif action.startswith("interval:"):
            core.set_setting("refresh_seconds", int(action.split(":", 1)[1]))
            self.render()
        elif action.startswith("sel:"):
            self.selected = action.split(":", 1)[1]
            self.editing = False
            self.drag_value = None
            self.render()
        elif action == "refresh":
            core.start_refresh(force=True)
        elif action == "edit":
            self.editing = True
            self.drag_value = self.painter.device(self.selected).get("pct")
            self.render()
        elif action == "cancel":
            self.editing = False
            self.drag_value = None
            self.render()
        elif action == "save":
            if self.drag_value is not None:
                core.set_battery_override(self.selected, int(self.drag_value))
            self.editing = False
            self.drag_value = None
            self.root.after(500, self.render)
        elif action == "auto":
            core.set_battery_override(self.selected, None)
            self.editing = False
            self.drag_value = None
            self.root.after(500, self.render)
        elif action.startswith("conn:"):
            core.set_connection_override(self.selected, action.split(":", 1)[1])
            self.root.after(500, self.render)
        elif action == "autostart":
            core.toggle_autostart()
            self.render()

    def _on_release(self, event):
        # 松手后保留拖动值（点「保存」才写盘），不要弹回原值
        return

    def _toggle(self, key):
        """开关：autostart 走快捷方式文件，其余写 settings.json。"""
        started = time.perf_counter()
        if key == "autostart":
            core.toggle_autostart()
        else:
            core.set_setting(key, not core.get_settings().get(key))
        after_set = time.perf_counter()
        self.render()
        done = time.perf_counter()
        core.log_timing("click {} 设置 {:.1f}ms 重绘 {:.1f}ms 合计 {:.1f}ms".format(
            key, (after_set - started) * 1000.0,
            (done - after_set) * 1000.0, (done - started) * 1000.0))

    def _slide(self, x):
        x0, x1 = self.painter.slider_span
        pct = int(round((x - x0) * 100.0 / max(1, x1 - x0)))
        pct = max(0, min(100, pct))
        if pct != self.drag_value:
            self.drag_value = pct
            self.render()

    def _set_hover(self, target):
        if target != self.hover:
            self.hover = target
            self.render()

    # ---- 刷新 ----------------------------------------------------------- #
    def tick(self):
        _drain(self)
        data = self.data()
        stamp = data.get("updated_at")
        if stamp != self.last_seen:
            self.last_seen = stamp
            self.render()
        self.root.after(400, self.tick)

    def render(self):
        if self.root.state() == "withdrawn":
            return
        painter = Painter(self.data(), self.selected, self.hover, self.editing,
                          self.drag_value, self.view, core.get_settings())
        img, hits = painter.render()
        self.painter = painter
        self.photo = self.ImageTk.PhotoImage(img)
        self.canvas.itemconfig(self.image_id, image=self.photo)

    def run(self):
        self.render()
        self.root.mainloop()


_GUI = {"center": None, "starting": False, "lock": threading.Lock()}
_REQUESTS = []


def _request(kind, view=None):
    """跨线程唤起/隐藏：只入队，真正操作 Tk 的是 Tk 线程里的 tick()。"""
    _REQUESTS.append((kind, view))


def _drain(center):
    while _REQUESTS:
        kind, view = _REQUESTS.pop(0)
        if kind == "show":
            center.show(view)
        else:
            center.hide()


def _run(state, show=True, view="devices"):
    center = Center(state)
    center.view = view
    if not show:
        center.root.withdraw()
    _GUI["center"] = center
    _GUI["starting"] = False
    center.run()


def launch(state, blocking=False, show=True, view="devices"):
    """打开（或唤到前台）设备中心，可在任意线程调用。

    view 决定落在哪一页："devices"（默认）或 "settings"。
    注意：这里绝不直接调用 Tk 接口——Tk 只在它自己的线程里被使用，
    跨线程一律通过 _REQUESTS 队列，否则 mainloop 空转时会死锁。
    """
    kind = "show" if show else "hide"
    with _GUI["lock"]:
        if _GUI["center"] is not None or _GUI["starting"]:
            _request(kind, view)
            return
        _GUI["starting"] = True

    if blocking:
        try:
            _run(state, show, view)
        finally:
            _GUI["starting"] = False
        return

    threading.Thread(target=_run, args=(state, show, view), daemon=True).start()


def main():
    """命令行出图，用于核对版式：--shot out.png [--demo]"""
    import argparse
    import json
    parser = argparse.ArgumentParser(description="外设中心预览")
    parser.add_argument("--shot", default="center_preview.png")
    parser.add_argument("--demo", action="store_true")
    parser.add_argument("--edit", action="store_true", help="展示手动设置电量面板")
    parser.add_argument("--view", default="devices", choices=("devices", "settings"),
                        help="出图哪一页：设备 / 设置")
    parser.add_argument("--selected", default="headset")
    args = parser.parse_args()

    data = core.demo_status() if args.demo else core.collect_status()
    painter = Painter(data, args.selected, None, args.edit,
                      72 if args.edit else None, args.view, core.get_settings())
    img, _ = painter.render()
    img.convert("RGB").save(args.shot)
    print(json.dumps({"shot": os.path.abspath(args.shot),
                      "devices": {k: data.get(k, {}).get("label") for k in core.KINDS}},
                     ensure_ascii=False))


if __name__ == "__main__":
    main()
