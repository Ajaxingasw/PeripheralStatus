# -*- coding: utf-8 -*-
"""
外设状态：任务栏托盘电量指示 + 设备中心

托盘按「一类设备一枚图标」显示：鼠标 / 键盘 / 耳机，横向相邻。
- 只有读得到电量的设备才占位，读不到就整枚撤掉（见 in_tray）
- 图标为透明底细线条：左上设备轮廓、右上连接类型（蓝牙/2.4G/有线）、下半电量条
- 电量配色 0-20% 红 / 20-50% 黄 / 50-100% 绿；线条颜色跟随任务栏深浅色
- 图标按系统真实托盘像素（16/20/24/32…）原生渲染，≤16px 走整像素点阵，其余 4× 超采样
- 图标在任务栏上强制「始终显示」，不被折叠进溢出面板（见 promote_tray_icons）
- 品牌/用量来自 HID 固件字符串；电量优先 Windows 电池接口与 HID 标准字段
- 每次刷新写 status_report.json；右键可手动修正连接方式
- 每 30 秒自动刷新一次，一次 HID 枚举完成 品牌 / 用量 / 电量 采集

依赖: pywin32, Pillow
运行: pythonw tray_status.py
调试: python tray_status.py --debug
HID: python tray_status.py --hid
电量探测: python tray_status.py --hid-battery
预览: python tray_status.py --preview
演示: pythonw tray_status.py --demo
卸载: PeripheralStatusTray.exe --uninstall
"""

import argparse
import contextlib
import ctypes
import importlib.util
import io
import json
import os
import re
import struct
import subprocess
import sys
import tempfile
import threading
import time
import winreg
from collections import namedtuple
from ctypes import wintypes
from datetime import datetime

import pythoncom
import win32api
import win32com.client
import win32con
import win32gui
from PIL import Image, ImageDraw, ImageFont
from win32com.shell import shell, shellcon

# 关键：打包后入口脚本是以 __main__ 运行的，而 peripheral_center 里写的是
# `import tray_status`——那会再加载一份模块副本，两份 STATE 互不相干。设置页
# 改完开关只通知到了副本（它没有托盘窗口句柄），真正的托盘线程要等下一次定时
# 刷新才读到，表现就是「点了开关，图标过很久才变」。
# 把入口模块提前登记成 tray_status，保证整个进程只有一份状态。
sys.modules.setdefault("tray_status", sys.modules[__name__])

APP_NAME = "外设状态"
APP_VERSION = "2.0.1"
TITLE = "鼠标键盘状态"
CLASS_TRAY = "PeripheralStatusTrayClass"
WM_TRAY = win32con.WM_USER + 20
WM_APP_REFRESH = win32con.WM_APP + 1
WM_APP_TIMER = win32con.WM_APP + 2
WM_APP_CENTER = win32con.WM_APP + 3
WM_APP_ICONS = win32con.WM_APP + 4

ICON_MOUSE = 1001
ICON_KEYBOARD = 1002
ICON_HEADSET = 1003
ICON_OF = {"mouse": ICON_MOUSE, "keyboard": ICON_KEYBOARD, "headset": ICON_HEADSET}
KINDS = ("mouse", "keyboard", "headset")
KIND_LABEL = {"mouse": "鼠标", "keyboard": "键盘", "headset": "耳机"}
# 刷新间隔不写死：默认 30 秒，可在设备中心「设置」里改（见 DEFAULT_SETTINGS）。

# 托盘槽位是正方形，母版也就必须是正方形；
# 实际画布按系统当前托盘像素动态决定（见 tray_icon_px）。
ICON_SIZE = 64
ICON_SS = 4                     # 超采样倍数：4 倍绘制再降采样，细线条才平滑
SM_CXSMICON = 49

# 电量分段配色（用户指定：0-20 红 / 20-50 黄 / 50-100 绿）
LEVEL_RED = (239, 68, 68)
LEVEL_RED_LIGHT = (220, 38, 38)
LEVEL_YELLOW = (234, 179, 8)
LEVEL_YELLOW_LIGHT = (202, 138, 4)
LEVEL_GREEN = (34, 197, 94)
LEVEL_GREEN_LIGHT = (22, 163, 74)
LEVEL_NONE = (148, 163, 184)

# 透明底上的线条颜色：深色任务栏用浅色线，浅色任务栏用深色线
INK_ON_DARK = (246, 248, 251, 255)
INK_ON_LIGHT = (32, 40, 54, 255)

CONN_LABEL = {"bluetooth": "蓝牙", "2.4g": "2.4G 无线", "wired": "有线",
              "none": "未检测到"}

# --------------------------------------------------------------------------- #
# 厂商私有电量
#
# 大量无线外设（尤其 2.4G 游戏外设）不实现 HID 标准的 Battery Strength
# （usage page 0x06 / usage 0x20），而是回一帧厂商自定义报文，电量藏在某个
# 字节里。这里按「尾部非零字节 = 百分比」解析，但**不盲信单帧**：
#
#   1. 已实测确认的型号写进 VENDOR_BATTERY_KNOWN，直接按表读；
#   2. 没登记的型号要求**至少两处报文给出同一个值**才采信，否则宁可不显示。
#
# 第 2 条是必需的：本机耳机只有一条可读报文 `ED 02 02 0E`（尾部 0x0E=14），
# 键盘有一条 `… 08`（尾部 8），单帧硬猜就会把 14 / 8 当成电量显示出去。
# --------------------------------------------------------------------------- #
VENDOR_BATTERY_KNOWN = {
    # 迈从 K7 Ultra（2.4G 接收器）：0xFF0B 集合的 0x2A 帧，
    # 实测 `2A 01 00 00 04 15 40 00 00 62 …`，尾部非零字节 0x62 = 98%。
    ("3837", "1001"): (0xFF0B, 0x2A),
}
VENDOR_MIN_VOTES = 2          # 推断结果至少要有两处报文互相印证


WIRELESS_DONGLE_VIDS = {
    "046D", "1B1C", "1532", "0B05", "258A", "2DC8",
    "320F", "3837", "2E7E", "291D",
}
# 已实测确认的连接方式，优先于任何启发式推断。
# 有线键盘同样会暴露鼠标集合（多媒体键），所以「同一 VID/PID 同时出现在
# 鼠标和键盘列表」不能作为 2.4G 的判据，必须按具体型号区分。
CONN_KNOWN = {
    "3837_1001": "2.4g",    # 迈从 K7 Ultra，2.4G 接收器
    "320F_5088": "2.4g",    # Telink 2.4G 键盘接收器（Wireless Gaming Keyboard）
    "320F_5055": "wired",   # Crush 80 有线（插数据线后出现的新 PID）
    "291D_385D": "2.4g",    # 迈从 V9 PRO 耳机，C-Media 2.4G 音频接收器
}

# 已确认的耳机型号：2.4G 音频接收器的产品字符串较笼统，按 VID/PID 补全品牌型号。
# 电量仍只从标准 HID 或可信私有报文读取，不使用人工填值。
HEADSET_KNOWN = {
    "291D_385D": {"brand": "迈从 MCHOSE", "model": "V9 PRO"},
}

VENDORS = {
    "046D": "罗技 Logitech", "1532": "雷蛇 Razer", "1B1C": "海盗船 Corsair",
    "045E": "微软 Microsoft", "0B05": "华硕 ASUS", "1044": "微星 MSI",
    "1462": "微星 MSI", "04F2": "群光 Chicony", "8087": "英特尔 Intel",
    "0951": "金士顿 Kingston", "05AC": "苹果 Apple", "054C": "索尼 Sony",
    "18D1": "谷歌 Google", "2E7E": "罗技 Logitech", "1A86": "沁恒 WCH",
    "1D6B": "Linux Foundation",
}

# HID 厂商字符串里常见的关键字 -> 中文品牌
BRAND_MAP = [
    ("MCHOSE", "迈从"), ("LOGITECH", "罗技"), ("RAZER", "雷蛇"),
    ("CORSAIR", "海盗船"), ("MICROSOFT", "微软"), ("ASUS", "华硕"),
    ("ROG", "ROG"), ("MSI", "微星"), ("HYPERX", "HyperX"),
    ("STEELSERIES", "赛睿"), ("KEYCHRON", "Keychron"), ("AKKO", "Akko"),
    ("DAREU", "达尔优"), ("RAPOO", "雷柏"), ("A4TECH", "双飞燕"),
    ("SONY", "索尼"), ("APPLE", "苹果"), ("SAMSUNG", "三星"),
    ("HONOR", "荣耀"), ("HUAWEI", "华为"), ("XIAOMI", "小米"),
]
# 这些型号属于耳机/音箱，不能当鼠标识别
HEADSET_KEYWORDS = ("V9 PRO", "V9PRO", "HEADSET", "HEADPHONE", "耳机", "音箱")

# 芯片/方案商名字，不是用户看到的品牌
CHIP_VENDORS = {
    "REALTEK", "TELINK", "C-MEDIA", "C-MEDIA ELECTRONICS INC", "NUVOTON",
    "HOLTEK", "SONIX", "MICROCHIP", "GENERAL", "VIA", "NXP", "BROADCOM",
}

GENERIC_MANUFACTURERS = {
    "", "unknown", "microsoft", "(标准系统设备)", "(标准键盘)",
    "(standard system devices)", "(standard keyboard)",
}
GENERIC_NAMES = {
    "", "hid-compliant mouse", "hid keyboard device", "usb 输入设备",
    "enhanced (101 or 102 keys)", "增强型(101 或 102 键)",
}
# 通用接收器/公版固件常见的匿名产品名，不代表具体型号。
# 同一键盘同时插着无线接收器和数据线时，二者都会出现，
# 真实型号名（如 Crush 80）应优先于这种匿名名。
GENERIC_PRODUCTS = {
    "", "WIRELESS GAMING KEYBOARD", "USB KEYBOARD", "WIRELESS KEYBOARD",
    "HID INTERFACE", "USB INPUT DEVICE", "KEYBOARD",
}
BATTERY_STATE_TEXT = {
    1: "放电中", 2: "接通电源", 3: "已充满", 4: "电量低", 5: "电量极低",
    6: "充电中", 7: "充电中(低)", 8: "充电中(极低)", 9: "未知", 10: "部分充电",
}

STATE = {
    "hwnd_tray": None,
    "data": None,
    "icons": {},          # icon_id -> True，已注册到通知区
    "hicons": {},         # icon_id -> HICON，需要手动 DestroyIcon
    "icon_sig": {},       # icon_id -> 上次绘制用的签名，避免每轮重复渲染
    "refresh_thread": None,
    "stop_event": threading.Event(),
    "refresh_event": threading.Event(),   # 刷新间隔被改时唤醒定时线程重排
    "taskbar_restart": None,
    "fallback_tip": None,
    "demo": False,
}

# 图标注册/删除要串行：界面线程（点开关）和托盘线程（定时刷新）会同时调
# update_icons()，同一个 UID 并发 NIM_ADD 会失败，表现成「开关点了没反应」。
_ICON_LOCK = threading.RLock()

# --------------------------------------------------------------------------- #
# 通用工具
# --------------------------------------------------------------------------- #

def attr(obj, name, default=""):
    try:
        value = getattr(obj, name, default)
        return "" if value is None else str(value)
    except Exception:
        return default


def parse_vid_pid(text):
    text = text or ""
    m = re.search(r"VID_([0-9A-Fa-f]{4})", text)
    vid = m.group(1).upper() if m else ""
    m = re.search(r"PID_([0-9A-Fa-f]{4})", text)
    pid = m.group(1).upper() if m else ""
    return vid, pid


def device_key(device):
    return "{}_{}".format(device.get("vid") or "NA", device.get("pid") or "NA")


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def json_config(name):
    """配置文件优先放在程序目录（便携），不可写时退回 %APPDATA%。

    可写性探测用「建一个临时文件再删掉」，不能用 open(path, "a")——
    那样会在程序目录留下 0 字节的空配置文件，之后每次读取都要走一遍异常。
    """
    local = os.path.join(app_dir(), name)
    fallback = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), name)
    if os.path.exists(local):
        return local
    try:
        fd, probe = tempfile.mkstemp(prefix=".probe_", suffix=".tmp", dir=app_dir())
        os.close(fd)
        os.remove(probe)
        return local
    except Exception:
        return fallback


def load_json(name):
    try:
        with open(json_config(name), "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_json(name, data):
    """先写临时文件再原子替换，避免刷新线程与菜单同时写导致文件损坏。"""
    path = json_config(name)
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    except Exception:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except Exception:
            pass


def load_overrides():
    return load_json("connections.json")


# --------------------------------------------------------------------------- #
# 偏好设置（settings.json）：界面与右键菜单共享，改完立即生效
# --------------------------------------------------------------------------- #

SETTINGS_FILE = "settings.json"
DEFAULT_SETTINGS = {
    "show_icons": True,        # 在通知区显示设备图标
    "only_battery": True,      # 只显示读得到电量的设备
    "refresh_seconds": 30,     # 自动刷新间隔
}
REFRESH_CHOICES = (15, 30, 60, 120)


_SETTINGS_CACHE = {"stamp": None, "value": None}


def get_settings():
    """读偏好设置；缺失或类型不对的项回落到默认值，绝不因坏文件崩溃。

    结果按文件修改时间缓存——in_tray() 每轮要为每台设备调用，不能反复读盘。
    """
    path = json_config(SETTINGS_FILE)
    try:
        stamp = os.path.getmtime(path)
    except OSError:
        stamp = None
    if _SETTINGS_CACHE["stamp"] == stamp and _SETTINGS_CACHE["value"] is not None:
        return _SETTINGS_CACHE["value"]

    saved = load_json(SETTINGS_FILE)
    settings = dict(DEFAULT_SETTINGS)
    if isinstance(saved.get("show_icons"), bool):
        settings["show_icons"] = saved["show_icons"]
    if isinstance(saved.get("only_battery"), bool):
        settings["only_battery"] = saved["only_battery"]
    if saved.get("refresh_seconds") in REFRESH_CHOICES:
        settings["refresh_seconds"] = saved["refresh_seconds"]
    _SETTINGS_CACHE["stamp"] = stamp
    _SETTINGS_CACHE["value"] = settings
    return settings


def set_setting(key, value):
    """写一项偏好并立刻生效：图标增删 / 刷新节奏都会跟着变。"""
    if key not in DEFAULT_SETTINGS:
        return get_settings()
    data = load_json(SETTINGS_FILE)
    data[key] = value
    save_json(SETTINGS_FILE, data)
    _SETTINGS_CACHE["stamp"] = None
    _SETTINGS_CACHE["value"] = None
    if key == "refresh_seconds":
        STATE["refresh_event"].set()       # 唤醒定时线程按新间隔重排
    started = time.perf_counter()
    changed = request_icon_update()        # 图标当场增删，不等下一轮刷新
    icons_ms = (time.perf_counter() - started) * 1000.0
    if key == "show_icons" and value:
        # 重扫放到 1.5 秒后：立刻扫的话，扫描一结束图标会被重绘一次，
        # 用户看到的就是「图标出来了、过一下又变一下」——像卡顿。
        schedule_refresh(1.5)
    log_timing("toggle {}={} 图标同步 {:.1f}ms 变更={}".format(
        key, value, icons_ms, changed))
    return get_settings()


def schedule_refresh(delay):
    """延后重扫：开关那一刻只动图标，等视觉稳定了再更新读数。"""
    def worker():
        time.sleep(delay)
        try:
            start_refresh()
        except Exception as exc:
            log_error("延后重扫失败: {}".format(exc))

    threading.Thread(target=worker, daemon=True).start()


def set_connection_override(kind, value):
    data = STATE["data"]
    if not data or kind not in data:
        return
    key = data[kind].get("key")
    if not key:
        return
    overrides = load_overrides()
    if value == "auto":
        overrides.pop(key, None)
    else:
        overrides[key] = value
    save_json("connections.json", overrides)
    start_refresh(force=True)


def write_status_report(data):
    """把真实电量、电量来源和连接状态写入 status_report.json。"""
    report = {
        "updated_at": datetime.now().isoformat(timespec="seconds"),
        "devices": {},
    }
    for kind in KINDS:
        info = data.get(kind, {}) if isinstance(data, dict) else {}
        report["devices"][kind] = {
            "detected": bool(info.get("detected")),
            "label": info.get("label"),
            "connection": CONN_LABEL.get(info.get("conn"), info.get("conn")),
            "battery_percent": info.get("pct"),
            "battery_source": info.get("source") or "无电量数据",
            "device_key": info.get("key"),
            "shown_in_tray": in_tray(info),
        }
    report["error"] = data.get("error") if isinstance(data, dict) else None
    save_json("status_report.json", report)
    return report


# --------------------------------------------------------------------------- #
# HID 访问层：一次枚举拿齐「固件品牌名 / 顶层用途 / 标准电量字段」
# 原来 strings、usage、battery 各写了一遍 SetupAPI 样板，这里统一封装。
# --------------------------------------------------------------------------- #

GENERIC_READ = 0x80000000
GENERIC_WRITE = 0x40000000
GENERIC_RW = GENERIC_READ | GENERIC_WRITE
FILE_SHARE_RW = 0x00000003
OPEN_EXISTING = 3
HIDP_STATUS_SUCCESS = 0x00110000
DIGCF_PRESENT = 0x02
DIGCF_DEVICEINTERFACE = 0x10
INVALID_HANDLE = wintypes.HANDLE(-1).value


class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", wintypes.DWORD), ("Data2", wintypes.WORD),
        ("Data3", wintypes.WORD), ("Data4", ctypes.c_ubyte * 8),
    ]


class _HidAttributes(ctypes.Structure):
    _fields_ = [
        ("Size", wintypes.DWORD), ("VendorID", wintypes.WORD),
        ("ProductID", wintypes.WORD), ("VersionNumber", wintypes.WORD),
    ]


class _InterfaceData(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD), ("InterfaceClassGuid", _GUID),
        ("Flags", wintypes.DWORD), ("Reserved", ctypes.c_void_p),
    ]


class _HidCaps(ctypes.Structure):
    _fields_ = [
        ("Usage", wintypes.USHORT), ("UsagePage", wintypes.USHORT),
        ("InputReportByteLength", wintypes.USHORT),
        ("OutputReportByteLength", wintypes.USHORT),
        ("FeatureReportByteLength", wintypes.USHORT),
        ("Reserved", wintypes.USHORT * 17),
        ("NumberLinkCollectionNodes", wintypes.USHORT),
        ("NumberInputButtonCaps", wintypes.USHORT),
        ("NumberInputValueCaps", wintypes.USHORT),
        ("NumberInputDataIndices", wintypes.USHORT),
        ("NumberOutputButtonCaps", wintypes.USHORT),
        ("NumberOutputValueCaps", wintypes.USHORT),
        ("NumberOutputDataIndices", wintypes.USHORT),
        ("NumberFeatureButtonCaps", wintypes.USHORT),
        ("NumberFeatureValueCaps", wintypes.USHORT),
        ("NumberFeatureDataIndices", wintypes.USHORT),
    ]


HidDevice = namedtuple("HidDevice", "path handle vid pid caps")


class _HidApi(object):
    """hid.dll / setupapi.dll 的函数声明只配置一次。"""

    def __init__(self):
        self.hid = ctypes.WinDLL("hid.dll")
        self.setup = ctypes.WinDLL("setupapi.dll")
        self.kernel = ctypes.WinDLL("kernel32")
        hid, setup, kernel = self.hid, self.setup, self.kernel

        hid.HidD_GetHidGuid.argtypes = [ctypes.POINTER(_GUID)]
        hid.HidD_GetAttributes.argtypes = [wintypes.HANDLE, ctypes.POINTER(_HidAttributes)]
        hid.HidD_GetManufacturerString.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.ULONG]
        hid.HidD_GetProductString.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.ULONG]
        hid.HidD_GetPreparsedData.argtypes = [wintypes.HANDLE, ctypes.POINTER(ctypes.c_void_p)]
        hid.HidD_FreePreparsedData.argtypes = [ctypes.c_void_p]
        hid.HidP_GetCaps.argtypes = [ctypes.c_void_p, ctypes.POINTER(_HidCaps)]
        hid.HidD_GetFeature.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.ULONG]
        hid.HidD_GetInputReport.argtypes = [wintypes.HANDLE, ctypes.c_void_p, wintypes.ULONG]

        setup.SetupDiGetClassDevsW.argtypes = [
            ctypes.POINTER(_GUID), wintypes.LPCWSTR, wintypes.HWND, wintypes.DWORD]
        setup.SetupDiGetClassDevsW.restype = wintypes.HANDLE
        setup.SetupDiDestroyDeviceInfoList.argtypes = [wintypes.HANDLE]
        setup.SetupDiEnumDeviceInterfaces.argtypes = [
            wintypes.HANDLE, ctypes.c_void_p, ctypes.POINTER(_GUID),
            wintypes.DWORD, ctypes.POINTER(_InterfaceData)]
        setup.SetupDiGetDeviceInterfaceDetailW.argtypes = [
            wintypes.HANDLE, ctypes.POINTER(_InterfaceData), ctypes.c_void_p,
            wintypes.DWORD, ctypes.POINTER(wintypes.DWORD), ctypes.c_void_p]

        kernel.CreateFileW.argtypes = [
            wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
            wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        kernel.CreateFileW.restype = wintypes.HANDLE
        kernel.CloseHandle.argtypes = [wintypes.HANDLE]

    def open(self, path, access):
        handle = self.kernel.CreateFileW(path, access, FILE_SHARE_RW, None,
                                         OPEN_EXISTING, 0, 0)
        if handle in (None, 0, -1, INVALID_HANDLE):
            return None
        return handle

    def caps(self, handle):
        preparsed = ctypes.c_void_p()
        if not self.hid.HidD_GetPreparsedData(handle, ctypes.byref(preparsed)):
            return None
        try:
            caps = _HidCaps()
            if self.hid.HidP_GetCaps(preparsed, ctypes.byref(caps)) != HIDP_STATUS_SUCCESS:
                return None
            return caps
        finally:
            self.hid.HidD_FreePreparsedData(preparsed)


_HID_API = None


def hid_api():
    global _HID_API
    if _HID_API is None:
        _HID_API = _HidApi()
    return _HID_API


def iter_hid_devices(access_modes=(GENERIC_RW, GENERIC_READ, 0), limit=120):
    """逐个 yield 已打开的 HID 接口；句柄在 yield 结束后自动关闭。"""
    api = hid_api()
    guid = _GUID()
    api.hid.HidD_GetHidGuid(ctypes.byref(guid))
    hdev = api.setup.SetupDiGetClassDevsW(
        ctypes.byref(guid), None, 0, DIGCF_PRESENT | DIGCF_DEVICEINTERFACE)
    if not hdev or hdev == INVALID_HANDLE:
        return
    detail_size = 8 if ctypes.sizeof(ctypes.c_void_p) == 8 else 6
    try:
        for index in range(limit):
            iface = _InterfaceData()
            iface.cbSize = ctypes.sizeof(iface)
            if not api.setup.SetupDiEnumDeviceInterfaces(
                    hdev, None, ctypes.byref(guid), index, ctypes.byref(iface)):
                break
            required = wintypes.DWORD()
            api.setup.SetupDiGetDeviceInterfaceDetailW(
                hdev, ctypes.byref(iface), None, 0, ctypes.byref(required), None)
            if required.value < detail_size:
                continue
            path_buf = ctypes.create_string_buffer(required.value)
            ctypes.c_uint32.from_buffer(path_buf, 0).value = detail_size
            if not api.setup.SetupDiGetDeviceInterfaceDetailW(
                    hdev, ctypes.byref(iface), path_buf, required.value,
                    ctypes.byref(required), None):
                continue
            path = ctypes.wstring_at(ctypes.addressof(path_buf) + 4)

            handle = None
            for access in access_modes:
                handle = api.open(path, access)
                if handle:
                    break
            if not handle:
                continue
            try:
                attrs = _HidAttributes()
                attrs.Size = ctypes.sizeof(attrs)
                if not api.hid.HidD_GetAttributes(handle, ctypes.byref(attrs)):
                    continue
                yield HidDevice(path, handle,
                                "{:04X}".format(attrs.VendorID),
                                "{:04X}".format(attrs.ProductID),
                                api.caps(handle))
            finally:
                api.kernel.CloseHandle(handle)
    finally:
        api.setup.SetupDiDestroyDeviceInfoList(hdev)


def _read_hid_string(handle, fn):
    buf = ctypes.create_unicode_buffer(256)
    try:
        if fn(handle, buf, 512):
            return buf.value.strip()
    except Exception:
        pass
    return ""


def _read_report(api, dev, kind, length, report_id):
    report = (ctypes.c_ubyte * length)()
    report[0] = report_id
    fn = api.hid.HidD_GetFeature if kind == "feature" else api.hid.HidD_GetInputReport
    try:
        if not fn(dev.handle, ctypes.byref(report), length):
            return None
    except Exception:
        return None
    return bytes(report)


# HID 标准电量字段 = Usage Page 0x06（通用设备控制）/ Usage 0x20（Battery Strength）。
# 读取方式改用 HidP_GetValueCaps + HidP_GetUsageValue：
# 直接解析报告描述符要靠 IOCTL_HID_GET_REPORT_DESCRIPTOR，而这条 IOCTL
# 在本机所有 HID 设备上都返回 ERROR_INVALID_FUNCTION（旧实现因此从未生效）。
USAGE_PAGE_BATTERY = 0x06
USAGE_BATTERY_STRENGTH = 0x20
REPORT_TYPES = (("feature", 2), ("input", 0))


class _HidValueCaps(ctypes.Structure):
    """HIDP_VALUE_CAPS，pack=1 与 hidpi.h 的 72 字节布局一致。"""

    _pack_ = 1
    _fields_ = [
        ("UsagePage", wintypes.USHORT),
        ("ReportID", ctypes.c_ubyte),
        ("IsAlias", ctypes.c_ubyte),
        ("BitField", wintypes.USHORT),
        ("LinkCollection", wintypes.USHORT),
        ("LinkUsage", wintypes.USHORT),
        ("LinkUsagePage", wintypes.USHORT),
        ("IsRange", ctypes.c_ubyte),
        ("IsStringRange", ctypes.c_ubyte),
        ("IsDesignatorRange", ctypes.c_ubyte),
        ("IsAbsolute", ctypes.c_ubyte),
        ("HasNull", ctypes.c_ubyte),
        ("Reserved", ctypes.c_ubyte),
        ("BitSize", wintypes.USHORT),
        ("ReportCount", wintypes.USHORT),
        ("Reserved2a", wintypes.USHORT),
        ("Reserved2b", wintypes.USHORT),
        ("Reserved2c", wintypes.USHORT),
        ("Reserved2d", wintypes.USHORT),
        ("Reserved2e", wintypes.USHORT),
        ("UnitsExp", wintypes.ULONG),
        ("Units", wintypes.ULONG),
        ("LogicalMin", wintypes.LONG),
        ("LogicalMax", wintypes.LONG),
        ("PhysicalMin", wintypes.LONG),
        ("PhysicalMax", wintypes.LONG),
        ("UsageMin", wintypes.USHORT),
        ("UsageMax", wintypes.USHORT),
        ("StringMin", wintypes.USHORT),
        ("StringMax", wintypes.USHORT),
        ("DesignatorMin", wintypes.USHORT),
        ("DesignatorMax", wintypes.USHORT),
        ("DataIndexMin", wintypes.USHORT),
        ("DataIndexMax", wintypes.USHORT),
    ]


def _declare_hidp(hid):
    hid.HidP_GetValueCaps.argtypes = [
        ctypes.c_int, ctypes.POINTER(_HidValueCaps),
        ctypes.POINTER(wintypes.USHORT), ctypes.c_void_p]
    hid.HidP_GetValueCaps.restype = ctypes.c_long
    hid.HidP_GetUsageValue.argtypes = [
        ctypes.c_int, wintypes.USHORT, wintypes.USHORT, wintypes.USHORT,
        ctypes.POINTER(wintypes.ULONG), ctypes.c_void_p, ctypes.c_void_p,
        wintypes.ULONG]
    hid.HidP_GetUsageValue.restype = ctypes.c_long


def preparsed_data(api, handle):
    """取得 HID 预解析数据；失败返回 None。

    预解析数据是一次枚举内可复用的只读结构，用完必须 HidD_FreePreparsedData。
    """
    pre = ctypes.c_void_p()
    if not api.hid.HidD_GetPreparsedData(handle, ctypes.byref(pre)):
        return None
    return pre


def value_caps(api, pre, report_type):
    """列出某类报告里的全部字段（只取定位电量需要的信息）。"""
    _declare_hidp(api.hid)
    used = wintypes.USHORT(128)
    caps = (_HidValueCaps * 128)()
    status = api.hid.HidP_GetValueCaps(report_type, caps, ctypes.byref(used), pre)
    if status != HIDP_STATUS_SUCCESS:
        return []
    result = []
    for index in range(used.value):
        cap = caps[index]
        result.append({
            "page": cap.UsagePage,
            "usage": cap.UsageMin,
            "usage_max": cap.UsageMax,
            "report_id": cap.ReportID,
            "logical_max": cap.LogicalMax,
        })
    return result


def _battery_from_device(api, dev):
    """按 HID 标准 Battery Strength 字段读电量；读不到就返回 None（不猜）。"""
    caps = dev.caps
    if caps is None:
        return None
    pre = preparsed_data(api, dev.handle)
    if not pre:
        return None
    try:
        for name, report_type in REPORT_TYPES:
            length = (caps.FeatureReportByteLength if name == "feature"
                      else caps.InputReportByteLength)
            if not 2 <= length <= 256:
                continue
            caps_for_type = value_caps(api, pre, report_type)
            battery_caps = [cap for cap in caps_for_type
                            if cap["page"] == USAGE_PAGE_BATTERY
                            and cap["usage"] <= USAGE_BATTERY_STRENGTH <= max(
                                cap["usage_max"], cap["usage"])]
            report_ids = {cap["report_id"] for cap in battery_caps}
            for report_id in sorted(report_ids):
                raw = _read_report(api, dev, name, length, report_id)
                if raw is None:
                    continue
                # 让 Windows 自己按描述符算位偏移，避免手工解析出错
                buf = (ctypes.c_ubyte * len(raw)).from_buffer_copy(raw)
                value = wintypes.ULONG(0)
                status = api.hid.HidP_GetUsageValue(
                    report_type, USAGE_PAGE_BATTERY, 0, USAGE_BATTERY_STRENGTH,
                    ctypes.byref(value), pre, buf, len(raw))
                if status != HIDP_STATUS_SUCCESS:
                    continue
                logical_max = next((cap["logical_max"] for cap in battery_caps
                                    if cap["report_id"] == report_id
                                    and cap["logical_max"] > 0), 100)
                pct = (int(value.value) if logical_max == 100 else
                       int(round(value.value * 100.0 / logical_max)))
                if not 0 <= pct <= 100:
                    continue
                return {
                    "pct": pct,
                    "state": "自动探测",
                    "confidence": 99,
                    "raw": raw.hex(),
                    "source": "HID 标准电量（{} 0x{:02X}）".format(name, report_id),
                }
    finally:
        api.hid.HidD_FreePreparsedData(pre)
    return None


def _tail_percent(payload):
    """取报文尾部第一个非零字节当电量百分比；0 和 >100 一律不采信。

    厂商私有报文普遍会用 0x00 或 0xFF 把剩余字节填满，所以「末字节」要理解成
    「从尾部往前第一个有意义的字节」：`… 00 00 62 00 00` → 0x62 = 98%。
    满填充是 0xFF 的报文（例如 LED 配置位图）会得到 255，直接被 >100 挡掉。
    """
    for byte in reversed(payload):
        if byte:
            return byte if 1 <= byte <= 100 else None
    return None


def _vendor_reports(api, dev):
    """产出厂商私有集合里、设备自己声明过的报告：(page, kind, id, body)。"""
    caps = dev.caps
    if caps is None or caps.UsagePage < 0xFF00:
        return
    pre = preparsed_data(api, dev.handle)
    if not pre:
        return
    try:
        for name, rtype in REPORT_TYPES:
            length = (caps.FeatureReportByteLength if name == "feature"
                      else caps.InputReportByteLength)
            if not 2 <= length <= 256:
                continue
            ids = sorted({cap["report_id"] for cap in value_caps(api, pre, rtype)})
            for report_id in ids:
                raw = _read_report(api, dev, name, length, report_id)
                if not raw:
                    continue
                body = raw[1:] if report_id and raw[0] == report_id else raw
                yield caps.UsagePage, name, report_id, body
    finally:
        api.hid.HidD_FreePreparsedData(pre)


def _known_vendor_battery(api, dev, rule):
    """按已实测的型号规则读一帧，返回 (pct, 描述) 或 None。"""
    page, report_id = rule
    caps = dev.caps
    if caps is None or caps.UsagePage != page:
        return None
    for name in ("feature", "input"):
        length = (caps.FeatureReportByteLength if name == "feature"
                  else caps.InputReportByteLength)
        if not 2 <= length <= 256:
            continue
        raw = _read_report(api, dev, name, length, report_id)
        if not raw:
            continue
        body = raw[1:] if report_id and raw[0] == report_id else raw
        pct = _tail_percent(body)
        if pct is not None:
            return pct, "厂商私有报文（{} 0x{:02X}）".format(name, report_id)
    return None


def _consensus_percent(candidates):
    """多帧一致才采信；返回 (百分比, 票数)，不足时返回 (None, 最高票数)。"""
    votes = {}
    for pct in candidates:
        votes[pct] = votes.get(pct, 0) + 1
    if not votes:
        return None, 0
    pct, count = max(votes.items(), key=lambda item: (item[1], item[0]))
    return (pct, count) if count >= VENDOR_MIN_VOTES else (None, count)


def scan_hid():
    """一次枚举完成：固件品牌名、顶层用途、标准电量、厂商私有电量。

    返回 {"strings": {(vid,pid): (厂商, 产品)},
          "usage":   {(vid,pid): [[page, usage], ...]},
          "battery": {(vid,pid): {...}},
          "vendor":  {(vid,pid): {"pct", "source"}}}
    """
    api = hid_api()
    strings, usage, battery, vendor = {}, {}, {}, {}
    votes = {}
    try:
        with contextlib.closing(iter_hid_devices()) as devices:
            for dev in devices:
                key = (dev.vid, dev.pid)
                if key not in strings:
                    strings[key] = (
                        _read_hid_string(dev.handle, api.hid.HidD_GetManufacturerString),
                        _read_hid_string(dev.handle, api.hid.HidD_GetProductString))
                caps = dev.caps
                if caps is None:
                    continue
                usage.setdefault(key, set()).add((caps.UsagePage, caps.Usage))
                if key not in battery:
                    item = _battery_from_device(api, dev)
                    if item:
                        battery[key] = item
                if key in battery:
                    continue           # 有标准通道就不用碰私有报文
                rule = VENDOR_BATTERY_KNOWN.get(key)
                if rule:
                    hit = _known_vendor_battery(api, dev, rule)
                    if hit:
                        vendor[key] = {"pct": hit[0], "source": hit[1]}
                        continue
                for _page, _kind, _rid, body in _vendor_reports(api, dev):
                    pct = _tail_percent(body)
                    if pct is None:
                        continue
                    votes.setdefault(key, []).append(pct)
    except Exception:
        pass

    # 按「至少两处报文给出同一个值」采信本轮推断；不使用缓存，
    # 保证每次刷新都读取设备当前电量，避免充电/放电后图标滞后。
    for key, candidates in votes.items():
        pct, count = _consensus_percent(candidates)
        if pct is not None:
            vendor[key] = {"pct": pct, "source": "厂商私有报文（{} 处一致）".format(count)}
    return {
        "strings": strings,
        "usage": {k: sorted([list(u) for u in v]) for k, v in usage.items()},
        "battery": battery,
        "vendor": vendor,
    }


def battery_probe():
    """诊断用：列出每台设备的私有报文候选，方便给新厂商补 VENDOR_BATTERY_KNOWN。

    每项给出 {page, kind, id, tail, tail_hex, raw}：
    `tail` 就是「尾部第一个非零字节」，落在 1–100 才有可能是电量。
    """
    api = hid_api()
    result = []
    with contextlib.closing(iter_hid_devices()) as devices:
        for dev in devices:
            caps = dev.caps
            if caps is None or caps.UsagePage < 0xFF00:
                continue
            item = {"key": "{}_{}".format(dev.vid, dev.pid),
                    "page": "0x{:04X}".format(caps.UsagePage),
                    "usage": "0x{:04X}".format(caps.Usage)}
            if (dev.vid, dev.pid) in VENDOR_BATTERY_KNOWN:
                item["rule"] = "已登记 {}".format(
                    "0x{:04X}/0x{:02X}".format(*VENDOR_BATTERY_KNOWN[(dev.vid, dev.pid)]))
            candidates, samples = [], []
            for page, kind, report_id, body in _vendor_reports(api, dev):
                tail = _tail_percent(body)
                samples.append({
                    "page": "0x{:04X}".format(page), "type": kind,
                    "id": "0x{:02X}".format(report_id),
                    "tail": tail, "len": len(body),
                    "raw": body[:24].hex(),
                })
                if tail is not None:
                    candidates.append(tail)
            item["samples"] = samples[:12]
            item["candidates"] = candidates
            pct, count = _consensus_percent(candidates)
            item["verdict"] = ("采信 {}%（{} 处一致）".format(pct, count)
                               if pct is not None else
                               "票数不足，不采信（最高 {} 票）".format(count))
            result.append(item)
    return result


def hid_diagnose():
    """诊断用：列出每个 HID 接口的字段结构、可读报告与标准电量字段。"""
    api = hid_api()
    result = []
    with contextlib.closing(iter_hid_devices()) as devices:
        for dev in devices:
            caps = dev.caps
            entry = {
                "key": "{}_{}".format(dev.vid, dev.pid),
                "usage": [caps.UsagePage, caps.Usage] if caps else None,
                "path_tail": dev.path[-56:],
            }
            if caps is not None:
                entry["feature_len"] = caps.FeatureReportByteLength
                entry["input_len"] = caps.InputReportByteLength
                entry["battery"] = _battery_from_device(api, dev)
                reports = []
                for kind, length in (("feature", caps.FeatureReportByteLength),
                                     ("input", caps.InputReportByteLength)):
                    if not 2 <= length <= 256:
                        continue
                    for report_id in range(256):
                        raw = _read_report(api, dev, kind, length, report_id)
                        if raw is not None:
                            reports.append({"type": kind, "id": report_id, "raw": raw.hex()})
                entry["readable"] = len(reports)
                entry["reports"] = reports[:20]
            result.append(entry)
    return result


# --------------------------------------------------------------------------- #
# 设备采集
# --------------------------------------------------------------------------- #

def make_device(obj, kind):
    pnp = attr(obj, "PNPDeviceID")
    vid, pid = parse_vid_pid(pnp)
    return {
        "kind": kind, "name": attr(obj, "Name"),
        "manufacturer": attr(obj, "Manufacturer"),
        "pnp": pnp, "vid": vid, "pid": pid, "battery": None,
    }


def match_battery(device, batteries):
    vid, pid = device["vid"], device["pid"]
    for b in batteries:
        if vid and b["vid"] == vid and (not pid or not b["pid"] or b["pid"] == pid):
            found = dict(b)
            found["source"] = "Windows Win32_Battery"
            return found
    for b in batteries:
        if vid and vid in b["name"].upper():
            found = dict(b)
            found["source"] = "Windows Win32_Battery"
            return found
    return None


def device_score(device, kind=None):
    s = 0
    if device["battery"]:
        s += 100
    if device["vid"] in VENDORS:
        s += 30
    if device.get("hid_product"):
        s += 25
    if device["manufacturer"].strip().lower() not in GENERIC_MANUFACTURERS:
        s += 20

    # 1) WMI 设备名是最直接证据：Win32_PointingDevice 的 "HID-compliant mouse"
    #    就是鼠标；但复合接收器会把同一 VID_PID 同时挂到鼠标和键盘列表。
    name = (device.get("name") or "").lower()
    if kind == "mouse":
        if "mouse" in name or "鼠标" in name:
            s += 260
        elif "keyboard" in name or "键盘" in name or "增强型" in name:
            s -= 120
    elif kind == "keyboard":
        if "keyboard" in name or "键盘" in name or "增强型" in name:
            s += 260
        elif "mouse" in name or "鼠标" in name:
            s -= 120

    # 2) HID Usage Page 1/Usage 2 = 真鼠标，1/6 = 键盘。缺此证据的鼠标接口
    #    多为接收器复合接口或虚拟设备，不能当成独立鼠标。
    usages = [tuple(u) for u in device.get("hid_usage", [])]
    if kind == "mouse":
        if (1, 2) in usages:
            s += 200
        elif usages and (1, 6) in usages:
            s -= 200
    elif kind == "keyboard":
        if (1, 6) in usages:
            s += 120
        if (1, 2) in usages:
            s -= 60

    # 3) HID 产品名仅作弱辅助：共用接收器会写同一个名字，不能因此否掉设备类型
    product = (device.get("hid_product") or "").upper()
    # 匿名通用名（如 Wireless Gaming Keyboard）降权：同型号同时存在接收器
    # 与有线设备时，应优先选有真实型号名的那个
    if product.strip() in GENERIC_PRODUCTS:
        s -= 110
    is_headset_name = any(k in product for k in HEADSET_KEYWORDS)
    if kind == "headset":
        if is_headset_name or device_key(device) in HEADSET_KNOWN:
            s += 220
        else:
            s -= 200
    elif is_headset_name:
        s -= 200
    if kind == "mouse":
        if any(k in product for k in ("MOUSE", "鼠标", "GAMING MOUSE")):
            s += 40
        if any(k in product for k in ("KEYBOARD", "键盘")):
            s -= 15
    elif kind == "keyboard":
        if any(k in product for k in ("KEYBOARD", "键盘")):
            s += 40
        if any(k in product for k in ("MOUSE", "鼠标", "GAMING MOUSE")):
            s -= 15

    pnp_up = device["pnp"].upper()
    if "VHF" in pnp_up or "HID_DEVICE_SYSTEM" in pnp_up or "VIRTUAL" in pnp_up:
        s -= 80
    if not device["vid"]:
        s -= 200
    if device["vid"]:
        s += 5
    if pnp_up.startswith("USB\\"):
        s += 3
    return s


def describe_device(device, hid_info=None):
    vid, pid = device["vid"], device["pid"]
    hid_man, hid_prod = "", ""
    if hid_info and vid:
        hid_man, hid_prod = hid_info.get((vid, pid), ("", ""))
    device["hid_manufacturer"] = hid_man
    device["hid_product"] = hid_prod

    # HID 固件字符串优先，这是唯一能拿到真实品牌/型号的地方
    if hid_prod or (hid_man and hid_man.upper() not in CHIP_VENDORS):
        product = hid_prod.strip()
        manufacturer = hid_man.strip()
        brand_cn = ""
        for keyword, cn in BRAND_MAP:
            if keyword in (product + " " + manufacturer).upper():
                brand_cn = cn
                break
        if brand_cn:
            label = brand_cn
            if product and product.upper() not in BRAND_MAP and brand_cn not in product:
                label += " " + product
            elif manufacturer and manufacturer.upper() not in BRAND_MAP and manufacturer.upper() not in CHIP_VENDORS:
                label += " " + manufacturer
        elif manufacturer and manufacturer.upper() not in CHIP_VENDORS:
            label = manufacturer + (" " + product if product else "")
        else:
            label = product or "未知品牌"
        return label

    # 回退：WMI 信息
    man = device["manufacturer"].strip()
    if man and man.lower() not in GENERIC_MANUFACTURERS:
        brand = man
    elif vid and vid in VENDORS:
        brand = VENDORS[vid]
    elif vid:
        brand = "VID_" + vid
    else:
        brand = "未知品牌"
    name = device["name"].strip()
    if name and name.lower() not in GENERIC_NAMES:
        brand += " · " + name
    elif device["pid"]:
        brand += " · PID_" + device["pid"]
    return brand


def detect_connections(devices, overrides):
    """手动 > 蓝牙 > 已知型号 > 复合接收器/无线 VID > 有线。"""
    mouse_ids = {device_key(d) for d in devices["mouse"] if d["vid"]}
    keyboard_ids = {device_key(d) for d in devices["keyboard"] if d["vid"]}
    shared_ids = mouse_ids & keyboard_ids

    for kind, items in devices.items():
        for d in items:
            pnp_up = d["pnp"].upper()
            name_up = " ".join((d["name"], d["manufacturer"],
                                d.get("hid_product", ""), d.get("hid_manufacturer", ""))).upper()
            key = device_key(d)
            if key in overrides:
                conn = overrides[key]
            elif ("BTHENUM" in pnp_up or "BTH\\" in pnp_up
                  or "BLUETOOTH" in pnp_up or "BLUETOOTH" in name_up):
                conn = "bluetooth"
            elif key in CONN_KNOWN:
                conn = CONN_KNOWN[key]
            elif kind == "headset":
                # 耳机没有 WMI 线索，2.4G 音频接收器是独立 USB 设备，
                # 没命中已知表时按无线处理，绝不误判成有线
                conn = "2.4g"
            elif d["vid"] and key in shared_ids:
                conn = "2.4g"
            elif d["vid"] in WIRELESS_DONGLE_VIDS:
                conn = "2.4g"
            elif any(k in name_up for k in ("RECEIVER", "UNIFYING", "BOLT", "2.4G",
                                            "NANO", "DONGLE", "WIRELESS", "无线")):
                conn = "2.4g"
            elif d.get("battery"):
                conn = "2.4g"
            else:
                conn = "wired"
            d["conn"] = conn if conn in CONN_LABEL else "wired"


def build_result(devices, hid_info):

    def real_kind(device):
        """按厂商官方资料纠正 WMI 对复合 HID 接口的误分类。"""
        product = (device.get("hid_product") or "").upper()
        if "K7 ULTRA" in product:
            return "mouse"      # 迈从 K7 Ultra 是 59g 无线游戏鼠标
        if "CRUSH 80" in product or "CRUSH80" in product:
            return "keyboard"   # Crush 80 机械键盘（有线 PID_5055 / 2.4G 接收器）
        if "WIRELESS GAMING KEYBOARD" in product:
            return "keyboard"   # Telink 2.4G 键盘接收器
        if any(k in product for k in HEADSET_KEYWORDS):
            return "headset"    # V9 PRO 是耳机
        if device_key(device) in HEADSET_KNOWN:
            return "headset"
        return None

    selected = {}
    # 同一 VID_PID 同时挂在鼠标与键盘列表 = 2.4G 复合接收器的伪鼠标接口，
    # 它只是键盘接收器暴露出来的一个 collection，不是独立物理鼠标。
    keyboard_ids = {device_key(d) for d in devices["keyboard"] if d["vid"]}

    for kind in ("mouse", "keyboard"):
        pool = devices[kind]
        # 已确认型号的设备优先于一切启发式评分：
        # 键盘的复合 HID 也会在 Win32_PointingDevice 里挂一个 "HID-compliant mouse"，
        # 它的 WMI 名称得分远高于真鼠标，必须先按型号把真身挑出来。
        known = [d for d in pool if real_kind(d) == kind]
        if known:
            candidates = known
        else:
            candidates = [d for d in pool if real_kind(d) is None]
        best = max(candidates, key=lambda d: device_score(d, kind)) if candidates else None
        if kind == "mouse" and best is not None:
            usages = [tuple(u) for u in best.get("hid_usage", [])]
            # 已知真实鼠标（如 K7 Ultra）即使和键盘共用接收器也要保留
            known_mouse = real_kind(best) == "mouse"
            is_composite_dongle = (
                not known_mouse
                and device_key(best) in keyboard_ids
                and (1, 2) not in usages
            )
            if is_composite_dongle:
                best = None
        # 已知真实型号（如 K7 Ultra）降低阈值：它可能没有可读电量，分数会偏低
        threshold = 0 if (best is not None and real_kind(best) == kind) else 100
        if best is not None and device_score(best, kind) < threshold:
            best = None
        selected[kind] = _entry(kind, best, hid_info)

    # 耳机：只有 HID 枚举到接收器/本体才算在位，绝不凭空显示
    headsets = [d for d in devices.get("headset", []) if real_kind(d) == "headset"]
    best_headset = max(headsets, key=lambda d: device_score(d, "headset")) if headsets else None
    selected["headset"] = _entry("headset", best_headset, hid_info,
                                 extra=HEADSET_KNOWN.get(device_key(best_headset or {}), {}))

    result = {kind: selected[kind] for kind in KINDS}
    result["counts"] = {kind: len(devices.get(kind, [])) for kind in KINDS}
    result["error"] = None
    result["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return result


def _entry(kind, device, hid_info, extra=None):
    """把选中的设备整理成 UI/托盘统一使用的条目。

    电量只有设备自己给的：标准 HID Battery Strength、Windows Win32_Battery，
    或者厂商私有报文（在 collect_status 里已经并进 device["battery"]）。
    这里不再接受任何人工设定值。
    """
    extra = extra or {}
    if device is None:
        return {
            "kind": kind, "detected": False, "label": "未检测到设备",
            "pct": None, "state": "无设备", "conn": "none", "key": "NA_NA",
            "source": None, "vid": "", "pid": "",
            "brand": extra.get("brand", ""), "model": extra.get("model", ""),
        }
    label = describe_device(device, hid_info)
    if extra.get("brand") and extra.get("model"):
        label = "{} {}".format(extra["brand"], extra["model"])
    b = device.get("battery")
    pct = b["pct"] if b else None
    if b and b.get("source_kind") in ("hid", "vendor"):
        state = b.get("state_text") or "自动探测"
    else:
        state = BATTERY_STATE_TEXT.get(b["state"], "") if b else ""
    source = b.get("source") if b else None
    return {
        "kind": kind, "detected": True, "label": label,
        "pct": pct,
        "state": state or ("无电量数据" if pct is None else ""),
        "conn": device.get("conn", "wired"),
        "key": device_key(device),
        "source": source,
        "vid": device.get("vid", ""), "pid": device.get("pid", ""),
        "brand": extra.get("brand", ""), "model": extra.get("model", ""),
    }


def _hid_candidate(vid, pid, kind, strings, usages):
    man, prod = strings.get((vid, pid), ("", ""))
    return {
        "kind": kind, "name": prod or "HID 设备", "manufacturer": man,
        "pnp": "HID\\VID_{}&PID_{}".format(vid, pid),
        "vid": vid, "pid": pid, "battery": None,
        "hid_manufacturer": man, "hid_product": prod, "hid_usage": usages,
    }


def enrich_devices(devices, hid):
    """并入 HID 固件名/用途，并用 HID 顶层集合补齐 WMI 漏掉的设备。"""
    strings, usage = hid["strings"], hid["usage"]
    for items in devices.values():
        for d in items:
            man, prod = strings.get((d["vid"], d["pid"]), ("", ""))
            d["hid_manufacturer"] = man
            d["hid_product"] = prod
            d["hid_usage"] = usage.get((d["vid"], d["pid"]), [])

    for (vid, pid), usages in usage.items():
        for kind, wanted in (("mouse", [1, 2]), ("keyboard", [1, 6])):
            if wanted not in usages:
                continue
            if any(d["vid"] == vid and d["pid"] == pid for d in devices[kind]):
                continue
            devices[kind].append(_hid_candidate(vid, pid, kind, strings, usages))

    # HID 固件名明确是鼠标的，也补成候选（WMI 的 PointingDevice 可能漏掉）
    for (vid, pid), (man, prod) in strings.items():
        text = (prod + " " + man).upper()
        if any(k in text for k in HEADSET_KEYWORDS):
            continue
        if not any(k in text for k in ("MOUSE", "鼠标", "GAMING MOUSE")):
            continue
        if any(d["vid"] == vid and d["pid"] == pid for d in devices["mouse"]):
            continue
        devices["mouse"].append(
            _hid_candidate(vid, pid, "mouse", strings, usage.get((vid, pid), [])))

    # 耳机只可能来自 HID（WMI 的输入设备列表里没有音频设备），
    # 按固件产品名或已确认型号表识别，避免把音箱/声卡当成耳机
    for (vid, pid), (man, prod) in strings.items():
        key = "{}_{}".format(vid, pid)
        text = (prod + " " + man).upper()
        if key not in HEADSET_KNOWN and not any(k in text for k in HEADSET_KEYWORDS):
            continue
        if any(d["vid"] == vid and d["pid"] == pid for d in devices["headset"]):
            continue
        devices["headset"].append(
            _hid_candidate(vid, pid, "headset", strings, usage.get((vid, pid), [])))
    return devices


def _collect_devices(wmi):
    return {
        "mouse": [make_device(o, "mouse") for o in wmi.InstancesOf("Win32_PointingDevice")],
        "keyboard": [make_device(o, "keyboard") for o in wmi.InstancesOf("Win32_Keyboard")],
        "headset": [],
    }


def _read_system_batteries(wmi):
    batteries = []
    for o in wmi.InstancesOf("Win32_Battery"):
        vid, pid = parse_vid_pid(attr(o, "DeviceID"))
        try:
            pct = int(o.EstimatedChargeRemaining)
        except Exception:
            pct = None
        try:
            state = int(o.BatteryStatus)
        except Exception:
            state = 0
        batteries.append({"name": attr(o, "Name"), "vid": vid, "pid": pid,
                          "pct": pct, "state": state})
    return batteries


def collect_status():
    co_initialized = False
    try:
        pythoncom.CoInitialize()
        co_initialized = True
        wmi = win32com.client.GetObject(
            r"winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2"
        )
        devices = _collect_devices(wmi)
        hid = scan_hid()
        enrich_devices(devices, hid)
        batteries = _read_system_batteries(wmi)

        for items in devices.values():
            for d in items:
                d["battery"] = match_battery(d, batteries)
                if d["battery"]:
                    continue
                auto = hid["battery"].get(device_key(d))
                if auto:
                    d["battery"] = {
                        "pct": auto["pct"], "state": 0, "source_kind": "hid",
                        "source": auto.get("source") or "HID 自动探测",
                        "state_text": auto.get("state") or "自动探测",
                    }
                    continue
                vendor = hid["vendor"].get((d["vid"], d["pid"]))
                if vendor:
                    d["battery"] = {
                        "pct": vendor["pct"], "state": 0, "source_kind": "vendor",
                        "source": vendor["source"], "state_text": "厂商私有协议",
                    }
        detect_connections(devices, load_overrides())
        return build_result(devices, hid["strings"])
    except Exception as exc:
        failed = {
            kind: {"kind": kind, "detected": False, "label": "读取失败",
                   "pct": None, "state": "", "conn": "none", "key": "NA_NA",
                   "source": None, "vid": "", "pid": "", "brand": "", "model": ""}
            for kind in KINDS
        }
        failed["counts"] = {kind: 0 for kind in KINDS}
        failed["error"] = str(exc)
        failed["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        return failed
    finally:
        if co_initialized:
            pythoncom.CoUninitialize()


def collect_devices_debug():
    pythoncom.CoInitialize()
    try:
        wmi = win32com.client.GetObject(
            r"winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2"
        )
        devices = enrich_devices(_collect_devices(wmi), scan_hid())
        for items in devices.values():
            for d in items:
                d["score"] = device_score(d, d["kind"])
        return devices
    finally:
        pythoncom.CoUninitialize()


def demo_status():
    return {
        "mouse": {"kind": "mouse", "detected": True, "label": "迈从 MCHOSE K7 Ultra",
                  "pct": 100, "state": "演示", "conn": "2.4g", "key": "3837_1001",
                  "source": "演示数据", "vid": "3837", "pid": "1001",
                  "brand": "迈从 MCHOSE", "model": "K7 Ultra"},
        "keyboard": {"kind": "keyboard", "detected": True,
                     "label": "RDR Crush 80", "pct": 40,
                     "state": "演示", "conn": "bluetooth", "key": "320F_5088",
                     "source": "演示数据", "vid": "320F", "pid": "5088",
                     "brand": "RDR", "model": "Crush 80"},
        "headset": {"kind": "headset", "detected": True, "label": "迈从 MCHOSE V9 PRO",
                    "pct": 85, "state": "演示", "conn": "2.4g", "key": "291D_385D",
                    "source": "演示数据", "vid": "291D", "pid": "385D",
                    "brand": "迈从 MCHOSE", "model": "V9 PRO"},
        "counts": {"mouse": 2, "keyboard": 2, "headset": 1},
        "error": None,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


# --------------------------------------------------------------------------- #
# 开机自启动
# --------------------------------------------------------------------------- #

def startup_shortcut():
    try:
        folder = shell.SHGetFolderPath(0, shellcon.CSIDL_STARTUP, None, 0)
    except Exception:
        folder = os.path.join(os.environ.get("APPDATA", ""),
                              r"Microsoft\Windows\Start Menu\Programs\Startup")
    return os.path.join(folder, "PeripheralStatus.lnk")


def write_shortcut(path, target, args="", workdir="", desc=""):
    """创建/覆盖一个 .lnk（走 WScript.Shell COM，免去手写 ShellLink 结构）。"""
    shortcut = win32com.client.Dispatch("WScript.Shell").CreateShortcut(path)
    shortcut.TargetPath = target
    shortcut.Arguments = args
    shortcut.WorkingDirectory = workdir or os.path.dirname(target)
    shortcut.Description = desc or APP_NAME
    shortcut.IconLocation = "{},0".format(target)
    shortcut.Save()
    return path


def is_autostart():
    return os.path.exists(startup_shortcut())


def launch_target():
    if getattr(sys, "frozen", False):
        return sys.executable, ""
    script = os.path.abspath(__file__)
    exe = sys.executable
    pythonw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    if os.path.exists(pythonw) and os.path.basename(exe).lower() == "python.exe":
        exe = pythonw
    return exe, '"{}"'.format(script)


def toggle_autostart():
    lnk = startup_shortcut()
    if os.path.exists(lnk):
        os.remove(lnk)
        return False
    exe, args = launch_target()
    write_shortcut(lnk, exe, args, app_dir(), TITLE)
    return True


# --------------------------------------------------------------------------- #
# 托盘图标常显：不让 Windows 把图标折叠进「隐藏的图标」面板
# --------------------------------------------------------------------------- #

# Win11 22H2+ 用它记录每个托盘图标的位置/显隐，IsPromoted=1 即「在任务栏上显示」。
# 键由 explorer 在图标首次注册时创建，所以必须在 NIM_ADD 之后写，且可能要重试。
NOTIFY_SETTINGS_KEY = r"Control Panel\NotifyIconSettings"


def exe_identity():
    """匹配 NotifyIconSettings 用的可执行文件路径（规范化为小写绝对路径）。"""
    return os.path.normcase(os.path.abspath(sys.executable))


def promote_tray_icons():
    """把本程序已注册的托盘图标标为「始终显示」，返回本次改动条数。

    Windows 10 及更早没有 NotifyIconSettings，函数直接返回 0；
    那些系统上只有 _clear_hidden_flag 的 state 位可用。
    """
    target = exe_identity()
    changed = 0
    try:
        root = winreg.OpenKey(winreg.HKEY_CURRENT_USER, NOTIFY_SETTINGS_KEY,
                              0, winreg.KEY_READ)
    except OSError:
        return 0
    try:
        index = 0
        while True:
            try:
                name = winreg.EnumKey(root, index)
            except OSError:
                break
            index += 1
            key = None
            try:
                key = winreg.OpenKey(root, name, 0, winreg.KEY_READ | winreg.KEY_WRITE)
                path, _ = winreg.QueryValueEx(key, "ExecutablePath")
                if os.path.normcase(os.path.abspath(path)) != target:
                    continue
                try:
                    promoted = winreg.QueryValueEx(key, "IsPromoted")[0]
                except OSError:
                    promoted = 0
                if promoted != 1:
                    winreg.SetValueEx(key, "IsPromoted", 0, winreg.REG_DWORD, 1)
                    changed += 1
            except OSError:
                continue
            finally:
                if key:
                    winreg.CloseKey(key)
    finally:
        winreg.CloseKey(root)
    return changed


_PROMOTE_LOCK = threading.Lock()
_PROMOTE_RUNNING = [False]


def _promote_now():
    """注册完立刻标「常显」，再挂后台快速重试。

    不立刻标的话，新图标会先掉进折叠区（任务栏上看不见），等下一次重试才
    爬出来——用户看到的就是「开关点了，图标过一会儿才出现」。
    """
    try:
        promote_tray_icons()
    except Exception as exc:
        log_error("promote 失败: {}".format(exc))
    schedule_promote()


def schedule_promote(rounds=12, interval=0.25):
    """后台重试 promote：explorer 建键有延迟，注册完立刻查常常还查不到。

    间隔从 1.5 秒收紧到 0.25 秒：图标从折叠区回到任务栏只需等一个重试周期。
    """
    with _PROMOTE_LOCK:
        if _PROMOTE_RUNNING[0]:
            return
        _PROMOTE_RUNNING[0] = True

    def worker():
        try:
            for _ in range(rounds):
                try:
                    if promote_tray_icons():
                        return
                except Exception as exc:
                    log_error("promote 失败: {}".format(exc))
                    return
                time.sleep(interval)
        finally:
            with _PROMOTE_LOCK:
                _PROMOTE_RUNNING[0] = False

    threading.Thread(target=worker, daemon=True).start()


def force_promote():
    """置顶图标并重新注册一遍，让 shell 立即读取新的可见性设置。"""
    with _ICON_LOCK:
        promote_tray_icons()
        for icon_id in list(STATE["icons"]):
            try:
                win32gui.Shell_NotifyIcon(
                    win32gui.NIM_DELETE, (STATE["hwnd_tray"], icon_id))
            except Exception:
                pass
        for hicon in STATE["hicons"].values():
            try:
                win32gui.DestroyIcon(hicon)
            except Exception:
                pass
        STATE["icons"].clear()
        STATE["hicons"].clear()
        STATE["icon_sig"].clear()
        if STATE["hwnd_tray"]:
            _update_icons_locked()
    refresh_tray()


# --------------------------------------------------------------------------- #
# 图标绘制：透明底 + 细线条，按托盘实际像素原生渲染
# 设计网格为 32×32 单位：上半（设备轮廓 | 连接类型）1~11，
# 下半电量条 13.4~31，四条边各留 1 单位透明边距。
# --------------------------------------------------------------------------- #

_THEME = {"light": None, "ts": 0.0}


def taskbar_is_light():
    """任务栏是否为浅色（决定线条用深色还是浅色）。结果缓存 30 秒。"""
    now = time.time()
    if _THEME["light"] is not None and now - _THEME["ts"] < 30:
        return _THEME["light"]
    light = False
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
        light = bool(winreg.QueryValueEx(key, "SystemUsesLightTheme")[0])
        winreg.CloseKey(key)
    except Exception:
        light = False
    _THEME["light"] = light
    _THEME["ts"] = now
    return light


def ink_color(light):
    return INK_ON_LIGHT if light else INK_ON_DARK


def battery_color(pct, light=False):
    """0-20% 红、20-50% 黄、50-100% 绿；无数据用灰。"""
    if pct is None:
        return LEVEL_NONE
    if pct <= 20:
        color = LEVEL_RED_LIGHT if light else LEVEL_RED
    elif pct <= 50:
        color = LEVEL_YELLOW_LIGHT if light else LEVEL_YELLOW
    else:
        color = LEVEL_GREEN_LIGHT if light else LEVEL_GREEN
    return color[:3] + (255,)


def load_font(size, bold=True):
    candidates = [
        r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\segoeuib.ttf" if bold else r"C:\Windows\Fonts\segoeui.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                pass
    return ImageFont.load_default()


def load_cjk_font(size):
    for path in (r"C:\Windows\Fonts\msyhbd.ttc", r"C:\Windows\Fonts\msyh.ttc",
                 r"C:\Windows\Fonts\simhei.ttf"):
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                pass
    return load_font(size, True)


def _rounded(d, box, radius, color, width=None, fill=None):
    """圆角矩形，半径自动夹到合法范围。"""
    x0, y0, x1, y1 = box
    if x1 - x0 <= 0 or y1 - y0 <= 0:
        return
    radius = max(0, min(radius, (x1 - x0) / 2.0, (y1 - y0) / 2.0))
    d.rounded_rectangle((x0, y0, x1, y1), radius=radius,
                        outline=color, width=width or 1, fill=fill)


def _poly(d, points, color, width):
    d.line([(round(x, 2), round(y, 2)) for x, y in points],
           fill=color, width=width, joint="curve")


# 蓝牙符号（24 网格标准单笔路径：M7 7 L17 12 L12 17 V2 L17 7 L7 17）
_BLUETOOTH_POINTS = ((7, 7), (17, 12), (12, 17), (12, 2), (17, 7), (7, 17))


def draw_bluetooth(d, box, color, width):
    x0, y0, x1, y1 = box
    k = (y1 - y0) / 15.0
    ox = x0 + (x1 - x0 - 10 * k) / 2.0 - 7 * k
    oy = y0 - 2 * k
    _poly(d, [(ox + px * k, oy + py * k) for px, py in _BLUETOOTH_POINTS],
          color, width)


def draw_wireless(d, box, color, width):
    """2.4G：底部圆点 + 两道信号弧。"""
    x0, y0, x1, y1 = box
    cx = (x0 + x1) / 2.0
    dot = max(width * 0.85, (x1 - x0) * 0.07)
    base = y1 - dot
    d.ellipse((cx - dot, base - dot, cx + dot, base + dot), fill=color)
    radius = min((x1 - x0) / 2.0, base - y0) * 0.98
    for factor in (0.58, 1.0):
        r = radius * factor
        d.arc((cx - r, base - r, cx + r, base + r), start=205, end=335,
              fill=color, width=width)


def draw_usb(d, box, color, width):
    """有线：插头（两根针 + 横梁 + 线缆），小尺寸下比三叉戟更好认。"""
    x0, y0, x1, y1 = box
    cx = (x0 + x1) / 2.0
    w, h = x1 - x0, y1 - y0
    bar_y = y0 + h * 0.20
    pin = max(w * 0.17, width * 1.2)
    d.line((cx - pin, y0, cx - pin, bar_y), fill=color, width=width)
    d.line((cx + pin, y0, cx + pin, bar_y), fill=color, width=width)
    d.line((cx - pin - width * 0.2, bar_y, cx + pin + width * 0.2, bar_y),
           fill=color, width=width)
    d.line((cx, bar_y, cx, y1), fill=color, width=width)


def draw_missing(d, box, color, width):
    """未检测到：空心圆 + 斜杠。"""
    x0, y0, x1, y1 = box
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    r = min(x1 - x0, y1 - y0) * 0.40
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=color, width=width)
    k = r * 0.72
    d.line((cx - k, cy + k, cx + k, cy - k), fill=color, width=width)


def draw_mouse(d, box, color, width, detail):
    """鼠标：竖向圆角轮廓 + 中缝，细节级别高时补滚轮。"""
    x0, y0, x1, y1 = box
    w, h = x1 - x0, y1 - y0
    body_w = min(h * 0.76, w * 0.92)
    cx = (x0 + x1) / 2.0
    bx0, bx1 = cx - body_w / 2.0, cx + body_w / 2.0
    _rounded(d, (bx0, y0, bx1, y1), body_w / 2.0, color, width)
    split = y0 + h * 0.42
    d.line((cx, y0 + width * 0.4, cx, split), fill=color, width=width)
    if detail >= 3:
        wheel = body_w * 0.12
        d.line((cx, y0 + h * 0.14, cx, y0 + h * 0.14 + wheel * 2.2),
               fill=color, width=max(1, int(width * 1.5)))


def draw_keyboard(d, box, color, width, detail):
    """键盘：圆角轮廓 + 按键点阵 + 空格键。"""
    x0, y0, x1, y1 = box
    h = y1 - y0
    body = (x0, y0 + h * 0.12, x1, y1 - h * 0.12)
    _rounded(d, body, (body[3] - body[1]) * 0.26, color, width)

    bx0, by0, bx1, by1 = body
    bw, bh = bx1 - bx0, by1 - by0
    pad = max(width * 1.4, bw * 0.06)
    cols = 4
    rows = 2 if detail >= 2 else 1
    dot = max(width * 0.85, bw * 0.048)
    usable = bw - pad * 2
    step = (usable - dot * (cols - 1)) / float(cols - 1)
    if step <= dot * 0.6:                       # 太挤就减列，保证点之间有缝
        cols = 3
        step = (usable - dot * (cols - 1)) / float(cols - 1)

    top = by0 + bh * (0.22 if rows == 1 else 0.20)
    for row in range(rows):
        cy = top + row * bh * 0.27
        for col in range(cols):
            cx = bx0 + pad + col * step
            d.rectangle((cx - dot, cy - dot, cx + dot, cy + dot), fill=color)
    bar_y = by0 + bh * (0.52 if rows == 1 else 0.70)
    bar_x0 = bx0 + pad + usable * 0.28
    bar_x1 = bx0 + pad + usable * 0.72
    d.line((bar_x0, bar_y, bar_x1, bar_y), fill=color, width=max(1, int(width * 1.2)))


def draw_headset(d, box, color, width, detail):
    """耳机：头梁圆弧 + 两侧耳罩（耳罩向下探出，小尺寸下才不像一顶帽子）。"""
    x0, y0, x1, y1 = box
    w, h = x1 - x0, y1 - y0
    cx = (x0 + x1) / 2.0
    r = min(w * 0.42, h * 0.58)
    cy = y0 + h * 0.70
    cup_w = max(width * 2.1, r * 0.30)
    cup_h = max(width * 3.4, h * 0.40)
    for sign in (-1, 1):
        left = cx + sign * r - cup_w / 2.0
        top = cy - cup_h * 0.18
        _rounded(d, (left, top, left + cup_w, top + cup_h),
                 cup_w * 0.45, color, width, fill=color)
    d.arc((cx - r, cy - r, cx + r, cy + r), start=182, end=358,
          fill=color, width=width)


def draw_battery(d, box, pct, light, width, detail):
    """电池：细线外框 + 三格电量（颜色按 0-20 红 / 20-50 黄 / 50-100 绿）。"""
    x0, y0, x1, y1 = box
    ink = ink_color(light)
    frame = ink[:3] + (210,)
    empty = ink[:3] + (70,)
    # 外框比主线条略细一点，避免整块电池看起来比上半部分的线稿沉重
    _rounded(d, box, (y1 - y0) * 0.22, frame, max(1, int(round(width * 0.85))))

    pad_x, pad_y = (x1 - x0) * 0.07, (y1 - y0) * 0.28
    ix0, ix1 = x0 + pad_x, x1 - pad_x
    iy0, iy1 = y0 + pad_y, y1 - pad_y
    cells = 3
    gap = max(width * 1.0, (ix1 - ix0) * 0.05)
    cell_w = (ix1 - ix0 - gap * (cells - 1)) / float(cells)
    radius = min(cell_w, iy1 - iy0) * 0.2
    color = battery_color(pct, light)

    filled = 0
    if pct is not None:
        filled = int(pct * cells / 100.0 + 0.999)
        filled = max(0, min(cells, filled))
    for index in range(cells):
        cx0 = ix0 + index * (cell_w + gap)
        cell = (cx0, iy0, cx0 + cell_w, iy1)
        if index < filled:
            _rounded(d, cell, radius, color, fill=color)
        else:
            _rounded(d, cell, radius, empty, max(1, int(width * 0.7)))


# ---- 16px 整像素档：100% 缩放下的托盘就是 16×16，点阵绘制才能保持锐利 ---- #

def _px_keyboard(d, ink):
    d.rectangle((0, 1, 7, 6), outline=ink)
    for x in (1, 3, 5):
        d.point((x, 3), fill=ink)
    d.line((2, 5, 5, 5), fill=ink)


def _px_mouse(d, ink):
    d.rounded_rectangle((1, 0, 6, 6), radius=3, outline=ink)
    d.line((3, 0, 3, 2), fill=ink)


def _px_headset(d, ink):
    """16px 耳机：头梁半圆 + 两侧耳罩方块（1px 线条，肉眼可辨）。"""
    d.arc((1, 0, 7, 5), start=180, end=360, fill=ink)
    d.rectangle((0, 2, 1, 4), fill=ink)
    d.rectangle((7, 2, 8, 4), fill=ink)


def _px_bluetooth(d, ink):
    d.line((11, 0, 11, 6), fill=ink)
    d.line((11, 0, 13, 2), fill=ink)
    d.line((13, 2, 11, 3), fill=ink)
    d.line((11, 3, 13, 4), fill=ink)
    d.line((13, 4, 11, 6), fill=ink)


def _px_wireless(d, ink):
    for index, top in enumerate((4, 2, 0)):
        x = 9 + index * 2
        d.line((x, 6, x, top), fill=ink)


def _px_usb(d, ink):
    d.line((9, 0, 9, 2), fill=ink)
    d.line((13, 0, 13, 2), fill=ink)
    d.line((9, 2, 13, 2), fill=ink)
    d.line((11, 2, 11, 6), fill=ink)


def _px_missing(d, ink):
    d.ellipse((9, 1, 14, 6), outline=ink)
    d.line((10, 5, 13, 2), fill=ink)


_PIXEL_GLYPHS = {
    "bluetooth": _px_bluetooth,
    "2.4g": _px_wireless,
    "wired": _px_usb,
    "none": _px_missing,
}


def _render_pixel(kind, info, light):
    """16×16 点阵版：1px 线条，避免降采样后糊成一团白。"""
    size = 16
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    ink = ink_color(light)

    if kind == "mouse":
        _px_mouse(d, ink)
    elif kind == "headset":
        _px_headset(d, ink)
    else:
        _px_keyboard(d, ink)
    _PIXEL_GLYPHS.get(info.get("conn") or "none", _px_missing)(d, ink)

    pct = info.get("pct")
    color = battery_color(pct, light)
    d.rounded_rectangle((0, 8, 15, 15), radius=2, outline=ink)
    filled = 0 if pct is None else max(0, min(3, int(pct * 3 / 100.0 + 0.999)))
    for index in range(3):
        x0 = 2 + index * 4
        cell = (x0, 10, x0 + 2, 13)
        if index < filled:
            d.rectangle(cell, fill=color)
        else:
            d.rectangle(cell, fill=ink[:3] + (48,))
    return img


def render_icon(kind, info, size=None, light=None):
    """绘制 size×size 的透明底细线条图标。"""
    size = int(size or ICON_SIZE)
    if light is None:
        light = taskbar_is_light()
    if size <= 16:
        return _render_pixel(kind, info, light)
    ss = ICON_SS if size <= 256 else 1
    canvas = size * ss
    u = canvas / 32.0                          # 1 个设计单位对应的像素
    img = Image.new("RGBA", (canvas, canvas), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    width = max(2, int(round(canvas * 0.065)))  # 主线条宽（超采样像素）
    ink = ink_color(light)
    detail = 2 if size <= 40 else 3

    device_box = (0.8 * u, 0.8 * u, 14.2 * u, 12.0 * u)
    conn_box = (17.8 * u, 0.8 * u, 31.2 * u, 12.0 * u)
    battery_box = (0.8 * u, 13.6 * u, 31.2 * u, 31.2 * u)

    if kind == "mouse":
        draw_mouse(d, device_box, ink, width, detail)
    elif kind == "headset":
        draw_headset(d, device_box, ink, width, detail)
    else:
        draw_keyboard(d, device_box, ink, width, detail)

    conn = info.get("conn") or "none"
    if conn == "bluetooth":
        draw_bluetooth(d, conn_box, ink, width)
    elif conn == "2.4g":
        draw_wireless(d, conn_box, ink, width)
    elif conn == "wired":
        draw_usb(d, conn_box, ink, width)
    else:
        draw_missing(d, conn_box, ink, width)

    draw_battery(d, battery_box, info.get("pct"), light, width, detail)
    return img.resize((size, size), Image.LANCZOS)


def tray_icon_px():
    """系统托盘实际使用的图标像素（16px@100%，24px@150% …）。"""
    try:
        px = int(ctypes.windll.user32.GetSystemMetrics(SM_CXSMICON))
        if 12 <= px <= 256:
            return px
    except Exception:
        pass
    return 16


def _icon_dib(img):
    """RGBA → RT_ICON 资源块（BITMAPINFOHEADER + 32bpp XOR + AND 掩码）。

    仅作为兜底：GDI 走掩码路径绘制时 1px 细线会明显发暗，正常路径见 make_icon。
    """
    w, h = img.size
    rgba = img.convert("RGBA")
    xor = rgba.transpose(Image.FLIP_TOP_BOTTOM).tobytes("raw", "BGRA")
    alpha = rgba.split()[-1]
    stride = ((w + 31) // 32) * 4
    mask = bytearray()
    for y in range(h - 1, -1, -1):
        row = bytearray(stride)
        for x in range(w):
            if alpha.getpixel((x, y)) < 128:
                row[x // 8] |= 0x80 >> (x % 8)
        mask += row
    header = struct.pack("<IiiHHIIiiII", 40, w, h * 2, 1, 32, 0,
                         len(xor), 0, 0, 0, 0)
    return header + xor + bytes(mask)


_ICON_DIR = [None]


def icon_dir():
    if _ICON_DIR[0] is None:
        path = os.path.join(tempfile.gettempdir(), "peripheral_status_icons")
        try:
            os.makedirs(path, exist_ok=True)
        except Exception:
            path = tempfile.gettempdir()
        _ICON_DIR[0] = path
    return _ICON_DIR[0]


def make_icon(kind, info):
    """先落一个临时 ICO 再 LoadImage。

    实测：CreateIconFromResource 走 AND 掩码 + XOR 的旧路径，1px 细线会被画暗
    （白色线条变成灰色）；而 ICO 的 PNG 条目能完整保留逐像素 alpha，细线才干净。
    """
    px = tray_icon_px()
    img = render_icon(kind, info, px)
    path = os.path.join(icon_dir(), "{}_{}.ico".format(kind, px))
    try:
        with open(path, "wb") as f:
            f.write(build_ico([img]))
        hicon = win32gui.LoadImage(0, path, win32con.IMAGE_ICON, px, px,
                                   win32con.LR_LOADFROMFILE)
        if hicon:
            return hicon
    except Exception:
        pass
    return win32gui.CreateIconFromResource(_icon_dib(img), True, 0x30000)


def build_ico(images):
    """多尺寸 ICO：每个尺寸都用 PNG 条目保存，alpha 无损。"""
    payloads, blobs = [], []
    for img in images:
        buf = io.BytesIO()
        img.convert("RGBA").save(buf, format="PNG")
        payloads.append((buf.getvalue(), img.size))
    offset = 6 + 16 * len(payloads)
    entries = []
    for data, (w, h) in payloads:
        entries.append(struct.pack("<BBBBHHII", w % 256, h % 256, 0, 0, 1, 32,
                                   len(data), offset))
        blobs.append(data)
        offset += len(data)
    return (struct.pack("<HHH", 0, 1, len(payloads)) + b"".join(entries)
            + b"".join(blobs))


def write_app_icon(path=None):
    """生成 exe 用的多尺寸图标（每档原生渲染，不缩放）。"""
    path = path or os.path.join(app_dir(), "app.ico")
    info = {"conn": "2.4g", "pct": 66}
    sizes = (16, 20, 24, 32, 40, 48, 64, 128, 256)
    with open(path, "wb") as f:
        f.write(build_ico([render_icon("keyboard", info, s) for s in sizes]))
    return path


def render_preview(path=None):
    """明暗两种任务栏下的实际尺寸 / 放大对照图，用来校验细线条与透明底。"""
    preview_path = path or os.path.join(app_dir(), "tray_icon_preview.png")
    zoom = 8
    rows = (
        ("深色任务栏", (32, 36, 44), False),
        ("浅色任务栏", (243, 244, 246), True),
    )
    devices = (("keyboard", "键盘 · 2.4G 66%"), ("mouse", "鼠标 · 蓝牙 15%"),
               ("headset", "耳机 · 2.4G 100%"))
    sizes = (16, 24, 32, 48)
    info = {"keyboard": {"conn": "2.4g", "pct": 66},
            "mouse": {"conn": "bluetooth", "pct": 15},
            "headset": {"conn": "2.4g", "pct": 100}}

    pad, label_w, slot_w, zoom_w = 22, 150, 76, 16 * zoom
    row_h = 150
    width = pad * 2 + label_w + slot_w * len(sizes) + 24 + zoom_w
    height = 44 + row_h * len(rows) * len(devices) + 76
    canvas = Image.new("RGBA", (width, height), (248, 249, 251, 255))
    draw = ImageDraw.Draw(canvas)
    title_font, small = load_cjk_font(18), load_cjk_font(14)

    draw.text((pad, 14), "托盘图标设计稿：透明底 / 细线条 / 电量分段配色",
              font=title_font, fill=(30, 41, 59))

    y = 44
    for name, bg, light in rows:
        for kind, label in devices:
            draw.rectangle((pad // 2, y, width - pad // 2, y + row_h - 10),
                           fill=bg + (255,))
            ink = ink_color(light)[:3]
            draw.text((pad, y + row_h / 2 - 26), name, font=small, fill=ink)
            draw.text((pad, y + row_h / 2 - 4), label, font=small, fill=ink)
            x = pad + label_w
            for size in sizes:
                icon = render_icon(kind, info[kind], size, light)
                canvas.alpha_composite(icon, (int(x + (slot_w - size) / 2),
                                              int(y + (row_h - 34 - size) / 2)))
                draw.text((x + slot_w / 2 - 8, y + row_h - 34), str(size),
                          font=small, fill=ink)
                x += slot_w
            x += 24
            big = render_icon(kind, info[kind], 16, light).resize(
                (zoom_w, zoom_w), Image.NEAREST)
            canvas.alpha_composite(big, (int(x), int(y + (row_h - 30 - zoom_w) / 2)))
            y += row_h

    legend_y = height - 54
    x = pad
    for color, text in ((LEVEL_RED, "0%-20% 红"), (LEVEL_YELLOW, "20%-50% 黄"),
                        (LEVEL_GREEN, "50%-100% 绿"), (LEVEL_NONE, "无数据 灰")):
        draw.ellipse((x, legend_y, x + 18, legend_y + 18), fill=color + (255,))
        draw.text((x + 26, legend_y), text, font=small, fill=(55, 65, 81))
        x += 172

    canvas.convert("RGB").save(preview_path)
    return preview_path


def make_tip(kind, info):
    name = KIND_LABEL.get(kind, "设备")
    if not info.get("detected"):
        return "{}：未检测到设备".format(name)
    pct = info.get("pct")
    if pct is not None:
        power = "电量 {}%".format(pct)
        if info.get("state"):
            power += "（{}）".format(info["state"])
    else:
        power = "无电量数据"
    # Shell_NotifyIcon 的提示文本上限 128 字符，超出会被截断或整条丢弃
    return "{}：{}\n{} · {}".format(
        name, info.get("label", ""), CONN_LABEL.get(info.get("conn"), ""), power
    )[:127]


def log_error(message):
    """把托盘注册/绘制失败写到 tray_error.log，方便无窗口模式下排查。"""
    try:
        path = os.path.join(app_dir(), "tray_error.log")
        with open(path, "a", encoding="utf-8") as f:
            f.write("[{}] {}\n".format(datetime.now().strftime("%H:%M:%S"), message))
    except Exception:
        pass


def log_timing(message):
    """开关耗时流水账：只留最近 200 行，用来定位「用户觉得慢」的真实环节。"""
    try:
        path = os.path.join(app_dir(), "tray_timing.log")
        with open(path, "a", encoding="utf-8") as f:
            f.write("[{}] {}\n".format(datetime.now().strftime("%m-%d %H:%M:%S"), message))
        if os.path.getsize(path) > 24000:
            with open(path, "r", encoding="utf-8") as f:
                lines = f.readlines()[-150:]
            with open(path, "w", encoding="utf-8") as f:
                f.writelines(lines)
    except Exception:
        pass


def in_tray(info):
    """托盘显示条件，由 settings.json 决定。

    - `show_icons` 关掉：任何设备都不占位（只留一枚程序入口图标）；
    - `only_battery` 开（默认）：设备在位 **且** 拿到了电量；
    - `only_battery` 关：只要在位就显示，没电量的那台显示 `--`。

    有线键盘这类读不到电量的设备依旧在设备中心和右键菜单里可见。
    """
    settings = get_settings()
    if not settings["show_icons"] or not info.get("detected"):
        return False
    if settings["only_battery"]:
        return info.get("pct") is not None
    return True


def icon_signature(kind, info):
    """决定一枚图标外观的全部输入：电量 / 连接方式 / 任务栏深浅 / 托盘像素。"""
    return (kind, info.get("pct"), info.get("conn"),
            taskbar_is_light(), tray_icon_px())


def _register_icon(icon_id, hicon, tip):
    """注册或更新一枚通知区图标，返回 'add' / 'modify' / None（失败）。"""
    flags = win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP
    nid = (STATE["hwnd_tray"], icon_id, flags, WM_TRAY, hicon, tip)
    try:
        if icon_id in STATE["icons"]:
            win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY, nid)
            return "modify"
        win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, nid)
    except win32gui.error as exc:
        log_error("Shell_NotifyIcon 失败(id={}): {}".format(icon_id, exc))
        return None
    STATE["icons"][icon_id] = True
    _clear_hidden_flag(icon_id, hicon, tip)
    return "add"


def _clear_hidden_flag(icon_id, hicon, tip):
    """清掉 NOTIFYICONDATA 自带的 NIS_HIDDEN 隐藏位。

    新系统靠 NotifyIconSettings 注册表决定图标是否折叠（见 promote_tray_icons），
    但 state 位在 Win10 及部分 shell 版本上仍是唯一开关，两处一起处理才稳。
    """
    nid = (STATE["hwnd_tray"], icon_id,
           win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP
           | win32gui.NIF_STATE,
           WM_TRAY, hicon, tip, 0, getattr(win32gui, "NIS_HIDDEN", 1))
    try:
        win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY, nid)
    except Exception:
        pass                              # 老 pywin32 不支持扩展字段，忽略即可


def update_icons():
    """按当前检测结果增删托盘图标：没插或没电量的设备都不占位。

    返回本次是否真的动过通知区，调用方可据此决定要不要强制重绘。
    """
    with _ICON_LOCK:
        return _update_icons_locked()


def _update_icons_locked():
    if not STATE["hwnd_tray"] or STATE["data"] is None:
        log_timing("同步跳过 hwnd={} data={} 已有图标={}".format(
            STATE["hwnd_tray"], "未就绪" if STATE["data"] is None else "就绪",
            sorted(STATE["icons"])))
        return False
    changed = False
    for kind in KINDS:
        info = STATE["data"].get(kind) or {}
        icon_id = ICON_OF[kind]
        if not in_tray(info):
            changed = remove_icon(kind) or changed
            continue
        sig = icon_signature(kind, info)
        if STATE["icon_sig"].get(kind) == sig and icon_id in STATE["icons"]:
            continue                       # 电量/连接/主题都没变，跳过重绘
        try:
            hicon = make_icon(kind, info)
        except Exception as exc:
            log_error("make_icon {} 失败: {}".format(kind, exc))
            continue
        if not hicon:
            log_error("make_icon {} 返回空句柄".format(kind))
            continue
        state = _register_icon(icon_id, hicon, make_tip(kind, info))
        if state is None:
            win32gui.DestroyIcon(hicon)
            continue
        old = STATE["hicons"].get(icon_id)
        if old:
            win32gui.DestroyIcon(old)
        STATE["hicons"][icon_id] = hicon
        STATE["icon_sig"][kind] = sig
        changed = True

    changed = _sync_fallback() or changed
    if changed:
        _promote_now()                     # 新图标要立刻「钉」到任务栏上
    log_timing("同步 变更={} 注册表={} 应显示={}".format(
        changed, sorted(STATE["icons"]),
        [k for k in KINDS if in_tray(STATE["data"].get(k) or {})]))
    return changed


def request_icon_update():
    """开关类操作专用：把图标同步压缩到一次点击之内完成。

    三步走，缺一不可：
    1. 当前线程先做一遍（实测 10~30ms），保证点完开关立刻看到结果；
    2. 再让托盘线程复核一遍——Shell_NotifyIcon 在窗口所属线程里调用最稳；
    3. 本次真有增删就强制通知区重绘，不等鼠标划过才刷新。
    """
    changed = update_icons()
    hwnd = STATE["hwnd_tray"]
    if not hwnd:
        # 本进程没跑托盘消息循环（例如只开了设备中心）：直接通知正在跑的那个，
        # 别让开关的效果拖到下一次定时刷新才生效。
        try:
            hwnd = win32gui.FindWindow(CLASS_TRAY, None)
        except Exception:
            hwnd = 0
    if hwnd:
        try:
            win32gui.PostMessage(hwnd, WM_APP_ICONS, 0, 0)
        except Exception:
            pass
    if changed:
        refresh_tray()
    return changed


def refresh_tray():
    """强制通知区重画一次。

    explorer 增删图标后不一定立刻重绘：任务栏自动隐藏时尤其明显——
    图标其实已经删掉了，屏幕上还留着旧的，要等鼠标划过才更新。这里直接
    把托盘窗口 invalidate，让它当场重画。
    """
    try:
        hwnd_tray = win32gui.FindWindow("Shell_TrayWnd", None)
    except Exception:
        return
    if not hwnd_tray:
        return
    targets = []
    try:
        child = win32gui.FindWindowEx(hwnd_tray, 0, "TrayNotifyWnd", None)
        if child:
            targets.append(child)
    except Exception:
        pass
    try:
        # 图标被折叠进「隐藏图标」面板时，那个面板也要一起重绘
        overflow = win32gui.FindWindow("NotifyIconOverflowWindow", None)
        if overflow and win32gui.IsWindowVisible(overflow):
            targets.append(overflow)
    except Exception:
        pass
    targets.append(hwnd_tray)
    # RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN
    flags = 0x0001 | 0x0100 | 0x0080
    for h in targets:
        try:
            win32gui.RedrawWindow(h, None, None, flags)
        except Exception:
            pass


FALLBACK_ICON = 1010
FALLBACK_TIP = "外设状态：当前没有可显示电量的设备\n单击打开外设中心，右键更多操作"
FALLBACK_TIP_HIDDEN = "外设状态：设备图标已隐藏\n单击打开外设中心，在「设置」里可重新开启"


def _app_icon_path():
    """兜底图标：优先程序目录（便携/可替换），其次 onefile 解包目录。"""
    roots = [app_dir()]
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        roots.append(meipass)
    for root in roots:
        for name in ("app.ico", "app.png"):
            path = os.path.join(root, name)
            if os.path.exists(path):
                return path
    return None


def _drop_fallback():
    if FALLBACK_ICON not in STATE["icons"]:
        STATE["hicons"].pop(FALLBACK_ICON, None)
        STATE["fallback_tip"] = None
        return False
    try:
        win32gui.Shell_NotifyIcon(
            win32gui.NIM_DELETE, (STATE["hwnd_tray"], FALLBACK_ICON))
    except Exception:
        pass
    STATE["icons"].pop(FALLBACK_ICON, None)
    hicon = STATE["hicons"].pop(FALLBACK_ICON, None)
    if hicon:
        win32gui.DestroyIcon(hicon)
    STATE["fallback_tip"] = None
    return True


def _ensure_fallback(tip):
    """保证托盘上始终有一枚程序图标，提示文字随场景变化。"""
    if FALLBACK_ICON in STATE["icons"]:
        hicon = STATE["hicons"].get(FALLBACK_ICON)
        if hicon and STATE["fallback_tip"] != tip:
            _register_icon(FALLBACK_ICON, hicon, tip)     # 只更新提示
            STATE["fallback_tip"] = tip
        return False
    path = _app_icon_path()
    if not path:
        return False
    px = tray_icon_px()
    try:
        hicon = win32gui.LoadImage(0, path, win32con.IMAGE_ICON, px, px,
                                   win32con.LR_LOADFROMFILE)
    except Exception as exc:
        log_error("加载兜底图标失败: {}".format(exc))
        return False
    if not hicon:
        return False
    if _register_icon(FALLBACK_ICON, hicon, tip) is None:
        win32gui.DestroyIcon(hicon)
        return False
    STATE["hicons"][FALLBACK_ICON] = hicon
    STATE["fallback_tip"] = tip
    return True


def _sync_fallback():
    """兜底图标：设备图标一个都不显示时，留一枚程序入口。

    两种情况会走到这里：一台设备都没读到电量，或者用户主动关掉了
    「在通知区显示设备图标」。没有这枚图标，右键菜单（刷新 / 设置 / 退出）
    就彻底失联了，所以它不能被一起关掉。
    """
    data = STATE["data"] or {}
    shown = [k for k in KINDS if in_tray(data.get(k) or {})]
    if shown:
        return _drop_fallback()
    if not get_settings()["show_icons"]:
        return _ensure_fallback(FALLBACK_TIP_HIDDEN)
    return _ensure_fallback(FALLBACK_TIP)


def remove_icon(kind):
    """移除一枚设备图标，返回本次是否真的删掉了。"""
    icon_id = ICON_OF[kind]
    STATE["icon_sig"].pop(kind, None)
    if icon_id not in STATE["icons"]:
        return False
    try:
        win32gui.Shell_NotifyIcon(
            win32gui.NIM_DELETE, (STATE["hwnd_tray"], icon_id))
    except Exception:
        pass
    hicon = STATE["hicons"].pop(icon_id, None)
    if hicon:
        win32gui.DestroyIcon(hicon)
    STATE["icons"].pop(icon_id, None)
    return True


def remove_icons():
    with _ICON_LOCK:
        for kind in KINDS:
            remove_icon(kind)
        if FALLBACK_ICON in STATE["icons"]:
            try:
                win32gui.Shell_NotifyIcon(
                    win32gui.NIM_DELETE, (STATE["hwnd_tray"], FALLBACK_ICON))
            except Exception:
                pass
            hicon = STATE["hicons"].pop(FALLBACK_ICON, None)
            if hicon:
                win32gui.DestroyIcon(hicon)
        STATE["icons"].clear()
        STATE["icon_sig"].clear()


# --------------------------------------------------------------------------- #
# 刷新与菜单
# --------------------------------------------------------------------------- #

def start_refresh(force=False):
    thread = STATE["refresh_thread"]
    if thread and thread.is_alive() and not force:
        return

    def worker():
        pythoncom.CoInitialize()
        try:
            data = demo_status() if STATE["demo"] else collect_status()
        except Exception as exc:
            # 采集整体失败时也要保持结构完整，三台设备一律按「未检测到」处理
            data = {"error": str(exc), "counts": {k: 0 for k in KINDS}}
            for kind in KINDS:
                data[kind] = {"kind": kind, "detected": False, "label": "读取失败",
                              "pct": None, "state": str(exc), "conn": "none",
                              "key": "NA_NA", "source": None}
        finally:
            pythoncom.CoUninitialize()
        STATE["data"] = data
        write_status_report(data)
        hwnd = STATE["hwnd_tray"]
        if hwnd and win32gui.IsWindow(hwnd):
            win32gui.PostMessage(hwnd, WM_APP_REFRESH, 0, 0)

    t = threading.Thread(target=worker, daemon=True)
    STATE["refresh_thread"] = t
    t.start()


def _append_choice_menu(parent, base, title, choices, current):
    sub = win32gui.CreatePopupMenu()
    for i, (value, text) in enumerate(choices):
        flag = win32con.MF_STRING | (win32con.MF_CHECKED if value == current else 0)
        win32gui.AppendMenu(sub, flag, base + i, text)
    win32gui.AppendMenu(parent, win32con.MF_POPUP | win32con.MF_STRING, sub, title)


MENU_REFRESH = 1001
MENU_AUTOSTART = 1002
MENU_QUIT = 1003
MENU_CENTER = 1004
MENU_PROMOTE = 1005
MENU_SHOW_ICONS = 1006
MENU_SETTINGS = 1007
MENU_CONN_BASE = 2000          # 每类设备占 10 个命令位

CONN_CHOICES = (("auto", "自动识别"), ("bluetooth", "蓝牙"),
                ("2.4g", "2.4G 无线"), ("wired", "有线"))


def show_context_menu(hwnd):
    menu = win32gui.CreatePopupMenu()
    win32gui.AppendMenu(menu, win32con.MF_STRING, MENU_CENTER, "打开设备中心(&C)")
    win32gui.AppendMenu(menu, win32con.MF_STRING, MENU_SETTINGS, "设置(&T)")
    win32gui.AppendMenu(menu, win32con.MF_STRING, MENU_REFRESH, "立即刷新(&R)")

    data = STATE["data"] or {}
    for index, kind in enumerate(KINDS):
        info = data.get(kind) or {}
        if not info.get("detected"):
            continue
        base = MENU_CONN_BASE + index * 10
        # 没有电量的设备不占托盘，但这里仍能改连接方式（影响图标上的符号）
        hidden = "" if in_tray(info) else "（无电量·不显示图标）"
        _append_choice_menu(menu, base, "{}连接方式{}".format(KIND_LABEL[kind], hidden),
                            CONN_CHOICES, info.get("conn", "wired"))

    win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
    settings = get_settings()
    auto_flag = win32con.MF_STRING | (win32con.MF_CHECKED if is_autostart() else 0)
    win32gui.AppendMenu(menu, auto_flag, MENU_AUTOSTART, "开机自动启动(&S)")
    icon_flag = win32con.MF_STRING | (win32con.MF_CHECKED if settings["show_icons"] else 0)
    win32gui.AppendMenu(menu, icon_flag, MENU_SHOW_ICONS, "在通知区显示设备图标(&I)")
    win32gui.AppendMenu(menu, win32con.MF_STRING, MENU_PROMOTE, "图标常显（不被折叠）(&P)")
    win32gui.AppendMenu(menu, win32con.MF_STRING, MENU_QUIT, "退出(&X)")

    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pass
    x, y = win32gui.GetCursorPos()
    cmd = win32gui.TrackPopupMenu(
        menu, win32con.TPM_RIGHTBUTTON | win32con.TPM_RETURNCMD, x, y, 0, hwnd, None
    )
    win32gui.DestroyMenu(menu)

    if cmd == MENU_CENTER:
        open_center()
    elif cmd == MENU_SETTINGS:
        open_center("settings")
    elif cmd == MENU_REFRESH:
        start_refresh(force=True)
    elif cmd == MENU_AUTOSTART:
        toggle_autostart()
    elif cmd == MENU_SHOW_ICONS:
        set_setting("show_icons", not get_settings()["show_icons"])
    elif cmd == MENU_PROMOTE:
        force_promote()
    elif cmd == MENU_QUIT:
        win32gui.DestroyWindow(STATE["hwnd_tray"])
    elif MENU_CONN_BASE <= cmd < MENU_CONN_BASE + len(KINDS) * 10:
        index, offset = divmod(cmd - MENU_CONN_BASE, 10)
        if offset < len(CONN_CHOICES):
            set_connection_override(KINDS[index], CONN_CHOICES[offset][0])


# --------------------------------------------------------------------------- #
# 消息处理
# --------------------------------------------------------------------------- #

def open_center(view="devices"):
    """打开设备中心窗口（延迟导入，缺少 tkinter 时托盘仍可独立工作）。"""
    try:
        import peripheral_center
    except Exception as exc:
        log_error("加载设备中心失败: {}".format(exc))
        return
    try:
        peripheral_center.launch(STATE, view=view)
    except Exception as exc:
        log_error("打开设备中心失败: {}".format(exc))


def on_tray(hwnd, msg, wparam, lparam):
    """左键单击直接进管理界面（和快捷方式一致），右键出菜单。"""
    event = lparam & 0xFFFF
    if event == win32con.WM_RBUTTONUP:
        show_context_menu(hwnd)
    elif event in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
        open_center()
    return 1


def on_app_refresh(hwnd, msg, wparam, lparam):
    update_icons()
    return 0


def on_app_icons(hwnd, msg, wparam, lparam):
    """界面线程改了开关后，由托盘线程（窗口所属线程）再同步一遍图标。"""
    update_icons()
    return 0


def on_timer(hwnd, msg, wparam, lparam):
    start_refresh()
    return 0


def on_taskbar_restart(hwnd, msg, wparam, lparam):
    STATE["icons"].clear()
    STATE["hicons"].clear()
    STATE["icon_sig"].clear()
    update_icons()
    return 0


def on_destroy(hwnd, msg, wparam, lparam):
    STATE["stop_event"].set()
    STATE["refresh_event"].set()               # 让定时线程立刻醒来看退出标志
    remove_icons()
    win32gui.PostQuitMessage(0)
    # 图形界面模式下 Tk mainloop 还在主线程，消息循环退出不会带走进程，
    # 这里补一刀硬退出，否则「退出」和安装/卸载时的「先关旧实例」都会卡住。
    threading.Timer(0.3, os._exit, args=(0,)).start()
    return 0


TRAY_MAP = {
    WM_TRAY: on_tray,
    WM_APP_REFRESH: on_app_refresh,
    WM_APP_TIMER: on_timer,
    win32con.WM_DESTROY: on_destroy,
}


def on_show_center(hwnd, msg, wparam, lparam):
    """wparam = 1 表示打开「设置」页，0 表示设备页。"""
    open_center("settings" if wparam == 1 else "devices")
    return 0


def running_tray_window():
    """已存在的托盘窗口（用于单实例：避免开出两套托盘图标）。"""
    try:
        return win32gui.FindWindow(CLASS_TRAY, None)
    except Exception:
        return 0


# --------------------------------------------------------------------------- #
# 卸载：删快捷方式 / 自启 / 卸载登记，最后交给 cmd 删掉程序目录
# --------------------------------------------------------------------------- #

UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\PeripheralStatus"
CREATE_NO_WINDOW = 0x08000000


def desktop_dir():
    try:
        return shell.SHGetFolderPath(0, shellcon.CSIDL_DESKTOPDIRECTORY, None, 0)
    except Exception:
        return os.path.join(os.path.expanduser("~"), "Desktop")


def startmenu_dir():
    try:
        base = shell.SHGetFolderPath(0, shellcon.CSIDL_PROGRAMS, None, 0)
    except Exception:
        base = os.path.join(os.environ.get("APPDATA", ""),
                            r"Microsoft\Windows\Start Menu\Programs")
    return os.path.join(base, APP_NAME)


def desktop_shortcut():
    return os.path.join(desktop_dir(), APP_NAME + ".lnk")


def safe_remove(path):
    try:
        if os.path.exists(path):
            os.remove(path)
            return True
    except Exception as exc:
        log_error("删除 {} 失败: {}".format(path, exc))
    return False


def delete_reg_tree(root, path):
    """递归删除一个注册表键（winreg 不支持整树删除）。"""
    try:
        key = winreg.OpenKey(root, path, 0, winreg.KEY_ALL_ACCESS)
    except OSError:
        return
    try:
        while True:
            try:
                name = winreg.EnumKey(key, 0)
            except OSError:
                break
            delete_reg_tree(root, path + "\\" + name)
    finally:
        winreg.CloseKey(key)
    try:
        winreg.DeleteKey(root, path)
    except OSError as exc:
        log_error("删除注册表 {} 失败: {}".format(path, exc))


def schedule_self_delete(directory):
    """进程退出后再删目录：cmd 先等 2 秒，那时 exe 已解锁。"""
    if not directory:
        return
    cmd = 'ping -n 3 127.0.0.1 >nul & rmdir /s /q "{}"'.format(directory)
    try:
        subprocess.Popen(cmd, shell=True, creationflags=CREATE_NO_WINDOW)
    except Exception as exc:
        log_error("安排删除目录失败: {}".format(exc))


def exe_free():
    """自己的 exe 是否已不再被占用（卸载前要等旧进程彻底退出）。"""
    try:
        with open(sys.executable, "ab"):
            return True
    except OSError:
        return False


def quit_other_instances(timeout=6.0):
    """让已在运行的托盘进程自己退出，并等它释放 exe。"""
    hwnd = running_tray_window()
    if not hwnd:
        return exe_free()
    try:
        win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
    except Exception:
        pass
    deadline = time.time() + timeout
    while time.time() < deadline:
        if not running_tray_window() and exe_free():
            return True
        time.sleep(0.15)
    return False


def uninstall_app(confirm=True):
    """卸载流程；confirm=False 时静默执行（--uninstall --yes），返回退出码。"""
    if confirm:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        try:
            ok = messagebox.askyesno(
                APP_NAME + " 卸载",
                "确定要卸载 外设状态 吗？\n\n"
                "将删除程序文件、桌面与开始菜单快捷方式、开机自启，\n"
                "以及程序目录中的本地数据。")
        finally:
            root.destroy()
        if not ok:
            return 1

    quit_other_instances()
    remove_icons()
    # 开始菜单目录里除了程序快捷方式，还有「卸载外设状态」——只删前者会留下
    # 一个点不动的死入口，目录也删不掉。这里把该目录下的 lnk 全清掉再删目录。
    menu = startmenu_dir()
    if os.path.isdir(menu):
        for name in os.listdir(menu):
            if name.lower().endswith(".lnk"):
                safe_remove(os.path.join(menu, name))
    for path in (desktop_shortcut(), startup_shortcut()):
        safe_remove(path)
    try:
        os.rmdir(menu)                     # 空了才能删，里面还有别的东西就留着
    except OSError:
        pass
    delete_reg_tree(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY)
    schedule_self_delete(app_dir())
    return 0


def create_windows():
    hinst = win32api.GetModuleHandle(None)
    wc = win32gui.WNDCLASS()
    wc.hInstance = hinst
    wc.lpszClassName = CLASS_TRAY
    wc.lpfnWndProc = TRAY_MAP
    wc.hbrBackground = 0
    try:
        win32gui.RegisterClass(wc)
    except win32gui.error:
        pass

    STATE["taskbar_restart"] = win32gui.RegisterWindowMessage("TaskbarCreated")
    TRAY_MAP[STATE["taskbar_restart"]] = on_taskbar_restart
    TRAY_MAP[WM_APP_CENTER] = on_show_center
    TRAY_MAP[WM_APP_ICONS] = on_app_icons

    hwnd = win32gui.CreateWindowEx(
        0, CLASS_TRAY, TITLE, win32con.WS_OVERLAPPED,
        0, 0, 0, 0, 0, 0, hinst, None,
    )
    STATE["hwnd_tray"] = hwnd

    def timer_loop():
        """定时刷新：间隔读自 settings.json，改设置会立刻按新节奏重排。"""
        while not STATE["stop_event"].is_set():
            seconds = get_settings()["refresh_seconds"]
            woken = STATE["refresh_event"].wait(seconds)
            if STATE["stop_event"].is_set():
                break
            if woken:
                STATE["refresh_event"].clear()
                continue                   # 间隔被改，重新计时
            if win32gui.IsWindow(hwnd):
                win32gui.PostMessage(hwnd, WM_APP_TIMER, 0, 0)

    threading.Thread(target=timer_loop, daemon=True).start()
    start_refresh(force=True)


def enable_dpi_awareness():
    """声明 DPI 感知，托盘图标的像素尺寸才是真实物理尺寸（不发虚）。"""
    try:
        if ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)):
            return
    except Exception:
        pass
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def run_tray():
    """在任意线程里跑托盘消息循环。"""
    create_windows()
    win32gui.PumpMessages()


def has_gui():
    """确认当前解释器带 tkinter（打包/换解释器后可能缺失）。"""
    try:
        return importlib.util.find_spec("tkinter") is not None
    except Exception:
        return False


def main():
    parser = argparse.ArgumentParser(description="{} {}".format(APP_NAME, TITLE))
    parser.add_argument("--version", action="version",
                        version="{} {}".format(APP_NAME, APP_VERSION))
    parser.add_argument("--debug", action="store_true", help="输出设备信息后退出")
    parser.add_argument("--hid", action="store_true", help="输出 HID 固件品牌字符串后退出")
    parser.add_argument("--hid-battery", action="store_true",
                        help="诊断 HID 报告与标准电量字段后退出")
    parser.add_argument("--battery-probe", action="store_true",
                        help="列出厂商私有报文里的电量候选后退出（适配新设备用）")
    parser.add_argument("--devices", action="store_true", help="输出全部候选设备后退出")
    parser.add_argument("--preview", action="store_true", help="生成图标设计稿后退出")
    parser.add_argument("--icon", action="store_true", help="生成 app.ico 后退出")
    parser.add_argument("--promote", action="store_true",
                        help="把托盘图标设为「始终显示」后退出")
    parser.add_argument("--uninstall", action="store_true", help="卸载本程序")
    parser.add_argument("--yes", action="store_true",
                        help="配合 --uninstall 使用：静默卸载，不弹确认框")
    parser.add_argument("--center", action="store_true",
                        help="启动后直接打开设备中心（快捷方式用这个）")
    parser.add_argument("--settings", action="store_true",
                        help="启动后直接打开设备中心的「设置」页")
    parser.add_argument("--no-gui", action="store_true", help="只留托盘，不加载图形界面")
    parser.add_argument("--demo", action="store_true", help="使用演示数据")
    args = parser.parse_args()

    # 卸载必须在单实例判断之前：它要先让已在跑的实例退出
    if args.uninstall:
        return uninstall_app(confirm=not args.yes)
    if args.debug:
        data = demo_status() if args.demo else collect_status()
        write_status_report(data)
        print(json.dumps(data, ensure_ascii=False, indent=2))
        return
    if args.hid:
        strings = scan_hid()["strings"]
        print(json.dumps({"".join(k): v for k, v in strings.items()},
                         ensure_ascii=False, indent=2))
        return
    if args.hid_battery:
        print(json.dumps(hid_diagnose(), ensure_ascii=False, indent=2))
        return
    if args.battery_probe:
        print(json.dumps(battery_probe(), ensure_ascii=False, indent=2))
        return
    if args.devices:
        print(json.dumps(collect_devices_debug(), ensure_ascii=False, indent=2))
        return
    if args.preview:
        print(render_preview())
        return
    if args.icon:
        print(write_app_icon())
        return
    if args.promote:
        print("已设为始终显示的图标：{} 个".format(promote_tray_icons()))
        return

    enable_dpi_awareness()
    STATE["demo"] = args.demo

    # 单实例：已经有一份在跑就别再挂一套图标；
    # --center / --settings 只是让它把窗口唤出来（wparam 区分落在哪一页）。
    existing = running_tray_window()
    if existing:
        if args.center or args.settings:
            win32gui.PostMessage(existing, WM_APP_CENTER,
                                 1 if args.settings else 0, 0)
        return

    # 图形界面需要独占主线程（Tk 不是线程安全的），托盘消息循环放后台线程；
    # 没有 tkinter 时退化成纯托盘模式，功能不受影响。
    if args.no_gui or not has_gui():
        run_tray()
        return

    import peripheral_center
    threading.Thread(target=run_tray, daemon=True).start()
    peripheral_center.launch(STATE, blocking=True,
                             show=bool(args.center or args.settings),
                             view="settings" if args.settings else "devices")


if __name__ == "__main__":
    sys.exit(main() or 0)
