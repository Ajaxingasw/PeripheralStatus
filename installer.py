# -*- coding: utf-8 -*-
"""外设状态 安装程序（tkinter 向导 · 免管理员权限）

流程：
  1. 选择安装位置（默认 %LOCALAPPDATA%\\Programs\\PeripheralStatus）
  2. 复制程序文件、写入卸载登记、建开始菜单快捷方式
  3. 安装完成后询问：是否在桌面创建快捷方式 / 是否开机自启动
  4. 可直接启动程序

打包：pyinstaller Installer.spec
产物：外设状态_安装程序.exe（内含 PeripheralStatusTray.exe + app.ico）
"""

import ctypes
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
import winreg
from tkinter import filedialog, messagebox

from PIL import Image, ImageTk
import win32com.client
from win32com.shell import shell, shellcon

APP_NAME = "外设状态"
APP_VERSION = "1.3.4"
EXE_NAME = "PeripheralStatusTray.exe"
TRAY_CLASS = "PeripheralStatusTrayClass"
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\PeripheralStatus"

# 旧版本可能留在安装目录里的运行时产物：装新版时顺手清掉，避免「新装的程序
# 带着上一台机器的调试痕迹」。用户偏好 settings.json、手动电量 batteries.json
# 和耗时日志 tray_timing.log 都不在此列（那是用户数据 / 观测依据）。
STALE_FILES = ("connections.json", "tray_error.log", "status_report.json")

# ---- 与设备中心一致的深色配色 ------------------------------------------- #
BG = "#0b0e13"
PANEL = "#151a22"
PANEL_HI = "#1c232e"
STROKE = "#262f3d"
TEXT = "#e8edf5"
MUTED = "#8c98aa"
DIM = "#5e697a"
ACCENT = "#4c8dff"
ACCENT_HI = "#6aa1ff"
CHIP = "#242d3a"

FONT = "Microsoft YaHei UI"


# --------------------------------------------------------------------------- #
# 系统路径与快捷方式
# --------------------------------------------------------------------------- #

def shell_folder(csidl, fallback):
    try:
        return shell.SHGetFolderPath(0, csidl, None, 0)
    except Exception:
        return fallback


def desktop_dir():
    return shell_folder(shellcon.CSIDL_DESKTOPDIRECTORY,
                        os.path.join(os.path.expanduser("~"), "Desktop"))


def programs_dir():
    return shell_folder(shellcon.CSIDL_PROGRAMS,
                        os.path.join(os.environ.get("APPDATA", ""),
                                     r"Microsoft\Windows\Start Menu\Programs"))


def startup_dir():
    return shell_folder(shellcon.CSIDL_STARTUP,
                        os.path.join(os.environ.get("APPDATA", ""),
                                     r"Microsoft\Windows\Start Menu\Programs\Startup"))


def default_target():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "Programs", "PeripheralStatus")


def make_shortcut(path, target, args="", workdir="", desc="", icon=""):
    shell_obj = win32com.client.Dispatch("WScript.Shell")
    lnk = shell_obj.CreateShortcut(path)
    lnk.TargetPath = target
    lnk.Arguments = args
    lnk.WorkingDirectory = workdir or os.path.dirname(target)
    lnk.Description = desc or APP_NAME
    lnk.IconLocation = "{},0".format(icon or target)
    lnk.Save()
    return path


def payload_dir():
    """onefile 解包目录里的程序文件（打包时放在 payload/ 下）。"""
    roots = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        roots.append(os.path.join(meipass, "payload"))
        roots.append(meipass)
    here = os.path.dirname(os.path.abspath(__file__))
    roots += [os.path.join(here, "payload"), os.path.join(here, "dist"), here]
    for root in roots:
        if os.path.exists(os.path.join(root, EXE_NAME)):
            return root
    raise RuntimeError("安装包不完整：找不到 " + EXE_NAME)


def exe_writable(path):
    """目标 exe 是否已经没被占用（不存在也算可写）。"""
    if not path or not os.path.exists(path):
        return True
    try:
        with open(path, "ab"):
            return True
    except OSError:
        return False


def stop_running(path=""):
    """通知正在运行的托盘程序退出，并等它真正释放 exe 文件。

    WM_CLOSE 会走 on_destroy → DestroyWindow → 进程硬退出，全程约 0.3 秒；
    直接杀进程会留下僵尸图标，所以先礼后兵。
    """
    user32 = ctypes.windll.user32
    hwnd = user32.FindWindowW(TRAY_CLASS, None)
    if hwnd:
        user32.PostMessageW(hwnd, 0x0010, 0, 0)          # WM_CLOSE
    deadline = time.time() + 6
    while time.time() < deadline:
        if not user32.FindWindowW(TRAY_CLASS, None) and exe_writable(path):
            return True
        ctypes.windll.kernel32.Sleep(150)
    subprocess.run(["taskkill", "/F", "/IM", EXE_NAME],
                   creationflags=0x08000000, capture_output=True)
    ctypes.windll.kernel32.Sleep(600)
    return exe_writable(path)


def write_uninstall_entry(target):
    exe = os.path.join(target, EXE_NAME)
    try:
        size_kb = int(os.path.getsize(exe) / 1024)
    except OSError:
        size_kb = 0
    key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY)
    try:
        for name, value in (("DisplayName", "{}（托盘电量）".format(APP_NAME)),
                            ("DisplayVersion", APP_VERSION),
                            ("Publisher", "PeripheralStatus"),
                            ("DisplayIcon", os.path.join(target, "app.ico")),
                            ("InstallLocation", target),
                            ("UninstallString", '"{}" --uninstall'.format(exe)),
                            ("QuietUninstallString", '"{}" --uninstall'.format(exe))):
            winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)
        for name in ("NoModify", "NoRepair"):
            winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, 1)
        if size_kb:
            winreg.SetValueEx(key, "EstimatedSize", 0, winreg.REG_DWORD, size_kb)
    finally:
        winreg.CloseKey(key)


# --------------------------------------------------------------------------- #
# 安装流程（在工作线程里跑，进度经队列回到 UI）
# --------------------------------------------------------------------------- #

def do_install(target, post):
    """复制文件 + 卸载登记 + 开始菜单快捷方式；桌面/自启留到完成后询问。"""
    stop_running(os.path.join(target, EXE_NAME))
    post("关闭正在运行的实例")

    src = payload_dir()
    try:
        os.makedirs(target, exist_ok=True)
        probe = os.path.join(target, ".write_probe")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
    except OSError as exc:
        raise RuntimeError("安装位置不可写：{}（请换一个目录，或先关掉占用它的程序）"
                           .format(target)) from exc

    for name in (EXE_NAME, "app.ico", "batteries.json"):
        source = os.path.join(src, name)
        dest = os.path.join(target, name)
        if not os.path.exists(source):
            continue
        # 手动电量既是出厂种子也是用户数据：
        #   新机器——必须带上，否则三款设备都读不到电量，托盘会全空；
        #   覆盖安装——已有文件原样保留，不冲掉用户改过的值。
        if name == "batteries.json" and os.path.exists(dest):
            post("保留已有的手动电量设置")
            continue
        try:
            shutil.copy2(source, dest)
        except OSError as exc:
            raise RuntimeError("复制 {} 失败：{}（程序可能还在运行）".format(name, exc)) from exc
        post("复制 {}".format(name))

    # 清掉上一版留下的调试产物，新装环境从干净状态开始
    for name in STALE_FILES:
        stale = os.path.join(target, name)
        if os.path.exists(stale):
            try:
                os.remove(stale)
                post("清理旧文件 {}".format(name))
            except OSError:
                pass

    exe = os.path.join(target, EXE_NAME)
    if not os.path.exists(exe) or os.path.getsize(exe) < 1024 * 1024:
        raise RuntimeError("安装不完整：{} 缺失或损坏".format(exe))
    write_uninstall_entry(target)
    post("写入卸载登记（控制面板可卸载）")

    menu_dir = os.path.join(programs_dir(), APP_NAME)
    os.makedirs(menu_dir, exist_ok=True)
    # 快捷方式带 --center：点开就是管理界面，而不是「只挂个托盘图标」。
    make_shortcut(os.path.join(menu_dir, APP_NAME + ".lnk"), exe,
                  args="--center", workdir=target, desc="外设状态 · 设备管理")
    make_shortcut(os.path.join(menu_dir, "卸载{}.lnk".format(APP_NAME)), exe,
                  args="--uninstall", workdir=target, desc="卸载外设状态")
    post("创建开始菜单快捷方式")
    return exe


# --------------------------------------------------------------------------- #
# 界面
# --------------------------------------------------------------------------- #

class SetupUI:

    def __init__(self, root):
        self.root = root
        self.queue = queue.Queue()
        self.installed_exe = None
        self.applied = False

        root.title("{} 安装程序".format(APP_NAME))
        root.configure(bg=BG)
        root.resizable(False, False)
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.center(760, 540)
        self.set_window_icon()

        self.target_var = tk.StringVar(value=default_target())
        self.var_desktop = tk.BooleanVar(value=True)
        self.var_autostart = tk.BooleanVar(value=True)

        self.build_header()
        self.build_setup()

    # ---- 基础 ---------------------------------------------------------- #
    def center(self, w, h):
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry("{}x{}+{}+{}".format(w, h, (sw - w) // 2, (sh - h) // 2 - 40))

    def icon_path(self):
        try:
            return os.path.join(payload_dir(), "app.ico")
        except Exception:
            return ""

    def set_window_icon(self):
        path = self.icon_path()
        if path:
            try:
                self.root.iconbitmap(path)
            except Exception:
                pass

    def label(self, parent, text, size=11, color=TEXT, bold=False, bg=None):
        return tk.Label(parent, text=text, bg=bg or BG, fg=color,
                        font=(FONT, size, "bold" if bold else "normal"))

    def button(self, parent, text, command, primary=True, width=12):
        return tk.Button(
            parent, text=text, command=command, width=width,
            font=(FONT, 10, "bold" if primary else "normal"),
            bg=ACCENT if primary else CHIP,
            fg="#ffffff" if primary else TEXT,
            activebackground=ACCENT_HI if primary else PANEL_HI,
            activeforeground="#ffffff" if primary else TEXT,
            relief="flat", bd=0, padx=10, pady=7, cursor="hand2",
            highlightthickness=0)

    def build_header(self):
        head = tk.Frame(self.root, bg=BG)
        head.place(x=0, y=0, width=760, height=96)
        path = self.icon_path()
        if path:
            try:
                image = Image.open(path).convert("RGBA")
                image = image.resize((48, 48), Image.LANCZOS)
                self.logo = ImageTk.PhotoImage(image)
                tk.Label(head, image=self.logo, bg=BG).place(x=32, y=26)
            except Exception:
                pass
        self.label(head, APP_NAME, 18, TEXT, True).place(x=94, y=24)
        self.label(head, "托盘电量 · 设备中心", 10, MUTED).place(x=96, y=56)
        self.label(head, "v{}".format(APP_VERSION), 10, DIM).place(x=690, y=30)

    # ---- 第一页：选择目录 ---------------------------------------------- #
    def build_setup(self):
        self.page = tk.Frame(self.root, bg=BG)
        self.page.place(x=0, y=96, width=760, height=444)

        card = tk.Frame(self.page, bg=PANEL, highlightthickness=1,
                        highlightbackground=STROKE)
        card.place(x=24, y=8, width=712, height=150)

        self.label(card, "安装位置", 10, MUTED, bg=PANEL).place(x=24, y=18)
        entry = tk.Entry(card, textvariable=self.target_var, font=(FONT, 10),
                         bg=PANEL_HI, fg=TEXT, insertbackground=TEXT,
                         relief="flat", highlightthickness=1,
                         highlightbackground=STROKE, highlightcolor=ACCENT)
        entry.place(x=24, y=42, width=584, height=30)
        tk.Button(card, text="浏览…", command=self.browse, font=(FONT, 10),
                  bg=CHIP, fg=TEXT, activebackground=PANEL_HI, activeforeground=TEXT,
                  relief="flat", bd=0, cursor="hand2", highlightthickness=0
                  ).place(x=616, y=42, width=72, height=30)

        self.label(card, "安装到当前用户目录，无需管理员权限，不修改系统级设置。",
                   9, DIM, bg=PANEL).place(x=24, y=84)
        self.label(card, "包含：托盘电量图标（鼠标 / 键盘 / 耳机）+ 设备中心"
                         " + 开机自启（可选）", 9, DIM, bg=PANEL).place(x=24, y=106)

        self.log = tk.Text(self.page, bg=PANEL, fg=MUTED, font=(FONT, 9),
                           relief="flat", highlightthickness=1,
                           highlightbackground=STROKE, padx=16, pady=12,
                           state="disabled", wrap="word")
        self.log.place(x=24, y=172, width=712, height=150)
        self.set_log("准备就绪。点击「开始安装」写入文件。")

        self.btn_install = self.button(self.page, "开始安装", self.install, True, 12)
        self.btn_install.place(x=590, y=340, width=146, height=38)
        self.button(self.page, "退出", self.on_close, False, 8).place(
            x=500, y=340, width=78, height=38)

    def browse(self):
        path = filedialog.askdirectory(title="选择安装位置",
                                       initialdir=os.path.dirname(self.target_var.get()))
        if path:
            self.target_var.set(os.path.normpath(os.path.join(path, "PeripheralStatus"))
                                if not path.lower().endswith("peripheralstatus") else path)

    def set_log(self, text, append=True):
        self.log.configure(state="normal")
        if not append:
            self.log.delete("1.0", "end")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # ---- 安装 ---------------------------------------------------------- #
    def install(self):
        target = os.path.normpath(self.target_var.get().strip())
        if not target or len(target) < 4:
            messagebox.showwarning(APP_NAME, "请选择有效的安装位置。", parent=self.root)
            return
        self.target_var.set(target)
        self.btn_install.configure(state="disabled", text="安装中…")
        self.set_log("", append=False)

        def worker():
            try:
                exe = do_install(target, lambda msg: self.queue.put(("log", msg)))
                self.queue.put(("done", exe))
            except Exception as exc:
                self.queue.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()
        self.root.after(80, self.drain)

    def drain(self):
        try:
            while True:
                kind, value = self.queue.get_nowait()
                if kind == "log":
                    self.set_log("· " + value)
                elif kind == "done":
                    self.installed_exe = value
                    self.show_done()
                    return
                elif kind == "error":
                    self.set_log("× 安装失败：" + value)
                    self.btn_install.configure(state="normal", text="重试")
                    messagebox.showerror(APP_NAME, "安装失败：\n" + value,
                                         parent=self.root)
                    return
        except queue.Empty:
            pass
        self.root.after(80, self.drain)

    # ---- 第二页：安装完成，询问两个选项 -------------------------------- #
    def show_done(self):
        for child in self.page.winfo_children():
            child.destroy()
        self.page.place_forget()
        page = tk.Frame(self.root, bg=BG)
        page.place(x=0, y=96, width=760, height=444)
        self.done_page = page

        card = tk.Frame(page, bg=PANEL, highlightthickness=1,
                        highlightbackground=STROKE)
        card.place(x=24, y=8, width=712, height=210)

        tk.Label(card, text="✓", bg=PANEL, fg="#22c55e",
                 font=(FONT, 20, "bold")).place(x=24, y=16)
        self.label(card, "安装完成", 15, TEXT, True, bg=PANEL).place(x=62, y=20)
        self.label(card, "程序已安装到 " + self.target_var.get(), 9, MUTED,
                   bg=PANEL).place(x=62, y=52)

        self.label(card, "还需要两个小设置（取消勾选即不创建）：", 10, TEXT,
                   bg=PANEL).place(x=24, y=86)

        tk.Checkbutton(card, text="在桌面创建快捷方式（点开即进入管理界面）",
                       variable=self.var_desktop,
                       bg=PANEL, fg=TEXT, selectcolor=PANEL_HI,
                       activebackground=PANEL, activeforeground=TEXT,
                       font=(FONT, 10), bd=0, highlightthickness=0,
                       anchor="w", cursor="hand2").place(x=24, y=114, width=420)

        tk.Checkbutton(card, text="开机自动启动（登录后静默进入托盘，不弹窗）",
                       variable=self.var_autostart,
                       bg=PANEL, fg=TEXT, selectcolor=PANEL_HI,
                       activebackground=PANEL, activeforeground=TEXT,
                       font=(FONT, 10), bd=0, highlightthickness=0,
                       anchor="w", cursor="hand2").place(x=24, y=146, width=440)

        self.hint = self.label(card, "", 9, DIM, bg=PANEL)
        self.hint.place(x=24, y=178)

        self.button(page, "完成", self.finish, True, 10).place(
            x=576, y=248, width=160, height=40)
        tk.Button(page, text="立即启动", command=self.launch_now, font=(FONT, 10),
                  bg=CHIP, fg=TEXT, activebackground=PANEL_HI, activeforeground=TEXT,
                  relief="flat", bd=0, cursor="hand2", highlightthickness=0
                  ).place(x=444, y=248, width=118, height=40)

    def apply_choices(self):
        """把完成页的两个勾选落到实处（幂等，关闭窗口时也会调用）。"""
        if self.applied or not self.installed_exe:
            return
        self.applied = True
        exe = self.installed_exe
        target = self.target_var.get()
        notes = []
        try:
            if self.var_desktop.get():
                make_shortcut(os.path.join(desktop_dir(), APP_NAME + ".lnk"), exe,
                              args="--center", workdir=target,
                              desc="外设状态 · 设备管理")
                notes.append("已创建桌面快捷方式（直接打开管理界面）")
            else:
                notes.append("未创建桌面快捷方式")
            startup_lnk = os.path.join(startup_dir(), "PeripheralStatus.lnk")
            if self.var_autostart.get():
                make_shortcut(startup_lnk, exe, workdir=target, desc="外设状态 开机自启")
                notes.append("已开启开机自启")
            else:
                if os.path.exists(startup_lnk):
                    os.remove(startup_lnk)
                notes.append("未开启开机自启")
        except Exception as exc:
            notes.append("设置失败：" + str(exc))
        try:
            self.hint.configure(text=" · ".join(notes))
        except Exception:
            pass

    def finish(self):
        self.apply_choices()
        self.root.destroy()

    def launch_now(self):
        self.apply_choices()
        if self.installed_exe:
            try:
                subprocess.Popen([self.installed_exe, "--center"],
                                 cwd=os.path.dirname(self.installed_exe))
            except Exception as exc:
                messagebox.showwarning(APP_NAME, "启动失败：\n{}".format(exc),
                                       parent=self.root)
        self.root.destroy()

    def on_close(self):
        if self.installed_exe:                 # 已经装完：按当前勾选收尾
            self.apply_choices()
        self.root.destroy()


def silent_install(target=None, desktop=True, autostart=True, start=False):
    """--silent：不弹窗，一次装完程序 + 快捷方式 + 自启，结果写到临时 JSON。

    换台机器 / 批量部署时用得上，也是发布前唯一可信的「安装包自证」手段：
    装完读结果文件即可确认每个环节是否真的落地。
    """
    target = os.path.normpath(target or default_target())
    logs = []
    exe = do_install(target, logs.append)

    desktop_lnk = os.path.join(desktop_dir(), APP_NAME + ".lnk")
    if desktop:
        make_shortcut(desktop_lnk, exe, args="--center", workdir=target,
                      desc="外设状态 · 设备管理")
        logs.append("创建桌面快捷方式")
    elif os.path.exists(desktop_lnk):
        os.remove(desktop_lnk)
        logs.append("删除桌面快捷方式")

    startup_lnk = os.path.join(startup_dir(), "PeripheralStatus.lnk")
    if autostart:
        make_shortcut(startup_lnk, exe, workdir=target, desc="外设状态 开机自启")
        logs.append("开启开机自启")
    elif os.path.exists(startup_lnk):
        os.remove(startup_lnk)
        logs.append("关闭开机自启")

    started = False
    if start:
        try:
            subprocess.Popen([exe, "--center"], cwd=target,
                             creationflags=0x00000008)
            started = True
            logs.append("启动设备中心")
        except Exception as exc:
            logs.append("启动失败：" + str(exc))

    result = {
        "version": APP_VERSION,
        "target": target,
        "files": sorted(n for n in os.listdir(target)
                        if os.path.isfile(os.path.join(target, n))),
        "desktop_lnk": os.path.exists(desktop_lnk),
        "startup_lnk": os.path.exists(startup_lnk),
        "startmenu_lnk": os.path.exists(
            os.path.join(programs_dir(), APP_NAME, APP_NAME + ".lnk")),
        "uninstall_entry": uninstall_entry_exists(),
        "started": started,
        "steps": logs,
    }
    path = os.path.join(tempfile.gettempdir(), "peripheral_setup_result.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    return result


def uninstall_entry_exists():
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY))
        return True
    except OSError:
        return False


def self_check():
    """--check：把安装包里到底带了什么写到临时文件，便于打包后核对。"""
    info = {"frozen": bool(getattr(sys, "frozen", False)),
            "meipass": getattr(sys, "_MEIPASS", None),
            "version": APP_VERSION}
    try:
        root = payload_dir()
        info["payload"] = root
        info["files"] = sorted(os.listdir(root))
        info["exe_size"] = os.path.getsize(os.path.join(root, EXE_NAME))
    except Exception as exc:
        info["error"] = str(exc)
    info["target"] = default_target()
    path = os.path.join(tempfile.gettempdir(), "peripheral_setup_check.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=2)
    return path


def arg_value(flag):
    """取 --flag=value 的 value；没写就返回 None。"""
    prefix = flag + "="
    for item in sys.argv:
        if item.startswith(prefix):
            return item[len(prefix):].strip('"').strip()
    return None


def main():
    if "--check" in sys.argv:
        self_check()
        return
    if "--silent" in sys.argv or "/S" in sys.argv:
        silent_install(target=arg_value("--dir"),
                       desktop="--no-desktop" not in sys.argv,
                       autostart="--no-autostart" not in sys.argv,
                       start="--start" in sys.argv)
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    SetupUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
