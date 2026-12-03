# -*- mode: python ; coding: utf-8 -*-
# 安装包：把托盘程序、图标、出厂电量种子打进 payload/，安装时解包复制
# batteries.json 必须打进包：这三款设备的固件都不声明 Battery Strength，
# 手动电量文件是唯一的电量来源，缺了它新机器会「全部设备无电量、托盘全空」。
# 覆盖安装时安装器会保留已有的 batteries.json，不会冲掉用户改过的值。
import os

PAYLOAD = os.path.join('build', 'out', 'PeripheralStatusTray.exe')
assert os.path.exists(PAYLOAD), '先运行 python build.py tray 构建 PeripheralStatusTray.exe'

a = Analysis(
    ['installer.py'],
    pathex=[],
    binaries=[],
    datas=[(PAYLOAD, 'payload'), ('app.ico', 'payload'),
           ('batteries.json', 'payload')],
    hiddenimports=['win32com.client', 'win32timezone', 'PIL.ImageTk'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['numpy', 'scipy', 'pandas', 'matplotlib', 'PyQt5', 'PySide2'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='外设状态_安装程序',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=['app.ico'],
    version='version_setup.txt',
)
