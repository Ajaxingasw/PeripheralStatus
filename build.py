# -*- coding: utf-8 -*-
"""一键构建：托盘程序 → 安装包。

用法： python build.py            # 全量构建
       python build.py tray       # 只构建托盘程序（中间产物）
       python build.py setup      # 只构建安装包（需先 tray）

产物：
  build/out/PeripheralStatusTray.exe   托盘 + 设备中心（中间产物，不发布）
  dist/外设状态_安装程序.exe            唯一交付物（内含上面那个 exe）

dist/ 里只允许存在安装包一个文件：避免「发出去的到底是哪个 exe」这种混淆，
也让别人拿到的东西天然就是完整安装包。
"""

import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(HERE, "dist")
TRAY_OUT = os.path.join(HERE, "build", "out")
SETUP_NAME = "外设状态_安装程序.exe"
TRAY_NAME = "PeripheralStatusTray.exe"


def build(spec, distpath):
    print("\n=== 构建 {} → {} ===".format(spec, distpath))
    os.makedirs(distpath, exist_ok=True)
    started = time.time()
    code = subprocess.call([sys.executable, "-m", "PyInstaller", "--noconfirm",
                            "--clean", "--distpath", distpath, spec], cwd=HERE)
    if code != 0:
        raise SystemExit("构建失败: {} (exit {})".format(spec, code))
    print("完成，用时 {:.1f}s".format(time.time() - started))


def size_of(path):
    return os.path.getsize(path) / (1024.0 * 1024.0) if os.path.exists(path) else 0


def tidy_dist():
    """dist 里只留安装包，其它一律清掉（历史中间文件会让人分不清该发哪个）。"""
    keep = SETUP_NAME.lower()
    for name in os.listdir(DIST):
        path = os.path.join(DIST, name)
        if name.lower() == keep:
            continue
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)
        else:
            os.remove(path)
        print("清理 dist/{}".format(name))


def main():
    what = (sys.argv[1] if len(sys.argv) > 1 else "all").lower()
    if what not in ("all", "tray", "setup"):
        raise SystemExit("用法: python build.py [all|tray|setup]")
    if what in ("all", "tray"):
        build("PeripheralStatusTray.spec", TRAY_OUT)
    if what in ("all", "setup"):
        tray = os.path.join(TRAY_OUT, TRAY_NAME)
        if not os.path.exists(tray):
            raise SystemExit("缺少 {}，请先运行 python build.py tray".format(tray))
        build("Installer.spec", DIST)
        tidy_dist()
        setup = os.path.join(DIST, SETUP_NAME)
        print("\n托盘程序: {:.1f} MB  {}".format(size_of(tray), tray))
        print("安装程序: {:.1f} MB  {}".format(size_of(setup), setup))
        print("dist/ 内容: {}".format(os.listdir(DIST)))


if __name__ == "__main__":
    main()
