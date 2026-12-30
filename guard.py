# -*- coding: utf-8 -*-
"""
日报保活守护 guard.py

- 开机自启：写入当前用户的注册表 Run 键，无需管理员权限
- 工作时间 08:00-12:00 / 13:00-18:00 每 1 分钟检测一次主程序
- 未运行 -> 静默拉起（不弹控制台、不弹输入窗）；已运行 -> 不动
- 非工作时间不检测、不拉起

用法：
  python guard.py --install     设置开机自启
  python guard.py --uninstall   取消开机自启
  python guard.py --selftest    自检（工作时段判断）
  python guard.py --once        单次检测并打印结果
  无参数                        进入守护循环（开机自启走这条）
"""

import logging
import os
import socket
import subprocess
import sys
import time
from datetime import datetime, time as dtime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PYW = os.path.join(BASE_DIR, ".venv2", "Scripts", "pythonw.exe")
MAIN = os.path.join(BASE_DIR, "daily_report.py")
GUARD_SCRIPT = os.path.join(BASE_DIR, "guard.py")
LOG_PATH = os.path.join(BASE_DIR, "守护日志.log")

LOCK_HOST = "127.0.0.1"
MAIN_PORT = 47821       # 主程序单实例锁端口
GUARD_PORT = 47822      # 守护自身单实例锁端口
CHECK_INTERVAL = 60     # 1 分钟

WORK_WINDOWS = [(dtime(8, 0), dtime(12, 0)), (dtime(13, 0), dtime(18, 0))]
RUN_KEY_NAME = "DailyReportGuard"

logging.basicConfig(
    filename=LOG_PATH, level=logging.INFO, encoding="utf-8",
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger("guard")


def in_work_time(now=None):
    """当前是否处于工作时段。now 可传 datetime 或 time，默认取当前。"""
    now = now or datetime.now()
    t = now.time() if isinstance(now, datetime) else now
    return any(start <= t < end for start, end in WORK_WINDOWS)


def main_running():
    """
    用「能否绑定主程序锁端口」判断是否在运行。
    绑定失败 = 端口被主程序占着 = 在运行。比 connect 无副作用。
    """
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        s.bind((LOCK_HOST, MAIN_PORT))
        return False
    except OSError:
        return True
    finally:
        s.close()


def start_main():
    """静默拉起主程序：pythonw + CREATE_NO_WINDOW，不弹任何窗口。"""
    if not os.path.exists(PYW):
        log.error("pythonw 不存在：%s", PYW)
        return False
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        subprocess.Popen(
            [PYW, MAIN], cwd=BASE_DIR, creationflags=flags,
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        log.info("已拉起主程序")
        return True
    except Exception:
        log.exception("拉起主程序失败")
        return False


def acquire_guard_lock():
    """守护自身单实例锁，防止重复守护。"""
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        s.bind((LOCK_HOST, GUARD_PORT))
        s.listen(1)
        return s
    except OSError:
        return None


def guard_loop(interval=CHECK_INTERVAL):
    lock = acquire_guard_lock()
    if lock is None:
        log.info("已有守护在运行，本次退出")
        return
    log.info("守护启动：工作时段 8:00-12:00 / 13:00-18:00，每 %d 秒检测", interval)
    while True:
        try:
            if in_work_time():
                if main_running():
                    log.info("检测：主程序在运行，不改动")
                else:
                    log.info("检测：主程序未运行，准备拉起")
                    start_main()
            else:
                log.info("检测：非工作时段，跳过")
        except Exception:
            log.exception("检测异常")
        time.sleep(interval)


def install_autostart():
    """写注册表 Run 键，开机自启（当前用户）。"""
    import winreg
    cmd = '"{}" "{}"'.format(PYW, GUARD_SCRIPT)
    key = winreg.OpenKey(
        winreg.HKEY_CURRENT_USER,
        r"Software\Microsoft\Windows\CurrentVersion\Run",
        0, winreg.KEY_SET_VALUE,
    )
    try:
        winreg.SetValueEx(key, RUN_KEY_NAME, 0, winreg.REG_SZ, cmd)
    finally:
        winreg.CloseKey(key)
    log.info("开机自启已设置：%s", cmd)
    print("开机自启已设置。")


def uninstall_autostart():
    """删除注册表 Run 键。"""
    import winreg
    key = winreg.OpenKey(
        winreg.HKEY_CURRENT_USER,
        r"Software\Microsoft\Windows\CurrentVersion\Run",
        0, winreg.KEY_SET_VALUE,
    )
    try:
        winreg.DeleteValue(key, RUN_KEY_NAME)
        print("开机自启已取消。")
    except FileNotFoundError:
        print("本来就没有设置开机自启。")
    finally:
        winreg.CloseKey(key)


def selftest():
    assert in_work_time(dtime(8, 0)), "8:00 应在工作时段"
    assert in_work_time(dtime(11, 59)), "11:59 应在工作时段"
    assert not in_work_time(dtime(12, 0)), "12:00 不在工作时段"
    assert in_work_time(dtime(13, 0)), "13:00 应在工作时段"
    assert in_work_time(dtime(17, 59)), "17:59 应在工作时段"
    assert not in_work_time(dtime(18, 0)), "18:00 不在工作时段"
    assert not in_work_time(dtime(7, 59)), "7:59 不在工作时段"
    assert not in_work_time(dtime(12, 0)), "12:00 不在工作时段"
    assert not in_work_time(dtime(12, 59)), "12:59 不在工作时段"
    print("GUARD SELFTEST PASS: 工作时段判断正确（8:00-12:00 / 13:00-18:00）")


def main():
    if "--selftest" in sys.argv:
        selftest()
    elif "--install" in sys.argv:
        install_autostart()
    elif "--uninstall" in sys.argv:
        uninstall_autostart()
    elif "--once" in sys.argv:
        print("当前时间:", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        print("是否工作时段:", in_work_time())
        print("主程序是否运行:", main_running())
    elif "--interval" in sys.argv:
        # 测试专用：python guard.py --interval 2
        guard_loop(int(sys.argv[sys.argv.index("--interval") + 1]))
    else:
        guard_loop()


if __name__ == "__main__":
    main()
