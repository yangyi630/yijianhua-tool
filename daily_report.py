# -*- coding: utf-8 -*-
"""
实习日报速记工具

按全局热键弹出速记框，写入的内容会追加到「当天唯一」的 Word 日报里。
同一天无论按多少次，都只会写进同一个文件，不会重复创建。

运行方式：双击「启动日报速记.bat」
自检方式：python daily_report.py --selftest
"""

import ctypes
import json
import logging
import os
import queue
import re
import socket
import sys
import tempfile
import threading
import time
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import messagebox

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
LOG_PATH = os.path.join(BASE_DIR, "日报速记.log")

DEFAULT_CONFIG = {
    "hotkey": "ctrl+q",
    "diary_hotkey": "ctrl+x",
    "report_dir": "实习日报",
    "diary_dir": "生活日记",
    "backup_dir": "备份",
    "backup_keep_days": 7,
    "start_date": "2026-12-18",
    "section_key": "一、主要工作及完成情况",
}

TEMPLATE = [
    "本日总结：",
    "一、主要工作及完成情况：",
    "二、工作中问题及改进措施：",
    "下一日计划：",
]

CN_DIGITS = "零一二三四五六七八九"
LOCK_PORT = 47821

log = logging.getLogger("daily_report")


def force_foreground(hwnd):
    """
    跨进程强制把窗口设为前台并拿到键盘焦点。
    tkinter 的 focus_force 抢不过 PDF 阅读器等应用，必须走 Windows API：
    1) AllowSetForegroundWindow 解除前台锁定
    2) AttachThreadInput 把本线程与前台线程连起来（突破焦点限制）
    3) SetForegroundWindow + SetFocus 真正抢到键盘
    全部容错，任一环节失败不影响程序。
    """
    if not hwnd or os.name != "nt":
        return
    try:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        # 允许本进程设置前台窗口（ASFW_ANY = -1）
        try:
            user32.AllowSetForegroundWindow(-1)
        except Exception:
            pass

        # 注意：不能用 keybd_event 模拟 Alt 解锁前台锁定——
        # 那会触发其他程序的 Alt 热键（如企业微信被唤起），还会在窗口上弹出
        # 系统菜单（移动/大小/最小化/最大化/关闭）。仅靠 grab_set + 下面的 API 即可。

        # 窗口若最小化则恢复
        try:
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        except Exception:
            pass

        fg = user32.GetForegroundWindow()
        fg_thread = user32.GetWindowThreadProcessId(fg, None)
        cur_thread = kernel32.GetCurrentThreadId()
        attached = False
        if fg_thread and fg_thread != cur_thread:
            try:
                attached = user32.AttachThreadInput(cur_thread, fg_thread, True)
            except Exception:
                attached = False

        try:
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            user32.SetFocus(hwnd)
        finally:
            if attached:
                try:
                    user32.AttachThreadInput(cur_thread, fg_thread, False)
                except Exception:
                    pass
    except Exception:
        log.exception("强制前台失败（不影响使用）")


def setup_log():
    logging.basicConfig(
        filename=LOG_PATH,
        level=logging.INFO,
        encoding="utf-8",
        format="%(asctime)s [%(levelname)s] %(message)s",
    )


def load_config():
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                cfg.update(json.load(f))
        except Exception as exc:
            log.warning("读取配置失败，使用默认值：%s", exc)
    return cfg


CFG = load_config()
REPORT_DIR = os.path.join(BASE_DIR, CFG["report_dir"])
DIARY_DIR = os.path.join(BASE_DIR, CFG["diary_dir"])
START_DATE = date.fromisoformat(CFG["start_date"])
SECTION_KEY = CFG["section_key"]

# 防误删备份：独立备份目录 + 保留天数 + 大变动阈值（字数变化超过该值视为可能的误编辑/误删除）
BACKUP_DIR = os.path.join(BASE_DIR, CFG.get("backup_dir", "备份"))
BACKUP_KEEP_DAYS = int(CFG.get("backup_keep_days", 7))
BACKUP_THRESHOLD = 5
BACKUP_NAME_RE = re.compile(r"^备用文档(\d+)_")
BAD_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]+')
_last_cleanup_date = None


def cn_number(n):
    """1 -> 一, 12 -> 十二，实习周期足够用。"""
    if n < 10:
        return CN_DIGITS[n]
    if n < 20:
        return "十" + (CN_DIGITS[n % 10] if n % 10 else "")
    if n < 100:
        return CN_DIGITS[n // 10] + "十" + (CN_DIGITS[n % 10] if n % 10 else "")
    return str(n)


def monday_of(d):
    return d - timedelta(days=d.weekday())


def week_index(d):
    """以包含 start_date 的那一周为第 1 周，之后每过一个周一加一周。"""
    return 1 + (monday_of(d) - monday_of(START_DATE)).days // 7


def doc_template(d, kind="report"):
    """日报预置固定模板；生活日记只以当天日期开头。"""
    if kind == "diary":
        return ["{}月{}日".format(cn_number(d.month), cn_number(d.day))]
    return TEMPLATE


def build_path(d, kind="report"):
    """文件名完全由日期决定 —— 这是「当天只有一个文件」的关键。"""
    if kind == "diary":
        return os.path.join(DIARY_DIR, "{:04d}-{:02d}-{:02d}日记.docx".format(d.year, d.month, d.day))
    name = "第{}周{:02d}.{:02d}日报.docx".format(cn_number(week_index(d)), d.month, d.day)
    return os.path.join(REPORT_DIR, name)


def style_run(run, bold=False):
    run.font.name = "微软雅黑"
    run.font.size = Pt(11)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0x1F, 0x29, 0x3D)
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")


def ensure_doc(path, template=None):
    """文件不存在时创建带模板的空文档；已存在则原样返回。"""
    if os.path.exists(path):
        return False
    template = template or TEMPLATE
    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc = Document()
    for line in template:
        p = doc.add_paragraph()
        style_run(p.add_run(line), bold=(line == template[0] or line.startswith("下一日")))
    doc.save(path)
    log.info("创建文档：%s", path)
    return True


def read_notes(now=None, kind="report"):
    """读回当天全文（模板+内容）。当天首次唤起时返回预置模板。"""
    now = now or datetime.now()
    path = build_path(now.date(), kind)
    if not os.path.exists(path):
        return "\n".join(doc_template(now.date(), kind))
    doc = Document(path)
    return "\n".join(p.text for p in doc.paragraphs)


def write_notes(text, now=None, kind="report"):
    """整篇覆盖当天文档：每行一个段落，模板行加粗。所见即所得。"""
    now = now or datetime.now()
    path = build_path(now.date(), kind)
    template = doc_template(now.date(), kind)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc = Document(path) if os.path.exists(path) else Document()
    old_text = "\n".join(p.text for p in doc.paragraphs)  # 保存前全文，用于计算本次字数变化
    for p in list(doc.paragraphs):
        p._element.getparent().remove(p._element)

    lines = text.split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    for line in lines:
        new_p = doc.add_paragraph()
        style_run(new_p.add_run(line), bold=(line in template))
    doc.save(path)
    # 正式文档写成功后再维护防误删备份；备份失败只记日志，不影响正式保存
    backup_on_save(kind, now, old_text, "\n".join(lines))
    log.info("保存%s %d 行 -> %s", "日记" if kind == "diary" else "日报", len(lines), path)
    return path


def count_chars(text):
    """字数：去掉空白（空格、换行、制表符）后的字符数。"""
    return len(re.sub(r"\s+", "", text or ""))


def diff_summary(old, new, limit=10):
    """提取本次变动的文字摘要（优先新增/替换后的文字，其次被删除的文字），用于备份文件名。"""
    o = re.sub(r"\s+", "", old or "")
    n = re.sub(r"\s+", "", new or "")
    if o == n:
        return ""
    p = 0
    m = min(len(o), len(n))
    while p < m and o[p] == n[p]:
        p += 1
    s = 0
    while s < min(len(o), len(n)) - p and o[-1 - s] == n[-1 - s]:
        s += 1
    inserted = n[p:len(n) - s] if len(n) - s > p else ""
    deleted = o[p:len(o) - s] if len(o) - s > p else ""
    frag = BAD_FILENAME_CHARS.sub("", inserted or deleted)
    return frag[:limit] + ("…" if len(frag) > limit else "")


def backup_filename(num, ts, delta, summary):
    """备用文档命名：备用文档N_时间+变动多少字+变动内容.docx（变动带正负号，如 +3字 / -6字）。"""
    return "备用文档{}_{}{}字+{}.docx".format(
        num, ts.strftime("%H时%M分%S秒"), "{:+d}".format(delta), summary or "无"
    )


def _find_active_backup(day_dir):
    """当天当前活跃备份 = 编号最大的一份（同编号多份时取最新修改的）。返回 (编号, 路径)。"""
    if not os.path.isdir(day_dir):
        return None, None
    best = None
    for fname in os.listdir(day_dir):
        if not fname.lower().endswith(".docx") or not BACKUP_NAME_RE.match(fname):
            continue
        p = os.path.join(day_dir, fname)
        try:
            key = (int(BACKUP_NAME_RE.match(fname).group(1)), os.path.getmtime(p))
        except OSError:
            continue
        if best is None or key > best[0]:
            best = (key, p)
    if best is None:
        return None, None
    return best[0][0], best[1]


def _write_backup(path, text, template):
    """把一份快照写成与正式文档同样式（微软雅黑、模板行加粗）的 .docx。"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    lines = text.split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    doc = Document()
    for line in lines:
        new_p = doc.add_paragraph()
        style_run(new_p.add_run(line), bold=(line in template))
    doc.save(path)


def backup_on_save(kind, now, old_text, new_text):
    """
    正式文档保存成功后调用，维护当天的防误删备份（独立「备份」文件夹）。

    规则（变化量 = 本次保存相对上次保存的当天整篇文档字数差，绝对值）：
      - 当天尚无备份：新建「备用文档1」；
      - 变化 <= 5 字：视为正常编辑，同步更新当前活跃备份（文件名带最新时间/变动字数/变动内容）；
      - 变化 > 5 字：视为可能的误编辑或误删除，不覆盖当前备份——将其固定且不再修改，
        并新建下一个编号的备用文档跟进后续变化；之后再出现 >5 字变化同样固定并 +1 编号。
    备份写入失败只记日志，不影响正式文档保存。
    """
    try:
        maybe_cleanup_backups(now)
        day_dir = os.path.join(
            BACKUP_DIR, "实习日报" if kind == "report" else "生活日记", now.strftime("%Y-%m-%d")
        )
        template = doc_template(now.date(), kind)
        delta = count_chars(new_text) - count_chars(old_text or "")
        summary = diff_summary(old_text or "", new_text)
        num, cur_path = _find_active_backup(day_dir)

        if num is not None and abs(delta) > BACKUP_THRESHOLD:
            # 大变动：固定当前备份（不改内容、不改名），新建下一个编号
            path = os.path.join(day_dir, backup_filename(num + 1, now, delta, summary))
            _write_backup(path, new_text, template)
            log.info("大变动 %+d 字：固定备用文档%d，新建 %s", delta, num, path)
            return path

        if num is None:
            num = 1  # 当天尚无备份（首次保存，或当天首次保存就是大变动）
        path = os.path.join(day_dir, backup_filename(num, now, delta, summary))
        _write_backup(path, new_text, template)
        if cur_path and os.path.abspath(cur_path) != os.path.abspath(path):
            try:
                os.remove(cur_path)  # 同步更新后删掉旧文件名的备份
            except OSError:
                log.warning("旧备份删除失败（可能被 Word 打开）：%s", cur_path)
        log.info("%s：%s", "更新备份" if cur_path else "新建备份", path)
        return path
    except Exception:
        log.exception("备份失败（不影响正式文档保存）")
        return None


def cleanup_backups(now=None, keep_days=None):
    """删除备份时间超过 keep_days 天的备用文档并清理空目录，返回删除数量。备份时间取文件修改时间。"""
    now = now or datetime.now()
    keep_days = BACKUP_KEEP_DAYS if keep_days is None else keep_days
    if not os.path.isdir(BACKUP_DIR):
        return 0
    cutoff = now.timestamp() - keep_days * 86400
    removed = 0
    for root, dirs, files in os.walk(BACKUP_DIR, topdown=False):
        for fname in files:
            p = os.path.join(root, fname)
            try:
                if os.path.getmtime(p) < cutoff:
                    os.remove(p)
                    removed += 1
            except OSError:
                log.warning("过期备份删除失败：%s", p)
        if os.path.abspath(root) != os.path.abspath(BACKUP_DIR):
            try:
                if not os.listdir(root):
                    os.rmdir(root)
            except OSError:
                pass
    if removed:
        log.info("清理过期备份 %d 份", removed)
    return removed


def maybe_cleanup_backups(now=None):
    """每天检查一次过期备份：程序启动时 + 每次保存发现跨天时各触发一次。"""
    global _last_cleanup_date
    now = now or datetime.now()
    if _last_cleanup_date != now.date():
        cleanup_backups(now)
        _last_cleanup_date = now.date()


def open_today(kind="report"):
    d = date.today()
    path = build_path(d, kind)
    ensure_doc(path, doc_template(d, kind))
    os.startfile(path)
    return path


def open_folder():
    os.makedirs(REPORT_DIR, exist_ok=True)
    os.startfile(REPORT_DIR)


def single_instance():
    """占住固定端口，重复启动直接退出，避免两个程序抢热键。"""
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.bind(("127.0.0.1", LOCK_PORT))
        sock.listen(1)
        return sock
    except OSError:
        log.info("检测到已在运行，本次启动退出")
        return None


def make_icon():
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (64, 64), "#2563EB")
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((11, 8, 53, 56), radius=6, fill="#FFFFFF")
    for y in (20, 28, 36, 44):
        d.line((18, y, 46, y), fill="#2563EB", width=3)
    return img


class HotkeyWatcher:
    """
    用 keyboard.hook() 自己实现全局热键，绕过 add_hotkey。
    实测本环境 add_hotkey 回调不触发，而 hook 能可靠捕获按键事件。
    支持 "ctrl+q" 这类 修饰键+主键 组合；带冷却防长按重复。
    """
    MOD_ALIASES = {
        "ctrl": ("ctrl", "left ctrl", "right ctrl", "control"),
        "shift": ("shift", "left shift", "right shift"),
        "alt": ("alt", "left alt", "right alt"),
        "win": ("windows", "win"),
    }

    def __init__(self, hotkey_str, callback, cooldown=0.3):
        self.callback = callback
        self.cooldown = cooldown
        self.last_fire = 0.0
        self.modifiers = set()
        self.main_key = None
        self._parse(hotkey_str)
        self._hook = None

    def _parse(self, hotkey_str):
        parts = [p.strip().lower() for p in hotkey_str.split("+")]
        mods = []
        mains = []
        for p in parts:
            matched = False
            for canon, aliases in self.MOD_ALIASES.items():
                if p in aliases:
                    mods.append(canon)
                    matched = True
                    break
            if not matched:
                mains.append(p)
        self.required_mods = set(mods)
        self.main_key = mains[-1] if mains else None

    def _is_mod(self, name):
        for canon, aliases in self.MOD_ALIASES.items():
            if name in aliases:
                return canon
        return None

    def on_event(self, event):
        name = event.name.lower()
        canon_mod = self._is_mod(name)
        if canon_mod:
            if event.event_type == "down":
                self.modifiers.add(canon_mod)
            else:
                self.modifiers.discard(canon_mod)
            return
        # 主键按下
        if name == self.main_key and event.event_type == "down":
            if self.required_mods.issubset(self.modifiers):
                now = time.monotonic()
                if now - self.last_fire >= self.cooldown:
                    self.last_fire = now
                    self.callback()

    def start(self):
        import keyboard
        self._hook = keyboard.hook(self.on_event)

    def stop(self):
        import keyboard
        if self._hook is not None:
            keyboard.unhook_all()


class App:
    def __init__(self, root, events):
        self.root = root
        self.events = events
        self.popup = None
        self.popup_kind = None
        self.icon = None
        root.withdraw()
        root.after(120, self._poll)

    def _poll(self):
        while True:
            try:
                action = self.events.get_nowait()
            except queue.Empty:
                break
            if action == "open":
                self.show_popup("report")
            elif action == "open_diary":
                self.show_popup("diary")
            elif action == "quit":
                self.quit()
        self.root.after(120, self._poll)

    def show_popup(self, kind="report"):
        # 热键复用：同种窗口已开则关闭；异种窗口先关再唤起
        if self.popup is not None and self.popup.winfo_exists():
            same = self.popup_kind == kind
            self._close_popup()
            if same:
                return

        now = datetime.now()
        win = tk.Toplevel(self.root)
        self.popup = win
        self.popup_kind = kind
        state = {"timer": None, "dirty": False, "closed": False}
        is_diary = kind == "diary"

        win.title("生活日记" if is_diary else "有所感，有所得")
        win.geometry("560x400")
        win.minsize(420, 260)
        win.configure(bg="#F7F8FA")

        head = tk.Frame(win, bg="#2563EB", height=4)
        head.pack(fill="x", side="top")
        tk.Label(
            win, text="生活日记（边写边存）" if is_diary else "（边写边存）",
            font=("微软雅黑", 13, "bold"), fg="#1F293D", bg="#F7F8FA",
        ).pack(anchor="w", padx=22, pady=(18, 2))
        if is_diary:
            sub = "{}月{}日 · 自动保存".format(cn_number(now.month), cn_number(now.day))
        else:
            sub = "第{}周 · {:02d}月{:02d}日 · 已预置模板，直接填写 · 自动保存".format(
                cn_number(week_index(now.date())), now.month, now.day
            )
        tk.Label(win, text=sub, font=("微软雅黑", 9), fg="#7B8494", bg="#F7F8FA").pack(
            anchor="w", padx=22, pady=(0, 12)
        )

        box = tk.Frame(win, bg="#FFFFFF", highlightbackground="#D8DEE8", highlightthickness=1)
        # 注意：box 不能在这里先 pack——Text 默认请求 80x24 字符会吃满剩余空间，
        # 把后 pack 的底部状态栏挤出窗口，「已保存」提示就看不见了。
        # 正确顺序：先 pack 状态栏（side=bottom），再让 box 占满上方剩余区域。
        text = tk.Text(
            box, font=("微软雅黑", 11), fg="#1F293D", bg="#FFFFFF",
            wrap="word", bd=0, padx=12, pady=10, insertbackground="#2563EB",
        )
        text.pack(fill="both", expand=True)

        # 重新唤起：把当天已写的内容读回来，可继续改
        try:
            existing = read_notes(now, kind)
            if existing:
                text.insert("1.0", existing)
        except Exception as exc:
            log.exception("读取已有内容失败")
        text.edit_modified(False)
        text.mark_set("insert", "end")

        foot = tk.Frame(win, bg="#F7F8FA")
        foot.pack(side="bottom", fill="x", padx=22, pady=(10, 16))
        box.pack(side="top", fill="both", expand=True, padx=22)
        status = tk.Label(
            foot,
            text="就绪 · 再按热键会直接关闭",
            font=("微软雅黑", 9), fg="#7B8494", bg="#F7F8FA", anchor="w",
        )
        status.pack(side="left", fill="x", expand=True)

        def do_save():
            """实际落盘：整段覆盖当天文档，不打断输入。"""
            state["timer"] = None
            if state["closed"] or not state["dirty"]:
                return
            content = text.get("1.0", "end")
            try:
                write_notes(content, now, kind)
                state["dirty"] = False
                status.configure(
                    text="已保存 {:02d}:{:02d}:{:02d}".format(
                        datetime.now().hour, datetime.now().minute, datetime.now().second
                    ),
                    fg="#16A34A",
                )
            except Exception as exc:
                log.exception("自动保存失败")
                status.configure(text="保存失败：{}（关闭文档后重试）".format(exc), fg="#DC2626")

        def on_change(event=None):
            if not text.edit_modified():
                return
            text.edit_modified(False)
            state["dirty"] = True
            status.configure(text="输入中…", fg="#7B8494")
            if state["timer"] is not None:
                win.after_cancel(state["timer"])
            # 防抖 250ms：停止打字即落盘，避免每敲一字就重写 docx
            state["timer"] = win.after(250, do_save)

        def close():
            if state["closed"]:
                return
            if state["timer"] is not None:
                win.after_cancel(state["timer"])
                state["timer"] = None
            if state["dirty"]:
                content = text.get("1.0", "end")
                try:
                    write_notes(content, now, kind)
                    log.info("关闭时补存完成")
                except Exception as exc:
                    log.exception("关闭补存失败")
                    messagebox.showerror(
                        "保存失败",
                        "写不进去：{}\n\n如果文档正用 Word 打开着，请先关闭。".format(exc),
                        parent=win,
                    )
            state["closed"] = True
            try:
                win.grab_release()
            except Exception:
                pass
            win.destroy()
            self.popup = None
            self.popup_kind = None

        self._close_popup = close

        text.bind("<<Modified>>", on_change)
        win.bind("<Escape>", lambda e: close())
        win.attributes("-topmost", True)
        win.update_idletasks()
        x = (win.winfo_screenwidth() - 560) // 2
        y = max(0, (win.winfo_screenheight() - 400) // 3)
        win.geometry("+{}+{}".format(x, y))
        # 唤起即把光标放进输入框，可直接打字，无需移动鼠标点击。
        # 跨进程（PDF 阅读器等）抢焦点必须走 Windows API，纯 focus_force 抢不过。
        def grab_focus():
            try:
                win.lift()
                win.attributes("-topmost", True)
                force_foreground(win.winfo_id())
                text.focus_set()
            except Exception:
                log.exception("聚焦弹窗失败")

        text.focus_set()
        # 模态抓取：把键盘/鼠标事件锁在本窗口，背景 PDF 即使在前台也收不到按键
        try:
            win.grab_set()
        except Exception:
            log.exception("grab_set 失败")
        # 多次重试：窗口刚弹出时前台线程可能尚未切换，延迟补抢
        for delay in (30, 100, 250, 500):
            win.after(delay, grab_focus)
        win.protocol("WM_DELETE_WINDOW", close)

    def run_tray(self):
        import pystray

        def on_open(icon, item):
            self.events.put("open")

        def on_doc(icon, item):
            try:
                open_today()
            except Exception as exc:
                log.exception("打开日报失败")
                messagebox.showerror("打开失败", str(exc))

        def on_folder(icon, item):
            open_folder()

        def on_quit(icon, item):
            self.events.put("quit")

        menu = pystray.Menu(
            pystray.MenuItem("写感悟（自动保存）", on_open, default=True),
            pystray.MenuItem("打开今天的日报", on_doc),
            pystray.MenuItem("打开日报文件夹", on_folder),
            pystray.MenuSeparator(),
            pystray.MenuItem("退出", on_quit),
        )
        self.icon = pystray.Icon("daily_report", make_icon(), "实习日报速记", menu)
        self.icon.run()

    def quit(self):
        if self.icon:
            self.icon.stop()
        self.root.quit()


def selftest():
    global REPORT_DIR, DIARY_DIR, BACKUP_DIR, _last_cleanup_date
    with tempfile.TemporaryDirectory(prefix="daily_report_test_") as tmp:
        REPORT_DIR = tmp
        DIARY_DIR = os.path.join(tmp, "diary")
        BACKUP_DIR = os.path.join(tmp, "backup")
        _last_cleanup_date = None
        os.makedirs(DIARY_DIR)

        assert week_index(date(2026, 12, 18)) == 1, "12-18 应为第1周"
        assert week_index(date(2026, 12, 20)) == 1, "12-20 周日仍属第1周"
        assert week_index(date(2026, 12, 21)) == 2, "12-21 应为第2周"
        assert week_index(date(2026, 12, 28)) == 3, "12-28 应为第3周"
        assert week_index(date(2027, 1, 4)) == 4, "跨年周次"

        assert os.path.basename(build_path(date(2026, 12, 18))) == "第一周12.18日报.docx"
        assert os.path.basename(build_path(date(2026, 12, 21))) == "第二周12.21日报.docx"

        d1 = datetime(2026, 12, 18, 9, 5)
        # 当天首次唤起：文件不存在，读回必须是预置模板全文
        first = read_notes(d1)
        assert first == "\n".join(TEMPLATE), first

        # 用户在模板上填写（模板仍在，感悟写在第 1 节下）
        filled = first.replace(
            TEMPLATE[1], TEMPLATE[1] + "\n学了规章制度\n跟着师傅看流程"
        )
        p1 = write_notes(filled, d1)
        assert read_notes(d1) == filled, read_notes(d1)

        # 重新唤起：读回 → 改一处 → 整篇写回，模板和内容都还在、可修改
        loaded = read_notes(d1)
        edited = loaded.replace("跟着师傅看流程", "跟着师傅看流程（已改）") + "\n新增一条"
        p2 = write_notes(edited, d1)
        assert p2 == p1, "同一天必须同一个文件"
        assert read_notes(d1) == edited, read_notes(d1)
        files = [f for f in os.listdir(tmp) if f.endswith(".docx")]
        assert len(files) == 1, "同一天只能有一个文件，实际：{}".format(files)

        paras = [p.text for p in Document(p1).paragraphs]
        assert paras == edited.split("\n"), paras
        assert all(t in paras for t in TEMPLATE), "模板四行必须都还在"

        d2 = datetime(2026, 12, 21, 10, 0)
        assert read_notes(d2) == "\n".join(TEMPLATE), "新的一天首次唤起也带模板"
        p3 = write_notes("第二周第一天", d2)
        assert p3 != p1
        assert len([f for f in os.listdir(tmp) if f.endswith(".docx")]) == 2, "新的一天新建文件"
        assert read_notes(d1) == edited, "改当天不应影响另一天"

        # 生活日记：首次唤起以当天日期开头、当天唯一、读回可改、与日报互不干扰
        d3 = datetime(2026, 12, 23, 20, 0)
        assert os.path.basename(build_path(d3.date(), "diary")) == "2026-12-23日记.docx"
        assert read_notes(d3, "diary") == "十二月二十三日", read_notes(d3, "diary")
        assert doc_template(date(2026, 12, 24), "diary") == ["十二月二十四日"]
        assert doc_template(date(2026, 1, 10), "diary") == ["一月十日"]
        assert doc_template(date(2026, 10, 31), "diary") == ["十月三十一日"]
        diary_text = "十二月二十三日\n今天看了两章书"
        dp1 = write_notes(diary_text, d3, "diary")
        assert read_notes(d3, "diary") == diary_text
        diary_edited = diary_text.replace("两章书", "三章书") + "\n晚上散步"
        dp2 = write_notes(diary_edited, d3, "diary")
        assert dp2 == dp1, "日记同一天必须同一个文件"
        assert read_notes(d3, "diary") == diary_edited
        assert os.listdir(DIARY_DIR) == ["2026-12-23日记.docx"]
        assert read_notes(d3) == "\n".join(TEMPLATE), "写日记不应影响日报"
        assert read_notes(d1) == edited, "写日记不应影响已有日报"

        # ---------- 防误删备份 ----------
        def doc_text(p):
            return "\n".join(x.text for x in Document(p).paragraphs)

        def day_backups(sub, day):
            d = os.path.join(BACKUP_DIR, sub, day)
            return sorted(os.listdir(d)) if os.path.isdir(d) else []

        bd = datetime(2026, 12, 25, 9, 0)
        base = "\n".join(TEMPLATE) + "\n第一行内容甲乙丙丁"
        # 1) 当天尚无备份 + 首次保存（大变动）：新建 备用文档1，命名含 时间+变动字数+变动内容
        write_notes(base, bd)
        b1 = day_backups("实习日报", "2026-12-25")
        assert len(b1) == 1 and b1[0].startswith("备用文档1_"), b1
        assert re.search(r"_\d{2}时\d{2}分\d{2}秒\+\d+字\+", b1[0]), b1[0]
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", b1[0])) == base

        # 2) 变化 <=5 字（+1 字）：同步更新同一个 备用文档1，不产生新编号
        t2 = base + "改"
        write_notes(t2, bd)
        b2 = day_backups("实习日报", "2026-12-25")
        assert len(b2) == 1 and b2[0].startswith("备用文档1_"), b2
        assert "+1字" in b2[0], b2[0]
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", b2[0])) == t2

        # 3) 变化 >5 字（删 6 字）：固定 备用文档1（内容不变），新建 备用文档2
        t3 = t2.replace("第一行内容甲乙丙丁", "第一行")
        write_notes(t3, bd)
        b3 = day_backups("实习日报", "2026-12-25")
        assert len(b3) == 2, b3
        f1 = [f for f in b3 if f.startswith("备用文档1_")][0]
        f2 = [f for f in b3 if f.startswith("备用文档2_")][0]
        assert "-6字" in f2 and "内容甲乙丙丁" in f2, f2
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", f1)) == t2, "备用文档1 应被固定"
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", f2)) == t3

        # 4) 再小改 1 字：更新 备用文档2，备用文档1 仍固定不动
        t4 = t3 + "！"
        write_notes(t4, bd)
        b4 = day_backups("实习日报", "2026-12-25")
        assert len(b4) == 2, b4
        f1 = [f for f in b4 if f.startswith("备用文档1_")][0]
        f2 = [f for f in b4 if f.startswith("备用文档2_")][0]
        assert "+1字" in f2, f2
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", f1)) == t2
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", f2)) == t4

        # 5) 再 >5 字（+7 字）：固定 备用文档2，新建 备用文档3
        t5 = t4 + "abcdefg"
        write_notes(t5, bd)
        b5 = day_backups("实习日报", "2026-12-25")
        assert len(b5) == 3, b5
        f2 = [f for f in b5 if f.startswith("备用文档2_")][0]
        f3 = [f for f in b5 if f.startswith("备用文档3_")][0]
        assert "+7字" in f3, f3
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", f2)) == t4, "备用文档2 应被固定"
        assert doc_text(os.path.join(BACKUP_DIR, "实习日报", "2026-12-25", f3)) == t5

        # 6) 另一天独立编号；生活日记也走同一套备份
        write_notes("新的一天", datetime(2026, 12, 26, 10, 0))
        b_other = day_backups("实习日报", "2026-12-26")
        assert len(b_other) == 1 and b_other[0].startswith("备用文档1_"), b_other
        write_notes("十二月二十五日\n今天写日记", datetime(2026, 12, 25, 21, 0), "diary")
        b_diary = day_backups("生活日记", "2026-12-25")
        assert len(b_diary) == 1 and b_diary[0].startswith("备用文档1_"), b_diary

        # 7) 保留一周：超过 7 天的备份删除，未超过的保留，空目录一并清理
        old_day = os.path.join(BACKUP_DIR, "实习日报", "2026-12-10")
        fresh_day = os.path.join(BACKUP_DIR, "实习日报", "2026-12-29")
        os.makedirs(old_day)
        os.makedirs(fresh_day)
        old_file = os.path.join(old_day, "备用文档1_08时00分00秒+9字+旧内容.docx")
        fresh_file = os.path.join(fresh_day, "备用文档1_08时00分00秒+9字+新内容.docx")
        for p in (old_file, fresh_file):
            with open(p, "wb") as f:
                f.write(b"x")
        now_c = datetime(2026, 12, 31, 8, 0)
        stale = (now_c - timedelta(days=8)).timestamp()
        os.utime(old_file, (stale, stale))
        recent = (now_c - timedelta(days=2)).timestamp()
        os.utime(fresh_file, (recent, recent))
        removed = cleanup_backups(now_c)
        assert removed == 1, removed
        assert not os.path.exists(old_file), "超过一周的备份应被删除"
        assert not os.path.exists(old_day), "清理后空目录应一并删除"
        assert os.path.exists(fresh_file), "一周内的备份必须保留"

    # 热键 watcher 解析 + 真实按键触发（验证 add_hotkey 不触发时 hook 方案可用）
    for key_str, mod, main in (("ctrl+q", "ctrl", "q"), ("ctrl+x", "ctrl", "x")):
        w = HotkeyWatcher(key_str, lambda: None, cooldown=0)
        assert w.required_mods == {mod}, w.required_mods
        assert w.main_key == main, w.main_key
        fired = []
        w2 = HotkeyWatcher(key_str, lambda: fired.append(1), cooldown=0)
        w2.on_event(type("E", (), {"name": mod, "event_type": "down"})())
        w2.on_event(type("E", (), {"name": main, "event_type": "down"})())
        assert len(fired) == 1, "hook 方案应能触发 " + key_str
        w2.on_event(type("E", (), {"name": main, "event_type": "down"})())
        assert len(fired) == 2, "再次按下应再次触发（冷却为0时）"

    print("SELFTEST PASS: 周次 / 文件名 / 单文件幂等 / 首次预置模板 / 整篇读回 / 可修改 / 生活日记 / "
          "防误删备份(编号固定/命名/一周清理) / hook热键触发 全部通过")


def main():
    setup_log()
    if "--selftest" in sys.argv:
        selftest()
        return

    maybe_cleanup_backups()  # 每天检查一次：删除超过一周的旧备份

    lock = single_instance()
    if lock is None:
        return

    events = queue.Queue()

    # 用 hook 自实现热键（本环境 add_hotkey 不触发），0.3s 冷却防长按重复。
    watcher = HotkeyWatcher(CFG["hotkey"], lambda: events.put("open"), cooldown=0.3)
    diary_watcher = HotkeyWatcher(CFG["diary_hotkey"], lambda: events.put("open_diary"), cooldown=0.3)
    watcher.start()
    diary_watcher.start()
    log.info(
        "已启动，热键 %s（日报）/ %s（生活日记），hook 监听，0.3s 冷却防长按重复",
        CFG["hotkey"], CFG["diary_hotkey"],
    )

    root = tk.Tk()
    app = App(root, events)
    threading.Thread(target=app.run_tray, daemon=True).start()
    try:
        root.mainloop()
    finally:
        watcher.stop()
        lock.close()
        log.info("已退出")


if __name__ == "__main__":
    main()
