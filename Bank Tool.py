#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
银行单据批量处理 —— 图形界面版
=====================================

三个页签：
  1. HSBC综合回单    —— 批量解密 HSBC 安全信封 HTML，导出 PDF 并按 OpCo / 月份归档
  2. 手续费发票      —— 扫描文件名含 20 位手续费发票号的 PDF，按文件月份归档
  3. ARC SIAM 回单   —— 扫描 Payment Advice_ARC SIAM_xxx，按文件月份归档

本文件可直接运行：python hsbc_receipt_gui.py
打包为 exe：见同目录 build_exe.bat（Windows 上双击即可）
"""

import json
import re
import threading
import time
import traceback
import queue
import shutil
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

import requests
import urllib3

# 关闭 SSL 告警刷屏（仅在 VERIFY_SSL=False 时相关）
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ==================== 内部常量（无需修改） ====================
BASE = ("https://www.asiapacific.ecorrespondence.hsbc.com"
        "/gatewayServlet/gatewayController/feChannelSvc")
MAIN_URL = "https://www.asiapacific.ecorrespondence.hsbc.com/hsbc/main.jsp"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
AUTH_OK = "ATH1001"  # 密码验证成功码
VERIFY_SSL = False   # SSL 证书验证：公司网络/代理导致证书校验失败时保持 False

# 归档根路径（如需修改请改这里）
NETWORK_ROOT = Path(r"\\172.16.210.26\Groups\DBS\01_AP\07-Bank reconciliation\03_Bank slip")
INVOICE_DIR = "手续费发票"   # 手续费发票归档子目录
ARC_DIR = "ARC SIAM"         # ARC SIAM 回单归档子目录


# ==================== 核心逻辑（回单下载，与命令行版一致） ====================
def parse_inputs(html, form_id=None):
    """提取指定 form（缺省为第一个 form）里所有 input 的 name/value。"""
    if form_id:
        m = re.search(rf'<form[^>]*id=["\']{form_id}["\'][^>]*>(.*?)</form>',
                      html, re.I | re.S)
    else:
        m = re.search(r"<form[^>]*>(.*?)</form>", html, re.I | re.S)
    if not m:
        return {}
    fields = {}
    for i in re.finditer(r"<input([^>]*)>", m.group(1), re.I):
        attrs = i.group(1)
        name = re.search(r"""name=["']([^"']*)["']""", attrs)
        value = re.search(r"""value=["']([^"']*)["']""", attrs)
        if name:
            fields[name.group(1)] = value.group(1) if value else ""
    return fields


def parse_filename(stem: str):
    """从文件名解析 OpCo 与月份。

    例：'电子回单_VSG_20261211_001-76' -> ('VSG', '202612')
    """
    m = re.search(r"(\d{8})", stem)
    if not m:
        raise RuntimeError(f"文件名中未找到 8 位日期：{stem}")
    month = m.group(1)[:6]
    opco = stem[:m.start()].rstrip("_").split("_")[-1]
    if not opco:
        raise RuntimeError(f"文件名中未找到 OpCo：{stem}")
    return opco, month


def post(session, url, data=None, json_data=None, headers=None,
         timeout=60, retries=2):
    """带简单重试的 POST。"""
    h = {"User-Agent": UA}
    if headers:
        h.update(headers)
    last = None
    for attempt in range(retries + 1):
        try:
            if json_data is not None:
                return session.post(url, data=json.dumps(json_data),
                                    headers=h, timeout=timeout,
                                    verify=VERIFY_SSL)
            return session.post(url, data=data, headers=h, timeout=timeout,
                                verify=VERIFY_SSL)
        except requests.RequestException as e:
            last = e
            time.sleep(2 * (attempt + 1))
    raise last


def process_file(html_path: Path, password: str, target_dir: Path,
                 target_pdf: Path) -> Path:
    """处理单个 HTML：下载 PDF -> 移动到归档目录 -> 删除原 HTML。"""
    html = html_path.read_text(encoding="utf-8", errors="replace")

    open_fields = parse_inputs(html, "openForm")
    if not open_fields:
        raise RuntimeError("未找到 openForm 表单")
    uuid = open_fields.get("enNam") or ""
    if not uuid:
        raise RuntimeError("未找到 enNam/uuid 字段")

    s = requests.Session()

    r = post(s, BASE + "/dcrptEml", data=open_fields, timeout=90)
    step2 = parse_inputs(r.text)

    r = post(s, MAIN_URL, data=step2, timeout=90)
    pfrm_fields = parse_inputs(r.text, "pfrm")

    hdr = {"Content-Type": "application/json", "Envlp-ID": uuid}
    r = post(s, BASE + "/getSessnInf", json_data={"sessionKey": uuid},
             headers=hdr, timeout=60)
    info = r.json()
    mdat = ((info or {}).get("obj") or {}).get("dcrptedEmailMdat") or {}
    atch = mdat.get("atchName") or ""
    if not atch:
        raise RuntimeError(f"获取附件名失败：{info}")

    r = post(s, BASE + "/autnUser",
             json_data={"password": password, "sessionKey": uuid},
             headers=hdr, timeout=60)
    resp = r.json()
    code = ((resp or {}).get("baseRespInfo") or {}).get("rsultCde") or ""
    if code != AUTH_OK:
        bi = (resp or {}).get("baseRespInfo") or {}
        msg = bi.get("errorMsg") or (resp or {}).get("errorMsg") or ""
        raise RuntimeError(f"密码验证失败 [{code}] {msg}")

    name = atch.rsplit(".", 1)[0]
    r = post(s, BASE + "/eStatement/" + name, data=pfrm_fields,
             headers={"Referer": MAIN_URL}, timeout=180)
    ctype = r.headers.get("content-type", "")
    if r.status_code == 200 and "application/pdf" in ctype:
        tmp_pdf = html_path.with_suffix(".pdf")
        tmp_pdf.write_bytes(r.content)
        target_dir.mkdir(parents=True, exist_ok=True)
        shutil.move(str(tmp_pdf), str(target_pdf))
        try:
            html_path.unlink()
        except FileNotFoundError:
            pass
        return target_pdf
    raise RuntimeError(f"PDF 下载异常：HTTP {r.status_code}，"
                       f"content-type={ctype}，响应片段={r.content[:200]!r}")


# ==================== 新增功能：本地文件按月归档 ====================
INVOICE_NO_RE = re.compile(r"(?<!\d)\d{20}(?!\d)")   # 连续 20 位发票号


def file_month(path: Path, use_ctime: bool = True) -> str:
    """取文件的年月（YYYYMM）。

    Windows 上 st_ctime 即「创建时间」；use_ctime=False 时改用「修改时间」。
    """
    st = path.stat()
    ts = st.st_ctime if use_ctime else st.st_mtime
    return time.strftime("%Y%m", time.localtime(ts))


def is_invoice_pdf(p: Path) -> bool:
    """手续费发票：PDF，且文件名里含连续 20 位发票号。"""
    if p.suffix.lower() != ".pdf":
        return False
    return bool(INVOICE_NO_RE.search(p.stem))


def is_arc_advice(p: Path) -> bool:
    """ARC SIAM 回单：文件名同时含 'Payment Advice' 与 'ARC SIAM'。"""
    if p.suffix.lower() in (".tmp", ".crdownload", ".part", ".lnk"):
        return False
    n = p.stem.lower()
    return ("payment advice" in n) and ("arc siam" in n)


# ==================== 图形界面 ====================
class App:
    # ===== 配色方案（仅界面视觉） =====
    C_BG        = "#F3F5F8"   # 窗口底色
    C_HEADER    = "#C8102E"   # 汇丰红（顶栏 / 主按钮）
    C_HEADER_A  = "#A80D26"   # 主按钮悬停
    C_CARD      = "#FFFFFF"   # 卡片底色
    C_BORDER    = "#E3E6EA"   # 卡片描边
    C_TEXT      = "#1F2937"   # 主文字
    C_MUTED     = "#6B7280"   # 次要文字
    C_FIELD     = "#FFFFFF"   # 输入框底色
    C_FIELD_BD  = "#D1D5DB"   # 输入框描边
    C_TROUGH    = "#E9EDF2"   # 进度条底槽

    def __init__(self, root):
        self.root = root
        self.root.title("")  # 不显示 Windows 窗口标题栏文字
        self.root.geometry("820x560")
        self.root.minsize(760, 540)
        self.root.configure(bg=self.C_BG)
        self.current = None

        self._build_header()
        self._build_tabs()
        self._show_tab("download")

    # ---- 界面辅助：字体（Windows 用微软雅黑；截图环境回退到 Noto） ----
    def _font(self, size=10, weight="normal"):
        try:
            from tkinter import font as tkfont
            families = set(tkfont.families())
        except Exception:
            families = set()
        for name in ("Microsoft YaHei UI", "Microsoft YaHei",
                     "Noto Sans CJK SC", "SimHei"):
            if name in families:
                return (name, size, weight)
        return ("TkDefaultFont", size, weight)

    def _build_header(self):
        header = tk.Frame(self.root, bg=self.C_HEADER, height=82)
        header.pack(fill="x")
        header.pack_propagate(False)
        self.header = header
        tk.Label(header, text="银行单据批量处理", bg=self.C_HEADER,
                 fg="white", font=self._font(17, "bold"),
                 anchor="center", justify="center").pack(fill="x", pady=(16, 0))
        tk.Label(header, text="designed by ChellieChen", bg=self.C_HEADER,
                 fg="#F8D7DD", font=self._font(10),
                 anchor="center", justify="center").pack(fill="x", pady=(3, 0))

    def _build_tabs(self):
        # 主体：左侧竖排导航 + 右侧内容区
        main = tk.Frame(self.root, bg=self.C_BG)
        main.pack(fill="both", expand=True, padx=16, pady=(14, 0))

        # 侧边栏（竖排页签）
        bar = tk.Frame(main, bg=self.C_CARD, highlightthickness=1,
                       highlightbackground=self.C_BORDER, bd=0)
        bar.pack(side="left", fill="y", padx=(0, 14))
        self.tabbar = bar

        self.container = tk.Frame(main, bg=self.C_BG)
        self.container.pack(side="left", fill="both", expand=True)

        self.tabs = {
            "download": DownloadTab(self.container, self),
            "invoice": ArchiveTab(
                self.container, self,
                title="HSBC手续费发票",
                target_subdir=INVOICE_DIR,
                matcher=is_invoice_pdf),
            "arc": ArchiveTab(
                self.container, self,
                title="ARC TH回单",
                target_subdir=ARC_DIR,
                matcher=is_arc_advice),
        }

        self.tab_btns = {}
        for key, label in (("download", "HSBC综合回单"),
                           ("invoice", "HSBC手续费发票"),
                           ("arc", "ARC TH回单")):
            b = tk.Button(bar, text="  " + label, font=self._font(10, "bold"),
                          relief="flat", bd=0, cursor="hand2",
                          anchor="w", padx=18, pady=12,
                          highlightthickness=0,
                          command=lambda k=key: self._show_tab(k))
            b.pack(fill="x", padx=6, pady=(6, 0))
            self.tab_btns[key] = b

    def _show_tab(self, key):
        if self.current == key:
            return
        for k, tab in self.tabs.items():
            if k == key:
                tab.pack(fill="both", expand=True)
            else:
                tab.pack_forget()
        for k, b in self.tab_btns.items():
            if k == key:
                b.config(bg="#FDECEF", fg=self.C_HEADER,
                         activebackground="#FDECEF",
                         activeforeground=self.C_HEADER)
            else:
                b.config(bg=self.C_CARD, fg=self.C_MUTED,
                         activebackground="#F7F8FA",
                         activeforeground=self.C_TEXT)
        self.current = key
        self.autofit()

    def autofit(self):
        """按当前页签内容高度自适应窗口高度（日志展开 / 收起时也会调用）。"""
        if not self.current:
            return
        self.root.update_idletasks()
        tab = self.tabs[self.current]
        # 侧边栏为竖排、不占垂直高度；高度主要由右侧内容决定
        need = tab.winfo_reqheight() + 82 + 14 + 12  # 顶栏 + 上边距 + 余量
        need = min(need, self.root.winfo_screenheight() - 100)
        need = max(need, 480)
        w = self.root.winfo_width()
        if w < 200:
            w = 820
        self.root.geometry(f"{w}x{need}")


class TabBase(tk.Frame):
    """页签基类：统一卡片样式、进度条、折叠日志与线程消息轮询。"""

    def __init__(self, master, app):
        super().__init__(master, bg=app.C_BG)
        self.app = app
        self.C_BG = app.C_BG
        self.C_CARD = app.C_CARD
        self.C_BORDER = app.C_BORDER
        self.C_TEXT = app.C_TEXT
        self.C_MUTED = app.C_MUTED
        self.C_HEADER = app.C_HEADER
        self.C_HEADER_A = app.C_HEADER_A
        self.C_FIELD = app.C_FIELD
        self.C_FIELD_BD = app.C_FIELD_BD
        self.C_TROUGH = app.C_TROUGH

        self.q = queue.Queue()
        self.running = False
        self.start_btn = None
        self.status = tk.StringVar(value="就绪  ·  请选择文件夹")
        self.log_expanded = tk.BooleanVar(value=False)

        self.body = tk.Frame(self, bg=self.C_BG)
        self.body.pack(fill="x", padx=16, pady=(14, 0))
        self.build_content(self.body)
        self._build_footer()
        self.after(100, self._poll)

    # ---------- 子类实现 ----------
    def build_content(self, body):
        raise NotImplementedError

    def start(self):
        raise NotImplementedError

    # ---------- 通用控件 ----------
    def _card(self, parent=None):
        return tk.Frame(parent or self.body, bg=self.C_CARD,
                        highlightthickness=1,
                        highlightbackground=self.C_BORDER, bd=0)

    def _badge(self, parent, num):
        c = tk.Canvas(parent, width=28, height=28, bg=self.C_CARD,
                      highlightthickness=0)
        c.create_oval(2, 2, 26, 26, fill=self.C_HEADER, outline="")
        c.create_text(14, 14, text=str(num), fill="white",
                      font=self.app._font(12, "bold"))
        return c

    def _section_title(self, parent, num, text, hint=""):
        row = tk.Frame(parent, bg=self.C_CARD)
        row.pack(fill="x", padx=16, pady=(14, 6))
        self._badge(row, num).pack(side="left", padx=(0, 8))
        tk.Label(row, text=text, bg=self.C_CARD, fg=self.C_TEXT,
                 font=self.app._font(11, "bold"), anchor="w").pack(side="left")
        if hint:
            tk.Label(row, text=hint, bg=self.C_CARD, fg=self.C_MUTED,
                     font=self.app._font(9), anchor="e").pack(side="right")

    def _styled_entry(self, parent, textvariable, show=""):
        return tk.Entry(parent, textvariable=textvariable, show=show,
                        bg=self.C_FIELD, fg=self.C_TEXT,
                        insertbackground=self.C_HEADER,
                        relief="flat", highlightthickness=1,
                        highlightbackground=self.C_FIELD_BD,
                        highlightcolor=self.C_HEADER,
                        font=self.app._font(10), bd=0)

    def _browse_row(self, card, var, title):
        """卡片内的「输入框 + 浏览…」一行。"""
        row = tk.Frame(card, bg=self.C_CARD)
        row.pack(fill="x", padx=16, pady=(0, 14))
        self._styled_entry(row, var).pack(
            side="left", fill="x", expand=True, ipady=7, padx=(0, 8))
        tk.Button(row, text="浏览…",
                  command=lambda: self._choose_folder(var, title),
                  bg=self.C_CARD, fg=self.C_HEADER,
                  font=self.app._font(10, "bold"),
                  activebackground="#FDECEF", activeforeground=self.C_HEADER,
                  relief="flat", cursor="hand2", padx=14, pady=6,
                  highlightthickness=1,
                  highlightbackground=self.C_HEADER).pack(side="left")

    def _primary_btn(self, parent, text, command):
        b = tk.Button(parent, text=text, command=command,
                      bg=self.C_HEADER, fg="white",
                      font=self.app._font(11, "bold"),
                      activebackground=self.C_HEADER_A,
                      activeforeground="white",
                      relief="flat", cursor="hand2", padx=22, pady=8, bd=0)
        return b

    def _choose_folder(self, var, title):
        d = filedialog.askdirectory(title=title)
        if d:
            var.set(d)

    def _build_footer(self):
        style = ttk.Style()
        style.configure("Accent.Horizontal.TProgressbar",
                        troughcolor=self.C_TROUGH,
                        background=self.C_HEADER,
                        bordercolor=self.C_TROUGH,
                        lightcolor=self.C_HEADER,
                        darkcolor=self.C_HEADER,
                        thickness=10)
        self.progress = ttk.Progressbar(self, mode="determinate",
                                        style="Accent.Horizontal.TProgressbar")
        self.progress.pack(fill="x", padx=16, pady=(12, 10))

        card = self._card(self)
        card.pack(fill="x", padx=16, pady=(0, 12))
        head = tk.Frame(card, bg=self.C_CARD)
        head.pack(fill="x", padx=16, pady=12)
        self.log_arrow = tk.Label(head, text="▸", bg=self.C_CARD,
                                  fg=self.C_HEADER,
                                  font=self.app._font(11, "bold"))
        self.log_arrow.pack(side="left", padx=(0, 6))
        self.log_title = tk.Label(head, text="运行日志（点击展开）",
                                  bg=self.C_CARD, fg=self.C_TEXT,
                                  font=self.app._font(11, "bold"), anchor="w")
        self.log_title.pack(side="left")
        tk.Label(head, textvariable=self.status, bg=self.C_CARD,
                 fg=self.C_MUTED, font=self.app._font(9),
                 anchor="e").pack(side="right")
        for w in (self.log_arrow, self.log_title, head):
            w.bind("<Button-1>", lambda e: self._toggle_log())

        self.log_box = tk.Frame(card, bg=self.C_CARD)
        self.log = scrolledtext.ScrolledText(
            self.log_box, height=11, state="disabled", wrap="word",
            bg="#FBFCFD", fg=self.C_TEXT, font=self.app._font(9),
            insertbackground=self.C_HEADER, relief="flat",
            highlightthickness=1, highlightbackground=self.C_BORDER,
            padx=10, pady=8, spacing1=1, spacing3=1)
        self.log.pack(fill="both", padx=12, pady=(0, 12))
        # 默认折叠：不 pack log_box

    def _toggle_log(self):
        if self.log_expanded.get():
            self.log_box.pack_forget()
            self.log_arrow.config(text="▸")
            self.log_title.config(text="运行日志（点击展开）")
        else:
            self.log_box.pack(fill="both")
            self.log_arrow.config(text="▾")
            self.log_title.config(text="运行日志（点击收起）")
        self.log_expanded.set(not self.log_expanded.get())
        self.app.autofit()

    # ---------- 日志与轮询 ----------
    def _log(self, msg):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def _clear_log(self):
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")

    def _poll(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "progress":
                    cur, total = payload
                    self.progress["maximum"] = max(total, 1)
                    self.progress["value"] = cur
                elif kind == "status":
                    self.status.set(payload)
                elif kind == "done":
                    self.running = False
                    if self.start_btn:
                        self.start_btn.config(state="normal")
                    ok, fail, skp = payload
                    self.status.set(f"完成：成功 {ok}，失败 {fail}，跳过 {skp}")
                    messagebox.showinfo(
                        "完成", f"成功 {ok} 个，失败 {fail} 个，跳过 {skp} 个")
        except queue.Empty:
            pass
        self.after(100, self._poll)


class DownloadTab(TabBase):
    """页签 1：汇丰电子回单批量下载（逻辑与之前完全一致）。"""

    def build_content(self, body):
        F = self.app._font

        # 卡片 1：文件夹
        c1 = self._card()
        c1.pack(fill="x", pady=(0, 10))
        self._section_title(c1, 1, "选择原始路径")
        self.folder_var = tk.StringVar()
        self._browse_row(c1, self.folder_var, "选择原始路径")

        # 卡片 2：密码
        c2 = self._card()
        c2.pack(fill="x", pady=(0, 10))
        self._section_title(c2, 2, "输入回单密码")
        r2 = tk.Frame(c2, bg=self.C_CARD)
        r2.pack(fill="x", padx=16, pady=(0, 14))
        self.pw_var = tk.StringVar()
        self.pw_entry = self._styled_entry(r2, self.pw_var, show="*")
        self.pw_entry.pack(side="left", fill="x", expand=True,
                           ipady=7, padx=(0, 8))
        self.show_pw = tk.BooleanVar(value=False)
        tk.Checkbutton(r2, text="显示", variable=self.show_pw,
                       command=self._toggle_pw, bg=self.C_CARD,
                       fg=self.C_MUTED, font=F(9),
                       activebackground=self.C_CARD,
                       selectcolor=self.C_FIELD,
                       relief="flat").pack(side="left")

        # 卡片 3：选项 + 开始
        c3 = self._card()
        c3.pack(fill="x", pady=(0, 12))
        r3 = tk.Frame(c3, bg=self.C_CARD)
        r3.pack(fill="x", padx=16, pady=14)
        self.skip_var = tk.BooleanVar(value=True)
        tk.Checkbutton(r3, text="目标已有同名 PDF 则跳过", variable=self.skip_var,
                       bg=self.C_CARD, fg=self.C_TEXT, font=F(10),
                       activebackground=self.C_CARD,
                       selectcolor=self.C_FIELD,
                       relief="flat").pack(side="left")
        self.start_btn = self._primary_btn(r3, "开始处理", self.start)
        self.start_btn.pack(side="right")

    def _toggle_pw(self):
        self.pw_entry.config(show="" if self.show_pw.get() else "*")

    def start(self):
        if self.running:
            return
        folder = self.folder_var.get().strip()
        if not folder or not Path(folder).is_dir():
            messagebox.showwarning("提示", "请先选择一个有效的文件夹")
            return
        password = self.pw_var.get()
        if not password:
            messagebox.showwarning("提示", "请输入密码")
            return

        self.running = True
        self.start_btn.config(state="disabled")
        self.progress["value"] = 0
        self._clear_log()
        self.status.set("正在处理…")

        threading.Thread(target=self._worker,
                         args=(Path(folder), password, self.skip_var.get()),
                         daemon=True).start()

    def _worker(self, folder, password, skip):
        try:
            files = sorted(folder.glob("*.html")) + sorted(folder.glob("*.htm"))
            if not files:
                self.q.put(("log", f"在 {folder} 下没有找到 .html/.htm 文件"))
                self.q.put(("done", (0, 0, 0)))
                return
            total = len(files)
            self.q.put(("progress", (0, total)))
            self.q.put(("log", f"共 {total} 个文件，开始处理…\n"))
            ok = fail = skp = 0
            for idx, f in enumerate(files, 1):
                self.q.put(("log", f"[{idx}/{total}] 处理：{f.name}"))
                try:
                    opco, month = parse_filename(f.stem)
                    target_dir = NETWORK_ROOT / opco / month
                    target_pdf = target_dir / (f.stem + ".pdf")
                except Exception as e:
                    self.q.put(("log", f"    [失败] 文件名解析：{e}"))
                    fail += 1
                    self.q.put(("progress", (idx, total)))
                    self.q.put(("status", f"进度 {idx}/{total}"))
                    continue

                if skip and target_pdf.exists():
                    self.q.put(("log", f"    [跳过] 目标已存在 -> {target_pdf}"))
                    skp += 1
                else:
                    try:
                        saved = process_file(f, password, target_dir, target_pdf)
                        self.q.put(("log", f"    [成功] -> {saved}"))
                        ok += 1
                    except Exception as e:
                        self.q.put(("log", f"    [失败] {e}"))
                        fail += 1
                self.q.put(("progress", (idx, total)))
                self.q.put(("status", f"进度 {idx}/{total}"))
            self.q.put(("log", f"\n完成：成功 {ok}，失败 {fail}，跳过 {skp}"))
            self.q.put(("done", (ok, fail, skp)))
        except Exception:
            self.q.put(("log", "发生异常：\n" + traceback.format_exc()))
            self.q.put(("done", (0, 0, 0)))


class ArchiveTab(TabBase):
    """页签 2 / 3：扫描文件夹内的指定单据，按月归档到网络盘，删除原文件。"""

    def __init__(self, master, app, *, title, target_subdir, matcher):
        self.tab_title = title
        self.target_subdir = target_subdir
        self.matcher = matcher
        super().__init__(master, app)

    def build_content(self, body):
        F = self.app._font

        # 卡片 1：文件夹
        c1 = self._card()
        c1.pack(fill="x", pady=(0, 10))
        self._section_title(c1, 1, "选择原始路径")
        self.folder_var = tk.StringVar()
        self._browse_row(c1, self.folder_var, "选择原始路径")

        # 卡片 2：选项 + 开始
        c2 = self._card()
        c2.pack(fill="x", pady=(0, 12))
        r2 = tk.Frame(c2, bg=self.C_CARD)
        r2.pack(fill="x", padx=16, pady=(14, 6))
        tk.Label(r2, text="月份依据：", bg=self.C_CARD, fg=self.C_MUTED,
                 font=F(10)).pack(side="left")
        self.month_mode = tk.StringVar(value="ctime")
        for val, txt in (("ctime", "文件创建时间"), ("mtime", "文件修改时间")):
            tk.Radiobutton(r2, text=txt, value=val, variable=self.month_mode,
                           bg=self.C_CARD, fg=self.C_TEXT, font=F(10),
                           activebackground=self.C_CARD,
                           selectcolor=self.C_FIELD,
                           relief="flat").pack(side="left", padx=(0, 12))

        r2b = tk.Frame(c2, bg=self.C_CARD)
        r2b.pack(fill="x", padx=16, pady=(0, 14))
        self.skip_var = tk.BooleanVar(value=True)
        tk.Checkbutton(r2b, text="目标已存在同名文件则跳过", variable=self.skip_var,
                       bg=self.C_CARD, fg=self.C_TEXT, font=F(10),
                       activebackground=self.C_CARD,
                       selectcolor=self.C_FIELD,
                       relief="flat").pack(side="left")
        self.start_btn = self._primary_btn(r2b, "开始处理", self.start)
        self.start_btn.pack(side="right")

    def start(self):
        if self.running:
            return
        folder = self.folder_var.get().strip()
        if not folder or not Path(folder).is_dir():
            messagebox.showwarning("提示", "请先选择一个有效的文件夹")
            return

        if not NETWORK_ROOT.exists():
            ok = messagebox.askyesno(
                "无法访问归档路径",
                f"当前无法访问：\n{NETWORK_ROOT}\n\n"
                "请确认已连接公司内网 / VPN。\n是否仍要继续尝试？")
            if not ok:
                return

        self.running = True
        self.start_btn.config(state="disabled")
        self.progress["value"] = 0
        self._clear_log()
        self.status.set("正在扫描…")

        threading.Thread(
            target=self._worker,
            args=(Path(folder), self.skip_var.get(),
                  self.month_mode.get() == "ctime"),
            daemon=True).start()

    def _worker(self, folder, skip, use_ctime):
        try:
            files = [p for p in sorted(folder.iterdir(), key=lambda x: x.name.lower())
                     if p.is_file() and self.matcher(p)]
            if not files:
                self.q.put(("log", f"在 {folder} 下没有找到「{self.tab_title}」文件"))
                self.q.put(("done", (0, 0, 0)))
                return

            total = len(files)
            self.q.put(("progress", (0, total)))
            self.q.put(("log", f"共 {total} 个文件，开始处理…\n"))

            ok = fail = skp = 0
            for idx, f in enumerate(files, 1):
                self.q.put(("log", f"[{idx}/{total}] {f.name}"))
                try:
                    month = file_month(f, use_ctime)
                    target_dir = NETWORK_ROOT / self.target_subdir / month
                    target = target_dir / f.name

                    if target.exists():
                        if skip:
                            self.q.put(("log", f"    [跳过] 目标已存在 -> {target}"))
                            skp += 1
                            self.q.put(("progress", (idx, total)))
                            self.q.put(("status", f"进度 {idx}/{total}"))
                            continue
                        target.unlink()

                    target_dir.mkdir(parents=True, exist_ok=True)
                    shutil.move(str(f), str(target))
                    if not target.exists():
                        raise RuntimeError("移动后目标文件不存在")
                    # 确保原始文件已删除（正常情况下 move 已删除）
                    if f.exists():
                        f.unlink()

                    self.q.put(("log", f"    [成功] -> {target}"))
                    ok += 1
                except Exception as e:
                    self.q.put(("log", f"    [失败] {e}"))
                    fail += 1
                self.q.put(("progress", (idx, total)))
                self.q.put(("status", f"进度 {idx}/{total}"))

            self.q.put(("log", f"\n完成：成功 {ok}，失败 {fail}，跳过 {skp}"))
            self.q.put(("done", (ok, fail, skp)))
        except Exception:
            self.q.put(("log", "发生异常：\n" + traceback.format_exc()))
            self.q.put(("done", (0, 0, 0)))


def main():
    root = tk.Tk()
    try:
        root.call("tk", "scaling", 1.2)  # 高 DPI 屏下更清晰
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
