# -*- coding: utf-8 -*-
"""
文档脱敏助手 v2.0.0  —— 本地离线，敏感信息换化名后交给 AI，再一键还原。

模块：
  desens_core.py    检测 / 化名 / 替换 / Office 读写 / DPAPI 加密 / 批量
  desens_dialogs.py 扫描确认、批量、化名库管理窗口
本文件只负责主界面。
"""

import os
import sys
import json
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

import desens_core as C
import desens_columns as COL
from desens_dialogs import ScanDialog, BatchDialog, PseudoManagerDialog, ColumnDialog

APP_NAME = C.APP_NAME
VERSION = C.VERSION

try:
    from docx import Document
except Exception:
    Document = None

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
    ROOT_BASE = TkinterDnD.Tk
except Exception:
    DND_FILES = None
    HAS_DND = False
    ROOT_BASE = tk.Tk

FONT_UI = ("Microsoft YaHei UI", 10)
FONT_SMALL = ("Microsoft YaHei UI", 9)


def make_text(parent, height=18):
    box = ttk.Frame(parent)
    t = tk.Text(box, wrap="word", font=FONT_UI, undo=True, height=height,
                relief="solid", borderwidth=1, padx=8, pady=6,
                spacing1=2, spacing3=4)
    sb = ttk.Scrollbar(box, orient="vertical", command=t.yview)
    t.configure(yscrollcommand=sb.set)
    t.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    return box, t


AI_PROMPT = (
    "请修改下面这份文书。文中的人名（如“陈晓东”）、地名（如“甲村”）、"
    "机构名（如“甲小学”）、住址和号码等都是占位用的化名，不是真实信息。\n"
    "修改时请务必：\n"
    "1. 原样保留这些占位符，不要改写成“他/该村/该单位”等代词，也不要新增或更换化名；\n"
    "2. 保持号码、日期、金额的位数和整体结构，不要删除对应主体；\n"
    "3. 只调整语句表达、逻辑和格式。\n"
    "以下是正文：\n\n"
)


HELP_TEXT = """【这个工具干什么】

把文档里的真实姓名、村名、电话、身份证号等换成化名/假号码，你把脱敏版发给 AI 修改，
AI 返回后再用加密保存的映射表一键还原。全程本机运行，不联网。

v2.0 新增：映射表本机加密归档、固定化名库、批量脱敏、门牌地址/金额规则、
Word 页眉页脚与文档属性清理、词表导入导出、换机加密迁移包。

v2.1 新增：Excel 台账按表头整列识别（姓名/证件/电话/住址/编号/村社等），
一列几百人也无需逐条勾选；列规则可记忆、按模板位置兜底并导入导出；
仿真身份证隐藏归属地且校验位合法；修复合并单元格写入问题。


【四步用法】

第一步（脱敏页）
  · 打开 .docx/.xlsx/.txt/.csv，或直接拖进窗口，也可粘贴文字
  · 点“扫描敏感信息 → 生成脱敏版”，在弹窗里逐条确认
  · 词表中已确认的词带 ＊ 并自动勾选；新识别项默认不勾
  · 选中一行可在下方看原文上下文；可用搜索框和“只看词表命中”筛选
  · 漏掉的词在底部手动添加并选择类别；确定后人名/地名/机构/地址自动进词表

第二步（保存）
  · 点“保存脱敏文档…”，保留原排版生成 _脱敏 文件
  · 映射表不再放在文档旁边，而是加密存到程序目录的“映射表_勿发”文件夹，
    文件名带原文档名和时间，还原时在“还原”页下拉选择即可
  · 请勿把“映射表_勿发”文件夹、迁移包发给别人

第三步（交给 AI）
  · 可点“复制给 AI 的保护指令”，连同脱敏正文一起发给 AI，
    提醒它不要把“甲村”改成“该村”，否则可能无法还原

第四步（还原）
  · 在“还原”页先选择对应映射表（本机自动解密）
  · 把脱敏后的 Word / Excel 文件直接拖进“还原整份文档”区域，或点“选择文件…”
  · 保存路径默认是原文件同目录的“文件名_还原”，可点“选择路径…”自行修改
  · 点“开始还原并保存文档”，直接生成保留原排版的完整还原文件
  · 若 AI 只返回了文字，也可在下方文本框粘贴后点“还原文本”


【批量处理】

脱敏页点“批量脱敏文件夹”：
  · 只自动替换词表确认词，以及可选的手机号/身份证等规则号码
  · 新识别的人名地名不会擅自替换，统一写进“批量扫描报告”供你核对
  · 每个文件的映射表分别加密归档，固定化名库保证同一人跨文件同名


【Excel 整列脱敏（台账）】

打开“一行一人”的成员表、低保/特困台账并点扫描后，会出现按列确认窗口：
  · 姓名、监护人、跟进人、身份证、电话、住址、村/社区、档案编号等列默认整列替换；
    性别、年龄、民族、关系、日期以及服务跟进/成效等列默认保留，可逐列修改。
  · “整列替换”把该列每个不同值换成化名，同一人在户主列、成员列或不同表格中同名；
    整列人员只进入加密的固定化名库，不会批量写入明文词表。
  · 服务记录等长文本列默认“不处理”；如确需，可把方式改为“内容扫描”，
    再在识别窗口勾选要替换的片段。长文本不建议直接“整列替换”，会丢失内容。
  · 调整过的同名列规则会记住；整套表的表头行、工作表和列位置会存为模板，
    表头缺失或合并时按位置兜底。规则可在列窗口导入/导出（只含表头，不含人员数据）。
  · 键值交错的“一人一张排查表”不是清单式台账，仍走原来的全文逐条扫描。
  · 身份证生成符合校验规则的假号，地区码和生日一并虚构；若原表把身份证存成
    数值且超过 15 位，末位可能已在 Excel 中永久丢失，需先转文本格式核对。


【固定化名库】

词表页可打开“固定化名库”。词表中的人/地/机构第一次脱敏后会得到固定化名，
以后不同文档都用同一个；临时识别且未入词表的词仍按文档随机分配。
删除某条固定化名不影响已生成的旧映射表，只影响以后的分配。


【词表导入导出】

词表页可导出 JSON 备份或分享地名/机构词表（导出文件含真实人名，请自行保管）；
导入时可选择“合并去重”或“覆盖”。


【换机 / 换电脑】

映射表和固定化名库绑定当前 Windows 用户加密，直接复制到别的电脑无法打开。
换电脑前，在“还原”页点“导出加密迁移包”并设置密码；新电脑用“导入迁移包”输入密码恢复。


【识别与格式说明】

1. 人名靠姓氏、称呼、上下文规则猜测，不能保证 100%；常用案主请录入词表。
2. 金额、出生日期误报较多，默认不勾选；门牌地址归为“地址”类。
3. Word 正文、表格（含嵌套）、页眉页脚、文本框、脚注批注都会处理，
   并清空作者、最后保存者、单位等文档属性；跨格式片段的替换可能合并局部样式。
4. Excel 保留字体、列宽、公式；若身份证/卡号在表中是“数值”格式且超过 15 位，
   Excel 可能已永久丢失末位精度，扫描时会提示，建议先把该列转为文本。
5. 暂不支持 .doc/.wps/.pdf/.et，请先另存为 .docx/.xlsx。
6. 还原容忍化名中间被插入空格；若 AI 把化名改写成代词则无法自动还原。
7. 程序不会覆盖原始文件；保存时若选择与源文件同路径会被拒绝，请使用默认的新文件名。
"""


class App(ROOT_BASE):

    def __init__(self):
        super().__init__()
        self.title("%s v%s —— 本地离线，不上传任何内容" % (APP_NAME, VERSION))
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(1200, int(sw * 0.94))
        h = min(840, int(sh * 0.88))
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 2 - 20)))
        self.minsize(900, 620)

        self.mapping = {}
        self.src_path = ""
        self.key_path = ""
        self.generated_out = None
        self.last_found = {}
        self.column_plan = None
        self.wordlist = C.load_wordlist()
        self.db = C.PseudoDB()
        self.column_rules = COL.ColumnRuleStore()

        self._style()
        self._build()
        self.refresh_key_list()
        self._status("就绪。第一步：打开文档、拖入文件，或粘贴文字。映射表将加密归档。")
        C.append_log("start", version=VERSION)

    # ---------------- 样式与骨架 ----------------
    def _style(self):
        try:
            ttk.Style().theme_use("clam")
        except Exception:
            pass
        st = ttk.Style()
        st.configure(".", font=FONT_UI)
        st.configure("Treeview", font=FONT_UI, rowheight=26)
        st.configure("Treeview.Heading", font=FONT_UI)
        st.configure("Accent.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        st.configure("TNotebook.Tab", font=FONT_UI, padding=(16, 8))

    def _build(self):
        head = ttk.Frame(self, padding=(14, 10, 14, 4))
        head.pack(fill="x")
        ttk.Label(head, text="文档脱敏助手",
                  font=("Microsoft YaHei UI", 14, "bold")).pack(side="left")
        ttk.Label(head, text="敏感信息换化名 → 交给 AI 修改 → 加密映射一键改回",
                  font=FONT_SMALL, foreground="#666").pack(side="left", padx=12)

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=12, pady=6)
        self.nb = nb
        self.tab1 = ttk.Frame(nb, padding=10)
        self.tab2 = ttk.Frame(nb, padding=10)
        self.tab3 = ttk.Frame(nb, padding=10)
        self.tab4 = ttk.Frame(nb, padding=10)
        nb.add(self.tab1, text="①  脱敏")
        nb.add(self.tab2, text="②  还原")
        nb.add(self.tab3, text="③  我的词表 / 化名库")
        nb.add(self.tab4, text="使用说明")

        self._build_tab1()
        self._build_tab2()
        self._build_tab3()
        self._build_tab4()
        self._setup_dnd()

        self.status_var = tk.StringVar(value="")
        bar = ttk.Frame(self, padding=(14, 4, 14, 8))
        bar.pack(fill="x", side="bottom")
        ttk.Label(bar, textvariable=self.status_var, font=FONT_SMALL,
                  foreground="#444").pack(side="left")

    def _status(self, msg):
        self.status_var.set(msg)

    # ---------------- ① 脱敏页 ----------------
    def _build_tab1(self):
        top = ttk.Frame(self.tab1)
        top.pack(fill="x", pady=(0, 8))
        ttk.Button(top, text="打开文档…", command=self.open_file).pack(side="left")
        ttk.Button(top, text="从剪贴板读入", command=self.from_clip).pack(side="left", padx=6)
        ttk.Button(top, text="批量脱敏文件夹…", command=self.open_batch).pack(side="left")
        ttk.Button(top, text="清空", command=self.clear1).pack(side="left", padx=6)
        self.lbl_src = ttk.Label(top, text="未载入文档", font=FONT_SMALL, foreground="#666")
        self.lbl_src.pack(side="left", padx=12)
        ttk.Label(top, text="（文件可直接拖入）", font=FONT_SMALL, foreground="#999").pack(side="left")

        pane = ttk.PanedWindow(self.tab1, orient="horizontal")
        pane.pack(fill="both", expand=True)
        left = ttk.Frame(pane, padding=(0, 0, 6, 0))
        ttk.Label(left, text="① 原文", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(0, 4))
        b1, self.txt_src = make_text(left)
        b1.pack(fill="both", expand=True)
        pane.add(left, weight=1)

        right = ttk.Frame(pane, padding=(6, 0, 0, 0))
        ttk.Label(right, text="② 脱敏后 —— 这一份才可以发给 AI",
                  font=("Microsoft YaHei UI", 10, "bold"), foreground="#0a7d3e").pack(anchor="w", pady=(0, 4))
        b2, self.txt_out = make_text(right)
        b2.pack(fill="both", expand=True)
        pane.add(right, weight=1)

        foot = ttk.Frame(self.tab1)
        foot.pack(fill="x", pady=(10, 0))
        ttk.Button(foot, text="扫描敏感信息 → 生成脱敏版", style="Accent.TButton",
                   command=self.do_scan).pack(side="left")
        ttk.Button(foot, text="保存脱敏文档…", command=self.save_deidentified).pack(side="left", padx=8)
        ttk.Button(foot, text="复制脱敏文本", command=lambda: self.copy(self.txt_out, "脱敏文本")).pack(side="left")
        ttk.Button(foot, text="复制给 AI 的保护指令", command=self.copy_ai_prompt).pack(side="left", padx=8)
        ttk.Button(foot, text="外发前残留检查", command=self.residual_check).pack(side="left")
        self.lbl_map = ttk.Label(foot, text="", font=FONT_SMALL, foreground="#666")
        self.lbl_map.pack(side="right")

    # ---------------- ② 还原页 ----------------
    def _build_tab2(self):
        top = ttk.LabelFrame(self.tab2, text="映射表（已加密归档到“映射表_勿发”，本机自动解密）", padding=8)
        top.pack(fill="x", pady=(0, 8))

        row1 = ttk.Frame(top)
        row1.pack(fill="x")
        ttk.Label(row1, text="历史映射：", font=FONT_SMALL).pack(side="left")
        self.var_key = tk.StringVar()
        self.cb_key = ttk.Combobox(row1, textvariable=self.var_key, state="readonly", width=52)
        self.cb_key.pack(side="left", padx=6)
        self.cb_key.bind("<<ComboboxSelected>>", self.on_key_select)
        ttk.Button(row1, text="浏览其他 key…", command=self.load_key_file).pack(side="left", padx=4)
        ttk.Button(row1, text="打开归档文件夹", command=self.open_key_dir).pack(side="left")

        row2 = ttk.Frame(top)
        row2.pack(fill="x", pady=(8, 0))
        self.lbl_key = ttk.Label(row2, text="未载入映射表", font=FONT_SMALL, foreground="#c0392b")
        self.lbl_key.pack(side="left")
        ttk.Button(row2, text="导出加密迁移包（换电脑）", command=self.export_migration).pack(side="right")
        ttk.Button(row2, text="导入迁移包", command=self.import_migration).pack(side="right", padx=8)

        # 文档级还原（Word / Excel 直接处理，保留原排版）
        filebox = ttk.LabelFrame(
            self.tab2, text="④ 还原整份文档（Word / Excel，直接拖入文件）", padding=8)
        filebox.pack(fill="x", pady=(0, 8))

        r1 = ttk.Frame(filebox)
        r1.pack(fill="x")
        ttk.Label(r1, text="待还原文件：", font=FONT_SMALL).pack(side="left")
        self.var_rfile = tk.StringVar()
        self.ent_rfile = ttk.Entry(r1, textvariable=self.var_rfile)
        self.ent_rfile.pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(r1, text="选择文件…", command=self.pick_restore_file).pack(side="left")
        ttk.Button(r1, text="清空", command=self.clear_restore_file).pack(side="left", padx=(4, 0))

        r2 = ttk.Frame(filebox)
        r2.pack(fill="x", pady=(6, 0))
        ttk.Label(r2, text="保存路径：  ", font=FONT_SMALL).pack(side="left")
        self.var_rout = tk.StringVar()
        self.ent_rout = ttk.Entry(r2, textvariable=self.var_rout)
        self.ent_rout.pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(r2, text="选择路径…", command=self.pick_restore_out).pack(side="left")

        r3 = ttk.Frame(filebox)
        r3.pack(fill="x", pady=(8, 0))
        ttk.Button(r3, text="开始还原并保存文档", style="Accent.TButton",
                   command=self.restore_file).pack(side="left")
        self.lbl_rfile = ttk.Label(
            r3, text="拖入 Word / Excel 脱敏文件，或点“选择文件…”；输出路径可自行修改",
            font=FONT_SMALL, foreground="#666")
        self.lbl_rfile.pack(side="left", padx=10)

        ttk.Label(self.tab2, text="⑤ 文本快速还原（可选：把 AI 返回的文字粘在这里）",
                  font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(4, 4))
        b3, self.txt_ai = make_text(self.tab2, height=6)
        b3.pack(fill="both", expand=True)

        ttk.Label(self.tab2, text="⑥ 还原结果",
                  font=("Microsoft YaHei UI", 10, "bold"), foreground="#0a4b8c").pack(anchor="w", pady=(6, 4))
        b4, self.txt_back = make_text(self.tab2, height=6)
        b4.pack(fill="both", expand=True)

        self.lbl_residual = ttk.Label(self.tab2, text="", font=FONT_SMALL, foreground="#c0392b")
        self.lbl_residual.pack(anchor="w", pady=(4, 0))

        foot = ttk.Frame(self.tab2)
        foot.pack(fill="x", pady=(8, 0))
        ttk.Button(foot, text="还原文本", style="Accent.TButton", command=self.do_restore).pack(side="left")
        ttk.Button(foot, text="保存还原结果…", command=self.save_restored).pack(side="left", padx=8)
        ttk.Button(foot, text="复制", command=lambda: self.copy(self.txt_back, "还原结果")).pack(side="left")

    # ---------------- ③ 词表页 ----------------
    def _build_tab3(self):
        top = ttk.Frame(self.tab3)
        top.pack(fill="x", pady=(0, 6))
        ttk.Label(top, text="常用词每个一行；扫描时自动勾选。新确认的词会自动插到最前面。",
                  font=FONT_SMALL, foreground="#555").pack(side="left")
        ttk.Button(top, text="固定化名库管理", command=self.manage_pseudo).pack(side="right")

        grid = ttk.Frame(self.tab3)
        grid.pack(fill="both", expand=True)
        self.wl_texts = {}
        titles = [("人名", "人名（案主、家属）"), ("地名", "地名（村、镇、路）"),
                  ("机构", "机构（学校、医院）"), ("地址", "门牌/楼栋地址"),
                  ("其它", "其它（项目名、编号）")]
        for i, (key, title) in enumerate(titles):
            f = ttk.Frame(grid)
            f.grid(row=0, column=i, sticky="nsew", padx=3)
            grid.columnconfigure(i, weight=1)
            ttk.Label(f, text=title, font=("Microsoft YaHei UI", 9, "bold")).pack(anchor="w", pady=(0, 4))
            box, t = make_text(f, height=16)
            box.pack(fill="both", expand=True)
            t.insert("1.0", "\n".join(self.wordlist.get(key, [])))
            self.wl_texts[key] = t
        grid.rowconfigure(0, weight=1)

        foot = ttk.Frame(self.tab3)
        foot.pack(fill="x", pady=(10, 0))
        ttk.Button(foot, text="保存词表", command=self.save_wl).pack(side="left")
        ttk.Button(foot, text="重新载入", command=self.reload_wl).pack(side="left", padx=8)
        ttk.Button(foot, text="导入词表…", command=self.import_wl).pack(side="left")
        ttk.Button(foot, text="导出词表…", command=self.export_wl).pack(side="left", padx=8)

    # ---------------- ④ 说明 ----------------
    def _build_tab4(self):
        box, t = make_text(self.tab4, height=30)
        box.pack(fill="both", expand=True)
        t.insert("1.0", HELP_TEXT)
        t.configure(state="disabled")

    # ---------------- 通用 ----------------
    def copy(self, widget, name):
        txt = widget.get("1.0", "end-1c")
        if not txt.strip():
            messagebox.showinfo("提示", "没有内容可复制。")
            return
        self.clipboard_clear()
        self.clipboard_append(txt)
        self._status("已复制%s到剪贴板。" % name)

    def from_clip(self):
        try:
            txt = self.clipboard_get()
        except Exception:
            messagebox.showinfo("提示", "剪贴板里没有文本。")
            return
        self.txt_src.delete("1.0", "end")
        self.txt_src.insert("1.0", txt)
        self.src_path = ""
        self.lbl_src.config(text="来自剪贴板")
        self._reset_output()
        self._status("已读入剪贴板内容，共 %d 字。" % len(txt))

    def clear1(self):
        self.txt_src.delete("1.0", "end")
        self._reset_output()
        self.src_path = ""
        self.lbl_src.config(text="未载入文档")
        self.lbl_map.config(text="")
        self._status("已清空。")

    def _reset_output(self):
        self.txt_out.delete("1.0", "end")
        self.generated_out = None
        self.last_found = {}
        self.column_plan = None

    def _setup_dnd(self):
        if not HAS_DND:
            return
        try:
            for w in (self, self.txt_src, self.txt_out):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)
            for w in (self.tab2, self.ent_rfile, self.ent_rout,
                      self.txt_ai, self.txt_back):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop_restore)
        except Exception:
            pass

    def _drop_files(self, event):
        raw = str(getattr(event, "data", "")).strip()
        # 单文件路径直接判断，避免 Windows 反斜杠被 Tcl 当转义字符
        single = raw.strip("{}").strip()
        if single and os.path.isfile(single):
            return [single]
        try:
            files = list(self.tk.splitlist(raw))
        except Exception:
            files = [raw]
        out = []
        for f in files:
            f = str(f).strip("{}")
            if os.path.isfile(f):
                out.append(f)
        return out

    def _on_drop(self, event):
        files = self._drop_files(event)
        if files:
            try:
                if self.nb.index(self.nb.select()) == 1:
                    self._set_restore_file(files[0])
                    return
            except Exception:
                pass
            self.load_path(files[0])
            self.nb.select(0)

    def _on_drop_restore(self, event):
        files = self._drop_files(event)
        if files:
            self._set_restore_file(files[0])

    def open_file(self):
        path = filedialog.askopenfilename(
            title="选择要脱敏的文档",
            filetypes=[("Word / Excel", "*.docx *.xlsx *.xlsm"),
                       ("Word", "*.docx"), ("Excel", "*.xlsx *.xlsm"),
                       ("文本", "*.txt *.md *.csv"), ("所有文件", "*.*")])
        if path:
            self.load_path(path)

    def load_path(self, path):
        self.config(cursor="watch")
        self.update()
        try:
            txt = C.read_any(path)
        except Exception as e:
            self.config(cursor="")
            messagebox.showerror("打不开", str(e))
            return
        self.config(cursor="")
        self.txt_src.delete("1.0", "end")
        self.txt_src.insert("1.0", txt)
        self.src_path = path
        self.lbl_src.config(text=os.path.basename(path))
        self._reset_output()
        self._status("已载入 %s，共 %d 字。" % (os.path.basename(path), len(txt)))

        # Excel 数值型身份证/卡号精度预警
        if path.lower().endswith(C.XLSX_EXT):
            hits = C.detect_numeric_id_cells(path)
            if hits:
                messagebox.showwarning(
                    "请先检查 Excel 格式",
                    "发现 %d 个以“数值”格式存储的超长数字（如身份证/银行卡），例如：\n"
                    "%s\n\nExcel 对超过 15 位的数字会丢失末位精度，这类号码即使替换也无法还原。\n"
                    "建议先关闭本工具，把该列设置为“文本”格式并重新核对号码后再处理。"
                    % (len(hits), "\n".join("%s!%s = %s" % h for h in hits[:5])))

    # ---------------- 词表界面数据 ----------------
    def collect_wl_from_ui(self):
        d = C.empty_wordlist()
        for k, t in self.wl_texts.items():
            d[k] = [x.strip() for x in t.get("1.0", "end-1c").splitlines() if x.strip()]
        self.wordlist = d
        return d

    def refresh_wl_texts(self):
        for k, t in self.wl_texts.items():
            t.delete("1.0", "end")
            t.insert("1.0", "\n".join(self.wordlist.get(k, [])))

    def absorb_wordlist(self, selections):
        """勾选/手动添加的词（号码类除外）入库；先收界面内容，避免覆盖未保存编辑。"""
        self.collect_wl_from_ui()
        added = 0
        for val, label in selections:
            if label not in C.CATEGORIES:
                continue
            bucket = self.wordlist.setdefault(label, [])
            if val in bucket:
                continue
            bucket.insert(0, val)   # 新词置顶
            added += 1
        if added:
            C.save_wordlist(self.wordlist)
            self.refresh_wl_texts()
        return added

    # ---------------- 扫描与脱敏 ----------------
    def do_scan(self):
        text = self.txt_src.get("1.0", "end-1c")
        if not text.strip():
            messagebox.showinfo("提示", "请先打开文档或粘贴原文。")
            return
        self.collect_wl_from_ui()

        # Excel 清单式台账（一行一人）优先走“按列识别”，避免几百条逐条勾选
        if self.src_path and self.src_path.lower().endswith(C.XLSX_EXT):
            handled = self._scan_excel_by_columns(text)
            if handled:
                return

        self._scan_classic(text)

    def _scan_classic(self, text):
        try:
            found = C.scan_sensitive(text, self.wordlist)
        except Exception as e:
            messagebox.showerror("扫描出错", str(e))
            return
        if not found:
            messagebox.showinfo("提示", "没扫到明显敏感信息。可在弹窗中手动添加，或先在词表录入。")
            return

        dlg = ScanDialog(self, found, text)
        self.wait_window(dlg)
        if dlg.result is None or not dlg.result:
            return

        added = self.absorb_wordlist(dlg.result)
        self.mapping = C.build_mapping(dlg.result, text, db=self.db, stable=True)
        out = C.Replacer(self.mapping).apply(text)
        self.txt_out.delete("1.0", "end")
        self.txt_out.insert("1.0", out)
        self.generated_out = out
        self.last_found = found
        self.column_plan = None
        self.lbl_map.config(text="本次替换 %d 个词条" % len(self.mapping))
        msg = "已生成脱敏版，共 %d 个词条。" % len(self.mapping)
        if added:
            msg += " %d 个新词已记入词表。" % added
        self._status(msg + " 保存时映射表将加密归档。")
        C.append_log("scan", count=len(self.mapping), added_words=added)

    def _scan_excel_by_columns(self, full_text: str) -> bool:
        """返回 True 表示已接管本次扫描（含取消）；False 表示应回退全文扫描。"""
        path = self.src_path
        try:
            profiles = COL.analyze_workbook(path)
        except Exception as e:
            messagebox.showerror("Excel 读取失败", str(e))
            return True

        if not any(p.get("list_layout") for p in profiles.values()):
            return False  # 键值交错的个人排查表等，走旧的全文流程

        for prof in profiles.values():
            self.column_rules.apply(prof)

        dlg = ColumnDialog(self, profiles, self.column_rules, path)
        self.wait_window(dlg)
        if dlg.result is None:
            return True
        if dlg.result.get("action") == "fulltext":
            return False

        try:
            self.column_rules.remember(
                path, profiles,
                remember_headers=dlg.result.get("remember_headers", True),
                remember_template=dlg.result.get("remember_template", True))
        except Exception:
            pass

        plans = {}
        for sheet, prof in profiles.items():
            plans[sheet] = {
                "header_row": prof["header_row"],
                "data_start": prof["data_start"],
                "headers": {str(c["index"]): c["header"] for c in prof["columns"]},
                "columns": {
                    str(c["index"]): {"label": c["label"], "mode": c["mode"]}
                    for c in prof["columns"]},
            }

        self.config(cursor="watch")
        self._status("正在按列收集数据并生成化名映射，请稍候…")
        self.update()
        try:
            # 整列替换：直接汇总该列唯一值，复用固定化名库，不逐条弹窗
            items = COL.collect_workbook_items(path, plans, modes=(COL.MODE_COLUMN,))
        except Exception as e:
            self.config(cursor="")
            messagebox.showerror("收集数据失败", str(e))
            return True

        # 内容扫描列（长文本，用户手动开启）：仍走一次识别确认窗
        scan_text = COL.collect_scan_text(path, plans)
        added = 0
        if scan_text.strip():
            try:
                found = C.scan_sensitive(scan_text, self.wordlist)
            except Exception:
                found = {}
            if found:
                self.config(cursor="")
                sd = ScanDialog(self, found, scan_text)
                self.wait_window(sd)
                if sd.result is None:
                    return True
                added = self.absorb_wordlist(sd.result)
                items.extend(sd.result)
                self.config(cursor="watch")
                self.update()

        merged = {}
        for val, label in items:
            pri = COL.LABEL_PRIORITY.get(label, 10)
            if val not in merged or pri > COL.LABEL_PRIORITY.get(merged[val], 10):
                merged[val] = label
        items = list(merged.items())

        if not items:
            self.config(cursor="")
            messagebox.showinfo("提示", "所选列没有可替换的内容，或未确认任何扫描项。")
            return True

        try:
            mapping = C.build_mapping(items, full_text, db=self.db, stable=True)
            preview = COL.render_preview(path, plans, mapping)
        except Exception as e:
            self.config(cursor="")
            messagebox.showerror("生成失败", str(e))
            return True
        self.config(cursor="")

        self.mapping = mapping
        self.column_plan = plans
        self.generated_out = preview
        self.last_found = {}
        self.txt_out.delete("1.0", "end")
        self.txt_out.insert("1.0", preview)

        ncols = sum(len(COL.active_columns(p["columns"])) for p in plans.values())
        self.lbl_map.config(text="按列替换 %d 个不同值" % len(mapping))
        msg = "已按 %d 列生成脱敏映射，共 %d 个不同值。" % (ncols, len(mapping))
        if added:
            msg += " 内容扫描确认的 %d 个词已记入词表。" % added
        self._status(msg + " 点“保存脱敏文档…”生成 Excel，映射表将加密归档。")
        C.append_log("column_scan", columns=ncols, count=len(mapping), scan_words=added)
        return True

    def copy_ai_prompt(self):
        if not self.mapping:
            messagebox.showinfo("提示", "请先生成脱敏版。")
            return
        pseudos = [str(v) for v in list(self.mapping.values())[:40]]
        extra = ""
        if pseudos:
            extra = "本文出现的占位符主要有：%s 等，均需原样保留。\n\n" % "、".join(pseudos)
        self.clipboard_clear()
        self.clipboard_append(AI_PROMPT + extra)
        self._status("已复制保护指令，可粘贴到发给 AI 的消息开头。")
        messagebox.showinfo("已复制", "保护指令已复制，粘贴到发给 AI 的正文前即可。")

    def residual_check(self):
        if not self.last_found:
            messagebox.showinfo("提示", "请先扫描生成脱敏版。")
            return
        out = self.txt_out.get("1.0", "end-1c")
        left = []
        for val, info in self.last_found.items():
            if not info.get("checked") and val in out:
                left.append((val, info))
        if not left:
            messagebox.showinfo("残留检查", "未发现“未勾选且仍留在脱敏文本中”的识别项。")
            return
        nums = [x for x in left if x[1]["label"] in C.NUMBER_LABELS]
        lines = ["以下 %d 个识别项本次未替换，仍在脱敏文本中：" % len(left), ""]
        for val, info in sorted(left, key=lambda x: -x[1]["count"])[:100]:
            warn = "  ⚠高敏感号码" if info["label"] in C.NUMBER_LABELS else ""
            lines.append("· %s（%s，%d 次）%s" % (val, info["label"], info["count"], warn))
        if len(left) > 100:
            lines.append("…另有 %d 条" % (len(left) - 100))
        messagebox.showwarning("外发前残留检查", "\n".join(lines))

    def _write_plain(self, path, text):
        if path.lower().endswith(".docx") and Document is not None:
            doc = Document()
            for line in text.split("\n"):
                doc.add_paragraph(line)
            doc.save(path)
        else:
            with open(path, "w", encoding="utf-8") as f:
                f.write(text)

    def save_deidentified(self):
        text = self.txt_out.get("1.0", "end-1c")
        if not text.strip():
            messagebox.showinfo("提示", "还没有生成脱敏版。")
            return
        if not self.mapping and not messagebox.askyesno("提示", "当前没有映射表，之后无法还原。仍保存？"):
            return

        low = (self.src_path or "").lower()
        base = os.path.splitext(os.path.basename(self.src_path or "脱敏文档"))[0]
        if low.endswith(".docx"):
            default, ext, ftypes = base + "_脱敏.docx", ".docx", [("Word", "*.docx")]
        elif low.endswith(C.XLSX_EXT):
            default, ext, ftypes = base + "_脱敏.xlsx", ".xlsx", [("Excel", "*.xlsx")]
        else:
            default, ext, ftypes = base + "_脱敏.txt", ".txt", [("文本", "*.txt")]

        path = filedialog.asksaveasfilename(
            title="保存脱敏文档", defaultextension=ext, initialfile=default,
            initialdir=os.path.dirname(self.src_path) if self.src_path else "",
            filetypes=ftypes + [("所有文件", "*.*")])
        if not path:
            return

        # 禁止覆盖原始文件
        if self.src_path and os.path.normcase(os.path.abspath(path)) == \
                os.path.normcase(os.path.abspath(self.src_path)):
            messagebox.showerror("已阻止覆盖",
                                 "不能直接覆盖原始文件。请使用默认的“_脱敏”文件名另存。")
            return

        manual = self.generated_out is not None and text != self.generated_out
        use_plain = not C.is_office(self.src_path)

        try:
            if C.is_office(self.src_path) and path.lower().endswith((".docx", ".xlsx")):
                if low.endswith(C.XLSX_EXT):
                    if manual and not messagebox.askokcancel(
                            "Excel 无法按文本框保存",
                            "你在文本框中的手动修改无法写回 Excel 单元格。\n"
                            "点“确定”按原表格和映射重新生成（保留排版，忽略框内手改）；点取消返回。"):
                        return
                elif manual:
                    ans = messagebox.askyesnocancel(
                        "检测到手动修改",
                        "你在右侧结果框中手动改过内容。\n\n"
                        "【是】按文本框文字保存（Word 将变为纯文本段落，丢失原排版）\n"
                        "【否】按原文件和映射重新生成（保留排版，不含框内手改）\n"
                        "【取消】返回")
                    if ans is None:
                        return
                    use_plain = bool(ans)

                if use_plain:
                    self._write_plain(path, text)
                elif low.endswith(C.XLSX_EXT) and self.column_plan:
                    COL.apply_column_mapping(
                        self.src_path, path, self.column_plan,
                        self.mapping, progress=self._status)
                else:
                    rep = C.Replacer(self.mapping) if self.mapping else (lambda s: s)
                    C.replace_any(self.src_path, path,
                                 rep.apply if hasattr(rep, "apply") else rep,
                                 progress=self._status)
            else:
                self._write_plain(path, text)
        except Exception as e:
            messagebox.showerror("保存失败", str(e))
            return

        # 映射表加密归档（不再放在文档同目录）
        key_msg = ""
        if self.mapping:
            try:
                key_path = C.archive_key_path(os.path.basename(path))
                C.save_secret_json(key_path, {
                    "app": APP_NAME, "version": VERSION,
                    "created": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "source_file": os.path.basename(path),
                    "mapping": self.mapping})
                self.key_path = key_path
                self.refresh_key_list(select=key_path)
                key_msg = "\n\n映射表已加密归档到：\n%s\n（不在文档旁边，还原页可直接选择）" % key_path
                C.append_log("deidentify", output=os.path.basename(path),
                             count=len(self.mapping), key=os.path.basename(key_path))
            except Exception as e:
                key_msg = "\n\n⚠ 映射表归档失败：%s\n请稍后用“导出迁移包”备份。" % e

        self._status("已保存：%s" % path)
        messagebox.showinfo("已保存", "脱敏文档：\n%s%s" % (path, key_msg))

    # ---------------- 批量 ----------------
    def open_batch(self):
        self.collect_wl_from_ui()
        d = filedialog.askdirectory(title="选择要批量脱敏的文件夹")
        if not d:
            return
        BatchDialog(self, d, self.wordlist, self.db)

    # ---------------- 还原 ----------------
    def refresh_key_list(self, select=None):
        if not hasattr(self, "cb_key"):
            return
        self.key_options = {}
        display = []
        for p, mt, size in C.list_archived_keys():
            ts = datetime.datetime.fromtimestamp(mt).strftime("%Y-%m-%d %H:%M")
            name = os.path.basename(p)
            label = "%s  [%s]" % (name.replace(".key.json", "").replace(".key.enc", ""), ts)
            self.key_options[label] = p
            display.append(label)
        self.cb_key["values"] = display
        if select:
            for label, p in self.key_options.items():
                if os.path.normcase(p) == os.path.normcase(select):
                    self.var_key.set(label)
                    break
        elif display and not self.var_key.get():
            self.var_key.set(display[0])

    def on_key_select(self, _e=None):
        label = self.var_key.get()
        path = self.key_options.get(label)
        if path:
            self._load_key(path)

    def open_key_dir(self):
        try:
            os.makedirs(C.KEY_DIR, exist_ok=True)
            os.startfile(C.KEY_DIR)
        except Exception as e:
            messagebox.showerror("打不开", str(e))

    def load_key_file(self):
        path = filedialog.askopenfilename(
            title="选择映射表",
            filetypes=[("映射表", "*.json *.enc"), ("所有文件", "*.*")])
        if path:
            self._load_key(path)

    def _load_key(self, path, password=None):
        try:
            data = C.load_secret_json(path, password)
        except C.NeedPasswordError:
            for _ in range(3):
                pw = simpledialog.askstring("需要密码", "该映射表已用密码加密，请输入：",
                                            show="*", parent=self)
                if pw is None:
                    return
                try:
                    data = C.load_secret_json(path, pw)
                    break
                except C.CryptoError as e:
                    messagebox.showerror("密码错误", str(e))
            else:
                return
        except Exception as e:
            messagebox.showerror("载入失败", str(e))
            return

        mapping = data.get("mapping", data) if isinstance(data, dict) else data
        if not isinstance(mapping, dict):
            messagebox.showerror("载入失败", "映射表格式不正确。")
            return
        self.mapping = mapping
        self.key_path = path
        enc = C.is_encrypted_key(path)
        enc_txt = {"dpapi": "本机加密", "password": "密码加密", "none": "明文（旧版）"}.get(enc, enc)
        self.lbl_key.config(
            text="已载入：%s（%d 条，%s）" % (os.path.basename(path), len(mapping), enc_txt),
            foreground="#0a7d3e")
        self._status("映射表已载入：%d 条。" % len(mapping))

    def do_restore(self):
        if not self.mapping:
            messagebox.showinfo("提示", "请先在上方选择或载入映射表。")
            return
        txt = self.txt_ai.get("1.0", "end-1c")
        if not txt.strip():
            messagebox.showinfo("提示", "请先把 AI 返回内容粘到输入框。")
            return
        out = C.restore(txt, self.mapping)
        self.txt_back.delete("1.0", "end")
        self.txt_back.insert("1.0", out)

        residual_detail = C.find_unrestored_detail(out, self.mapping)
        residual = [(h["pseudo"], h["count"]) for h in residual_detail]
        if residual_detail:
            self.lbl_residual.config(
                text="⚠ 仍有 %d 个化名未还原（可能被 AI 改写），详见弹窗。" % len(residual_detail))
            lines = ["以下化名未能自动还原，请对照核对：", ""]
            for i, h in enumerate(residual_detail[:50], 1):
                lines.append("%d. 化名「%s」 ← 原词「%s」，残留 %d 处"
                             % (i, h["pseudo"], h["original"], h["count"]))
                for sn in h.get("snippets", [])[:2]:
                    lines.append("   片段：%s" % sn)
            if len(residual_detail) > 50:
                lines.append("…另有 %d 个化名" % (len(residual_detail) - 50))
            messagebox.showwarning("存在未还原化名", "\n".join(lines))
        else:
            self.lbl_residual.config(text="√ 所有化名均已还原。")
        self._status("还原完成，请通读核对；AI 若把化名改成代词则无法自动还原。")
        C.append_log("restore_text", count=len(self.mapping), residual=len(residual_detail))

    def save_restored(self):
        txt = self.txt_back.get("1.0", "end-1c")
        if not txt.strip():
            messagebox.showinfo("提示", "还没有还原结果。")
            return
        path = filedialog.asksaveasfilename(
            title="保存还原结果", defaultextension=".docx", initialfile="还原结果.docx",
            filetypes=[("Word", "*.docx"), ("文本", "*.txt")])
        if not path:
            return
        try:
            self._write_plain(path, txt)
        except Exception as e:
            messagebox.showerror("保存失败", str(e))
            return
        self._status("已保存：%s" % path)

    def _set_restore_file(self, path):
        if not path or not os.path.isfile(path):
            return
        low = path.lower()
        if not low.endswith((".docx", ".xlsx", ".xlsm", ".txt", ".md", ".csv")):
            messagebox.showwarning("格式不支持",
                                   "只支持还原 Word（.docx）、Excel（.xlsx/.xlsm）和文本文件。")
            return
        self.var_rfile.set(path)
        ext = C.output_ext(path)
        base = os.path.splitext(os.path.basename(path))[0]
        default_out = os.path.join(os.path.dirname(path), base + "_还原" + ext)
        self.var_rout.set(default_out)
        self.lbl_rfile.config(text="已选：%s（可直接修改保存路径）" % os.path.basename(path),
                              foreground="#0a7d3e")
        self._status("已选待还原文件：%s" % os.path.basename(path))

    def clear_restore_file(self):
        self.var_rfile.set("")
        self.var_rout.set("")
        self.lbl_rfile.config(text="拖入 Word / Excel 脱敏文件，或点“选择文件…”；输出路径可自行修改",
                              foreground="#666")

    def pick_restore_file(self):
        path = filedialog.askopenfilename(
            title="选择要还原的脱敏文件",
            filetypes=[("Word / Excel", "*.docx *.xlsx *.xlsm"),
                       ("文本", "*.txt *.md *.csv"), ("所有文件", "*.*")])
        if path:
            self._set_restore_file(path)

    def pick_restore_out(self):
        src = self.var_rfile.get().strip()
        ext = C.output_ext(src) if src else ".docx"
        init = self.var_rout.get().strip() or ""
        path = filedialog.asksaveasfilename(
            title="选择还原文档保存路径",
            defaultextension=ext,
            initialdir=os.path.dirname(init) if init else (os.path.dirname(src) if src else ""),
            initialfile=os.path.basename(init) if init else "", 
            filetypes=[("对应格式", "*" + ext), ("所有文件", "*.*")])
        if path:
            if src and not os.path.splitext(path)[1]:
                path += ext
            self.var_rout.set(path)

    def restore_file(self):
        if not self.mapping:
            messagebox.showinfo("提示", "请先在上方选择或载入映射表。")
            return
        src = self.var_rfile.get().strip().strip('"')
        if not src:
            messagebox.showinfo("提示", "请先选择或拖入要还原的脱敏文档。")
            return
        if not os.path.isfile(src):
            messagebox.showerror("文件不存在", "找不到待还原文件：\n%s" % src)
            return
        dst = self.var_rout.get().strip().strip('"')
        ext = C.output_ext(src)
        if not dst:
            base = os.path.splitext(os.path.basename(src))[0]
            dst = os.path.join(os.path.dirname(src), base + "_还原" + ext)
            self.var_rout.set(dst)
        if not os.path.splitext(dst)[1]:
            dst += ext
            self.var_rout.set(dst)

        if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(src)):
            messagebox.showerror("已阻止覆盖", "不能覆盖脱敏源文件，请换一个“_还原”文件名或路径。")
            return
        out_dir = os.path.dirname(os.path.abspath(dst))
        try:
            os.makedirs(out_dir, exist_ok=True)
        except Exception as e:
            messagebox.showerror("保存路径不可用", str(e))
            return

        self.config(cursor="watch")
        self.update()
        try:
            C.replace_any(src, dst, C.make_restorer(self.mapping).apply,
                          progress=self._status)
            residual_detail = []
            residual_locs = {}
            try:
                restored_text = C.read_any(dst)
                residual_detail = C.find_unrestored_detail(restored_text, self.mapping)
                if residual_detail and dst.lower().endswith((".xlsx", ".xlsm")):
                    residual_locs = C.find_unrestored_locations(
                        dst, self.mapping, detail=residual_detail)
            except Exception:
                pass
        except Exception as e:
            self.config(cursor="")
            messagebox.showerror("失败", str(e))
            return
        self.config(cursor="")
        self._status("已还原并保存：%s" % dst)
        residual_n = len(residual_detail)
        C.append_log("restore_file", output=os.path.basename(dst), residual=residual_n)
        if residual_detail:
            total = sum(h["count"] for h in residual_detail)
            lines = ["还原文档已保存：", dst, "",
                     "检测到 %d 个化名可能未还原（共 %d 处），请按下面位置核对："
                     % (len(residual_detail), total), ""]
            for i, h in enumerate(residual_detail[:25], 1):
                lines.append("%d. 化名「%s」 ← 原词「%s」，残留 %d 处"
                             % (i, h["pseudo"], h["original"], h["count"]))
                loclist = residual_locs.get(h["pseudo"], [])
                if loclist:
                    for loc, sn in loclist[:8]:
                        lines.append("   · %s：%s" % (loc, sn))
                    if len(loclist) >= 8:
                        lines.append("   · …其余位置省略")
                else:
                    for sn in h.get("snippets", [])[:2]:
                        lines.append("   · 片段：%s" % sn)
            if len(residual_detail) > 25:
                lines.append("…另有 %d 个化名" % (len(residual_detail) - 25))
            messagebox.showwarning("完成，但有残留", "\n".join(lines))
        else:
            messagebox.showinfo("完成", "还原文档已保存：\n%s" % dst)

    # ---------------- 词表操作 ----------------
    def save_wl(self):
        d = self.collect_wl_from_ui()
        try:
            C.save_wordlist(d)
            total = sum(len(v) for v in d.values())
            self._status("词表已保存，共 %d 个词。" % total)
            messagebox.showinfo("已保存", "词表已保存，共 %d 个词。" % total)
        except Exception as e:
            messagebox.showerror("保存失败", str(e))

    def reload_wl(self):
        self.wordlist = C.load_wordlist()
        self.refresh_wl_texts()
        self._status("词表已重新载入。")

    def export_wl(self):
        self.collect_wl_from_ui()
        path = filedialog.asksaveasfilename(
            title="导出词表", defaultextension=".json",
            initialfile="我的词表_导出.json", filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            C.export_wordlist(path, self.wordlist)
            messagebox.showwarning(
                "已导出", "词表（含真实人名）已导出：\n%s\n请妥善保管，不要随脱敏文档外发。" % path)
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def import_wl(self):
        path = filedialog.askopenfilename(title="选择要导入的词表 JSON",
                                          filetypes=[("JSON", "*.json"), ("所有文件", "*.*")])
        if not path:
            return
        try:
            incoming = C.read_wordlist_file(path)
        except Exception as e:
            messagebox.showerror("导入失败", str(e))
            return
        ans = messagebox.askyesnocancel(
            "导入方式",
            "读到 %d 个词。\n\n【是】合并去重（保留现有词）\n【否】覆盖现有词表\n【取消】"
            % sum(len(v) for v in incoming.values()))
        if ans is None:
            return
        self.collect_wl_from_ui()
        mode = "merge" if ans else "replace"
        self.wordlist = C.merge_wordlist(self.wordlist, incoming, mode)
        C.save_wordlist(self.wordlist)
        self.refresh_wl_texts()
        self._status("词表已%s，共 %d 个词。"
                     % ("合并" if ans else "覆盖", sum(len(v) for v in self.wordlist.values())))

    def manage_pseudo(self):
        PseudoManagerDialog(self, self.db)

    # ---------------- 换机迁移 ----------------
    def export_migration(self):
        pw = simpledialog.askstring("设置迁移密码", "为迁移包设置一个密码（换电脑恢复时需要）：",
                                    show="*", parent=self)
        if not pw:
            return
        pw2 = simpledialog.askstring("确认密码", "再输入一次：", show="*", parent=self)
        if pw != pw2:
            messagebox.showerror("不一致", "两次密码不一致，已取消。")
            return
        try:
            keys = {}
            skipped = 0
            for p, _mt, _sz in C.list_archived_keys():
                try:
                    data = C.load_secret_json(p)
                    keys[os.path.basename(p)] = data
                except Exception:
                    skipped += 1
            bundle = {
                "app": APP_NAME, "version": VERSION,
                "created": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "wordlist": self.collect_wl_from_ui(),
                "pseudo_db": self.db.data,
                "keys": keys,
            }
            shell = C.password_encrypt(
                json.dumps(bundle, ensure_ascii=False).encode("utf-8"), pw)
            default = "脱敏助手迁移包_%s.enc.json" % datetime.datetime.now().strftime("%Y%m%d_%H%M")
            path = filedialog.asksaveasfilename(
                title="保存迁移包", defaultextension=".json", initialfile=default,
                filetypes=[("加密迁移包", "*.json")])
            if not path:
                return
            with open(path, "w", encoding="utf-8") as f:
                json.dump(shell, f, ensure_ascii=False, indent=2)
            C.append_log("export_migration", keys=len(keys), skipped=skipped)
            messagebox.showinfo(
                "导出成功",
                "迁移包：\n%s\n\n含词表、固定化名库和 %d 份映射表。\n"
                "请用 U 盘等安全方式转移，密码不要和文件放在一起。%s"
                % (path, len(keys), ("\n有 %d 份密码加密的映射表未能导出。" % skipped) if skipped else ""))
        except Exception as e:
            messagebox.showerror("导出失败", str(e))

    def import_migration(self):
        path = filedialog.askopenfilename(title="选择迁移包",
                                          filetypes=[("加密迁移包", "*.json"), ("所有文件", "*.*")])
        if not path:
            return
        pw = simpledialog.askstring("迁移密码", "输入迁移包密码：", show="*", parent=self)
        if pw is None:
            return
        try:
            shell = json.load(open(path, "r", encoding="utf-8"))
            raw = C.password_decrypt(shell, pw)
            bundle = json.loads(raw.decode("utf-8"))
        except Exception as e:
            messagebox.showerror("导入失败", str(e))
            return

        try:
            # 词表
            if bundle.get("wordlist") and messagebox.askyesno(
                    "词表", "是否合并迁移包中的词表？（选“否”则不导入词表）"):
                self.collect_wl_from_ui()
                self.wordlist = C.merge_wordlist(self.wordlist, bundle["wordlist"], "merge")
                C.save_wordlist(self.wordlist)
                self.refresh_wl_texts()

            # 固定化名库合并
            pdata = bundle.get("pseudo_db", {})
            n_pseudo = 0
            for cat, kv in pdata.items():
                if not isinstance(kv, dict):
                    continue
                for src, pseudo in kv.items():
                    if not self.db.get(cat, src):
                        self.db.put(cat, src, pseudo)
                        n_pseudo += 1
            self.db.save()

            # 映射表重新以本机 DPAPI 归档
            n_key = 0
            for fn, data in (bundle.get("keys") or {}).items():
                safe_fn = re_sub_unsafe(fn)
                dst = os.path.join(C.KEY_DIR, safe_fn)
                if os.path.exists(dst):
                    dst = C.archive_key_path(fn)
                C.save_secret_json(dst, data)
                n_key += 1
            self.refresh_key_list()
            C.append_log("import_migration", pseudo=n_pseudo, keys=n_key)
            messagebox.showinfo("导入完成",
                                "词表已合并；固定化名新增 %d 条；映射表归档 %d 份。"
                                % (n_pseudo, n_key))
        except Exception as e:
            messagebox.showerror("导入处理失败", str(e))


def re_sub_unsafe(name: str) -> str:
    import re
    return re.sub(r'[\\/:*?"<>|]', "_", name)


def main():
    dump = os.environ.get("TM_DEBUG_DUMP")
    if dump:
        try:
            with open(dump, "w", encoding="utf-8") as f:
                f.write("HAS_DND=%s HAS_DOCX=%s HAS_XLSX=%s python=%s\n"
                        % (HAS_DND, C.HAS_DOCX, C.HAS_XLSX, sys.version))
        except Exception:
            pass
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
