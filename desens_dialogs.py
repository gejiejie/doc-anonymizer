# -*- coding: utf-8 -*-
"""文档脱敏助手 v2.0.0 - 弹窗：扫描确认 / 批量处理 / 固定化名库管理。"""

import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import desens_core as C
import desens_columns as COL

FONT_UI = ("Microsoft YaHei UI", 10)
FONT_SMALL = ("Microsoft YaHei UI", 9)


def block_wheel(combobox):
    """禁止鼠标滚轮在悬浮时改动只读下拉框的值（Windows 下 ttk 的默认行为）。"""
    combobox.bind("<MouseWheel>", lambda e: "break")
    return combobox


def glyph_check(parent, text, variable, **kw):
    """主题无关的勾选框：用 ☑ / ☐ 文字明确显示勾选状态。

    ttk 的 clam 主题自带勾选标记形似 ×，容易被误认为“出错/未选中”。
    """
    st = ttk.Style(parent)
    try:
        st.layout("Glyph.TCheckbutton", [
            ("Checkbutton.padding", {"children": [
                ("Checkbutton.label", {"sticky": "nswe"})], "sticky": "nswe"})])
        st.configure("Glyph.TCheckbutton", font=FONT_UI)
    except Exception:
        pass
    user_cmd = kw.pop("command", None)

    def _text():
        return ("☑ " if variable.get() else "☐ ") + text

    cb = ttk.Checkbutton(parent, text=_text(), variable=variable,
                         style="Glyph.TCheckbutton", cursor="hand2", **kw)

    def _on_toggle():
        if user_cmd:
            try:
                user_cmd()
            except Exception:
                pass
        try:
            cb.configure(text=_text())
        except Exception:
            pass

    cb.configure(command=_on_toggle)
    return cb


# ============================================================
# 扫描确认窗
# ============================================================

class ScanDialog(tk.Toplevel):
    def __init__(self, master, found, text=""):
        super().__init__(master)
        self.title("确认要替换的敏感信息")
        sw, sh = master.winfo_screenwidth(), master.winfo_screenheight()
        w = min(940, int(sw * 0.92))
        h = min(820, int(sh * 0.86))
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 2 - 20)))
        self.minsize(760, 560)
        self.transient(master)
        self.result = None
        self.items = found
        self.text = text

        for info in found.values():
            info["checked"] = (info.get("src") == "dict")

        self.grab_set()

        ttk.Label(
            self,
            text="带 ＊ 的是词表中已确认的词，自动勾上；其余为新识别项，默认不勾。"
                 "点整行勾选/取消，选中一行可在下方看原文上下文。",
            font=FONT_SMALL, foreground="#555", wraplength=max(420, w - 50),
            justify="left").pack(side="top", fill="x", padx=12, pady=(10, 6))

        # 底部按钮
        foot = ttk.Frame(self)
        foot.pack(side="bottom", fill="x", padx=12, pady=(6, 12))
        ttk.Button(foot, text="按词表全部替换（不选其他）",
                   command=self._only_dict).pack(side="left")
        ttk.Button(foot, text="确定，生成脱敏版", command=self._ok).pack(side="right")
        ttk.Button(foot, text="取消", command=self.destroy).pack(side="right", padx=8)

        # 手动添加
        addbar = ttk.Frame(self)
        addbar.pack(side="bottom", fill="x", padx=12, pady=(0, 6))
        ttk.Label(addbar, text="漏掉的自己加：", font=FONT_SMALL).pack(side="left")
        self.ent = ttk.Entry(addbar, font=FONT_UI)
        self.ent.pack(side="left", fill="x", expand=True, padx=6)
        self.ent.bind("<Return>", lambda e: self._manual_add())
        ttk.Label(addbar, text="归为", font=FONT_SMALL).pack(side="left")
        self.cat = ttk.Combobox(
            addbar, width=8, state="readonly",
            values=("自动判断",) + tuple(C.CATEGORIES))
        self.cat.current(0)
        block_wheel(self.cat)
        self.cat.pack(side="left", padx=4)
        ttk.Button(addbar, text="添加", command=self._manual_add).pack(side="left")
        self.lbl_msg = ttk.Label(addbar, text="", font=FONT_SMALL, foreground="#0a7d3e")
        self.lbl_msg.pack(side="left", padx=8)

        # 批量选择行
        bar = ttk.Frame(self)
        bar.pack(side="bottom", fill="x", padx=12, pady=(0, 6))
        ttk.Button(bar, text="全选", command=lambda: self._set_all(True)).pack(side="left")
        ttk.Button(bar, text="全不选", command=lambda: self._set_all(False)).pack(side="left", padx=6)
        ttk.Button(bar, text="只勾出现≥2次", command=self._pick_repeat).pack(side="left")
        self.lbl_cnt = ttk.Label(bar, text="", font=FONT_SMALL, foreground="#0a7d3e")
        self.lbl_cnt.pack(side="right", padx=(0, 10))

        # 搜索 / 筛选
        filt = ttk.Frame(self)
        filt.pack(side="bottom", fill="x", padx=12, pady=(0, 4))
        ttk.Label(filt, text="筛选：", font=FONT_SMALL).pack(side="left")
        self.var_search = tk.StringVar()
        self.var_search.trace_add("write", lambda *a: self._refresh())
        ttk.Entry(filt, textvariable=self.var_search, width=24,
                  font=FONT_UI).pack(side="left")
        self.var_only_dict = tk.BooleanVar(value=False)
        glyph_check(filt, text="只看词表命中＊", variable=self.var_only_dict,
                    command=self._refresh).pack(side="left", padx=10)
        ttk.Label(filt, text="（搜索词、类别或内容）", font=FONT_SMALL,
                  foreground="#999").pack(side="left")

        # 上下文预览
        prev = ttk.Frame(self)
        prev.pack(side="bottom", fill="x", padx=12, pady=(2, 6))
        ttk.Label(prev, text="上下文：", font=FONT_SMALL, foreground="#444").pack(anchor="w")
        self.txt_ctx = tk.Text(prev, height=3, wrap="word", font=FONT_SMALL,
                               relief="solid", borderwidth=1, padx=6, pady=4,
                               background="#fafafa")
        self.txt_ctx.pack(fill="x")
        self.txt_ctx.configure(state="disabled")

        # 列表
        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True, padx=12)
        cols = ("chk", "label", "value", "count")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", height=9)
        self.tree.heading("chk", text="选")
        self.tree.heading("label", text="类别")
        self.tree.heading("value", text="内容")
        self.tree.heading("count", text="次数")
        self.tree.column("chk", width=46, anchor="center", stretch=False)
        self.tree.column("label", width=96, anchor="center", stretch=False)
        self.tree.column("value", width=470, anchor="w")
        self.tree.column("count", width=60, anchor="center", stretch=False)
        self.tree.tag_configure("on", background="#e6f4ea")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        self._refresh()

    def _row_values(self, val):
        info = self.items[val]
        label = info["label"] + ("＊" if info.get("src") == "dict" else "")
        return ("☑" if info["checked"] else "☐", label, val, info["count"])

    def _tags(self, val):
        return ("on",) if self.items[val]["checked"] else ()

    def _visible_order(self):
        kw = self.var_search.get().strip().lower() if hasattr(self, "var_search") else ""
        only_dict = self.var_only_dict.get() if hasattr(self, "var_only_dict") else False
        order = sorted(
            self.items.items(),
            key=lambda kv: (0 if kv[1].get("src") == "dict" else 1,
                            -kv[1]["count"], kv[0]))
        out = []
        for val, info in order:
            if only_dict and info.get("src") != "dict":
                continue
            if kw and kw not in val.lower() and kw not in info["label"]:
                continue
            out.append((val, info))
        return out

    def _refresh(self):
        if not hasattr(self, "tree"):
            return
        sel = self.tree.selection()
        selected = sel[0] if sel else None
        for i in self.tree.get_children():
            self.tree.delete(i)
        for val, _info in self._visible_order():
            self.tree.insert("", "end", iid=val,
                             values=self._row_values(val), tags=self._tags(val))
        if selected and selected in self.tree.get_children():
            self.tree.selection_set(selected)
        self._update_count()

    def _update_count(self):
        n = sum(1 for v in self.items if self.items[v]["checked"])
        nd = sum(1 for v in self.items
                 if self.items[v].get("src") == "dict" and self.items[v]["checked"])
        self.lbl_cnt.config(text="已勾选 %d 条（其中词表命中 %d 条）" % (n, nd))

    def _only_dict(self):
        """一键只按词表命中替换，忽略程序猜测的其它候选。"""
        nd = 0
        for val, info in self.items.items():
            flag = info.get("src") == "dict"
            info["checked"] = flag
            if flag:
                nd += 1
        self._refresh()
        if nd == 0:
            messagebox.showinfo("提示", "当前文档没有命中词表里的词。", parent=self)
            return
        self._ok()

    def _show_context(self, val):
        self.txt_ctx.configure(state="normal")
        self.txt_ctx.delete("1.0", "end")
        snippets = C.find_contexts(self.text, val, limit=3)
        if snippets:
            self.txt_ctx.insert("1.0", "\n".join(snippets))
        else:
            self.txt_ctx.insert("1.0", "（原文中未找到，可能是手动添加的词）")
        self.txt_ctx.configure(state="disabled")

    def _on_select(self, _event=None):
        sel = self.tree.selection()
        if sel and sel[0] in self.items:
            self._show_context(sel[0])

    def _on_click(self, event):
        row = self.tree.identify_row(event.y)
        if not row or row not in self.items:
            return
        info = self.items[row]
        info["checked"] = not info["checked"]
        self.tree.item(row, values=self._row_values(row), tags=self._tags(row))
        self._update_count()
        self._show_context(row)

    def _set_all(self, flag):
        # 批量操作只影响当前筛选可见的行，避免搜索时误改隐藏项
        for val, _ in self._visible_order():
            self.items[val]["checked"] = flag
        self._refresh()

    def _pick_repeat(self):
        for val, info in self.items.items():
            info["checked"] = info["count"] >= 2
        self._refresh()

    def _manual_add(self):
        val = self.ent.get().strip()
        if not val:
            return
        sel = self.cat.get()
        label = C.guess_label(val) if sel in ("", "自动判断") else sel
        cnt = self.text.count(val) if self.text else 1
        if val in self.items:
            info = self.items[val]
            info["label"] = label
            info["checked"] = True
            info["count"] = max(info["count"], cnt, 1)
            info["src"] = "dict"
            try:
                self.tree.delete(val)
            except Exception:
                pass
        else:
            self.items[val] = {"label": label, "count": max(cnt, 1),
                               "checked": True, "src": "dict"}
        # 添加后清空筛选，保证新词可见并置顶
        self.var_search.set("")
        self.var_only_dict.set(False)
        self._refresh()
        self.tree.move(val, "", 0)
        self.tree.selection_set(val)
        self.tree.see(val)
        self._show_context(val)
        self.ent.delete(0, "end")
        self._update_count()
        self.lbl_msg.config(text="已添加：%s（%s）" % (val, label))

    def _ok(self):
        self.result = [(v, self.items[v]["label"])
                       for v in self.items if self.items[v]["checked"]]
        if not self.result:
            if not messagebox.askyesno("提示", "一条都没勾，生成的文本不会有任何改动。确定继续？",
                                      parent=self):
                return
        self.destroy()


# ============================================================
# 批量处理窗
# ============================================================

class BatchDialog(tk.Toplevel):
    def __init__(self, master, input_dir, wordlist, db):
        super().__init__(master)
        self.title("批量脱敏整个文件夹")
        self.geometry("720x520")
        self.minsize(640, 440)
        self.transient(master)
        self.input_dir = input_dir
        self.wordlist = wordlist
        self.db = db
        self.report_path = ""
        self.out_dir = os.path.join(input_dir, "脱敏输出")

        ttk.Label(self, text="只自动替换词表中确认过的词；手机号/身份证等号码可一并自动替换。"
                             "其余新人名、地名不会擅自替换，会写进扫描报告。",
                  font=FONT_SMALL, foreground="#555", wraplength=660,
                  justify="left").pack(anchor="w", padx=14, pady=(12, 8))

        form = ttk.Frame(self)
        form.pack(fill="x", padx=14)
        ttk.Label(form, text="输入文件夹：").grid(row=0, column=0, sticky="w", pady=4)
        self.var_in = tk.StringVar(value=input_dir)
        ttk.Entry(form, textvariable=self.var_in).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(form, text="更换…", command=self._pick_in).grid(row=0, column=2)

        ttk.Label(form, text="输出文件夹：").grid(row=1, column=0, sticky="w", pady=4)
        self.var_out = tk.StringVar(value=self.out_dir)
        ttk.Entry(form, textvariable=self.var_out).grid(row=1, column=1, sticky="ew", padx=6)
        ttk.Button(form, text="选择…", command=self._pick_out).grid(row=1, column=2)
        form.columnconfigure(1, weight=1)

        opt = ttk.Frame(self)
        opt.pack(fill="x", padx=14, pady=8)
        self.var_numbers = tk.BooleanVar(value=True)
        glyph_check(opt, text="同时自动替换手机号、身份证、银行卡等号码",
                    variable=self.var_numbers).pack(anchor="w")
        self.var_recursive = tk.BooleanVar(value=True)
        glyph_check(opt, text="包含子文件夹", variable=self.var_recursive,
                    command=self._count_files).pack(anchor="w")
        self.lbl_count = ttk.Label(opt, text="", font=FONT_SMALL, foreground="#666")
        self.lbl_count.pack(anchor="w", pady=(4, 0))

        self.pb = ttk.Progressbar(self, mode="determinate")
        self.pb.pack(fill="x", padx=14, pady=(6, 2))
        self.lbl_prog = ttk.Label(self, text="等待开始", font=FONT_SMALL, foreground="#444")
        self.lbl_prog.pack(anchor="w", padx=14)

        self.txt_log = tk.Text(self, height=10, wrap="word", font=FONT_SMALL,
                               relief="solid", borderwidth=1, padx=6, pady=4)
        self.txt_log.pack(fill="both", expand=True, padx=14, pady=8)

        foot = ttk.Frame(self)
        foot.pack(fill="x", padx=14, pady=(0, 12))
        self.btn_start = ttk.Button(foot, text="开始批量脱敏", command=self._start)
        self.btn_start.pack(side="left")
        ttk.Button(foot, text="打开输出文件夹", command=self._open_out).pack(side="left", padx=8)
        self.btn_report = ttk.Button(foot, text="打开扫描报告", command=self._open_report,
                                     state="disabled")
        self.btn_report.pack(side="left")
        ttk.Button(foot, text="关闭", command=self.destroy).pack(side="right")

        self._count_files()

    def _supported(self, path):
        low = path.lower()
        return low.endswith((".docx", ".xlsx", ".xlsm", ".txt", ".csv", ".md")) \
            and not os.path.basename(path).startswith("~$") \
            and "_脱敏" not in os.path.basename(path)

    def _collect(self):
        root = self.var_in.get()
        files = []
        if self.var_recursive.get():
            for dp, _dn, fns in os.walk(root):
                if os.path.abspath(self.var_out.get()).startswith(os.path.abspath(dp)):
                    continue
                for fn in fns:
                    p = os.path.join(dp, fn)
                    if self._supported(p):
                        files.append(p)
        else:
            for fn in os.listdir(root):
                p = os.path.join(root, fn)
                if os.path.isfile(p) and self._supported(p):
                    files.append(p)
        return sorted(files)

    def _count_files(self):
        try:
            files = self._collect()
            self.lbl_count.config(text="找到 %d 个可处理文件（docx/xlsx/txt/csv）" % len(files))
        except Exception:
            self.lbl_count.config(text="无法读取该文件夹")

    def _pick_in(self):
        d = filedialog.askdirectory(title="选择要批量脱敏的文件夹", initialdir=self.var_in.get())
        if d:
            self.var_in.set(d)
            self.var_out.set(os.path.join(d, "脱敏输出"))
            self._count_files()

    def _pick_out(self):
        d = filedialog.askdirectory(title="选择输出文件夹", initialdir=self.var_out.get())
        if d:
            self.var_out.set(d)

    def _log(self, s):
        self.txt_log.insert("end", s + "\n")
        self.txt_log.see("end")

    def _start(self):
        files = self._collect()
        if not files:
            messagebox.showinfo("提示", "该文件夹里没有可处理的文件。", parent=self)
            return
        if not messagebox.askyesno(
                "确认", "将处理 %d 个文件，脱敏结果输出到：\n%s\n\n"
                       "映射表会加密归档到“映射表_勿发”文件夹。继续？"
                % (len(files), self.var_out.get()), parent=self):
            return
        self.btn_start.config(state="disabled")
        self.pb.config(maximum=len(files), value=0)
        t = threading.Thread(target=self._worker, args=(files,), daemon=True)
        t.start()

    def _worker(self, files):
        def progress(i, total, name):
            self.after(0, lambda: (
                self.pb.config(value=i),
                self.lbl_prog.config(text="(%d/%d) %s" % (i, total, name)),
                self._log("处理：%s" % name)))

        try:
            report, rp, stats = C.batch_process(
                files, self.var_out.get(), self.wordlist, self.db,
                replace_numbers=self.var_numbers.get(), progress=progress)
            self.report_path = rp
            self.after(0, lambda: self._done(stats, rp))
        except Exception as e:
            self.after(0, lambda: self._fail(e))

    def _done(self, stats, rp):
        self.lbl_prog.config(
            text="完成：生成 %d 个脱敏文件，替换 %d 个词条；跳过 %d 个。"
                 % (stats["changed_files"], stats["replacements"], len(stats["skipped"])))
        self._log("\n完成。报告：%s" % rp)
        if stats["skipped"]:
            for n, why in stats["skipped"][:20]:
                self._log("跳过 %s：%s" % (n, why))
        self.btn_start.config(state="normal")
        if rp:
            self.btn_report.config(state="normal")
        messagebox.showinfo("批量完成",
                            "生成 %d 个脱敏文件，替换 %d 个词条。\n详细清单见扫描报告。"
                            % (stats["changed_files"], stats["replacements"]), parent=self)

    def _fail(self, e):
        self.btn_start.config(state="normal")
        self.lbl_prog.config(text="批量处理出错")
        self._log("错误：%s" % e)
        messagebox.showerror("批量处理失败", str(e), parent=self)

    def _open_out(self):
        d = self.var_out.get()
        if os.path.isdir(d):
            os.startfile(d)
        else:
            messagebox.showinfo("提示", "输出文件夹还没生成。", parent=self)

    def _open_report(self):
        if self.report_path and os.path.exists(self.report_path):
            os.startfile(self.report_path)


# ============================================================
# 固定化名库管理
# ============================================================

class PseudoManagerDialog(tk.Toplevel):
    def __init__(self, master, db: C.PseudoDB):
        super().__init__(master)
        self.title("固定化名库（同一人跨文档使用同一化名）")
        self.geometry("640x520")
        self.minsize(560, 420)
        self.transient(master)
        self.db = db

        ttk.Label(self, text="这里保存词表人员/地名/机构对应的固定化名，已加密。"
                             "删除某条后，下次脱敏会重新分配化名；不影响已生成的映射表。",
                  font=FONT_SMALL, foreground="#555", wraplength=600,
                  justify="left").pack(anchor="w", padx=12, pady=(10, 6))

        top = ttk.Frame(self)
        top.pack(fill="x", padx=12)
        ttk.Label(top, text="类别：", font=FONT_SMALL).pack(side="left")
        self.var_cat = tk.StringVar()
        cats = [c for c in C.CATEGORIES if db.items(c)] or C.CATEGORIES
        self.cb = ttk.Combobox(top, width=10, state="readonly", values=cats,
                               textvariable=self.var_cat)
        block_wheel(self.cb)
        self.cb.current(0)
        self.cb.pack(side="left")
        self.cb.bind("<<ComboboxSelected>>", lambda e: self._refresh())
        ttk.Button(top, text="删除选中", command=self._delete).pack(side="left", padx=10)
        self.lbl_n = ttk.Label(top, text="", font=FONT_SMALL, foreground="#666")
        self.lbl_n.pack(side="left")

        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True, padx=12, pady=8)
        self.tree = ttk.Treeview(wrap, columns=("src", "pseudo"), show="headings")
        self.tree.heading("src", text="原文")
        self.tree.heading("pseudo", text="固定化名")
        self.tree.column("src", width=300, anchor="w")
        self.tree.column("pseudo", width=240, anchor="w")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        ttk.Button(self, text="关闭", command=self.destroy).pack(side="right", padx=12, pady=(0, 12))
        self._refresh()

    def _refresh(self):
        for i in self.tree.get_children():
            self.tree.delete(i)
        cat = self.var_cat.get()
        items = self.db.items(cat)
        for src, pseudo in items:
            self.tree.insert("", "end", iid=src, values=(src, pseudo))
        self.lbl_n.config(text="共 %d 条" % len(items))

    def _delete(self):
        sel = self.tree.selection()
        if not sel:
            return
        if not messagebox.askyesno("确认", "删除选中的 %d 条固定化名？" % len(sel), parent=self):
            return
        cat = self.var_cat.get()
        for src in sel:
            self.db.delete(cat, src)
        self._refresh()


# ============================================================
# Excel 列规则配置窗
# ============================================================

class ColumnDialog(tk.Toplevel):
    """按列确认脱敏方式。profiles 为 desens_columns.analyze_workbook 结果，
    会被原地修改；确认后主程序直接读取。"""

    def __init__(self, master, profiles: dict, store: "COL.ColumnRuleStore",
                 source_name: str = ""):
        super().__init__(master)
        self.title("按列脱敏：确认每一列怎么处理")
        sw, sh = master.winfo_screenwidth(), master.winfo_screenheight()
        w = min(980, int(sw * 0.94))
        h = min(760, int(sh * 0.88))
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2),
                                       max(0, (sh - h) // 2 - 20)))
        self.minsize(820, 600)
        self.transient(master)
        self.grab_set()

        self.profiles = profiles
        self.store = store
        self.source_name = source_name
        self.sheets = list(profiles.keys())
        self.cur_sheet = self.sheets[0]
        self.result = None
        self._loading = False

        ttk.Label(
            self,
            text="已按表头和内容格式识别各列。整列替换适用于姓名、证件、电话、住址等短字段，"
                 "同一人在不同列会用同一化名；服务记录等长文本列默认“不处理”，可手动改为“内容扫描”。"
                 "想启用/停用某列，点该行任意位置即可切换 ☑/☐，选中后可在下方改类别和方式。",
            font=FONT_SMALL, foreground="#555", wraplength=w - 50,
            justify="left").pack(anchor="w", padx=12, pady=(10, 6))

        # 工作表切换 + 模板提示
        top = ttk.Frame(self)
        top.pack(fill="x", padx=12)
        ttk.Label(top, text="工作表：", font=FONT_SMALL).pack(side="left")
        self.var_sheet = tk.StringVar(value=self.cur_sheet)
        self.cb_sheet = block_wheel(ttk.Combobox(
            top, width=18, state="readonly", values=self.sheets,
            textvariable=self.var_sheet))
        if len(self.sheets) > 1:
            self.cb_sheet.pack(side="left")
            self.cb_sheet.bind("<<ComboboxSelected>>", self._on_sheet_change)
        else:
            self.cb_sheet.pack_forget()
        self.lbl_tpl = ttk.Label(top, text="", font=FONT_SMALL, foreground="#0a4b8c")
        self.lbl_tpl.pack(side="left", padx=12)

        # 列表
        wrap = ttk.Frame(self)
        wrap.pack(fill="both", expand=True, padx=12, pady=(8, 4))
        cols = ("on", "idx", "header", "label", "mode", "hint")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", height=14)
        self.tree.heading("on", text="勾选替换")
        self.tree.heading("idx", text="列")
        self.tree.heading("header", text="表头")
        self.tree.heading("label", text="识别类别")
        self.tree.heading("mode", text="方式")
        self.tree.heading("hint", text="数据情况")
        self.tree.column("on", width=72, anchor="center", stretch=False)
        self.tree.column("idx", width=52, anchor="center", stretch=False)
        self.tree.column("header", width=210, anchor="w")
        self.tree.column("label", width=110, anchor="center", stretch=False)
        self.tree.column("mode", width=96, anchor="center", stretch=False)
        self.tree.column("hint", width=300, anchor="w")
        self.tree.tag_configure("on", background="#e6f4ea")
        self.tree.tag_configure("scan", background="#fff6e0")
        self.tree.tag_configure("off", foreground="#999")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        # 选中列编辑
        edit = ttk.LabelFrame(self, text="选中列的设置", padding=8)
        edit.pack(fill="x", padx=12, pady=4)
        ttk.Label(edit, text="类别：", font=FONT_SMALL).grid(row=0, column=0, sticky="w")
        self.var_label = tk.StringVar()
        self.cb_label = block_wheel(ttk.Combobox(edit, width=14, state="readonly",
                                     values=COL.UI_LABELS, textvariable=self.var_label))
        self.cb_label.grid(row=0, column=1, padx=(0, 14))
        self.cb_label.bind("<<ComboboxSelected>>", self._on_label_change)

        ttk.Label(edit, text="方式：", font=FONT_SMALL).grid(row=0, column=2, sticky="w")
        self.var_mode = tk.StringVar()
        self.cb_mode = block_wheel(ttk.Combobox(
            edit, width=14, state="readonly",
            values=[COL.MODE_TEXT[COL.MODE_COLUMN],
                    COL.MODE_TEXT[COL.MODE_SCAN],
                    COL.MODE_TEXT[COL.MODE_SKIP]],
            textvariable=self.var_mode))
        self.cb_mode.grid(row=0, column=3, padx=(0, 14))
        self.cb_mode.bind("<<ComboboxSelected>>", self._on_mode_change)
        self.lbl_sel = ttk.Label(edit, text="", font=FONT_SMALL, foreground="#666")
        self.lbl_sel.grid(row=0, column=4, sticky="w")
        edit.columnconfigure(4, weight=1)

        # 批量按钮 + 规则导入导出
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=12, pady=(4, 2))
        ttk.Button(bar, text="只处理高敏感列", command=self._pick_sensitive).pack(side="left")
        ttk.Button(bar, text="全部不处理", command=self._pick_none).pack(side="left", padx=6)
        ttk.Button(bar, text="导入列规则…", command=self._import_rules).pack(side="right")
        ttk.Button(bar, text="导出列规则…", command=self._export_rules).pack(side="right", padx=6)

        # 记忆选项
        mem = ttk.Frame(self)
        mem.pack(fill="x", padx=12, pady=(2, 4))
        self.var_remember_headers = tk.BooleanVar(value=True)
        self.var_remember_template = tk.BooleanVar(value=True)
        glyph_check(mem, text="记住我调整过的同名列（其他表格遇到同名表头自动套用）",
                    variable=self.var_remember_headers).pack(anchor="w")
        glyph_check(mem, text="按本套表的工作表和列位置保存模板（表头缺失/合并时兜底）",
                    variable=self.var_remember_template).pack(anchor="w")

        # 底部
        foot = ttk.Frame(self)
        foot.pack(side="bottom", fill="x", padx=12, pady=(6, 12))
        ttk.Button(foot, text="改用全文逐条扫描",
                   command=self._use_fulltext).pack(side="left")
        ttk.Button(foot, text="取消", command=self.destroy).pack(side="right")
        ttk.Button(foot, text="确定，生成脱敏版", style="Accent.TButton",
                   command=self._ok).pack(side="right", padx=8)

        self._refresh()

    # ---------- 数据与刷新 ----------
    def _prof(self):
        return self.profiles[self.cur_sheet]

    def _columns(self):
        return self._prof()["columns"]

    def _refresh(self, select_idx=None):
        self._loading = True
        for i in self.tree.get_children():
            self.tree.delete(i)

        prof = self._prof()
        for col in prof["columns"]:
            mode = col["mode"]
            on = "☑" if mode in (COL.MODE_COLUMN, COL.MODE_SCAN) else "☐"
            tags = ("on",) if mode == COL.MODE_COLUMN else \
                   ("scan",) if mode == COL.MODE_SCAN else ("off",)
            header = col["header"] or "（空/合并列）"
            self.tree.insert(
                "", "end", iid=str(col["index"]),
                values=(on, "C%d" % col["index"], header, col["label"],
                        COL.MODE_TEXT.get(mode, mode), col["hint"]),
                tags=tags)

        tpl = prof.get("template")
        if tpl:
            self.lbl_tpl.config(
                text="已匹配保存的模板：%s（相似度 %.0f%%）"
                     % (tpl.get("name") or "", tpl.get("score", 0) * 100))
        else:
            self.lbl_tpl.config(text="新表头结构，确认后可保存为模板")

        if select_idx is not None and str(select_idx) in self.tree.get_children():
            self.tree.selection_set(str(select_idx))
        self._loading = False
        self._sync_editor()

    def _selected_col(self):
        sel = self.tree.selection()
        if not sel:
            return None
        idx = int(sel[0])
        for col in self._columns():
            if col["index"] == idx:
                return col
        return None

    def _sync_editor(self):
        col = self._selected_col()
        if not col:
            self.var_label.set("")
            self.var_mode.set("")
            self.lbl_sel.config(text="（选中一行后可调整类别和方式）")
            return
        self.var_label.set(col["label"])
        self.var_mode.set(COL.MODE_TEXT.get(col["mode"], col["mode"]))
        self.lbl_sel.config(
            text="%s ｜ 非空 %d 个单元格%s"
                 % (col["header"] or "（空表头）", col["nonempty"],
                    " ｜ 规则来源：%s" % {"header": "同名列记忆",
                                         "position": "模板位置",
                                         "content": "内容格式核验",
                                         "builtin": "自动识别"}.get(col.get("rule_from"), "")))

    def _update_row(self, col):
        iid = str(col["index"])
        if iid not in self.tree.get_children():
            return
        on = "☑" if col["mode"] in (COL.MODE_COLUMN, COL.MODE_SCAN) else "☐"
        tags = ("on",) if col["mode"] == COL.MODE_COLUMN else \
               ("scan",) if col["mode"] == COL.MODE_SCAN else ("off",)
        self.tree.item(
            iid,
            values=(on, "C%d" % col["index"], col["header"] or "（空/合并列）",
                    col["label"], COL.MODE_TEXT.get(col["mode"], col["mode"]),
                    col["hint"]),
            tags=tags)

    # ---------- 事件 ----------
    def _on_sheet_change(self, _e=None):
        self.cur_sheet = self.var_sheet.get()
        self._refresh()

    def _on_tree_click(self, event):
        # 整行任意位置点击都可切换勾选（不只限第一列小框）
        row = self.tree.identify_row(event.y)
        if not row:
            return
        idx = int(row)
        col = next((c for c in self._columns() if c["index"] == idx), None)
        if not col:
            return
        if col["mode"] == COL.MODE_SKIP:
            # 用户显式勾选：长文本/枚举默认不处理时，勾选即按整列替换
            col["mode"] = COL.MODE_COLUMN
        else:
            col["mode"] = COL.MODE_SKIP
        col["dirty"] = True
        self._update_row(col)
        self.tree.selection_set(row)
        self.tree.focus(row)
        self._sync_editor()
        return "break"

    def _on_select(self, _e=None):
        if not self._loading:
            self._sync_editor()

    def _on_label_change(self, _e=None):
        col = self._selected_col()
        if not col or self._loading:
            return
        col["label"] = self.var_label.get()
        # 改类别时给出推荐方式，但用户仍可在方式下拉里再改
        col["mode"] = COL.default_mode(col["label"])
        col["dirty"] = True
        self._update_row(col)
        self._sync_editor()

    def _on_mode_change(self, _e=None):
        col = self._selected_col()
        if not col or self._loading:
            return
        text = self.var_mode.get()
        mode = {v: k for k, v in COL.MODE_TEXT.items()}.get(text)
        if mode:
            col["mode"] = mode
            col["dirty"] = True
            self._update_row(col)

    def _pick_sensitive(self):
        for col in self._columns():
            if col["label"] in COL.DEFAULT_COLUMN_LABELS:
                col["mode"] = COL.MODE_COLUMN
                col["dirty"] = True
            elif col["mode"] == COL.MODE_COLUMN and \
                    col["label"] not in COL.DEFAULT_COLUMN_LABELS:
                col["mode"] = COL.MODE_SKIP
        self._refresh()

    def _pick_none(self):
        for col in self._columns():
            col["mode"] = COL.MODE_SKIP
            col["dirty"] = True
        self._refresh()

    def _export_rules(self):
        path = filedialog.asksaveasfilename(
            title="导出 Excel 列规则", defaultextension=".json",
            initialfile="Excel列规则.json",
            filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            self.store.export_to(path)
            messagebox.showinfo("已导出", "列规则（仅表头与处理方式，不含人员数据）：\n%s" % path,
                                parent=self)
        except Exception as e:
            messagebox.showerror("导出失败", str(e), parent=self)

    def _import_rules(self):
        path = filedialog.askopenfilename(
            title="导入 Excel 列规则", filetypes=[("JSON", "*.json"), ("所有文件", "*.*")])
        if not path:
            return
        if not messagebox.askyesno("导入", "导入后将按规则重新匹配当前各表，继续？", parent=self):
            return
        try:
            n = self.store.import_from(path, "merge")
            for prof in self.profiles.values():
                self.store.apply(prof)
            self._refresh()
            messagebox.showinfo("导入完成", "已合并 %d 条规则。" % n, parent=self)
        except Exception as e:
            messagebox.showerror("导入失败", str(e), parent=self)

    def _use_fulltext(self):
        if not messagebox.askyesno(
                "改用全文扫描",
                "将放弃按列配置，改为把表格内容拼接后逐条扫描确认。\n"
                "几百行人名时需要较多勾选操作，确定？", parent=self):
            return
        self.result = {"action": "fulltext"}
        self.destroy()

    def _ok(self):
        active = 0
        long_as_column = []
        for sheet, prof in self.profiles.items():
            for col in prof["columns"]:
                if col["mode"] in (COL.MODE_COLUMN, COL.MODE_SCAN) and col["nonempty"]:
                    active += 1
                if col["mode"] == COL.MODE_COLUMN and col["label"] == "长文本":
                    long_as_column.append("%s!%s" % (sheet, col["header"] or col["index"]))

        if active == 0:
            if not messagebox.askyesno(
                    "没有处理列", "当前没有任何列会被替换，生成的文件不会有改动。仍要继续？",
                    parent=self):
                return

        if long_as_column and not messagebox.askyesno(
                "长文本整列替换提醒",
                "以下长文本列被设为“整列替换”，每个单元格会整体换成占位符，"
                "服务记录内容将丢失、无法再让 AI 分析：\n\n%s\n\n"
                "建议改为“内容扫描”或“不处理”。仍要整列替换？"
                % "\n".join(long_as_column[:8]), parent=self):
            return

        self.result = {
            "action": "columns",
            "remember_headers": self.var_remember_headers.get(),
            "remember_template": self.var_remember_template.get(),
        }
        self.destroy()
