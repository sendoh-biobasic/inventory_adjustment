"""
库存扫码管理程序 v4
- 当前库存(U) 和 预览 只在成功弹窗点「确定」后才更新
- 预览格式: U: 48  ->  48 +1 = 49
- 所有弹窗用自定义 Toplevel，不冻结主循环
- Excel 读写在后台线程，UI 不卡顿
- template 数据预加载到内存，查询瞬间返回
"""

import tkinter as tk
from tkinter import ttk, filedialog
from openpyxl import load_workbook
from datetime import datetime
import os, json, threading

CONFIG_FILE    = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".inventory_config.json")
TEMPLATE_SHEET = "template"
DETAIL_SHEET   = "Detail(Do not delete)"

COL_SAP_ID = 2;  COL_H = 8;  COL_K = 11;  COL_U = 21
DET_SAP_CODE = 1; DET_H = 2; DET_K = 3; DET_QTY = 4; DET_DATETIME = 5
HEADER_ROW = 1

BLUE  = "#1A73E8"; RED   = "#D93025"; GREEN = "#188038"
GRAY  = "#5F6368"; BG    = "#F0F4F8"; CARD  = "#FFFFFF"
BORDER= "#DADCE0"; AMBER = "#F29900"


def load_config():
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def save_config(cfg):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _popup(parent, title, message, kind="info", on_yes=None, on_no=None):
    win = tk.Toplevel(parent)
    win.title(title)
    win.resizable(False, False)
    win.grab_set()
    win.configure(bg=CARD)

    icons = {"info": "✅", "confirm": "❓", "error": "⚠️"}
    icon = icons.get(kind, "ℹ️")
    title_color = RED if kind == "error" else "#202124"

    tk.Label(win, text=icon + "  " + title, bg=CARD,
             font=("Microsoft YaHei", 12, "bold"), fg=title_color,
             pady=14).pack()

    tk.Label(win, text=message, bg=CARD,
             font=("Microsoft YaHei", 10), fg="#202124",
             wraplength=320, justify="left", padx=20, pady=8).pack()

    btn_row = tk.Frame(win, bg=CARD, pady=14)
    btn_row.pack()

    def _yes():
        win.destroy()
        if on_yes:
            on_yes()

    def _no():
        win.destroy()
        if on_no:
            on_no()

    if kind == "confirm":
        tk.Button(btn_row, text="✅ 确认", command=_yes,
                  bg=BLUE, fg="white", bd=0,
                  font=("Microsoft YaHei", 10, "bold"),
                  padx=20, pady=6, cursor="hand2").pack(side="left", padx=(0, 12))
        tk.Button(btn_row, text="✕ 取消", command=_no,
                  bg="#E8EAED", fg=GRAY, bd=0,
                  font=("Microsoft YaHei", 10),
                  padx=20, pady=6, cursor="hand2").pack(side="left")
    else:
        tk.Button(btn_row, text="确定", command=_yes,
                  bg=BLUE, fg="white", bd=0,
                  font=("Microsoft YaHei", 10, "bold"),
                  padx=28, pady=6, cursor="hand2").pack()

    # auto-size then center over parent
    win.update_idletasks()
    ww = win.winfo_reqwidth()
    wh = win.winfo_reqheight()
    parent.update_idletasks()
    px = parent.winfo_rootx() + parent.winfo_width()  // 2 - ww // 2
    py = parent.winfo_rooty() + parent.winfo_height() // 2 - wh // 2
    win.geometry("%dx%d+%d+%d" % (ww, wh, px, py))


class InventoryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("库存扫码管理系统")
        self.geometry("860x720")
        self.resizable(True, True)
        self.configure(bg=BG)

        self.mode         = tk.StringVar(value="add")
        self.matched_row  = None
        self.matched_data = {}
        self.excel_path   = tk.StringVar()
        self._cache       = {}
        self._cache_path  = ""
        self._busy        = False

        cfg   = load_config()
        saved = cfg.get("excel_path", "")
        if saved and os.path.exists(saved):
            self.excel_path.set(saved)

        self._build_ui()
        self._refresh_file_status()
        if self.excel_path.get():
            self._preload_cache()

    def _build_ui(self):
        style = ttk.Style(self)
        style.theme_use("clam")

        # 标题
        top = tk.Frame(self, bg=BG, pady=14)
        top.pack(fill="x", padx=24)
        tk.Label(top, text="📦 库存扫码管理", bg=BG,
                 font=("Microsoft YaHei", 18, "bold"), fg="#202124").pack(side="left")

        # 文件选择
        fc = tk.Frame(self, bg=CARD, bd=0,
                      highlightbackground=BORDER, highlightthickness=1, padx=20, pady=14)
        fc.pack(fill="x", padx=24, pady=(0, 10))

        tr = tk.Frame(fc, bg=CARD); tr.pack(fill="x")
        tk.Label(tr, text="📂 Excel 数据文件", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(side="left")
        self.file_badge = tk.Label(tr, text="", bg=CARD, font=("Microsoft YaHei", 9, "bold"))
        self.file_badge.pack(side="left", padx=(10, 0))

        pr = tk.Frame(fc, bg=CARD); pr.pack(fill="x", pady=(8, 0))
        pc = tk.Frame(pr, bg="#F8F9FA", bd=1,
                      highlightbackground=BORDER, highlightthickness=1)
        pc.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.path_entry = tk.Entry(pc, textvariable=self.excel_path,
                                   font=("Consolas", 9), bg="#F8F9FA", fg="#202124",
                                   bd=0, state="readonly", readonlybackground="#F8F9FA")
        self.path_entry.pack(fill="x", ipady=6, padx=6)

        bg2 = tk.Frame(pr, bg=CARD); bg2.pack(side="left")
        tk.Button(bg2, text="🗂 浏览...", command=self._browse_file,
                  bg=BLUE, fg="white", bd=0, font=("Microsoft YaHei", 9, "bold"),
                  padx=12, pady=6, cursor="hand2",
                  activebackground="#1557B0", activeforeground="white").pack(side="left", padx=(0, 6))
        tk.Button(bg2, text="✕", command=self._clear_file,
                  bg="#E8EAED", fg=GRAY, bd=0, font=("Microsoft YaHei", 9),
                  padx=8, pady=6, cursor="hand2").pack(side="left")

        self.file_info_var = tk.StringVar(value="尚未选择文件")
        tk.Label(fc, textvariable=self.file_info_var,
                 bg=CARD, font=("Microsoft YaHei", 8), fg=GRAY).pack(anchor="w", pady=(4, 0))

        # 扫码
        sc = tk.Frame(self, bg=CARD, bd=0,
                      highlightbackground=BORDER, highlightthickness=1, padx=20, pady=14)
        sc.pack(fill="x", padx=24, pady=(0, 10))
        tk.Label(sc, text="SAP Code 扫码 / 输入", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(anchor="w")
        tk.Label(sc, text="将光标放到输入框，扫码枪扫描或手动输入 SAP Code，然后按 Enter",
                 bg=CARD, font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w", pady=(2, 8))
        er = tk.Frame(sc, bg=CARD); er.pack(fill="x")
        self.sap_var = tk.StringVar()
        self.sap_entry = tk.Entry(er, textvariable=self.sap_var,
                                  font=("Consolas", 14), width=28,
                                  bd=2, relief="groove", fg="#202124")
        self.sap_entry.pack(side="left", ipady=6, padx=(0, 10))
        self.sap_entry.bind("<Return>", lambda e: self._lookup())
        self.sap_entry.focus()
        tk.Button(er, text="🔍 查询", command=self._lookup,
                  bg=BLUE, fg="white", bd=0, font=("Microsoft YaHei", 10, "bold"),
                  padx=18, pady=7, cursor="hand2",
                  activebackground="#1557B0", activeforeground="white").pack(side="left")

        # 物料信息
        ic = tk.Frame(self, bg=CARD, bd=0,
                      highlightbackground=BORDER, highlightthickness=1, padx=20, pady=12)
        ic.pack(fill="x", padx=24, pady=(0, 10))
        tk.Label(ic, text="物料信息", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(anchor="w", pady=(0, 6))
        ff = tk.Frame(ic, bg=CARD); ff.pack(fill="x")

        def field(label, row, col):
            tk.Label(ff, text=label, bg=CARD,
                     font=("Microsoft YaHei", 9), fg=GRAY).grid(
                row=row, column=col*2, sticky="w", padx=(0, 4), pady=2)
            var = tk.StringVar(value="—")
            tk.Label(ff, textvariable=var, bg=CARD,
                     font=("Microsoft YaHei", 10, "bold"), fg="#202124",
                     wraplength=300, justify="left").grid(
                row=row, column=col*2+1, sticky="w", padx=(0, 30), pady=2)
            return var

        self.v_sap  = field("SAP ID:",       0, 0)
        self.v_desc = field("Description:",  1, 0)
        self.v_k    = field("Col-K (单位):", 2, 0)
        self.v_u    = field("当前库存 (U):", 0, 1)
        self.v_row  = field("Excel 行号:",   1, 1)

        # 操作区
        oc = tk.Frame(self, bg=CARD, bd=0,
                      highlightbackground=BORDER, highlightthickness=1, padx=20, pady=12)
        oc.pack(fill="x", padx=24, pady=(0, 10))
        tk.Label(oc, text="操作", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(anchor="w", pady=(0, 6))
        op_row = tk.Frame(oc, bg=CARD); op_row.pack(fill="x")

        bf = tk.Frame(op_row, bg=CARD); bf.pack(side="left", padx=(0, 28))
        tk.Label(bf, text="操作类型:", bg=CARD,
                 font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w")
        mr = tk.Frame(bf, bg=CARD); mr.pack(anchor="w", pady=(4, 0))
        self.add_btn = tk.Button(mr, text="➕ 增加库存",
                                 command=lambda: self._set_mode("add"),
                                 bg=GREEN, fg="white", bd=0,
                                 font=("Microsoft YaHei", 10, "bold"),
                                 padx=14, pady=8, cursor="hand2",
                                 activebackground="#145C2A", activeforeground="white")
        self.add_btn.pack(side="left", padx=(0, 8))
        self.sub_btn = tk.Button(mr, text="➖ 减少库存",
                                 command=lambda: self._set_mode("sub"),
                                 bg="#E8EAED", fg=GRAY, bd=0,
                                 font=("Microsoft YaHei", 10, "bold"),
                                 padx=14, pady=8, cursor="hand2")
        self.sub_btn.pack(side="left")

        qf = tk.Frame(op_row, bg=CARD); qf.pack(side="left", padx=(0, 28))
        tk.Label(qf, text="数量:", bg=CARD,
                 font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w")
        self.qty_var = tk.StringVar(value="1")
        qe = tk.Entry(qf, textvariable=self.qty_var,
                      font=("Microsoft YaHei", 14, "bold"),
                      width=8, bd=2, relief="groove", justify="center", fg="#202124")
        qe.pack(ipady=5, pady=(4, 0))
        qe.bind("<Return>", lambda e: self._submit())

        pf = tk.Frame(op_row, bg=CARD); pf.pack(side="left")
        tk.Label(pf, text="本次变动预览:", bg=CARD,
                 font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w")
        self.v_preview = tk.StringVar(value="—")
        self.preview_label = tk.Label(pf, textvariable=self.v_preview, bg=CARD,
                                      font=("Microsoft YaHei", 13, "bold"), fg=GRAY)
        self.preview_label.pack(anchor="w", pady=(4, 0))

        self.qty_var.trace_add("write", lambda *a: self._update_preview())
        self.mode.trace_add("write",    lambda *a: self._update_preview())

        # 提交/清空
        af = tk.Frame(self, bg=BG); af.pack(fill="x", padx=24, pady=(0, 10))
        self.submit_btn = tk.Button(af, text="✅ 提交入库 / 出库",
                                    command=self._submit,
                                    bg=BLUE, fg="white", bd=0,
                                    font=("Microsoft YaHei", 12, "bold"),
                                    padx=26, pady=9, cursor="hand2",
                                    activebackground="#1557B0", activeforeground="white",
                                    state="disabled")
        self.submit_btn.pack(side="left")
        self.clear_btn = tk.Button(af, text="🔄 清空 / 下一件",
                                   command=self._clear,
                                   bg="#E8EAED", fg=GRAY, bd=0,
                                   font=("Microsoft YaHei", 11),
                                   padx=16, pady=9, cursor="hand2")
        self.clear_btn.pack(side="left", padx=(10, 0))

        # 日志
        lc = tk.Frame(self, bg=CARD, bd=0,
                      highlightbackground=BORDER, highlightthickness=1, padx=16, pady=10)
        lc.pack(fill="both", expand=True, padx=24, pady=(0, 8))
        tk.Label(lc, text="操作日志", bg=CARD,
                 font=("Microsoft YaHei", 10, "bold"), fg="#202124").pack(anchor="w")
        lf = tk.Frame(lc, bg=CARD); lf.pack(fill="both", expand=True, pady=(6, 0))
        sb = ttk.Scrollbar(lf); sb.pack(side="right", fill="y")
        self.log_box = tk.Text(lf, height=7, bg="#F8F9FA",
                               font=("Consolas", 9), fg="#202124",
                               yscrollcommand=sb.set, state="disabled",
                               relief="flat", wrap="word")
        self.log_box.pack(fill="both", expand=True)
        sb.config(command=self.log_box.yview)
        self.log_box.tag_config("success", foreground=GREEN)
        self.log_box.tag_config("error",   foreground=RED)
        self.log_box.tag_config("info",    foreground=BLUE)

        # 状态栏
        self.status_var = tk.StringVar(value="就绪 — 请先选择 Excel 文件，然后扫码")
        tk.Label(self, textvariable=self.status_var, bg="#E8EAED", fg=GRAY,
                 font=("Microsoft YaHei", 9), anchor="w", padx=16, pady=6).pack(fill="x", side="bottom")

    # 文件操作
    def _browse_file(self):
        init_dir = os.path.dirname(self.excel_path.get()) if self.excel_path.get() else os.path.expanduser("~")
        path = filedialog.askopenfilename(
            title="选择库存 Excel 文件",
            initialdir=init_dir,
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")]
        )
        if path:
            self.excel_path.set(path)
            cfg = load_config(); cfg["excel_path"] = path; save_config(cfg)
            self._cache = {}; self._cache_path = ""
            self._refresh_file_status()
            self._log("已选择文件: " + path, "info")
            self._preload_cache()

    def _clear_file(self):
        self.excel_path.set("")
        self._cache = {}; self._cache_path = ""
        cfg = load_config(); cfg["excel_path"] = ""; save_config(cfg)
        self._refresh_file_status()
        self._clear()

    def _refresh_file_status(self):
        path = self.excel_path.get()
        if not path:
            self.file_badge.config(text="● 未选择", fg=GRAY)
            self.file_info_var.set("尚未选择文件 — 点击「浏览...」定位 Excel 文件")
            self.status_var.set("请先选择 Excel 文件"); return
        if os.path.exists(path):
            size_kb = os.path.getsize(path) / 1024
            mtime   = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d %H:%M")
            cached  = len(self._cache)
            self.file_badge.config(
                text=("● 已就绪 (%d 条)" % cached) if cached else "● 加载中…",
                fg=GREEN if cached else AMBER)
            self.file_info_var.set("%s   %.1f KB   最后修改: %s" % (os.path.basename(path), size_kb, mtime))
            self.status_var.set("就绪 — 请扫描或输入 SAP Code")
        else:
            self.file_badge.config(text="● 文件不存在", fg=RED)
            self.file_info_var.set("找不到文件: " + path)
            self.status_var.set("⚠ 文件路径无效，请重新选择")

    # 预加载缓存
    def _preload_cache(self):
        path = self.excel_path.get()
        if not path or not os.path.exists(path): return
        self._set_status("正在加载数据…")
        self.file_badge.config(text="● 加载中…", fg=AMBER)

        def worker():
            try:
                wb = load_workbook(path, read_only=True, data_only=True)
                ws = wb[TEMPLATE_SHEET]
                cache = {}
                for idx, row in enumerate(ws.iter_rows(min_row=HEADER_ROW+1, values_only=True),
                                          start=HEADER_ROW+1):
                    sap = str(row[COL_SAP_ID-1]).strip() if row[COL_SAP_ID-1] else ""
                    if sap:
                        cache[sap.upper()] = {"row": idx, "sap": sap,
                                              "h": row[COL_H-1], "k": row[COL_K-1],
                                              "u": row[COL_U-1]}
                wb.close()
                self.after(0, lambda: self._on_cache_loaded(path, cache))
            except Exception as e:
                self.after(0, lambda: self._on_cache_error(str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_cache_loaded(self, path, cache):
        self._cache = cache; self._cache_path = path
        self._refresh_file_status()
        self._log("数据已加载：%d 条 SAP 记录，扫码查询即时响应" % len(cache), "success")
        self._set_status("就绪 — 请扫描或输入 SAP Code")

    def _on_cache_error(self, err):
        self._log("加载失败: " + err, "error")
        self._set_status("⚠ 加载数据出错，请检查文件")

    def _get_path(self):
        path = self.excel_path.get().strip()
        if not path:
            _popup(self, "未选择文件", "请先点击「浏览...」选择 Excel 文件", kind="error")
            return None
        if not os.path.exists(path):
            _popup(self, "文件不存在", "找不到文件:\n" + path + "\n\n请重新选择", kind="error")
            return None
        return path

    def _set_mode(self, mode):
        self.mode.set(mode)
        if mode == "add":
            self.add_btn.config(bg=GREEN, fg="white")
            self.sub_btn.config(bg="#E8EAED", fg=GRAY)
        else:
            self.sub_btn.config(bg=RED, fg="white")
            self.add_btn.config(bg="#E8EAED", fg=GRAY)
        self._update_preview()

    def _update_preview(self):
        if not self.matched_row:
            self.v_preview.set("—")
            self.preview_label.config(fg=GRAY)
            return
        try:
            qty  = int(self.qty_var.get())
            sign = "+" if self.mode.get() == "add" else "-"
            cur  = self.matched_data.get("u") or 0
            new  = cur + qty if self.mode.get() == "add" else cur - qty
            self.v_preview.set("U: %s  ->  %s %s%d = %d" % (cur, cur, sign, qty, new))
            self.preview_label.config(fg=GRAY)
        except ValueError:
            self.v_preview.set("数量无效")
            self.preview_label.config(fg=RED)

    def _lookup(self):
        code = self.sap_var.get().strip()
        if not code: return
        if not self._get_path(): return

        if not self._cache:
            self._set_status("数据尚未加载，请稍候…")
            self._preload_cache()
            self.after(800, self._lookup)
            return

        found = self._cache.get(code.upper())
        if not found:
            self._set_status("❌ 未找到: " + code)
            self._log("查询失败: [" + code + "] 不在 template sheet", "error")
            self._reset_info(); return

        self.matched_row  = found["row"]
        self.matched_data = dict(found)
        self.v_sap.set(found["sap"])
        self.v_desc.set(str(found["h"]) if found["h"] else "—")
        self.v_k.set(str(found["k"])    if found["k"] else "—")
        self.v_u.set(str(found["u"])    if found["u"] is not None else "0")
        self.v_row.set(str(found["row"]))
        self._update_preview()
        self.submit_btn.config(state="normal")
        self._set_status("✅ 已匹配: " + found["sap"] + "  (行 %d)" % found["row"])
        self._log("匹配成功 [" + found["sap"] + "] 行%d  当前库存U=%s" % (found["row"], found["u"]), "success")

    def _submit(self):
        if not self.matched_row:
            _popup(self, "提示", "请先扫码查询物料", kind="error"); return
        if self._busy: return
        if not self._get_path(): return

        try:
            qty = int(self.qty_var.get())
            if qty <= 0: raise ValueError
        except ValueError:
            _popup(self, "错误", "请输入正整数数量", kind="error"); return

        mode       = self.mode.get()
        sign       = "+" if mode == "add" else "-"
        signed_qty = qty if mode == "add" else -qty
        cur_u      = self.matched_data.get("u") or 0
        new_u      = cur_u + signed_qty

        msg = ("SAP:  %s\n操作: %s%d\nU列:  %s  →  %d\n\n确认提交？"
               % (self.matched_data["sap"], sign, qty, cur_u, new_u))

        _popup(self, "确认操作", msg, kind="confirm",
               on_yes=lambda: self._do_submit(mode, sign, qty, signed_qty, cur_u, new_u))

    def _do_submit(self, mode, sign, qty, signed_qty, cur_u, new_u):
        path = self._get_path()
        if not path: return

        snap = {
            "path":    path,
            "row":     self.matched_row,
            "sap":     self.matched_data["sap"],
            "h":       self.matched_data["h"],
            "k":       self.matched_data["k"],
            "qty":     qty,
            "sign":    sign,
            "cur_u":   cur_u,
            "new_u":   new_u,
            "now_str": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "qty_str": ("+%d" if mode == "add" else "-%d") % qty,
        }

        self._set_busy(True)
        self._set_status("正在写入 Excel…")

        def worker():
            try:
                wb        = load_workbook(snap["path"], data_only=False)
                ws_tmpl   = wb[TEMPLATE_SHEET]
                ws_detail = wb[DETAIL_SHEET]

                first = list(ws_detail.iter_rows(min_row=1, max_row=1, values_only=True))
                insert_row = 1 if (first and all(v is None for v in first[0])) \
                             else ws_detail.max_row + 1

                ws_detail.cell(row=insert_row, column=DET_SAP_CODE, value=snap["sap"])
                ws_detail.cell(row=insert_row, column=DET_H,        value=snap["h"])
                ws_detail.cell(row=insert_row, column=DET_K,        value=snap["k"])
                ws_detail.cell(row=insert_row, column=DET_QTY,      value=snap["qty_str"])
                ws_detail.cell(row=insert_row, column=DET_DATETIME,  value=snap["now_str"])
                ws_tmpl.cell(row=snap["row"],  column=COL_U,         value=snap["new_u"])

                wb.save(snap["path"])
                wb.close()
                self.after(0, lambda: self._on_submit_ok(snap, insert_row))
            except PermissionError:
                self.after(0, lambda: self._on_submit_err(
                    "文件被占用", "Excel 文件正在被其他程序打开，请关闭后再试"))
            except Exception as e:
                self.after(0, lambda: self._on_submit_err("写入错误", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_submit_ok(self, snap, insert_row):
        self._set_busy(False)
        self._set_status("✅ 提交成功！U: %s → %d  (Detail 行 %d)" % (snap["cur_u"], snap["new_u"], insert_row))
        self._log("✅ [%s]  %s%d  U: %s→%d  Detail行%d  %s" % (
            snap["sap"], snap["sign"], snap["qty"],
            snap["cur_u"], snap["new_u"], insert_row, snap["now_str"]), "success")

        def _after_ok():
            # 用户点了成功弹窗「确定」后，才刷新当前库存显示和预览
            key = snap["sap"].upper()
            if key in self._cache:
                self._cache[key]["u"] = snap["new_u"]
            self.matched_data["u"] = snap["new_u"]
            self.v_u.set(str(snap["new_u"]))
            # 预览更新为完成态，格式与之前一致
            self.v_preview.set("U: %s  ->  %s %s%d = %d" % (
                snap["cur_u"], snap["cur_u"], snap["sign"], snap["qty"], snap["new_u"]))
            self.preview_label.config(fg="#202124")
            self._refresh_file_status()

        ok_msg = ("✅ 提交成功！\n\nSAP:    %s\n操作:   %s%d\n库存:   %s  →  %d\n时间:   %s"
                  % (snap["sap"], snap["sign"], snap["qty"],
                     snap["cur_u"], snap["new_u"], snap["now_str"]))
        _popup(self, "操作成功", ok_msg, kind="info", on_yes=_after_ok)

    def _on_submit_err(self, title, msg):
        self._set_busy(False)
        _popup(self, title, msg, kind="error")
        self._log("提交失败: " + msg, "error")
        self._set_status("⚠ 提交失败，请重试")

    def _set_busy(self, busy):
        self._busy = busy
        state = "disabled" if busy else "normal"
        self.submit_btn.config(state=state)
        self.clear_btn.config(state=state)
        self.sap_entry.config(state=state)
        self.configure(cursor="watch" if busy else "")

    def _clear(self):
        self.sap_var.set(""); self.qty_var.set("1")
        self.matched_row = None; self.matched_data = {}
        self._reset_info()
        self.submit_btn.config(state="disabled")
        self.v_preview.set("—")
        self.preview_label.config(fg=GRAY)
        self._set_status("就绪 — 请扫描或输入 SAP Code")
        self.sap_entry.focus()

    def _reset_info(self):
        for v in (self.v_sap, self.v_desc, self.v_k, self.v_u, self.v_row):
            v.set("—")

    def _set_status(self, msg):
        self.status_var.set(msg)

    def _log(self, msg, tag="info"):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.config(state="normal")
        self.log_box.insert("end", "[%s] %s\n" % (ts, msg), tag)
        self.log_box.see("end")
        self.log_box.config(state="disabled")


if __name__ == "__main__":
    app = InventoryApp()
    app.mainloop()