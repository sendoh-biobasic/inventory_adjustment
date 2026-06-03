"""
库存扫码管理程序
功能：扫码枪输入SAP Code → 匹配template sheet SAP ID列 → 写入Detail sheet → 更新template U列
新增：GUI文件选择器，可定位任意位置的Excel文件
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import load_workbook
from datetime import datetime
import os
import json

# ── 持久化配置 ────────────────────────────────────────────────────
CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".inventory_config.json")

TEMPLATE_SHEET = "template"
DETAIL_SHEET   = "Detail(Do not delete)"

COL_SAP_ID = 2   # B
COL_H      = 8   # H: Description
COL_K      = 11  # K
COL_U      = 21  # U: current stock

DET_SAP_CODE = 1  # A
DET_H        = 2  # B
DET_K        = 3  # C
DET_QTY      = 4  # D
DET_DATETIME = 5  # E

HEADER_ROW = 1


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


class InventoryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("库存扫码管理系统")
        self.geometry("860x720")
        self.resizable(True, True)
        self.configure(bg="#F0F4F8")

        self.mode         = tk.StringVar(value="add")
        self.matched_row  = None
        self.matched_data = {}
        self.excel_path   = tk.StringVar()

        cfg = load_config()
        saved = cfg.get("excel_path", "")
        if saved and os.path.exists(saved):
            self.excel_path.set(saved)

        self._build_ui()
        self._refresh_file_status()

    # ─────────────────────────────────────────────────────────────────
    def _build_ui(self):
        BLUE   = "#1A73E8"
        RED    = "#D93025"
        GREEN  = "#188038"
        GRAY   = "#5F6368"
        BG     = "#F0F4F8"
        CARD   = "#FFFFFF"
        BORDER = "#DADCE0"
        self._colors = dict(BLUE=BLUE,RED=RED,GREEN=GREEN,GRAY=GRAY,
                            BG=BG,CARD=CARD,BORDER=BORDER)

        style = ttk.Style(self)
        style.theme_use("clam")

        # ── 顶部标题 ──────────────────────────────────────────────────
        top = tk.Frame(self, bg=BG, pady=14)
        top.pack(fill="x", padx=24)
        tk.Label(top, text="📦 库存扫码管理", bg=BG,
                 font=("Microsoft YaHei", 18, "bold"), fg="#202124").pack(side="left")

        # ── Excel 文件选择区 ──────────────────────────────────────────
        file_card = tk.Frame(self, bg=CARD, bd=0,
                              highlightbackground=BORDER, highlightthickness=1,
                              padx=20, pady=14)
        file_card.pack(fill="x", padx=24, pady=(0, 10))

        title_row = tk.Frame(file_card, bg=CARD)
        title_row.pack(fill="x")
        tk.Label(title_row, text="📂 Excel 数据文件", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(side="left")

        # 状态徽章
        self.file_badge = tk.Label(title_row, text="", bg=CARD,
                                    font=("Microsoft YaHei", 9, "bold"))
        self.file_badge.pack(side="left", padx=(10, 0))

        # 路径显示行
        path_row = tk.Frame(file_card, bg=CARD)
        path_row.pack(fill="x", pady=(8, 0))

        path_bg = "#F8F9FA"
        path_border = "#DADCE0"

        # 路径文本框（只读显示）
        path_container = tk.Frame(path_row, bg=path_bg, bd=1,
                                   highlightbackground=path_border,
                                   highlightthickness=1)
        path_container.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.path_entry = tk.Entry(path_container, textvariable=self.excel_path,
                                    font=("Consolas", 9), bg=path_bg, fg="#202124",
                                    bd=0, state="readonly", readonlybackground=path_bg)
        self.path_entry.pack(fill="x", ipady=6, padx=6)

        # 按钮组
        btn_group = tk.Frame(path_row, bg=CARD)
        btn_group.pack(side="left")

        browse_btn = tk.Button(btn_group, text="🗂 浏览...",
                                command=self._browse_file,
                                bg=BLUE, fg="white", bd=0,
                                font=("Microsoft YaHei", 9, "bold"),
                                padx=12, pady=6, cursor="hand2",
                                activebackground="#1557B0", activeforeground="white")
        browse_btn.pack(side="left", padx=(0, 6))

        clear_path_btn = tk.Button(btn_group, text="✕",
                                    command=self._clear_file,
                                    bg="#E8EAED", fg=GRAY, bd=0,
                                    font=("Microsoft YaHei", 9),
                                    padx=8, pady=6, cursor="hand2")
        clear_path_btn.pack(side="left")

        # 文件信息行
        self.file_info_var = tk.StringVar(value="尚未选择文件")
        tk.Label(file_card, textvariable=self.file_info_var,
                  bg=CARD, font=("Microsoft YaHei", 8), fg=GRAY).pack(anchor="w", pady=(4, 0))

        # ── 扫码区 ────────────────────────────────────────────────────
        scan_card = tk.Frame(self, bg=CARD, bd=0,
                              highlightbackground=BORDER, highlightthickness=1,
                              padx=20, pady=14)
        scan_card.pack(fill="x", padx=24, pady=(0, 10))

        tk.Label(scan_card, text="SAP Code 扫码 / 输入", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(anchor="w")
        tk.Label(scan_card,
                  text="将光标放到输入框，扫码枪扫描或手动输入 SAP Code，然后按 Enter",
                  bg=CARD, font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w", pady=(2, 8))

        entry_row = tk.Frame(scan_card, bg=CARD)
        entry_row.pack(fill="x")

        self.sap_var = tk.StringVar()
        self.sap_entry = tk.Entry(entry_row, textvariable=self.sap_var,
                                   font=("Consolas", 14), width=28,
                                   bd=2, relief="groove", fg="#202124")
        self.sap_entry.pack(side="left", ipady=6, padx=(0, 10))
        self.sap_entry.bind("<Return>", lambda e: self._lookup())
        self.sap_entry.focus()

        tk.Button(entry_row, text="🔍 查询", command=self._lookup,
                   bg=BLUE, fg="white", bd=0,
                   font=("Microsoft YaHei", 10, "bold"),
                   padx=18, pady=7, cursor="hand2",
                   activebackground="#1557B0", activeforeground="white").pack(side="left")

        # ── 物料信息展示 ──────────────────────────────────────────────
        info_card = tk.Frame(self, bg=CARD, bd=0,
                              highlightbackground=BORDER, highlightthickness=1,
                              padx=20, pady=12)
        info_card.pack(fill="x", padx=24, pady=(0, 10))

        tk.Label(info_card, text="物料信息", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(anchor="w", pady=(0, 6))

        ff = tk.Frame(info_card, bg=CARD)
        ff.pack(fill="x")

        def field(parent, label, row, col):
            tk.Label(parent, text=label, bg=CARD,
                     font=("Microsoft YaHei", 9), fg=GRAY).grid(
                row=row, column=col*2, sticky="w", padx=(0, 4), pady=2)
            var = tk.StringVar(value="—")
            tk.Label(parent, textvariable=var, bg=CARD,
                     font=("Microsoft YaHei", 10, "bold"), fg="#202124",
                     wraplength=300, justify="left").grid(
                row=row, column=col*2+1, sticky="w", padx=(0, 30), pady=2)
            return var

        self.v_sap  = field(ff, "SAP ID:",       0, 0)
        self.v_desc = field(ff, "Description:",  1, 0)
        self.v_k    = field(ff, "Col-K (单位):", 2, 0)
        self.v_u    = field(ff, "当前库存 (U):", 0, 1)
        self.v_row  = field(ff, "Excel 行号:",   1, 1)

        # ── 操作区 ────────────────────────────────────────────────────
        op_card = tk.Frame(self, bg=CARD, bd=0,
                            highlightbackground=BORDER, highlightthickness=1,
                            padx=20, pady=12)
        op_card.pack(fill="x", padx=24, pady=(0, 10))

        tk.Label(op_card, text="操作", bg=CARD,
                 font=("Microsoft YaHei", 11, "bold"), fg="#202124").pack(anchor="w", pady=(0, 6))

        op_row = tk.Frame(op_card, bg=CARD)
        op_row.pack(fill="x")

        btn_frame = tk.Frame(op_row, bg=CARD)
        btn_frame.pack(side="left", padx=(0, 28))
        tk.Label(btn_frame, text="操作类型:", bg=CARD,
                 font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w")
        mode_row = tk.Frame(btn_frame, bg=CARD)
        mode_row.pack(anchor="w", pady=(4, 0))
        self.add_btn = tk.Button(mode_row, text="➕ 增加库存",
                                  command=lambda: self._set_mode("add"),
                                  bg=GREEN, fg="white", bd=0,
                                  font=("Microsoft YaHei", 10, "bold"),
                                  padx=14, pady=8, cursor="hand2",
                                  activebackground="#145C2A", activeforeground="white")
        self.add_btn.pack(side="left", padx=(0, 8))
        self.sub_btn = tk.Button(mode_row, text="➖ 减少库存",
                                  command=lambda: self._set_mode("sub"),
                                  bg="#E8EAED", fg=GRAY, bd=0,
                                  font=("Microsoft YaHei", 10, "bold"),
                                  padx=14, pady=8, cursor="hand2")
        self.sub_btn.pack(side="left")

        qty_frame = tk.Frame(op_row, bg=CARD)
        qty_frame.pack(side="left", padx=(0, 28))
        tk.Label(qty_frame, text="数量:", bg=CARD,
                 font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w")
        self.qty_var = tk.StringVar(value="1")
        qty_entry = tk.Entry(qty_frame, textvariable=self.qty_var,
                              font=("Microsoft YaHei", 14, "bold"),
                              width=8, bd=2, relief="groove",
                              justify="center", fg="#202124")
        qty_entry.pack(ipady=5, pady=(4, 0))
        qty_entry.bind("<Return>", lambda e: self._submit())

        preview_frame = tk.Frame(op_row, bg=CARD)
        preview_frame.pack(side="left")
        tk.Label(preview_frame, text="本次变动预览:", bg=CARD,
                 font=("Microsoft YaHei", 9), fg=GRAY).pack(anchor="w")
        self.v_preview = tk.StringVar(value="—")
        tk.Label(preview_frame, textvariable=self.v_preview, bg=CARD,
                 font=("Microsoft YaHei", 13, "bold"), fg="#202124").pack(anchor="w", pady=(4, 0))

        self.qty_var.trace_add("write", lambda *a: self._update_preview())
        self.mode.trace_add("write",    lambda *a: self._update_preview())

        # ── 提交 / 清空 按钮 ─────────────────────────────────────────
        act_frame = tk.Frame(self, bg=BG)
        act_frame.pack(fill="x", padx=24, pady=(0, 10))

        self.submit_btn = tk.Button(act_frame, text="✅ 提交入库 / 出库",
                                     command=self._submit,
                                     bg=BLUE, fg="white", bd=0,
                                     font=("Microsoft YaHei", 12, "bold"),
                                     padx=26, pady=9, cursor="hand2",
                                     activebackground="#1557B0", activeforeground="white",
                                     state="disabled")
        self.submit_btn.pack(side="left")

        tk.Button(act_frame, text="🔄 清空 / 下一件",
                   command=self._clear,
                   bg="#E8EAED", fg=GRAY, bd=0,
                   font=("Microsoft YaHei", 11),
                   padx=16, pady=9, cursor="hand2").pack(side="left", padx=(10, 0))

        # ── 操作日志 ──────────────────────────────────────────────────
        log_card = tk.Frame(self, bg=CARD, bd=0,
                             highlightbackground=BORDER, highlightthickness=1,
                             padx=16, pady=10)
        log_card.pack(fill="both", expand=True, padx=24, pady=(0, 8))

        tk.Label(log_card, text="操作日志", bg=CARD,
                 font=("Microsoft YaHei", 10, "bold"), fg="#202124").pack(anchor="w")

        log_frame = tk.Frame(log_card, bg=CARD)
        log_frame.pack(fill="both", expand=True, pady=(6, 0))

        sb = ttk.Scrollbar(log_frame)
        sb.pack(side="right", fill="y")
        self.log_box = tk.Text(log_frame, height=7, bg="#F8F9FA",
                                font=("Consolas", 9), fg="#202124",
                                yscrollcommand=sb.set, state="disabled",
                                relief="flat", wrap="word")
        self.log_box.pack(fill="both", expand=True)
        sb.config(command=self.log_box.yview)
        self.log_box.tag_config("success", foreground="#188038")
        self.log_box.tag_config("error",   foreground="#D93025")
        self.log_box.tag_config("info",    foreground="#1A73E8")

        # ── 状态栏 ────────────────────────────────────────────────────
        self.status_var = tk.StringVar(value="就绪 — 请先选择 Excel 文件，然后扫码")
        tk.Label(self, textvariable=self.status_var,
                  bg="#E8EAED", fg=GRAY,
                  font=("Microsoft YaHei", 9),
                  anchor="w", padx=16, pady=6).pack(fill="x", side="bottom")

    # ── 文件操作 ────────────────────────────────────────────────────
    def _browse_file(self):
        init_dir = os.path.dirname(self.excel_path.get()) if self.excel_path.get() else os.path.expanduser("~")
        path = filedialog.askopenfilename(
            title="选择库存 Excel 文件",
            initialdir=init_dir,
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")]
        )
        if path:
            self.excel_path.set(path)
            cfg = load_config()
            cfg["excel_path"] = path
            save_config(cfg)
            self._refresh_file_status()
            self._log(f"已选择文件: {path}", "info")
            self._set_status("文件已选择，请扫码查询物料")

    def _clear_file(self):
        self.excel_path.set("")
        cfg = load_config()
        cfg["excel_path"] = ""
        save_config(cfg)
        self._refresh_file_status()
        self._clear()

    def _refresh_file_status(self):
        path = self.excel_path.get()
        GRAY  = "#5F6368"
        GREEN = "#188038"
        RED   = "#D93025"

        if not path:
            self.file_badge.config(text="● 未选择", fg=GRAY)
            self.file_info_var.set("尚未选择文件 — 点击「浏览...」定位 Excel 文件")
            self.status_var.set("请先选择 Excel 文件")
            return

        if os.path.exists(path):
            size_kb = os.path.getsize(path) / 1024
            mtime   = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d %H:%M")
            fname   = os.path.basename(path)
            self.file_badge.config(text="● 已连接", fg=GREEN)
            self.file_info_var.set(f"{fname}   {size_kb:.1f} KB   最后修改: {mtime}")
            self.status_var.set("就绪 — 请扫描或输入 SAP Code")
        else:
            self.file_badge.config(text="● 文件不存在", fg=RED)
            self.file_info_var.set(f"找不到文件: {path}")
            self.status_var.set("⚠ 文件路径无效，请重新选择")

    # ── 核心逻辑 ────────────────────────────────────────────────────
    def _get_path(self):
        """获取并验证 Excel 路径，失败返回 None"""
        path = self.excel_path.get().strip()
        if not path:
            messagebox.showwarning("未选择文件", "请先点击「浏览...」选择 Excel 文件")
            return None
        if not os.path.exists(path):
            messagebox.showerror("文件不存在", f"找不到文件:\n{path}\n\n请重新选择")
            return None
        return path

    def _set_mode(self, mode):
        GREEN = "#188038"; RED = "#D93025"; GRAY = "#5F6368"
        self.mode.set(mode)
        if mode == "add":
            self.add_btn.config(bg=GREEN, fg="white")
            self.sub_btn.config(bg="#E8EAED", fg=GRAY)
        else:
            self.sub_btn.config(bg=RED, fg="white")
            self.add_btn.config(bg="#E8EAED", fg=GRAY)

    def _update_preview(self):
        if not self.matched_row:
            self.v_preview.set("—"); return
        try:
            qty  = int(self.qty_var.get())
            sign = "+" if self.mode.get() == "add" else "-"
            cur  = self.matched_data.get("u") or 0
            new  = cur + qty if self.mode.get() == "add" else cur - qty
            self.v_preview.set(f"U: {cur}  →  {cur} {sign}{qty} = {new}")
        except ValueError:
            self.v_preview.set("数量无效")

    def _lookup(self):
        code = self.sap_var.get().strip()
        if not code:
            return
        path = self._get_path()
        if not path:
            return

        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb[TEMPLATE_SHEET]
            found_row, found_data = None, {}

            for row_idx, row in enumerate(
                    ws.iter_rows(min_row=HEADER_ROW + 1, values_only=True),
                    start=HEADER_ROW + 1):
                sap_val = str(row[COL_SAP_ID - 1]).strip() if row[COL_SAP_ID - 1] else ""
                if sap_val.upper() == code.upper():
                    found_row  = row_idx
                    found_data = {"sap": sap_val,
                                  "h":   row[COL_H - 1],
                                  "k":   row[COL_K - 1],
                                  "u":   row[COL_U - 1]}
                    break
            wb.close()

            if not found_row:
                self._set_status(f"❌ 未找到: {code}")
                self._log(f"查询失败: [{code}] 不在 template sheet", "error")
                self._reset_info(); return

            self.matched_row  = found_row
            self.matched_data = found_data
            self.v_sap.set(found_data["sap"])
            self.v_desc.set(str(found_data["h"]) if found_data["h"] else "—")
            self.v_k.set(str(found_data["k"])    if found_data["k"] else "—")
            self.v_u.set(str(found_data["u"])    if found_data["u"] is not None else "0")
            self.v_row.set(str(found_row))
            self._update_preview()
            self.submit_btn.config(state="normal")
            self._set_status(f"✅ 已匹配: {found_data['sap']}  (行 {found_row})")
            self._log(f"匹配成功 [{found_data['sap']}] 行{found_row}  当前库存U={found_data['u']}", "success")
            self._refresh_file_status()

        except Exception as e:
            messagebox.showerror("读取错误", str(e))
            self._log(f"读取错误: {e}", "error")

    def _submit(self):
        if not self.matched_row:
            messagebox.showwarning("提示", "请先扫码查询物料"); return
        path = self._get_path()
        if not path:
            return
        try:
            qty = int(self.qty_var.get())
            if qty <= 0: raise ValueError
        except ValueError:
            messagebox.showerror("错误", "请输入正整数数量"); return

        mode = self.mode.get()
        sign = "+" if mode == "add" else "-"
        signed_qty = qty if mode == "add" else -qty
        cur_u  = self.matched_data.get("u") or 0
        new_u  = cur_u + signed_qty

        if not messagebox.askyesno("确认操作",
                                    f"SAP:  {self.matched_data['sap']}\n"
                                    f"操作: {sign}{qty}\n"
                                    f"U列:  {cur_u}  →  {new_u}\n\n确认提交？"):
            return

        try:
            wb        = load_workbook(path, data_only=False)
            ws_tmpl   = wb[TEMPLATE_SHEET]
            ws_detail = wb[DETAIL_SHEET]

            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            qty_str = f"+{qty}" if mode == "add" else f"-{qty}"

            first = list(ws_detail.iter_rows(min_row=1, max_row=1, values_only=True))
            if first and all(v is None for v in first[0]):
                insert_row = 1
            else:
                insert_row = ws_detail.max_row + 1

            ws_detail.cell(row=insert_row, column=DET_SAP_CODE, value=self.matched_data["sap"])
            ws_detail.cell(row=insert_row, column=DET_H,        value=self.matched_data["h"])
            ws_detail.cell(row=insert_row, column=DET_K,        value=self.matched_data["k"])
            ws_detail.cell(row=insert_row, column=DET_QTY,      value=qty_str)
            ws_detail.cell(row=insert_row, column=DET_DATETIME,  value=now_str)

            ws_tmpl.cell(row=self.matched_row, column=COL_U, value=new_u)

            wb.save(path)
            wb.close()

            self.matched_data["u"] = new_u
            self.v_u.set(str(new_u))
            self._update_preview()
            self._refresh_file_status()
            self._set_status(f"✅ 提交成功！U: {cur_u} → {new_u}  (Detail 行 {insert_row})")
            self._log(f"✅ [{self.matched_data['sap']}]  {sign}{qty}  "
                      f"U: {cur_u}→{new_u}  Detail行{insert_row}  {now_str}", "success")
            messagebox.showinfo("操作成功",
                                f"✅ 提交成功！\n\n"
                                f"SAP:    {self.matched_data['sap']}\n"
                                f"操作:   {sign}{qty}\n"
                                f"库存:   {cur_u}  →  {new_u}\n"
                                f"时间:   {now_str}")

        except PermissionError:
            messagebox.showerror("文件被占用", "Excel 文件正在被其他程序打开，请关闭后再试")
            self._log("提交失败: Excel 文件被占用", "error")
        except Exception as e:
            messagebox.showerror("写入错误", str(e))
            self._log(f"写入错误: {e}", "error")

    def _clear(self):
        self.sap_var.set(""); self.qty_var.set("1")
        self.matched_row = None; self.matched_data = {}
        self._reset_info()
        self.submit_btn.config(state="disabled")
        self.v_preview.set("—")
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
        self.log_box.insert("end", f"[{ts}] {msg}\n", tag)
        self.log_box.see("end")
        self.log_box.config(state="disabled")


if __name__ == "__main__":
    app = InventoryApp()
    app.mainloop()