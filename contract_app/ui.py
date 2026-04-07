"""Tkinter UI for generating contract, quotations, and acceptance report."""

import ctypes
import json
import os
import sys
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .docgen import Document, generate_acceptance_report, generate_document
from .rmb import num_to_rmb_upper


class App(tk.Tk):

    def __init__(self):
        if sys.platform == "win32":
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("contract.app")
        super().__init__()
        self._info_json_path = self._info_json_candidates()[0]
        self._info_json_encoding = "utf-8"
        self._info_data = self._load_info_data()
        self._supplier_options_map = self._build_supplier_options(self._info_data.get("companies"))

        invoice = self._info_data.get("invoice", {})
        self._buyer_default = str(invoice.get("title"))
        self._buyer_tax_default = str(invoice.get("taxpayer_id"))
        self._service_name_default = ""

        raw_projects = invoice.get("project_names") or self._info_data.get("project_names", [])
        self._project_options = raw_projects if isinstance(raw_projects, list) and raw_projects else [
            {"label": "信息技术服务", "contract_title": "信息技术服务合同", "quote_title": "信息技术服务报价单"}
        ]

        self.title("合同 & 报价单生成器")
        self.resizable(True, True)
        self.configure(bg="#f2f5fa")
        self._build_ui()
        self.update_idletasks()

        w, h = 980, 780
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self._apply_icon()

    def _apply_icon(self):
        ico = Path(__file__).resolve().parent.parent / "app.ico"
        if not ico.exists() or sys.platform != "win32":
            return
        self.iconbitmap(str(ico))
        # 直接通过 Windows API 更新任务栏图标
        hwnd = self.winfo_id()
        hicon = ctypes.windll.user32.LoadImageW(
            None, str(ico), 1, 0, 0, 0x10 | 0x40  # IMAGE_ICON, LR_LOADFROMFILE|LR_DEFAULTSIZE
        )
        if hicon:
            ctypes.windll.user32.SendMessageW(hwnd, 0x0080, 1, hicon)  # WM_SETICON ICON_BIG
            ctypes.windll.user32.SendMessageW(hwnd, 0x0080, 0, hicon)  # WM_SETICON ICON_SMALL

    @staticmethod
    def _info_json_candidates() -> list[Path]:
        return [
            Path.cwd() / "info.json",
            Path(__file__).resolve().parent.parent / "info.json",
        ]

    def _load_info_data(self) -> dict:
        for path in self._info_json_candidates():
            if not path.exists():
                continue
            for enc in ("utf-8-sig", "utf-8", "gb18030"):
                try:
                    with path.open("r", encoding=enc) as f:
                        data = json.load(f)
                except (OSError, json.JSONDecodeError, UnicodeDecodeError):
                    continue
                self._info_json_path = path
                self._info_json_encoding = enc
                return data if isinstance(data, dict) else {}
        return {}

    @staticmethod
    def _build_supplier_options(companies) -> dict[str, dict]:
        options: dict[str, dict] = {}
        if not isinstance(companies, list):
            return options
        for company in companies:
            if not isinstance(company, dict):
                continue
            company_name = str(company.get("company_name") or "").strip()
            if not company_name:
                continue
            provider = str(company.get("provider") or "").strip()
            label = f"{provider} | {company_name}" if provider else company_name
            if label in options:
                tax_id = str(company.get("tax_id") or "").strip()
                if tax_id:
                    label = f"{label} ({tax_id})"
            options[label] = company
        return options

    def _setup_styles(self):
        self._theme = {
            "app_bg": "#f2f5fa",
            "panel_bg": "#ffffff",
            "canvas_bg": "#f2f5fa",
            "header_bg": "#e9eefb",
            "header_fg": "#1f2d3d",
            "muted_fg": "#4e5d6c",
            "line": "#d8e0ed",
            "accent": "#2f6fed",
            "accent_hover": "#2358bd",
            "danger": "#d64545",
            "danger_hover": "#b72f2f",
            "total_bg": "#eef5ff",
        }

        style = ttk.Style(self)
        style.theme_use("clam")
        base_font = ("微软雅黑", 10)
        style.configure(".", font=base_font)
        style.configure("TLabel", background=self._theme["panel_bg"], foreground=self._theme["muted_fg"], font=base_font)
        style.configure(
            "Header.TLabel",
            background=self._theme["panel_bg"],
            foreground=self._theme["header_fg"],
            font=("微软雅黑", 10, "bold"),
        )
        style.configure(
            "Muted.TLabel",
            background=self._theme["panel_bg"],
            foreground=self._theme["muted_fg"],
            font=("微软雅黑", 9),
        )
        style.configure(
            "Form.TEntry",
            fieldbackground="#ffffff",
            bordercolor=self._theme["line"],
            lightcolor=self._theme["line"],
            darkcolor=self._theme["line"],
            padding=4,
        )
        style.configure(
            "Readonly.TEntry",
            fieldbackground="#f6f8fc",
            foreground="#415267",
            bordercolor=self._theme["line"],
            lightcolor=self._theme["line"],
            darkcolor=self._theme["line"],
            padding=4,
        )
        style.configure(
            "Primary.TButton",
            background=self._theme["accent"],
            foreground="#ffffff",
            borderwidth=0,
            padding=(16, 9),
            font=("微软雅黑", 10, "bold"),
        )
        style.map("Primary.TButton", background=[("active", self._theme["accent_hover"])])
        style.configure(
            "Ghost.TButton",
            background="#e8eefc",
            foreground="#214a96",
            borderwidth=0,
            padding=(10, 5),
            font=("微软雅黑", 9, "bold"),
        )
        style.map("Ghost.TButton", background=[("active", "#d6e2ff")])
        style.configure(
            "Danger.TButton",
            background="#fce8e8",
            foreground=self._theme["danger"],
            borderwidth=0,
            padding=(8, 3),
            font=("微软雅黑", 9, "bold"),
        )
        style.map(
            "Danger.TButton",
            background=[("active", "#f6d5d5")],
            foreground=[("active", self._theme["danger_hover"])],
        )
        style.configure("TRadiobutton", background=self._theme["panel_bg"], foreground=self._theme["muted_fg"])
        style.map("TRadiobutton", background=[("active", self._theme["panel_bg"])])
        style.configure(
            "TCombobox",
            fieldbackground="#ffffff",
            bordercolor=self._theme["line"],
            lightcolor=self._theme["line"],
            darkcolor=self._theme["line"],
            padding=4,
        )

    def _make_section(self, parent, title: str) -> tk.Frame:
        """Card-style section with header bar. Returns the content frame."""
        card = tk.Frame(
            parent,
            bg=self._theme["panel_bg"],
            highlightthickness=1,
            highlightbackground=self._theme["line"],
            highlightcolor=self._theme["line"],
        )
        card.pack(fill=tk.X, pady=(0, 10), padx=4)

        hdr = tk.Frame(card, bg=self._theme["header_bg"])
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr, text=title,
            bg=self._theme["header_bg"], fg=self._theme["header_fg"],
            font=("微软雅黑", 10, "bold"), padx=12, pady=6,
        ).pack(side=tk.LEFT)

        content = tk.Frame(card, bg=self._theme["panel_bg"])
        content.pack(fill=tk.BOTH, expand=True, padx=14, pady=10)
        return content

    def _build_ui(self):
        self._setup_styles()

        outer = tk.Frame(self, bg=self._theme["canvas_bg"])
        outer.pack(fill=tk.BOTH, expand=True)
        canvas = tk.Canvas(outer, highlightthickness=0, bg=self._theme["canvas_bg"])
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=16, pady=16)
        self._scroll_frame = tk.Frame(canvas, bg=self._theme["canvas_bg"])
        self._scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self._scroll_frame, anchor="nw")
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(-1 * (e.delta // 120), "units"))

        # ── 供应商（3 列横排）──────────────────────────────────────────────
        self._party_widgets = {}
        sup_content = self._make_section(self._scroll_frame, "供应商")
        sup_content.grid_columnconfigure(0, weight=1, uniform="sup")
        sup_content.grid_columnconfigure(1, weight=1, uniform="sup")
        sup_content.grid_columnconfigure(2, weight=1, uniform="sup")
        for ci, (key, title) in enumerate([
            ("contract", "合同供应商"),
            ("quote1",   "报价单 1 供应商"),
            ("quote2",   "报价单 2 供应商"),
        ]):
            self._build_party_col(sup_content, ci, key, title)

        # ── 购买方 ────────────────────────────────────────────────────────
        buyer_content = self._make_section(self._scroll_frame, "购买方")
        buyer_content.grid_columnconfigure(1, weight=1)
        buyer_content.grid_columnconfigure(3, weight=1)

        ttk.Label(buyer_content, text="购买方", style="Header.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8))
        self._buyer = ttk.Entry(buyer_content, style="Form.TEntry")
        self._buyer.insert(0, self._buyer_default)
        self._buyer.grid(row=0, column=1, sticky="ew", padx=(0, 20))

        ttk.Label(buyer_content, text="纳税人识别号", style="Header.TLabel").grid(
            row=0, column=2, sticky="w", padx=(0, 8))
        self._buyer_tax = ttk.Entry(buyer_content, style="Form.TEntry")
        self._buyer_tax.insert(0, self._buyer_tax_default)
        self._buyer_tax.grid(row=0, column=3, sticky="ew")

        # ── 合同信息 ──────────────────────────────────────────────────────
        info_content = self._make_section(self._scroll_frame, "合同信息")
        info_content.grid_columnconfigure(1, weight=1)
        info_content.grid_columnconfigure(3, weight=1)

        ttk.Label(info_content, text="合同类型 *", style="Header.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 6))
        self._project_var = tk.StringVar(value=self._project_options[0]["label"])
        project_cb = ttk.Combobox(
            info_content, textvariable=self._project_var,
            values=[p["label"] for p in self._project_options],
        )
        project_cb.grid(row=0, column=1, sticky="ew", pady=(0, 6), padx=(0, 20))

        ttk.Label(info_content, text="服务名称 *", style="Header.TLabel").grid(
            row=0, column=2, sticky="w", padx=(0, 8), pady=(0, 6))
        self._service_name = ttk.Entry(info_content, style="Form.TEntry")
        self._service_name.grid(row=0, column=3, sticky="ew", pady=(0, 6))

        ttk.Label(info_content, text="业务描述 *", style="Header.TLabel").grid(
            row=1, column=0, sticky="nw", padx=(0, 8))
        self._business_desc = tk.Text(
            info_content, height=3, font=("微软雅黑", 10),
            bd=1, relief="solid", bg="#ffffff", fg="#1f2d3d",
            insertbackground="#1f2d3d",
            highlightthickness=1,
            highlightbackground=self._theme["line"],
            highlightcolor=self._theme["accent"],
        )
        self._business_desc.grid(row=1, column=1, columnspan=3, sticky="ew")

        # ── 成本报价 ──────────────────────────────────────────────────────
        table_content = self._make_section(self._scroll_frame, "成本报价")

        type_row = tk.Frame(table_content, bg=self._theme["panel_bg"])
        type_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(type_row, text="表格类型", style="Header.TLabel").pack(side=tk.LEFT, padx=(0, 12))
        self._table_type = tk.StringVar(value="数据标注")
        ttk.Radiobutton(type_row, text="数据标注", variable=self._table_type,
                        value="数据标注", command=self._on_table_type_change).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Radiobutton(type_row, text="自定义", variable=self._table_type,
                        value="自定义", command=self._on_table_type_change).pack(side=tk.LEFT)

        self._table_outer = tk.Frame(table_content, bg=self._theme["panel_bg"])
        self._table_outer.pack(fill=tk.X)
        self._build_cost_table()

        # ── 签署 & 生成 ───────────────────────────────────────────────────
        bottom_content = self._make_section(self._scroll_frame, "签署 & 生成")
        bottom_content.grid_columnconfigure(3, weight=1)

        ttk.Label(bottom_content, text="签署日期", style="Header.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 8))
        today = date.today()
        self._date_var = tk.StringVar(value=f"{today.year}年{today.month:02d}月{today.day:02d}日")
        ttk.Entry(bottom_content, textvariable=self._date_var, width=18, style="Form.TEntry").grid(
            row=0, column=1, sticky="w", padx=(0, 8))
        ttk.Label(bottom_content, text="（格式：xxxx年xx月xx日）", style="Muted.TLabel").grid(
            row=0, column=2, sticky="w", padx=(0, 20))

        ttk.Button(bottom_content, text="  一次生成 1 合同 + 2 报价单 + 1 验收报告  ",
                   command=self._on_generate, style="Primary.TButton").grid(
            row=0, column=3, sticky="e")

    def _build_party_col(self, frm, col_idx: int, key: str, title: str):
        """Build one supplier column in the 3-column layout."""
        col = tk.Frame(frm, bg=self._theme["panel_bg"])
        col.grid(row=0, column=col_idx, sticky="nsew", padx=(0 if col_idx == 0 else 10, 0))
        col.grid_columnconfigure(0, weight=1)

        ttk.Label(col, text=title, style="Header.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 4))

        selector_var = tk.StringVar()
        selector = ttk.Combobox(col, textvariable=selector_var,
                                values=list(self._supplier_options_map.keys()) + ["其他"])
        selector.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        selector.bind("<<ComboboxSelected>>", lambda _e, k=key: self._on_supplier_selected(k))

        ttk.Label(col, text="公司名称 *", style="Muted.TLabel").grid(
            row=2, column=0, sticky="w", pady=(0, 2))
        name_var = tk.StringVar()
        name_entry = ttk.Entry(col, textvariable=name_var, style="Form.TEntry")
        name_entry.grid(row=3, column=0, sticky="ew", pady=(0, 6))

        _filling = [False]

        def _on_name_changed(*_, sv=selector_var, nv=name_var):
            if _filling[0]:
                return
            company = self._supplier_options_map.get(sv.get().strip())
            expected = str(company.get("company_name") or "").strip() if company else ""
            if nv.get().strip() != expected:
                sv.set("其他")

        name_var.trace_add("write", _on_name_changed)

        ttk.Label(col, text="纳税人识别号", style="Muted.TLabel").grid(
            row=4, column=0, sticky="w", pady=(0, 2))
        tax_entry = ttk.Entry(col, style="Form.TEntry")
        tax_entry.grid(row=5, column=0, sticky="ew")

        self._party_widgets[key] = {
            "selector_var": selector_var,
            "selector": selector,
            "name_entry": name_entry,
            "name_var": name_var,
            "tax_entry": tax_entry,
            "filling": _filling,
        }

    def _build_cost_table(self):
        for w in self._table_outer.winfo_children():
            w.destroy()
        self._cost_rows: list[dict] = []

        is_annotation = self._table_type.get() == "数据标注"
        first_col = "数据类型" if is_annotation else "项目"
        qty_col = "条数" if is_annotation else "数量"
        self._doc_headers = [first_col, qty_col, "单价（元）", "总价（元）"]
        data_headers = [
            first_col,
            qty_col,
            "合同单价（元）",
            "报价1单价（元）",
            "报价2单价（元）",
            "合同总价（元）",
            "报价1总价（元）",
            "报价2总价（元）",
        ]
        self._headers = data_headers + ["操作"]
        self._data_col_count = len(data_headers)
        self._op_col_index = self._data_col_count
        self._table_col_widths = [150, 80, 90, 90, 90, 90, 90, 90]
        op_col_width = 50

        # 表头和数据行共用同一个 grid frame，列配置只设置一次
        self._grid_frame = tk.Frame(self._table_outer, bg=self._theme["panel_bg"])
        self._grid_frame.pack(fill=tk.X)
        for ci, h in enumerate(self._headers):
            min_w = self._table_col_widths[ci] if ci < self._data_col_count else op_col_width
            self._grid_frame.grid_columnconfigure(ci, minsize=min_w, weight=1 if ci == 0 else 0)
            tk.Label(
                self._grid_frame, text=h,
                bg=self._theme["header_bg"], fg=self._theme["header_fg"],
                font=("微软雅黑", 10, "bold"), relief="solid", bd=1, anchor="center",
            ).grid(row=0, column=ci, padx=1, pady=1, sticky="nsew")

        for _ in range(4):
            self._add_cost_row()

        self._total_frame = tk.Frame(
            self._table_outer, bg=self._theme["total_bg"],
            highlightthickness=1, highlightbackground="#d9e6ff",
        )
        self._total_frame.pack(fill=tk.X, pady=(2, 0))
        self._contract_lower_var = tk.StringVar(value="¥0.00")
        self._contract_upper_var = tk.StringVar(value="零元整")
        self._quote1_lower_var = tk.StringVar(value="¥0.00")
        self._quote1_upper_var = tk.StringVar(value="零元整")
        self._quote2_lower_var = tk.StringVar(value="¥0.00")
        self._quote2_upper_var = tk.StringVar(value="零元整")

        self._build_total_line(0, "合同金额",   self._contract_lower_var, self._contract_upper_var)
        self._build_total_line(1, "报价单1金额", self._quote1_lower_var,   self._quote1_upper_var)
        self._build_total_line(2, "报价单2金额", self._quote2_lower_var,   self._quote2_upper_var)

        btn_row = tk.Frame(self._table_outer, bg=self._theme["panel_bg"])
        btn_row.pack(fill=tk.X, pady=4)
        ttk.Button(btn_row, text="+ 添加一行", command=self._add_cost_row, style="Ghost.TButton").pack(
            side=tk.LEFT, padx=4)

    def _build_total_line(self, row_idx: int, label: str, lower_var: tk.StringVar, upper_var: tk.StringVar):
        tk.Label(
            self._total_frame, text=label, width=18,
            bg=self._theme["total_bg"], fg=self._theme["header_fg"],
            font=("微软雅黑", 10, "bold"), relief="solid", bd=1, anchor="w",
        ).grid(row=row_idx, column=0, padx=1, pady=1)
        tk.Label(
            self._total_frame, textvariable=lower_var, width=16,
            bg=self._theme["total_bg"], fg=self._theme["header_fg"],
            font=("微软雅黑", 10), relief="solid", bd=1, anchor="center",
        ).grid(row=row_idx, column=1, padx=1, pady=1)
        tk.Label(
            self._total_frame, text="大写：",
            bg=self._theme["total_bg"], fg=self._theme["header_fg"],
            font=("微软雅黑", 10, "bold"),
        ).grid(row=row_idx, column=2, padx=(6, 0), pady=1)
        tk.Label(
            self._total_frame, textvariable=upper_var,
            bg=self._theme["total_bg"], fg=self._theme["header_fg"],
            font=("微软雅黑", 10), anchor="w",
        ).grid(row=row_idx, column=3, padx=1, pady=1, sticky="w")

    def _add_cost_row(self, values=None):
        row_idx = len(self._cost_rows)
        row_bg = "#ffffff" if row_idx % 2 == 0 else "#f8fbff"
        grid_row = row_idx + 1  # row 0 is the header

        widgets = []
        entries = []
        for ci in range(self._data_col_count):
            var = tk.StringVar(value=(values[ci] if values and ci < len(values) else ""))
            readonly = ci >= 5
            ent = ttk.Entry(
                self._grid_frame, textvariable=var, justify="center", width=1,
                state=("readonly" if readonly else "normal"),
                style=("Readonly.TEntry" if readonly else "Form.TEntry"),
            )
            ent.grid(row=grid_row, column=ci, padx=1, pady=1, sticky="nsew")
            widgets.append(ent)
            entries.append(var)
            if ci in (1, 2, 3, 4):
                var.trace_add("write", lambda *a, row_entries=entries: self._recalc_row(row_entries))

        row_dict = {"grid_row": grid_row, "vars": entries, "widgets": widgets, "bg": row_bg}
        self._cost_rows.append(row_dict)

        del_btn = ttk.Button(
            self._grid_frame, text="✕", width=4,
            command=lambda d=row_dict: self._delete_cost_row(d),
            style="Danger.TButton",
        )
        del_btn.grid(row=grid_row, column=self._op_col_index, padx=2)
        widgets.append(del_btn)

    def _delete_cost_row(self, row_dict):
        if len(self._cost_rows) <= 1:
            messagebox.showwarning("提示", "至少保留一行")
            return
        for w in row_dict["widgets"]:
            w.grid_forget()
            w.destroy()
        self._cost_rows.remove(row_dict)
        # 重新排列剩余行的 grid row
        for i, rd in enumerate(self._cost_rows):
            new_row = i + 1
            rd["grid_row"] = new_row
            for ci, w in enumerate(rd["widgets"][:-1]):  # entries
                w.grid(row=new_row, column=ci, padx=1, pady=1, sticky="nsew")
            rd["widgets"][-1].grid(row=new_row, column=self._op_col_index, padx=2, pady=1)  # delete btn
        self._schedule_recalc_total()

    def _recalc_row(self, entries):
        self._schedule_recalc_total()

    def _schedule_recalc_total(self):
        if hasattr(self, "_recalc_after_id"):
            self.after_cancel(self._recalc_after_id)
        self._recalc_after_id = self.after(500, self._recalc_total)

    def _recalc_total(self):
        contract_total = 0.0
        quote1_total = 0.0
        quote2_total = 0.0
        for row in self._cost_rows:
            vals = row["vars"]
            try:
                qty = float(vals[1].get().replace(",", "") or "0")
                v5 = qty * float(vals[2].get().replace(",", "") or "0")
                v6 = qty * float(vals[3].get().replace(",", "") or "0")
                v7 = qty * float(vals[4].get().replace(",", "") or "0")
                s5, s6, s7 = f"{v5:.2f}", f"{v6:.2f}", f"{v7:.2f}"
            except ValueError:
                v5 = v6 = v7 = 0.0
                s5 = s6 = s7 = ""
            if vals[5].get() != s5:
                vals[5].set(s5)
            if vals[6].get() != s6:
                vals[6].set(s6)
            if vals[7].get() != s7:
                vals[7].set(s7)
            contract_total += v5
            quote1_total += v6
            quote2_total += v7

        self._contract_lower_var.set(f"¥{contract_total:,.2f}")
        self._contract_upper_var.set(num_to_rmb_upper(contract_total))
        self._quote1_lower_var.set(f"¥{quote1_total:,.2f}")
        self._quote1_upper_var.set(num_to_rmb_upper(quote1_total))
        self._quote2_lower_var.set(f"¥{quote2_total:,.2f}")
        self._quote2_upper_var.set(num_to_rmb_upper(quote2_total))
        self._current_totals = {
            "contract": contract_total,
            "quote1": quote1_total,
            "quote2": quote2_total,
        }

    def _on_table_type_change(self):
        self._build_cost_table()

    def _collect_new_suppliers(self) -> list[dict]:
        companies = self._info_data.get("companies")
        existing: set[tuple[str, str]] = set()
        if isinstance(companies, list):
            for item in companies:
                if not isinstance(item, dict):
                    continue
                name = str(item.get("company_name") or "").strip()
                tax = str(item.get("tax_id") or "").strip()
                if name and tax:
                    existing.add((name, tax))

        new_suppliers: list[dict] = []
        pending_keys: set[tuple[str, str]] = set()
        for party in self._party_widgets.values():
            if party["selector_var"].get().strip() != "其他":
                continue
            company_name = party["name_var"].get().strip()
            tax_id = party["tax_entry"].get().strip()
            if not company_name or not tax_id:
                continue
            key = (company_name, tax_id)
            if key in existing or key in pending_keys:
                continue
            pending_keys.add(key)
            new_suppliers.append(
                {
                    "provider": "",
                    "company_name": company_name,
                    "tax_id": tax_id,
                }
            )
        return new_suppliers

    def _save_new_suppliers(self, suppliers: list[dict]) -> bool:
        if not suppliers:
            return True
        companies = self._info_data.get("companies")
        if not isinstance(companies, list):
            companies = []
            self._info_data["companies"] = companies

        existing: set[tuple[str, str]] = set()
        for item in companies:
            if not isinstance(item, dict):
                continue
            name = str(item.get("company_name") or "").strip()
            tax = str(item.get("tax_id") or "").strip()
            if name and tax:
                existing.add((name, tax))

        append_count = 0
        for item in suppliers:
            company_name = str(item.get("company_name") or "").strip()
            tax_id = str(item.get("tax_id") or "").strip()
            if not company_name or not tax_id:
                continue
            key = (company_name, tax_id)
            if key in existing:
                continue
            companies.append(
                {
                    "provider": str(item.get("provider") or "").strip(),
                    "company_name": company_name,
                    "tax_id": tax_id,
                }
            )
            existing.add(key)
            append_count += 1

        if append_count == 0:
            return True

        try:
            self._info_json_path.parent.mkdir(parents=True, exist_ok=True)
            with self._info_json_path.open("w", encoding=self._info_json_encoding) as f:
                json.dump(self._info_data, f, ensure_ascii=False, indent=2)
                f.write("\n")
        except (OSError, UnicodeEncodeError) as exc:
            messagebox.showerror("保存失败", f"写入 info.json 失败：\n{exc}")
            return False

        self._supplier_options_map = self._build_supplier_options(self._info_data.get("companies"))
        supplier_values = list(self._supplier_options_map.keys()) + ["其他"]
        for party in self._party_widgets.values():
            selector = party.get("selector")
            if selector is not None:
                selector.configure(values=supplier_values)
        return True

    def _confirm_save_new_suppliers(self) -> bool:
        suppliers = self._collect_new_suppliers()
        if not suppliers:
            return True

        lines = [
            f"{idx}. {item['company_name']}（{item['tax_id']}）"
            for idx, item in enumerate(suppliers, start=1)
        ]
        prompt = (
            "检测到以下新供应商（下拉框当前为“其他”）：\n"
            + "\n".join(lines)
            + "\n\n是否记录？"
        )
        if not messagebox.askyesno("记录新供应商", prompt):
            return True

        if not self._save_new_suppliers(suppliers):
            return False

        messagebox.showinfo("已记录", f"已记录{len(suppliers)} 个新供应商")
        return True

    def _on_supplier_selected(self, key: str):
        party = self._party_widgets.get(key)
        if not party:
            return
        selected = party["selector_var"].get().strip()
        company = self._supplier_options_map.get(selected)
        if not company:
            if selected == "其他":
                party["filling"][0] = True
                try:
                    party["name_entry"].delete(0, tk.END)
                    party["tax_entry"].delete(0, tk.END)
                finally:
                    party["filling"][0] = False
            return
        company_name = str(company.get("company_name") or "").strip()
        tax_id = str(company.get("tax_id") or "").strip()
        party["filling"][0] = True
        try:
            if company_name:
                party["name_entry"].delete(0, tk.END)
                party["name_entry"].insert(0, company_name)
            if tax_id:
                party["tax_entry"].delete(0, tk.END)
                party["tax_entry"].insert(0, tax_id)
        finally:
            party["filling"][0] = False

    def _collect_rows_for_doc(self, price_index: int, total_index: int) -> list[list[str]]:
        rows = []
        for row in self._cost_rows:
            vals = [v.get().strip() for v in row["vars"]]
            base_has_data = any(vals[i] for i in (0, 1, 2, 3, 4))
            if not base_has_data:
                continue
            rows.append([vals[0], vals[1], vals[price_index], vals[total_index]])
        return rows

    def _collect_acceptance_rows(self) -> list[list[str]]:
        rows = []
        for row in self._cost_rows:
            vals = [v.get().strip() for v in row["vars"]]
            base_has_data = any(vals[i] for i in (0, 1, 2, 3, 4))
            if not base_has_data:
                continue
            rows.append([vals[0], vals[1]])
        return rows

    def _validate_party(self, key: str, label: str) -> tuple[str, str] | None:
        party = self._party_widgets[key]
        name = party["name_var"].get().strip()
        tax = party["tax_entry"].get().strip()
        if not name:
            messagebox.showwarning("提示", f"请填写{label}名称")
            return None
        if not tax:
            messagebox.showwarning("提示", f"请填写{label}纳税人识别号")
            return None
        return name, tax

    def _on_generate(self):
        if Document is None:
            messagebox.showerror("缺少依赖", "请先安装 python-docx：\npip install python-docx")
            return

        contract_party = self._validate_party("contract", "合同供应商")
        if not contract_party:
            return
        quote1_party = self._validate_party("quote1", "报价单1供应商")
        if not quote1_party:
            return
        quote2_party = self._validate_party("quote2", "报价单2供应商")
        if not quote2_party:
            return

        buyer = self._buyer.get().strip() or self._buyer_default
        buyer_tax = self._buyer_tax.get().strip() or self._buyer_tax_default
        service_name = self._service_name.get().strip()
        if not service_name:
            messagebox.showwarning("提示", "请填写服务名称")
            return
        business_desc = self._business_desc.get("1.0", tk.END).strip()
        if not business_desc:
            messagebox.showwarning("提示", "请填写业务描述")
            return

        if not self._confirm_save_new_suppliers():
            return

        self._recalc_total()
        totals = getattr(self, "_current_totals", {"contract": 0.0, "quote1": 0.0, "quote2": 0.0})
        sign_date = self._date_var.get().strip()
        date_token = sign_date.replace("年", "").replace("月", "").replace("日", "")

        selected_label = self._project_var.get()
        project = next((p for p in self._project_options if p["label"] == selected_label), self._project_options[0])
        contract_title = project.get("contract_title", "信息技术服务合同")
        quote_title = project.get("quote_title", "信息技术服务报价单")

        docs_config = [
            {
                "name": "contract",
                "title": contract_title,
                "amount_label": "合同金额",
                "party": contract_party,
                "price_index": 2,
                "total_index": 5,
                "suffix": "合同",
            },
            {
                "name": "quote1",
                "title": quote_title,
                "amount_label": "报价金额",
                "party": quote1_party,
                "price_index": 3,
                "total_index": 6,
                "suffix": "报价单1",
            },
            {
                "name": "quote2",
                "title": quote_title,
                "amount_label": "报价金额",
                "party": quote2_party,
                "price_index": 4,
                "total_index": 7,
                "suffix": "报价单2",
            },
        ]

        save_dir = filedialog.askdirectory(title="选择保存文件夹")
        if not save_dir:
            return

        created_files = []
        for cfg in docs_config:
            supplier, supplier_tax = cfg["party"]
            rows_data = self._collect_rows_for_doc(cfg["price_index"], cfg["total_index"])
            data = {
                "title": cfg["title"],
                "amount_label": cfg["amount_label"],
                "supplier": supplier,
                "supplier_tax": supplier_tax,
                "buyer": buyer,
                "buyer_tax": buyer_tax,
                "service_name": service_name,
                "business_desc": business_desc,
                "headers": self._doc_headers,
                "rows": rows_data,
                "total": totals[cfg["name"]],
                "sign_date": sign_date,
            }
            filename = f"{supplier}_{cfg['suffix']}_{date_token}.docx"
            save_path = os.path.join(save_dir, filename)
            generate_document(data, save_path)
            created_files.append(save_path)

        contract_supplier, _ = contract_party
        acceptance_data = {
            "title": "验收报告",
            "buyer": buyer,
            "supplier": contract_supplier,
            "service_name": service_name,
            "business_desc": business_desc,
            "acceptance_headers": self._doc_headers[:2],
            "acceptance_rows": self._collect_acceptance_rows(),
        }
        acceptance_filename = f"{contract_supplier}_验收报告_{date_token}.docx"
        acceptance_save_path = os.path.join(save_dir, acceptance_filename)
        generate_acceptance_report(acceptance_data, acceptance_save_path)
        created_files.append(acceptance_save_path)

        result = "已生成以下文件：\n" + "\n".join(created_files)
        messagebox.showinfo("成功", result)
        if messagebox.askyesno("打开文件夹", "是否立即打开保存目录？"):
            os.startfile(save_dir)
