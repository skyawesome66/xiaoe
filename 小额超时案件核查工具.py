# -*- coding: utf-8 -*-
"""
小额超时案件核查工具
依赖：openpyxl
支持 .xlsx / .xlsm 文件。可用 build_exe.bat 在 Windows 上打包为 EXE。
"""
import os
import re
import csv
import sys
import traceback
from datetime import datetime, date
from pathlib import Path
from decimal import Decimal, InvalidOperation
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    raise SystemExit("缺少 openpyxl，请先运行：pip install openpyxl")

APP_TITLE = "小额超时案件核查工具"
ALIASES = {
    "立案号": ["立案号", "立案编号", "案件立案号", "立案单号"],
    "报案时间": ["报案时间", "出险报案时间", "首次报案时间", "报案日期"],
    "结案时间": ["结案时间", "案件结案时间", "结案日期"],
    "核赔时间": ["核赔时间", "核赔完成时间", "核赔日期", "核赔通过时间"],
    "人伤赔款": ["人伤赔款", "人伤赔款金额", "人伤金额", "人伤赔付金额", "人伤核赔金额"],
    "报案号": ["报案号", "报案编号", "案件报案号"],
    "首次跟踪流入时间": ["首次跟踪流入时间", "首次跟踪时间", "跟踪流入时间", "首次流入时间"],
}

def norm(v):
    return re.sub(r"[\s_\-（）()【】\[\]]+", "", str(v or "")).lower()

def find_header(ws, required_keys, scan_rows=30):
    best_row, best_score = 1, -1
    for r in range(1, min(ws.max_row, scan_rows) + 1):
        vals = [norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        score = 0
        for key in required_keys:
            aliases = [norm(x) for x in ALIASES[key]]
            if any(a and any(a in v or v in a for v in vals if v) for a in aliases):
                score += 1
        if score > best_score:
            best_row, best_score = r, score
    headers = [ws.cell(best_row, c).value for c in range(1, ws.max_column + 1)]
    return best_row, [str(x).strip() if x is not None else f"列{idx+1}" for idx, x in enumerate(headers)], best_score

def guess_col(headers, key):
    aliases = [norm(x) for x in ALIASES[key]]
    for i, h in enumerate(headers):
        nh = norm(h)
        if any(a == nh for a in aliases):
            return i
    for i, h in enumerate(headers):
        nh = norm(h)
        if any(a in nh or nh in a for a in aliases if a):
            return i
    return 0

def parse_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        # Excel serial date
        try:
            from openpyxl.utils.datetime import from_excel
            return from_excel(v)
        except Exception:
            return None
    s = str(v).strip()
    if not s:
        return None
    s = s.replace("年", "-").replace("月", "-").replace("日", "")
    s = s.replace("/", "-").replace(".", "-")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%Y%m%d", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None

def parse_amount(v):
    if v is None or v == "":
        return Decimal("0")
    if isinstance(v, (int, float, Decimal)):
        try: return Decimal(str(v))
        except InvalidOperation: return Decimal("0")
    s = str(v).strip().replace(",", "").replace("，", "")
    s = s.replace("￥", "").replace("¥", "").replace("元", "").replace(" ", "")
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        return Decimal(s)
    except InvalidOperation:
        # 非纯数字金额不擅自计算，按0计并在说明中提示
        return Decimal("0")

def clean_text(v):
    if v is None: return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def read_unl(path):
    """读取 UNL 文本，自动识别常见编码及分隔符。"""
    raw = Path(path).read_bytes()
    decoded = None
    used_encoding = None
    for enc in ("utf-8-sig", "gb18030", "utf-16", "big5", "latin1"):
        try:
            decoded = raw.decode(enc)
            used_encoding = enc
            # latin1 不报错但可能是错误编码，仅作为最后兜底
            if enc != "latin1" or not any("\ufffd" in decoded for _ in [0]):
                break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise ValueError("无法识别 UNL 文件编码。")
    lines = [line for line in decoded.splitlines() if line.strip()]
    if not lines:
        raise ValueError("UNL 文件内容为空。")

    candidates = ["|", "$", "\t", ",", ";", "^"]
    best = None
    best_score = None
    for delim in candidates:
        try:
            parsed = list(csv.reader(lines[:min(len(lines), 300)], delimiter=delim))
            widths = [len(r) for r in parsed if r]
            if not widths:
                continue
            # 偏好列数多、各行列数稳定的分隔符；避免把普通文本中的单个符号误判为分隔符
            from statistics import median
            med = median(widths)
            consistency = sum(1 for w in widths if w == med) / len(widths)
            score = (1 if med >= 2 else 0, consistency, med, candidates.index(delim) * -1)
            if best_score is None or score > best_score:
                best_score = score
                best = delim
        except Exception:
            continue
    if best is None or best_score[0] == 0:
        raise ValueError("未能识别 UNL 分隔符。支持 |、$、制表符、逗号、分号、^。")
    rows = list(csv.reader(lines, delimiter=best))
    # 统一移除每行末尾由终止分隔符产生的空列，保留中间空字段
    rows = [r[:-1] if len(r) > 1 and r[-1] == "" else r for r in rows]
    max_cols = max((len(r) for r in rows), default=0)
    rows = [r + [""] * (max_cols - len(r)) for r in rows]
    return rows, best, used_encoding

def find_unl_header(rows, required_keys, scan_rows=30):
    best_row, best_score = 0, -1
    for ri, row in enumerate(rows[:scan_rows]):
        vals = [norm(v) for v in row]
        score = 0
        for key in required_keys:
            aliases = [norm(x) for x in ALIASES[key]]
            if any(a and any(a == v or a in v or v in a for v in vals if v) for a in aliases):
                score += 1
        if score > best_score:
            best_row, best_score = ri, score
    headers = [str(x).strip() if x is not None else f"列{idx+1}" for idx, x in enumerate(rows[best_row])]
    return best_row, headers, best_score

def load_rows(path, sheet_name, header_row):
    if str(path).lower().endswith(".unl"):
        rows, _, _ = read_unl(path)
        return rows[header_row], rows[header_row + 1:]
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet_name]
    headers = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(v is not None and str(v).strip() for v in vals):
            rows.append(vals)
    wb.close()
    return headers, rows

class App:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("900x760")
        self.root.minsize(820, 680)
        self.paths = {"核赔": "", "自赔": ""}
        self.meta = {}
        self.maps = {}
        self._build()

    def _build(self):
        main = ttk.Frame(self.root, padding=16)
        main.pack(fill="both", expand=True)
        ttk.Label(main, text=APP_TITLE, font=("Microsoft YaHei UI", 19, "bold")).pack(anchor="w")
        ttk.Label(main, text="筛选 ZA 立案号、2026 年报案、未结案案件；按立案号汇总人伤赔款并匹配首次跟踪流入时间。",
                  foreground="#555").pack(anchor="w", pady=(4, 14))

        files = ttk.LabelFrame(main, text="一、选择 Excel 文件", padding=10)
        files.pack(fill="x", pady=5)
        for name in ("核赔", "自赔"):
            row = ttk.Frame(files); row.pack(fill="x", pady=5)
            ttk.Label(row, text=f"{name}文件：", width=12).pack(side="left")
            ent = ttk.Entry(row)
            ent.pack(side="left", fill="x", expand=True, padx=6)
            setattr(self, f"entry_{name}", ent)
            ttk.Button(row, text="浏览…", command=lambda n=name: self.pick(n)).pack(side="left")
            ttk.Button(row, text="读取表头", command=lambda n=name: self.inspect(n)).pack(side="left", padx=(6,0))

        opts = ttk.LabelFrame(main, text="二、核查参数", padding=10)
        opts.pack(fill="x", pady=8)
        rr = ttk.Frame(opts); rr.pack(fill="x")
        ttk.Label(rr, text="报案年份：").pack(side="left")
        self.year_var = tk.StringVar(value=str(datetime.now().year))
        ttk.Entry(rr, textvariable=self.year_var, width=10).pack(side="left")
        ttk.Label(rr, text="超时天数：").pack(side="left", padx=(24,0))
        self.days_var = tk.StringVar(value="15")
        ttk.Entry(rr, textvariable=self.days_var, width=8).pack(side="left")
        ttk.Label(rr, text="小额金额上限：").pack(side="left", padx=(24,0))
        self.amount_var = tk.StringVar(value="5000")
        ttk.Entry(rr, textvariable=self.amount_var, width=10).pack(side="left")
        ttk.Label(opts, text="判定规则：核赔时间－首次跟踪流入时间 > 超时天数，且同一立案号人伤赔款合计 ≤ 金额上限。",
                  foreground="#555").pack(anchor="w", pady=(8,0))

        mapping = ttk.LabelFrame(main, text="三、列名映射（读取表头后自动识别；识别不准可手动修改）", padding=10)
        mapping.pack(fill="both", expand=True, pady=8)
        self.mapping_frame = mapping
        self.mapping_widgets = {}
        self._mapping_placeholder()

        bottom = ttk.Frame(main); bottom.pack(fill="x", pady=(8,0))
        ttk.Button(bottom, text="开始核查并导出 Excel", command=self.run, style="Accent.TButton").pack(side="left")
        ttk.Button(bottom, text="打开结果文件夹", command=self.open_output).pack(side="left", padx=8)
        self.status = tk.StringVar(value="请先选择并读取核赔.unl 和自赔.unl 文件。")
        ttk.Label(main, textvariable=self.status, foreground="#176B3A", wraplength=850).pack(anchor="w", pady=(12,0))

    def _mapping_placeholder(self):
        ttk.Label(self.mapping_frame, text="分别点击两个文件旁边的“读取表头”，程序会自动识别字段并显示映射选项。",
                  foreground="#666").pack(anchor="w")

    def pick(self, name):
        p = filedialog.askopenfilename(title=f"选择{name}文件",
            filetypes=[("UNL 文件", "*.unl"), ("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if p:
            self.paths[name] = p
            getattr(self, f"entry_{name}").delete(0, "end")
            getattr(self, f"entry_{name}").insert(0, p)
            self.inspect(name)

    def inspect(self, name):
        p = self.paths.get(name) or getattr(self, f"entry_{name}").get().strip()
        if not p or not os.path.isfile(p):
            messagebox.showwarning("提示", f"请先选择{name}文件。"); return
        self.paths[name] = p
        try:
            required = ["立案号","报案号","报案时间","结案时间","核赔时间","人伤赔款"] if name == "核赔" else ["报案号","首次跟踪流入时间"]
            if p.lower().endswith(".unl"):
                rows, delimiter, encoding = read_unl(p)
                hr, headers, score = find_unl_header(rows, required)
                sheet = None
                self.meta[name] = {"sheet": sheet, "header_row": hr, "headers": headers,
                                   "required": required, "delimiter": delimiter, "encoding": encoding}
                source_desc = f"UNL，分隔符 {repr(delimiter)}，编码 {encoding}"
            else:
                wb = load_workbook(p, read_only=True, data_only=True)
                sheet = wb.sheetnames[0]
                ws = wb[sheet]
                hr, headers, score = find_header(ws, required)
                wb.close()
                self.meta[name] = {"sheet": sheet, "header_row": hr, "headers": headers, "required": required}
                source_desc = f"Excel 工作表“{sheet}”"
            self._render_mappings()
            self.status.set(f"{name}：已读取{source_desc}，表头位于第 {hr+1 if p.lower().endswith(chr(46)+chr(117)+chr(110)+chr(108)) else hr} 行。请核对列名映射。")
        except Exception as e:
            messagebox.showerror("读取失败", f"{name}文件读取失败：{e}")

    def _render_mappings(self):
        for w in self.mapping_frame.winfo_children(): w.destroy()
        self.mapping_widgets = {}
        for name in ("核赔","自赔"):
            if name not in self.meta: continue
            ttk.Label(self.mapping_frame, text=f"{name}文件", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(5,2))
            headers = self.meta[name]["headers"]
            for key in self.meta[name]["required"]:
                row = ttk.Frame(self.mapping_frame); row.pack(fill="x", pady=2)
                ttk.Label(row, text=key+"：", width=18).pack(side="left")
                var = tk.StringVar(value=headers[guess_col(headers,key)] if headers else "")
                cb = ttk.Combobox(row, textvariable=var, values=headers, state="readonly")
                cb.pack(side="left", fill="x", expand=True)
                self.mapping_widgets[(name,key)] = var

    def _col_index(self, name, key):
        headers = self.meta[name]["headers"]
        selected = self.mapping_widgets[(name,key)].get()
        return headers.index(selected)

    def run(self):
        try:
            if any(not self.paths.get(n) or not os.path.isfile(self.paths[n]) for n in ("核赔","自赔")):
                raise ValueError("请先选择核赔和自赔两个 Excel 文件。")
            if any(n not in self.meta for n in ("核赔","自赔")):
                raise ValueError("请先分别选择两个文件并点击“读取表头”。")
            year = int(self.year_var.get())
            days_limit = Decimal(self.days_var.get())
            amount_limit = Decimal(self.amount_var.get())
            if days_limit < 0 or amount_limit < 0: raise ValueError("超时天数和金额上限不能为负数。")

            _, krows = load_rows(self.paths["核赔"], self.meta["核赔"]["sheet"], self.meta["核赔"]["header_row"])
            _, zrows = load_rows(self.paths["自赔"], self.meta["自赔"]["sheet"], self.meta["自赔"]["header_row"])
            ki = {k:self._col_index("核赔",k) for k in self.meta["核赔"]["required"]}
            zi = {k:self._col_index("自赔",k) for k in self.meta["自赔"]["required"]}

            # 自赔：同一报案号出现多次时，取最早的有效首次跟踪流入时间
            self_first = {}
            self_detail = []
            for row in zrows:
                report = clean_text(row[zi["报案号"]]) if zi["报案号"] < len(row) else ""
                dt = parse_date(row[zi["首次跟踪流入时间"]]) if zi["首次跟踪流入时间"] < len(row) else None
                if report and dt:
                    if report not in self_first or dt < self_first[report]:
                        self_first[report] = dt
                    self_detail.append([report, dt])

            # 核赔筛选
            filtered = []
            invalid_amount_count = 0
            for row in krows:
                def val(key):
                    idx = ki[key]
                    return row[idx] if idx < len(row) else None
                claim = clean_text(val("立案号"))
                report = clean_text(val("报案号"))
                report_dt = parse_date(val("报案时间"))
                close_raw = val("结案时间")
                settle_dt = parse_date(val("核赔时间"))
                if not claim.startswith("ZA"): continue
                if not report_dt or report_dt.year != year: continue
                if close_raw is not None and str(close_raw).strip() != "": continue
                if not settle_dt: continue
                raw_amt = val("人伤赔款")
                amt = parse_amount(raw_amt)
                if raw_amt not in (None, "") and amt == 0 and str(raw_amt).strip() not in ("0","0.0","0.00"):
                    invalid_amount_count += 1
                filtered.append({
                    "claim": claim, "report": report, "report_dt": report_dt,
                    "settle_dt": settle_dt, "amount": amt, "raw_amount": raw_amt
                })
            filtered.sort(key=lambda x: x["settle_dt"])

            # 汇总前先按立案号合计；每个立案号仅保留核赔时间最早的一条作展示/报案号匹配依据
            grouped = {}
            for item in filtered:
                g = grouped.setdefault(item["claim"], {"sum": Decimal("0"), "first": item, "items": []})
                g["sum"] += item["amount"]
                g["items"].append(item)
                if item["settle_dt"] < g["first"]["settle_dt"]:
                    g["first"] = item

            results = []
            for claim, g in grouped.items():
                first = g["first"]
                inflow = self_first.get(first["report"])
                gap = (first["settle_dt"] - inflow).total_seconds()/86400 if inflow else None
                over = bool(gap is not None and Decimal(str(gap)) > days_limit and g["sum"] <= amount_limit)
                results.append({
                    "claim": claim, "report": first["report"], "report_dt": first["report_dt"],
                    "settle_dt": first["settle_dt"], "amount": g["sum"], "inflow": inflow,
                    "gap": gap, "status": "小额超时" if over else ("未匹配自赔" if inflow is None else "不符合小额超时"),
                    "count": len(g["items"])
                })
            results.sort(key=lambda x: x["settle_dt"])
            overdue = [x for x in results if x["status"] == "小额超时"]
            unmatched = [x for x in results if x["status"] == "未匹配自赔"]

            out = os.path.join(os.path.dirname(self.paths["核赔"]), f"小额超时核查结果_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
            self.write_output(out, results, overdue, filtered, self_detail, year, days_limit, amount_limit,
                              invalid_amount_count, unmatched)
            self.status.set(f"核查完成：筛选核赔记录 {len(filtered)} 条，立案号去重后 {len(results)} 件，小额超时 {len(overdue)} 件。")
            messagebox.showinfo("核查完成", f"结果已导出：\n{out}\n\n筛选记录：{len(filtered)} 条\n去重案件：{len(results)} 件\n小额超时：{len(overdue)} 件\n未匹配自赔：{len(unmatched)} 件")
            self.output_path = out
        except Exception as e:
            messagebox.showerror("核查失败", f"{e}\n\n{traceback.format_exc()}")

    def write_output(self, path, results, overdue, filtered, self_detail, year, days_limit, amount_limit, invalid_count, unmatched):
        wb = Workbook()
        ws = wb.active; ws.title = "核查结果"
        headers = ["立案号","匹配报案号","报案时间","核赔时间","首次跟踪流入时间","核赔-流入间隔天数","人伤赔款合计（元）","核赔原始记录数","核查结论"]
        ws.append(headers)
        for x in results:
            ws.append([x["claim"], x["report"], x["report_dt"], x["settle_dt"], x["inflow"],
                       round(x["gap"], 4) if x["gap"] is not None else None,
                       float(x["amount"]), x["count"], x["status"]])
        self.style_sheet(ws)

        ws2 = wb.create_sheet("小额超时清单")
        ws2.append(headers)
        for x in overdue:
            ws2.append([x["claim"], x["report"], x["report_dt"], x["settle_dt"], x["inflow"],
                        round(x["gap"],4), float(x["amount"]), x["count"], x["status"]])
        self.style_sheet(ws2)

        ws3 = wb.create_sheet("核赔筛选明细")
        ws3.append(["立案号","报案号","报案时间","核赔时间","人伤赔款"])
        for x in filtered:
            ws3.append([x["claim"], x["report"], x["report_dt"], x["settle_dt"], float(x["amount"])])
        self.style_sheet(ws3)

        ws4 = wb.create_sheet("自赔首次流入")
        ws4.append(["报案号","首次跟踪流入时间"])
        for x in sorted(self_detail, key=lambda a:a[1]):
            ws4.append(x)
        self.style_sheet(ws4)

        ws5 = wb.create_sheet("处理说明")
        notes = [
            ["项目","说明"],
            ["报案年份", year],
            ["立案号筛选","仅保留以 ZA 开头的立案号"],
            ["报案时间","仅保留指定年份"],
            ["结案时间","仅保留为空的记录"],
            ["排序","核赔明细按核赔时间升序；结果按保留记录的核赔时间升序"],
            ["金额汇总","先按立案号汇总全部筛选记录的人伤赔款，再按立案号去重展示，不因去重丢失汇总金额"],
            ["去重/匹配口径","每个立案号保留核赔时间最早的一条记录作为报案号及核赔时间匹配依据；自赔同一报案号取最早首次跟踪流入时间"],
            ["小额超时条件",f"核赔时间－首次跟踪流入时间 > {days_limit} 天，且立案号人伤赔款合计 ≤ {amount_limit} 元"],
            ["未匹配",f"未匹配自赔案件：{len(unmatched)} 件，不纳入小额超时判定"],
            ["金额提示",f"疑似无法解析的非标准金额单元格：{invalid_count} 个；请检查核赔筛选明细及原始数据"],
            ["日期口径","按自然日计算，使用完整时间差；例如 15天1小时大于15天，恰好15天不算超时"],
        ]
        for r in notes: ws5.append(r)
        self.style_sheet(ws5)
        wb.save(path)

    def style_sheet(self, ws):
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="245B4A")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col in ws.columns:
            max_len = 10
            letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value is not None:
                    max_len = max(max_len, min(len(str(cell.value)) + 2, 38))
                if isinstance(cell.value, datetime):
                    cell.number_format = "yyyy-mm-dd hh:mm:ss"
            ws.column_dimensions[letter].width = max_len

    def open_output(self):
        path = getattr(self, "output_path", "")
        folder = os.path.dirname(path) if path else os.path.dirname(self.paths.get("核赔","") or os.getcwd())
        if os.path.isdir(folder):
            try: os.startfile(folder)
            except Exception: messagebox.showinfo("输出文件夹", folder)
        else:
            messagebox.showinfo("输出文件夹", "请先选择核赔文件。")

def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names(): style.theme_use("vista")
    except Exception: pass
    App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
