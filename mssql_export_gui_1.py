import os
import sys
import traceback
from datetime import datetime

import pandas as pd
import pyodbc
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from tkcalendar import DateEntry


DEFAULT_SHEET = "Targets"


def safe_desktop_dir() -> str:
    home = os.path.expanduser("~")
    desktop = os.path.join(home, "Desktop")
    return desktop if os.path.isdir(desktop) else home


def fmt_filename_ts(dt: datetime) -> str:
    # Windows filename cannot contain ":" so use HH-mm-ss
    return dt.strftime("%Y-%m-%d %H-%M-%S")


def quote_ident(name: str) -> str:
    # MSSQL safe quoting for identifiers
    return f"[{name.replace(']', ']]')}]"

def parse_table_name(table_text: str):
    """
    Accept:
      - "dbo.TableA"
      - "TableA" (default schema dbo)
      - "[dbo].[TableA]" (will normalize)
    Return: (schema, table)
    """
    t = (table_text or "").strip()

    # remove brackets for parsing convenience
    t = t.replace("[", "").replace("]", "")

    if "." in t:
        parts = t.split(".")
        if len(parts) != 2:
            raise ValueError(f"Table 格式錯誤：{table_text}（只接受 schema.table 或 table）")
        schema, table = parts[0].strip(), parts[1].strip()
    else:
        schema, table = "dbo", t.strip()

    if not schema or not table:
        raise ValueError(f"Table 格式錯誤：{table_text}")

    return schema, table

def pick_best_driver(requested: str = "") -> str:
    """
    If user provides driver name (from Excel), use it.
    Otherwise auto-detect installed ODBC drivers and choose the best available:
    18 -> 17 -> 13 -> 11 -> SQL Server
    """
    if requested and requested.strip():
        return requested.strip()

    installed = list(pyodbc.drivers())
    installed_set = set(installed)

    candidates = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "ODBC Driver 13 for SQL Server",
        "ODBC Driver 11 for SQL Server",
        "SQL Server",
    ]
    for d in candidates:
        if d in installed_set:
            return d

    raise RuntimeError(f"找不到可用的 SQL Server ODBC Driver。已安裝：{installed}")


def build_conn_str(driver: str, server: str, database: str, username: str, password: str) -> str:
    # TrustServerCertificate helps for internal/self-signed cert environments
    return (
        f"DRIVER={{{driver}}};"
        f"SERVER={server};"
        f"DATABASE={database};"
        f"UID={username};"
        f"PWD={password};"
        "TrustServerCertificate=yes;"
    )


class ColumnPicker(tk.Toplevel):
    def __init__(self, master, columns, on_confirm):
        super().__init__(master)
        self.title("選擇匯出欄位（預設全選，可拖動）")
        self.geometry("420x520")
        self.resizable(True, True)

        self.columns = columns
        self.on_confirm = on_confirm
        self.vars = {}

        top = ttk.Frame(self)
        top.pack(fill="x", padx=10, pady=8)

        ttk.Button(top, text="全選", command=self.select_all).pack(side="left")
        ttk.Button(top, text="全不選", command=self.select_none).pack(side="left", padx=8)
        ttk.Button(top, text="確認匯出", command=self.confirm).pack(side="right")

        search_frame = ttk.Frame(self)
        search_frame.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Label(search_frame, text="搜尋：").pack(side="left")
        self.search_var = tk.StringVar()
        ent = ttk.Entry(search_frame, textvariable=self.search_var)
        ent.pack(side="left", fill="x", expand=True)
        ent.bind("<KeyRelease>", lambda e: self.render_checks())

        container = ttk.Frame(self)
        container.pack(fill="both", expand=True, padx=10, pady=10)

        self.canvas = tk.Canvas(container, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = ttk.Frame(self.canvas)

        self.scrollable_frame.bind(
            "<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )

        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        for c in columns:
            self.vars[c] = tk.BooleanVar(value=True)

        self.render_checks()

        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

    def _on_mousewheel(self, event):
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def render_checks(self):
        for w in self.scrollable_frame.winfo_children():
            w.destroy()

        keyword = (self.search_var.get() or "").strip().lower()

        for c in self.columns:
            if keyword and keyword not in c.lower():
                continue
            cb = ttk.Checkbutton(self.scrollable_frame, text=c, variable=self.vars[c])
            cb.pack(anchor="w", pady=2)

    def select_all(self):
        for v in self.vars.values():
            v.set(True)

    def select_none(self):
        for v in self.vars.values():
            v.set(False)

    def confirm(self):
        selected = [c for c, v in self.vars.items() if v.get()]
        if not selected:
            messagebox.showwarning("提醒", "至少要勾選一個欄位才能匯出。")
            return
        self.on_confirm(selected)
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("MSSQL Excel 匯出工具")
        self.geometry("720x520")
        self.resizable(True, True)

        self.targets_df = None
        self.current_row = None

        self._build_ui()
        self._log("程式啟動。請先載入 targets.xlsx，或直接按「載入設定」。")

    def _build_ui(self):
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        # 1) Excel config
        f0 = ttk.LabelFrame(root, text="1) 設定檔（Excel）")
        f0.pack(fill="x")

        self.cfg_path = tk.StringVar(value=os.path.join(os.getcwd(), "targets.xlsx"))
        ttk.Entry(f0, textvariable=self.cfg_path).pack(side="left", fill="x", expand=True, padx=(8, 6), pady=8)
        ttk.Button(f0, text="選擇檔案", command=self.pick_cfg).pack(side="left", padx=6, pady=8)
        ttk.Button(f0, text="載入設定", command=self.load_cfg).pack(side="left", padx=6, pady=8)

        # 2) Target dropdown
        f1 = ttk.LabelFrame(root, text="2) 選擇區域/電腦（下拉）")
        f1.pack(fill="x", pady=(10, 0))

        self.target_var = tk.StringVar()
        self.target_cb = ttk.Combobox(f1, textvariable=self.target_var, state="readonly")
        self.target_cb.pack(side="left", fill="x", expand=True, padx=8, pady=8)
        self.target_cb.bind("<<ComboboxSelected>>", lambda e: self.on_target_changed())

        # 3) Time range
        f2 = ttk.LabelFrame(root, text="3) 匯出區間（start_time / end_time）")
        f2.pack(fill="x", pady=(10, 0))

        row = ttk.Frame(f2)
        row.pack(fill="x", padx=8, pady=8)

        ttk.Label(row, text="Start Date:").grid(row=0, column=0, sticky="w")
        self.start_date = DateEntry(row, width=12)
        self.start_date.grid(row=0, column=1, padx=(6, 16), sticky="w")

        ttk.Label(row, text="Start Time (HH:MM:SS):").grid(row=0, column=2, sticky="w")
        self.start_time_str = tk.StringVar(value="00:00:00")
        ttk.Entry(row, textvariable=self.start_time_str, width=10).grid(row=0, column=3, padx=(6, 16), sticky="w")

        ttk.Label(row, text="End Date:").grid(row=1, column=0, sticky="w", pady=(8, 0))
        self.end_date = DateEntry(row, width=12)
        self.end_date.grid(row=1, column=1, padx=(6, 16), sticky="w", pady=(8, 0))

        ttk.Label(row, text="End Time (HH:MM:SS):").grid(row=1, column=2, sticky="w", pady=(8, 0))
        self.end_time_str = tk.StringVar(value="23:59:59")
        ttk.Entry(row, textvariable=self.end_time_str, width=10).grid(row=1, column=3, padx=(6, 16), sticky="w", pady=(8, 0))

        row.grid_columnconfigure(4, weight=1)

        # 4) Output
        f3 = ttk.LabelFrame(root, text="4) 輸出")
        f3.pack(fill="x", pady=(10, 0))

        self.out_dir = tk.StringVar(value=safe_desktop_dir())
        outrow = ttk.Frame(f3)
        outrow.pack(fill="x", padx=8, pady=8)

        ttk.Label(outrow, text="輸出資料夾：").pack(side="left")
        self.use_sql_var = tk.BooleanVar(value=False)
        self.sql_path = tk.StringVar(value="")
        
        sqlrow = ttk.Frame(f3)
        sqlrow.pack(fill="x", padx=8, pady=(0, 8))
        
        ttk.Checkbutton(sqlrow, text="使用 .sql 查詢（略過欄位選擇）", variable=self.use_sql_var).pack(side="left")
        
        ttk.Entry(sqlrow, textvariable=self.sql_path).pack(side="left", fill="x", expand=True, padx=(8, 6))
        
        ttk.Button(sqlrow, text="匯入 .sql", command=self.pick_sql).pack(side="left")
        ttk.Entry(outrow, textvariable=self.out_dir).pack(side="left", fill="x", expand=True, padx=(6, 6))
        ttk.Button(outrow, text="瀏覽", command=self.pick_out_dir).pack(side="left", padx=6)
        ttk.Button(outrow, text="下一步：抓欄位", command=self.fetch_columns).pack(side="right")

        # Status / log
        f4 = ttk.LabelFrame(root, text="狀態/除錯訊息")
        f4.pack(fill="both", expand=True, pady=(10, 0))

        self.log_box = tk.Text(f4, height=10, wrap="word")
        self.log_box.pack(fill="both", expand=True, padx=8, pady=8)

    def _log(self, msg: str):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_box.insert("end", f"[{ts}] {msg}\n")
        self.log_box.see("end")

    def pick_sql(self):
        path = filedialog.askopenfilename(
            title="選擇 SQL 檔案",
            filetypes=[("SQL files", "*.sql"), ("All files", "*.*")]
        )
    
        if path:
            self.sql_path.set(path)
            self.use_sql_var.set(True)
            self._log(f"已選擇 SQL 檔：{path}")

    def export_by_sql_file(self):
        sql_file = (self.sql_path.get() or "").strip()
        if not sql_file or not os.path.isfile(sql_file):
            messagebox.showerror("錯誤", "請先匯入有效的 .sql 檔案。")
            return
    
        # 讀取 SQL（容錯編碼）
        try:
            try:
                sql_text = open(sql_file, "r", encoding="utf-8-sig").read()
            except UnicodeDecodeError:
                sql_text = open(sql_file, "r", encoding="utf-8").read()
        except UnicodeDecodeError:
            sql_text = open(sql_file, "r", encoding="cp950", errors="replace").read()
    
        sql_text = (sql_text or "").strip()
        if not sql_text:
            messagebox.showerror("錯誤", "SQL 檔內容是空的。")
            return
    
        out_dir = self.out_dir.get().strip()
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showerror("錯誤", "輸出資料夾無效，請重新選擇。")
            return
    
        out_path = os.path.join(out_dir, f"{fmt_filename_ts(datetime.now())}_Data.xlsx")
    
        try:
            # =========================
            # 1) 安全檢查：禁止破壞性語法
            # =========================
            # 目的：避免有人塞 INSERT/UPDATE/DELETE/DROP
            # 注意：程式端檢查只是第二道防線，真正防護請用「唯讀帳號」。
            forbidden = {
                        "insert", "update", "delete", "drop",
                        "truncate", "alter", "merge",
                        "exec", "execute",
                        "create"
                    }
            # 簡單但有效：移除字串常值與註解後再掃描關鍵字（避免 'update' 這種字串誤判）
            s = sql_text
    
            # 移除 block comments /* ... */
            import re
            s = re.sub(r"/\*.*?\*/", " ", s, flags=re.S)
    
            # 移除 line comments -- ...
            #（簡化處理：以行為單位砍掉 -- 後面）
            lines = []
            for line in s.splitlines():
                if "--" in line:
                    line = line.split("--", 1)[0]
                lines.append(line)
            s = "\n".join(lines)
    
            # 移除單引號字串 '...'
            #（包含跳脫 ''）
            s = re.sub(r"'.*?(?<!')'(?!')", " ", s, flags=re.S)   # 先粗略砍
            s = re.sub(r"''", " ", s)  # 清掉殘留的 ''
    
            # 掃描禁止字（用單字邊界避免誤判）
            lowered = s.lower()
            for kw in forbidden:
                if re.search(rf"\b{kw}\b", lowered):
                    raise ValueError("FORBIDDEN_SQL")
    
            # =========================
            # 2) 執行 SQL：只允許 1 個結果集
            # =========================
            self._log("開始執行 SQL 檔查詢...")
    
            sql_to_run = "SET NOCOUNT ON;\n" + sql_text
    
            with self._connect() as conn:
                cur = conn.cursor()
                cur.execute(sql_to_run)
    
                result_count = 0
                last_df = None
    
                while True:
                    if cur.description:
                        result_count += 1
                        cols = [d[0] for d in cur.description]
                        rows = cur.fetchall()
                        last_df = pd.DataFrame.from_records(rows, columns=cols)
    
                        # ✅ 更嚴格：超過 1 個結果集就視為不合格
                        if result_count > 1:
                            raise ValueError("MULTI_RESULTSET_NOT_ALLOWED")
    
                    has_next = cur.nextset()
                    if not has_next:
                        break
    
                # ✅ 0 個結果集也視為不合格（代表沒有 SELECT 回傳）
                if result_count == 0 or last_df is None:
                    raise ValueError("NO_RESULTSET")
    
            # 只匯出最後結果（但因為我們限制只能 1 個，所以 last_df 就是唯一那個）
            last_df.to_excel(out_path, index=False)
    
            self._log(f"✅ SQL 檔匯出成功：{out_path}")
            messagebox.showinfo("完成", f"匯出成功：\n{out_path}")
    
        except (pyodbc.Error, ValueError):
            # ✅ 依你要求：不管是語法錯、禁止語法、多結果集、無結果集，一律同一句
            messagebox.showerror("錯誤", "請檢查sql語法是否有誤!!")
            self._log("SQL 檔被拒絕或執行失敗（已顯示統一訊息給使用者）")
            self._log(traceback.format_exc())
    
        except Exception as e:
            # 其他非 SQL 問題（例如寫檔權限/路徑）
            self._log(f"SQL 檔匯出失敗：{e}")
            self._log(traceback.format_exc())
            messagebox.showerror("錯誤", f"SQL 檔匯出失敗：{e}")



    def pick_cfg(self):
        path = filedialog.askopenfilename(
            title="選擇 targets.xlsx",
            filetypes=[("Excel files", "*.xlsx *.xls")],
        )
        if path:
            self.cfg_path.set(path)

    def pick_out_dir(self):
        d = filedialog.askdirectory(title="選擇輸出資料夾", initialdir=self.out_dir.get())
        if d:
            self.out_dir.set(d)

    def load_cfg(self):
        path = self.cfg_path.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showerror("錯誤", f"找不到設定檔：{path}")
            return

        try:
            df = pd.read_excel(path, sheet_name=DEFAULT_SHEET, dtype=str).fillna("")
        except Exception as e:
            self._log(f"讀取 Excel 失敗：{e}")
            messagebox.showerror("錯誤", f"讀取 Excel 失敗：{e}")
            return

        required = ["TargetName", "Server", "Database", "Username", "Password", "Table", "TimeColumn"]
        missing = [c for c in required if c not in df.columns]
        if missing:
            messagebox.showerror("錯誤", f"Targets sheet 缺少欄位：{', '.join(missing)}")
            return

        self.targets_df = df
        targets = df["TargetName"].tolist()
        self.target_cb["values"] = targets
        if targets:
            self.target_var.set(targets[0])
            self.on_target_changed()

        self._log(f"已載入設定：{path}（共 {len(df)} 筆目標）")

    def on_target_changed(self):
        if self.targets_df is None:
            return
        name = self.target_var.get()
        row = self.targets_df[self.targets_df["TargetName"] == name]
        if row.empty:
            self.current_row = None
            return
        self.current_row = row.iloc[0].to_dict()
        self._log(
            f"已選擇目標：{name}  ->  {self.current_row.get('Server')} / {self.current_row.get('Database')} / "
            f"{self.current_row.get('Schema')}.{self.current_row.get('Table')}"
        )

    def _parse_dt(self, date_entry: DateEntry, time_str: str) -> datetime:
        d = date_entry.get_date()
        t = (time_str or "").strip()

        parts = t.split(":")
        if len(parts) == 2:
            hh, mm = parts
            ss = "00"
        elif len(parts) == 3:
            hh, mm, ss = parts
        else:
            raise ValueError("時間格式請用 HH:MM 或 HH:MM:SS")

        return datetime(d.year, d.month, d.day, int(hh), int(mm), int(ss))

    def _connect(self) -> pyodbc.Connection:
        if not self.current_row:
            raise ValueError("尚未選擇目標。")

        requested_driver = (self.current_row.get("Driver") or "").strip()
        installed = list(pyodbc.drivers())
        self._log(f"本機可用 ODBC Drivers：{installed}")

        driver = pick_best_driver(requested_driver)

        server = self.current_row["Server"].strip()
        database = self.current_row["Database"].strip()
        username = self.current_row["Username"].strip()
        password = self.current_row["Password"].strip()

        conn_str = build_conn_str(driver, server, database, username, password)
        self._log(f"連線字串已建立（選用 Driver={driver}, Server={server}, DB={database}）。")

        conn = pyodbc.connect(conn_str, timeout=8)
        return conn

    def fetch_columns(self):
        if self.targets_df is None:
            self._log("尚未載入設定檔。")
            messagebox.showwarning("提醒", "請先按「載入設定」。")
            return
        if not self.current_row:
            messagebox.showwarning("提醒", "請先下拉選擇目標。")
            return

         # ✅【插入在這裡】SQL 檔模式：完全不管時間、不跳欄位選擇，直接匯出
        if getattr(self, "use_sql_var", None) and self.use_sql_var.get():
            self.export_by_sql_file()
            return
        # ✅ 一定要先初始化，避免 UnboundLocalError
        schema = "dbo"
        table = ""
    
        try:
            start_dt = self._parse_dt(self.start_date, self.start_time_str.get())
            end_dt = self._parse_dt(self.end_date, self.end_time_str.get())
            if start_dt > end_dt:
                messagebox.showerror("錯誤", "start_time 不能晚於 end_time。")
                return
    
            # ✅ 從 Table 解析 schema/table（不新增函式）
            table_text = (self.current_row.get("Table") or "").strip()
            if not table_text:
                raise ValueError("Excel 的 Table 欄位不可空白。")
    
            t = table_text.replace("[", "").replace("]", "")
            if "." in t:
                parts = t.split(".")
                if len(parts) != 2:
                    raise ValueError(f"Table 格式錯誤：{table_text}（只接受 schema.table 或 table）")
                schema = parts[0].strip() or "dbo"
                table = parts[1].strip()
            else:
                schema = "dbo"
                table = t.strip()
    
            self._log("開始連線 MSSQL 以抓取欄位...")
            with self._connect() as conn:
                 cur = conn.cursor()
                 cur.execute("""
                    SELECT COLUMN_NAME
                    FROM INFORMATION_SCHEMA.COLUMNS
                    WHERE TABLE_SCHEMA = ? AND TABLE_NAME = ?
                    ORDER BY ORDINAL_POSITION
                 """, (schema, table))
                 cols = [r[0] for r in cur.fetchall()]
    
            if not cols:
                messagebox.showerror("錯誤", f"抓不到欄位：{schema}.{table}（請確認資料表名稱）")
                return
    
            self._log(f"抓到欄位數：{len(cols)}，開啟欄位選擇視窗（預設全選）。")
    
            def on_confirm(selected_cols):
                self.export_data(selected_cols, start_dt, end_dt)
    
            ColumnPicker(self, cols, on_confirm)
    
        except Exception as e:
            self._log(f"抓欄位失敗：{e}")
            self._log(traceback.format_exc())
            messagebox.showerror("錯誤", f"抓欄位失敗：{e}")


    def export_data(self, selected_cols, start_dt, end_dt):
        # 先初始化，避免未賦值
        schema = "dbo"
        table = ""
    
        # 解析 Table（支援 dbo.Table 或 Table）
        table_text = (self.current_row.get("Table") or "").strip()
        if not table_text:
            messagebox.showerror("錯誤", "Excel 的 Table 欄位不可空白。")
            return
    
        t = table_text.replace("[", "").replace("]", "")
        if "." in t:
            parts = t.split(".")
            if len(parts) != 2:
                messagebox.showerror("錯誤", f"Table 格式錯誤：{table_text}（只接受 schema.table 或 table）")
                return
            schema = parts[0].strip() or "dbo"
            table = parts[1].strip()
        else:
            schema = "dbo"
            table = t.strip()
    
        time_col = (self.current_row.get("TimeColumn") or "").strip()
        if not time_col:
            messagebox.showerror("錯誤", "Excel 的 TimeColumn 欄位不可空白。")
            return
    
        out_dir = self.out_dir.get().strip()
        if not out_dir or not os.path.isdir(out_dir):
            messagebox.showerror("錯誤", "輸出資料夾無效，請重新選擇。")
            return
    
        # ✅ 這兩行一定要在 sql 字串之前
        col_sql = ", ".join(quote_ident(c) for c in selected_cols)
        full_table = f"{quote_ident(schema)}.{quote_ident(table)}"
        time_col_sql = quote_ident(time_col)
    
        sql = f"""
        SELECT {col_sql}
        FROM {full_table}
        WHERE {time_col_sql} >= ? AND {time_col_sql} <= ?
        ORDER BY {time_col_sql} ASC
        """
    
        try:
            self._log("開始匯出資料（查詢中）...")
            with self._connect() as conn:
                cur = conn.cursor()
                cur.execute(sql, (start_dt, end_dt))
                rows = cur.fetchall()
                colnames = [d[0] for d in cur.description]
                df = pd.DataFrame.from_records(rows, columns=colnames)
    
            self._log(f"查詢完成：共 {len(df)} 筆。")
    
            now = datetime.now()
            filename = f"{fmt_filename_ts(now)}_Data.xlsx"
            out_path = os.path.join(out_dir, filename)
    
            df.to_excel(out_path, index=False)
    
            # 格式化（可有可無）
            try:
                import openpyxl
                from openpyxl.utils import get_column_letter
    
                wb = openpyxl.load_workbook(out_path)
                ws = wb.active
                ws.freeze_panes = "A2"
                ws.auto_filter.ref = ws.dimensions
    
                for i, col in enumerate(
                    ws.iter_cols(min_row=1, max_row=min(2000, ws.max_row), values_only=True),
                    start=1
                ):
                    max_len = 0
                    for v in col:
                        if v is None:
                            continue
                        max_len = max(max_len, len(str(v)))
                    ws.column_dimensions[get_column_letter(i)].width = min(max(10, max_len + 2), 60)
    
                wb.save(out_path)
            except Exception as fmt_e:
                self._log(f"格式化略過（不影響匯出）：{fmt_e}")
    
            self._log(f"✅ 匯出成功：{out_path}")
            messagebox.showinfo("完成", f"匯出成功：\n{out_path}")
    
        except Exception as e:
            self._log(f"匯出失敗：{e}")
            self._log(traceback.format_exc())
            messagebox.showerror("錯誤", f"匯出失敗：{e}")



if __name__ == "__main__":
    try:
        app = App()
        app.mainloop()
    except Exception as e:
        print("Fatal error:", e)
        traceback.print_exc()
        sys.exit(1)
