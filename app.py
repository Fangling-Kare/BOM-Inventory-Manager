import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import sqlite3
import os
import tempfile
from collections import defaultdict
from typing import Optional, List, Dict

# ── 颜色定义 ──
GREEN = "#d4edda"
YELLOW = "#fff3cd"
RED = "#f8d7da"


class BOMApp:
    # ── 配置常量 ──
    DB_TABLE = "components"
    REQUIRED_BOM_COLS = ["Quantity", "Comment", "Footprint", "Value"]
    EXPORT_COLUMNS = ["No.", "需求数量", "型号(Comment)", "封装(Footprint)", "值(Value)", "库存数量", "匹配状态"]

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("BOM 库存管理工具")
        self.root.geometry("1200x700")
        self.root.minsize(900, 500)

        self.bom_df: Optional[pd.DataFrame] = None
        self.db_df: Optional[pd.DataFrame] = None
        self.result_df: Optional[list] = None

        self.bom_path = tk.StringVar()
        self.db_path = tk.StringVar()

        self._build_ui()

    # ═══════════════════════════════════════════
    # UI 构建
    # ═══════════════════════════════════════════
    def _build_ui(self) -> None:
        # ── 顶部：文件选择区 ──
        top_frame = ttk.Frame(self.root, padding=10)
        top_frame.pack(fill=tk.X)

        # BOM 文件行
        bom_frame = ttk.Frame(top_frame)
        bom_frame.pack(fill=tk.X, pady=2)
        ttk.Label(bom_frame, text="BOM 文件:", width=10).pack(side=tk.LEFT)
        ttk.Entry(bom_frame, textvariable=self.bom_path, state="readonly").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5)
        )
        ttk.Button(bom_frame, text="选择...", command=self._select_bom).pack(side=tk.LEFT)

        # 数据库文件行
        db_frame = ttk.Frame(top_frame)
        db_frame.pack(fill=tk.X, pady=2)
        ttk.Label(db_frame, text="数据库:", width=10).pack(side=tk.LEFT)
        ttk.Entry(db_frame, textvariable=self.db_path, state="readonly").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5)
        )
        ttk.Button(db_frame, text="选择...", command=self._select_db).pack(side=tk.LEFT)

        # 匹配按钮
        btn_frame = ttk.Frame(top_frame)
        btn_frame.pack(fill=tk.X, pady=(8, 4))
        self.match_btn = ttk.Button(btn_frame, text="开始匹配", command=self._do_match)
        self.match_btn.pack(side=tk.LEFT)

        # ── 统计栏 ──
        self.stats_frame = ttk.Frame(self.root, padding=(10, 0))
        self.stats_frame.pack(fill=tk.X)
        self.stats_label = ttk.Label(
            self.stats_frame, text="", font=("Microsoft YaHei UI", 10, "bold")
        )
        self.stats_label.pack(anchor=tk.W)

        # ── 表格区域 ──
        tree_frame = ttk.Frame(self.root, padding=(10, 5))
        tree_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("No.", "需求数量", "型号(Comment)", "封装(Footprint)", "值(Value)", "库存数量", "匹配状态")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=20)

        # 列标题和宽度
        col_widths = [50, 70, 200, 150, 100, 80, 180]
        for col, width in zip(columns, col_widths):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=width, anchor="center")

        # 滚动条
        vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        # 颜色 tag
        self.tree.tag_configure("green", background=GREEN)
        self.tree.tag_configure("yellow", background=YELLOW)
        self.tree.tag_configure("red", background=RED)

        # ── 底部：导出按钮 ──
        bottom_frame = ttk.Frame(self.root, padding=10)
        bottom_frame.pack(fill=tk.X)
        ttk.Button(bottom_frame, text="导出 Excel", command=self._export_excel).pack(
            side=tk.LEFT, padx=(0, 10)
        )
        ttk.Button(bottom_frame, text="导出 CSV", command=self._export_csv).pack(side=tk.LEFT)

    # ═══════════════════════════════════════════
    # 文件选择
    # ═══════════════════════════════════════════
    def _select_bom(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 BOM Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if path:
            self.bom_path.set(path)
            self._parse_bom(path)

    def _select_db(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 库存数据库",
            filetypes=[("SQLite 数据库", "*.db"), ("所有文件", "*.*")],
        )
        if path:
            self.db_path.set(path)
            self._parse_db(path)

    # ═══════════════════════════════════════════
    # 数据解析
    # ═══════════════════════════════════════════
    def _parse_bom(self, path: str) -> None:
        try:
            df = pd.read_excel(path)
            df.columns = [str(c).strip() for c in df.columns]

            missing = [c for c in self.REQUIRED_BOM_COLS if c not in df.columns]
            if missing:
                messagebox.showerror("错误", f"BOM 表缺少关键列: {', '.join(missing)}")
                return

            self.bom_df = df.dropna(how="all")
            messagebox.showinfo("成功", f"BOM 表已加载: {len(self.bom_df)} 行")
        except Exception as e:
            messagebox.showerror("错误", f"读取 BOM 文件失败:\n{e}")

    def _parse_db(self, path: str) -> None:
        tmp_path = None
        try:
            # 复制到临时文件避免锁定
            fd, tmp_path = tempfile.mkstemp(suffix=".db")
            with os.fdopen(fd, "wb") as dst:
                with open(path, "rb") as src:
                    dst.write(src.read())

            conn = sqlite3.connect(tmp_path)
            cursor = conn.cursor()
            cursor.execute(
                f"SELECT name FROM sqlite_master WHERE type='table' AND name='{self.DB_TABLE}'"
            )
            if not cursor.fetchone():
                messagebox.showerror("错误", f"数据库中未找到 '{self.DB_TABLE}' 表")
                conn.close()
                return

            self.db_df = pd.read_sql_query(
                f"SELECT model, package, category, quantity FROM {self.DB_TABLE}", conn
            )
            conn.close()
            messagebox.showinfo("成功", f"数据库已加载: {len(self.db_df)} 个元件")
        except Exception as e:
            messagebox.showerror("错误", f"读取数据库失败:\n{e}")
        finally:
            if tmp_path and os.path.exists(tmp_path):
                try:
                    os.unlink(tmp_path)
                except Exception:
                    pass

    # ═══════════════════════════════════════════
    # 匹配引擎
    # ═══════════════════════════════════════════
    def _do_match(self) -> None:
        if self.bom_df is None:
            messagebox.showwarning("提示", "请先选择 BOM Excel 文件")
            return
        if self.db_df is None:
            messagebox.showwarning("提示", "请先选择库存数据库")
            return

        # 匹配期间禁用按钮并显示等待光标
        self.match_btn.config(state=tk.DISABLED, text="匹配中...")
        self.root.config(cursor="watch")
        self.root.update_idletasks()

        try:
            db_models_raw = self.db_df["model"].dropna().tolist()
            db_df_indexed = self.db_df.set_index(
                self.db_df["model"].str.strip().str.lower()
            )

            # 构建模糊匹配前缀索引：将 DB 模型按首字母分桶
            prefix_index: Dict[str, List[str]] = defaultdict(list)
            for dm in db_models_raw:
                key = dm.strip().lower()
                if key:
                    prefix_index[key[0]].append(key)

            results = []

            for _, row in self.bom_df.iterrows():
                comment = str(row.get("Comment", "")).strip()
                quantity = row.get("Quantity", "")
                footprint = row.get("Footprint", "")
                value = row.get("Value", "")
                no = row.get("No.", "")

                if not comment or comment.lower() == "nan":
                    results.append([no, quantity, comment, footprint, value, 0, "型号缺失", "red"])
                    continue

                comment_key = comment.lower()

                # 1. 精确匹配
                if comment_key in db_df_indexed.index:
                    db_row = db_df_indexed.loc[comment_key]
                    if isinstance(db_row, pd.DataFrame):
                        db_row = db_row.iloc[db_row["quantity"].argmax()]
                    results.append(
                        [no, quantity, comment, footprint, value, int(db_row["quantity"]), "精确匹配", "green"]
                    )
                    continue

                # 2. 模糊匹配 — 仅在首字母相同的桶内查找
                fuzzy_matches = []
                candidates = prefix_index.get(comment_key[0], [])
                for db_key in candidates:
                    if comment_key.startswith(db_key) or db_key.startswith(comment_key):
                        fuzzy_matches.append(db_key)

                if fuzzy_matches:
                    best_qty = 0
                    best_model = ""
                    for fm in fuzzy_matches:
                        db_row = db_df_indexed.loc[fm]
                        if isinstance(db_row, pd.DataFrame):
                            qty = int(db_row["quantity"].iloc[db_row["quantity"].argmax()])
                        else:
                            qty = int(db_row["quantity"])
                        if qty > best_qty:
                            best_qty = qty
                            best_model = fm
                    results.append(
                        [no, quantity, comment, footprint, value, best_qty, f"近似匹配 ({best_model})", "yellow"]
                    )
                    continue

                # 3. 无匹配
                results.append([no, quantity, comment, footprint, value, 0, "需购买", "red"])

            self.result_df = results
            self._refresh_table()
        finally:
            self.match_btn.config(state=tk.NORMAL, text="开始匹配")
            self.root.config(cursor="")

    # ═══════════════════════════════════════════
    # 刷新表格
    # ═══════════════════════════════════════════
    def _refresh_table(self) -> None:
        # 清空
        for item in self.tree.get_children():
            self.tree.delete(item)

        exact_count = 0
        fuzzy_count = 0
        missing_count = 0

        for row in self.result_df:
            tag = row[-1]  # "green", "yellow", "red"
            self.tree.insert("", tk.END, values=row[:-1], tags=(tag,))

            if tag == "green":
                exact_count += 1
            elif tag == "yellow":
                fuzzy_count += 1
            else:
                missing_count += 1

        self.stats_label.config(
            text=f"有库存: {exact_count}    |    近似匹配: {fuzzy_count}    |    需购买: {missing_count}"
        )

    # ═══════════════════════════════════════════
    # 导出
    # ═══════════════════════════════════════════
    def _export_excel(self) -> None:
        if self.result_df is None:
            messagebox.showwarning("提示", "没有可导出的数据")
            return

        path = filedialog.asksaveasfilename(
            title="导出 Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialfile="BOM库存匹配结果.xlsx",
        )
        if not path:
            return

        try:
            export_data = [row[:-1] for row in self.result_df]  # 去掉 tag
            export_df = pd.DataFrame(export_data, columns=self.EXPORT_COLUMNS)
            export_df.to_excel(path, index=False, sheet_name="BOM库存匹配结果")
            messagebox.showinfo("成功", f"已导出到:\n{path}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败:\n{e}")

    def _export_csv(self) -> None:
        if self.result_df is None:
            messagebox.showwarning("提示", "没有可导出的数据")
            return

        path = filedialog.asksaveasfilename(
            title="导出 CSV",
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")],
            initialfile="BOM库存匹配结果.csv",
        )
        if not path:
            return

        try:
            export_data = [row[:-1] for row in self.result_df]
            export_df = pd.DataFrame(export_data, columns=self.EXPORT_COLUMNS)
            export_df.to_csv(path, index=False, encoding="utf-8-sig")
            messagebox.showinfo("成功", f"已导出到:\n{path}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败:\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = BOMApp(root)
    root.mainloop()