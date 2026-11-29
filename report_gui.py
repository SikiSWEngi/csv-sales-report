"""画面でCSVと保存先を選び、売上レポートを作成する。"""

import logging
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from aggregate import OUTPUT, generate_report


BASE_DIR = Path(__file__).resolve().parent


class ReportWindow:
    def __init__(self, root):
        self.root = root
        self.inputs = {}
        self.executor = ThreadPoolExecutor(max_workers=1)
        self.pending = None
        self.output = tk.StringVar(value=str(BASE_DIR / OUTPUT))
        self.status = tk.StringVar()

        root.title("売上レポート作成")
        root.geometry("740x500")
        root.minsize(540, 400)
        root.protocol("WM_DELETE_WINDOW", self.close)

        tk.Label(
            root, text="売上レポート作成", bg="#142643", fg="white",
            font=("", 20, "bold"), anchor="w", padx=20, pady=14,
        ).pack(fill="x")
        panel = ttk.Frame(root, padding=20)
        panel.pack(fill="both", expand=True)
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(1, weight=1)

        ttk.Label(panel, text="入力CSV").grid(row=0, column=0, sticky="w")
        input_box = ttk.Frame(panel)
        input_box.grid(row=1, column=0, sticky="nsew", pady=(6, 0))
        input_box.columnconfigure(0, weight=1)
        input_box.rowconfigure(0, weight=1)

        self.canvas = tk.Canvas(input_box, height=125, highlightthickness=0, borderwidth=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(input_box, orient="vertical", command=self.canvas.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.rows = ttk.Frame(self.canvas)
        rows_window = self.canvas.create_window(0, 0, window=self.rows, anchor="nw")
        self.rows.bind("<Configure>", self.update_scroll_region)
        self.canvas.bind("<Configure>", lambda event: self.canvas.itemconfigure(
            rows_window, width=event.width
        ))

        ttk.Button(panel, text="＋ CSVを追加", command=self.add_input).grid(
            row=2, column=0, sticky="w", pady=(6, 2)
        )
        ttk.Label(panel, text="ファイル名だけの入力は、アプリと同じフォルダから読み込みます。").grid(
            row=3, column=0, sticky="w", pady=(4, 16)
        )

        ttk.Label(panel, text="Excelの保存先").grid(row=4, column=0, sticky="w")
        output_row = ttk.Frame(panel)
        output_row.grid(row=5, column=0, sticky="ew", pady=(6, 16))
        ttk.Entry(output_row, textvariable=self.output).pack(side="left", fill="x", expand=True)
        ttk.Button(output_row, text="保存先を選択…", command=self.choose_output).pack(
            side="left", padx=(8, 0)
        )

        self.run_button = ttk.Button(panel, text="Excelレポートを作成", command=self.run)
        self.run_button.grid(row=6, column=0, sticky="e")
        self.status_label = ttk.Label(panel, textvariable=self.status, justify="left")
        self.status_label.grid(row=7, column=0, sticky="ew", pady=(10, 0))
        panel.bind("<Configure>", lambda event: self.status_label.configure(wraplength=event.width - 40))
        self.add_input()

    def update_scroll_region(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def add_input(self):
        row = ttk.Frame(self.rows, padding=(0, 2, 8, 4))
        row.pack(fill="x")
        value = tk.StringVar()
        self.inputs[row] = value
        entry = ttk.Entry(row, textvariable=value)
        entry.pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="参照…", command=lambda: self.choose_input(value)).pack(
            side="left", padx=(8, 0)
        )
        ttk.Button(row, text="削除", command=lambda: self.remove_input(row)).pack(
            side="left", padx=(4, 0)
        )
        self.root.update_idletasks()
        self.update_scroll_region()
        self.canvas.yview_moveto(1.0)
        entry.focus_set()

    def remove_input(self, row):
        if len(self.inputs) == 1:
            self.inputs[row].set("")
            return
        del self.inputs[row]
        row.destroy()

    def path_from_entry(self, value):
        return BASE_DIR / Path(value.strip()).expanduser()

    def choose_input(self, value):
        selected = filedialog.askopenfilename(
            parent=self.root, title="売上CSVを選択", initialdir=BASE_DIR,
            filetypes=[("CSVファイル", "*.csv"), ("すべてのファイル", "*")],
        )
        if selected:
            value.set(selected)

    def choose_output(self):
        current = self.path_from_entry(self.output.get() or OUTPUT)
        selected = filedialog.asksaveasfilename(
            parent=self.root, title="Excelの保存先を選択",
            initialdir=current.parent, initialfile=current.name, defaultextension=".xlsx",
            filetypes=[("Excelファイル", "*.xlsx")], confirmoverwrite=False,
        )
        if selected:
            self.output.set(selected)

    def run(self):
        inputs = [self.path_from_entry(value.get()) for value in self.inputs.values() if value.get().strip()]
        if not inputs:
            messagebox.showerror("入力CSVを指定", "CSVファイルを1つ以上指定してください。", parent=self.root)
            return
        if not self.output.get().strip():
            messagebox.showerror("保存先を指定", "Excelの保存先を指定してください。", parent=self.root)
            return

        output = self.path_from_entry(self.output.get())
        if output.suffix.lower() != ".xlsx":
            messagebox.showerror("保存先が不正", "出力先の拡張子には .xlsx を指定してください。", parent=self.root)
            return
        if output.resolve() in {path.resolve() for path in inputs}:
            messagebox.showerror("保存先が不正", "入力と出力に同じファイルは指定できません。", parent=self.root)
            return
        error_output = output.with_name(f"{output.stem}_import_errors.xlsx")
        existing = [path for path in (output, error_output) if path.exists()]
        if existing:
            names = "\n".join(str(path) for path in existing)
            if not messagebox.askyesno(
                "上書きの確認",
                f"次のファイルは、集計結果によって上書きされる可能性があります。\n{names}\n続行しますか？",
                parent=self.root,
            ):
                return

        self.run_button.state(["disabled"])
        self.status.set("CSVを取り込んでいます…")
        self.pending = self.executor.submit(generate_report, inputs, output)
        self.root.after(80, self.check_result)

    def check_result(self):
        if not self.pending.done():
            self.root.after(80, self.check_result)
            return

        future, self.pending = self.pending, None
        self.run_button.state(["!disabled"])
        try:
            report = future.result()
        except Exception as error:
            logging.exception("レポートの作成に失敗しました")
            self.status.set("レポートを作成できませんでした。")
            messagebox.showerror("作成エラー", str(error), parent=self.root)
            return

        if not report.detail_count:
            result = "集計できる明細がありません。「要確認」シートをご確認ください。"
        else:
            result = f"{report.detail_count:,} 明細を集計しました（売上合計 {report.sales_total:,} 円）。"
            if report.needs_review:
                result += "\n暫定集計です。「取込結果」「要確認」シートをご確認ください。"
        self.status.set(f"{result}\n保存先  {report.output}")

    def close(self):
        if self.pending is not None:
            messagebox.showinfo("集計中", "処理が終わってから閉じてください。", parent=self.root)
            return
        self.executor.shutdown(wait=False)
        self.root.destroy()


def main():
    root = tk.Tk()
    ReportWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
