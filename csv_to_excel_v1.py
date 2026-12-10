import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd


def get_base_dir():
    """取得目前執行程式所在的目錄"""
    return os.path.dirname(os.path.abspath(__file__))


def calc_text_width(text):
    """計算字串顯示寬度（中文字算 2，英數符號算 1）"""
    width = 0
    for ch in str(text):
        width += 2 if ord(ch) > 127 else 1
    return width


def clean_sheet_name(name, used_names):
    """清理 Excel 分頁名稱（移除非法字元、限制 31 字、避免重複）"""
    safe = re.sub(r"[\\/*?:\[\]]", "_", name).strip()
    safe = safe[:31] or "Sheet"

    base = safe
    idx = 1
    while safe in used_names:
        suffix = f"_{idx}"
        safe = base[: 31 - len(suffix)] + suffix
        idx += 1

    used_names.add(safe)
    return safe


def read_csv_auto(filepath):
    """自動嘗試常見編碼讀取 CSV，並保留文字格式避免店號前導零消失"""
    for enc in ("utf-8-sig", "utf-8", "cp950"):
        try:
            return pd.read_csv(filepath, encoding=enc, dtype=str)
        except UnicodeDecodeError:
            continue
    return pd.read_csv(filepath, encoding="utf-8", errors="replace", dtype=str)


def auto_fit_columns(df, worksheet, min_width=10, max_width=60):
    """依標題與資料最大字寬自動調整欄寬"""
    for col_idx, col_name in enumerate(df.columns):
        best_width = calc_text_width(col_name)

        for val in df[col_name].dropna():
            w = calc_text_width(val)
            if w > best_width:
                best_width = w

        final_width = max(min_width, min(best_width + 4, max_width))
        worksheet.set_column(col_idx, col_idx, final_width)


def convert_files_to_excel(
    csv_paths, output_dir, merge_to_one=True, merged_filename="ibon_data.xlsx"
):
    """執行 CSV 轉 Excel，輸出至指定資料夾（預設為執行檔旁的 output）"""
    path = output_dir
    os.makedirs(path, exist_ok=True)

    if merge_to_one:
        output_xlsx = os.path.join(path, merged_filename)
        used_names = set()
        with pd.ExcelWriter(output_xlsx, engine="xlsxwriter") as writer:
            header_fmt = writer.book.add_format(
                {
                    "bold": True,
                    "bg_color": "#2E7D32",
                    "font_color": "#FFFFFF",
                    "border": 1,
                    "align": "center",
                    "valign": "vcenter",
                }
            )

            for csv_path in csv_paths:
                df = read_csv_auto(csv_path)
                raw_name = os.path.splitext(os.path.basename(csv_path))[0]
                sheet_name = clean_sheet_name(raw_name, used_names)

                df.to_excel(writer, sheet_name=sheet_name, index=False)
                ws = writer.sheets[sheet_name]

                for col_idx, col_name in enumerate(df.columns):
                    ws.write(0, col_idx, col_name, header_fmt)
                ws.freeze_panes(1, 0)

                auto_fit_columns(df, ws)
        return output_xlsx
    else:
        for csv_path in csv_paths:
            df = read_csv_auto(csv_path)
            base_name = os.path.splitext(os.path.basename(csv_path))[0]
            single_xlsx = os.path.join(path, f"{base_name}.xlsx")

            with pd.ExcelWriter(single_xlsx, engine="xlsxwriter") as writer:
                df.to_excel(writer, sheet_name="資料", index=False)
                ws = writer.sheets["資料"]
                ws.freeze_panes(1, 0)
                auto_fit_columns(df, ws)
        return path


def main():
    root = tk.Tk()
    root.title("CSV 批次轉 Excel 小工具")
    root.geometry("640x620")
    root.configure(bg="#F1F8F4")

    # 綠色系主色調常數
    BG_MAIN = "#F1F8F4"
    BG_CARD = "#FFFFFF"
    GREEN_DARK = "#1B5E20"
    GREEN_PRIMARY = "#2E7D32"
    GREEN_MEDIUM = "#43A047"
    GREEN_TEAL = "#00796B"
    RED_ALERT = "#C62828"

    base_dir = get_base_dir()
    current_dir = tk.StringVar(value=os.path.join(base_dir, "csv"))
    output_dir_var = tk.StringVar(value=os.path.join(base_dir, "output"))
    merge_var = tk.BooleanVar(value=True)
    check_items = []

    # --- 1. 頂部綠色橫幅 ---
    banner_frame = tk.Frame(root, bg=GREEN_PRIMARY, pady=12)
    banner_frame.pack(fill="x")

    tk.Label(
        banner_frame,
        text="CSV 轉 Excel 批次小工具",
        font=("Microsoft JhengHei", 15, "bold"),
        fg="#FFFFFF",
        bg=GREEN_PRIMARY,
    ).pack()

    tk.Label(
        banner_frame,
        text="勾選 CSV 檔案 ‧ 自動適配欄寬 ‧ 一鍵匯出至 output 資料夾",
        font=("Microsoft JhengHei", 9),
        fg="#DCEDC8",
        bg=GREEN_PRIMARY,
    ).pack()

    # --- 2. 來源與輸出目錄設定 ---
    path_card = tk.LabelFrame(
        root,
        text=" 來源與輸出目錄設定 ",
        font=("Microsoft JhengHei", 10, "bold"),
        fg=GREEN_DARK,
        bg=BG_CARD,
        padx=12,
        pady=8,
        relief="groove",
    )
    path_card.pack(fill="x", padx=15, pady=8)

    # 來源 CSV 目錄列
    src_row = tk.Frame(path_card, bg=BG_CARD)
    src_row.pack(fill="x", pady=(0, 6))

    tk.Label(
        src_row,
        text="CSV 目錄：",
        font=("Microsoft JhengHei", 9, "bold"),
        fg=GREEN_DARK,
        bg=BG_CARD,
        width=10,
        anchor="w",
    ).pack(side="left")

    tk.Entry(
        src_row,
        textvariable=current_dir,
        font=("Consolas", 10),
        bg="#F4FAF6",
        fg="#1E2D24",
        bd=1,
        relief="solid",
    ).pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)

    def load_csv_list():
        for widget in list_inner.winfo_children():
            widget.destroy()
        check_items.clear()

        folder = current_dir.get().strip()
        if not os.path.isdir(folder):
            status_label.config(text=f"目錄不存在：{folder}", fg=RED_ALERT)
            messagebox.showerror("找不到目錄", f"目錄不存在：\n{folder}")
            return

        files = sorted(f for f in os.listdir(folder) if f.lower().endswith(".csv"))
        if not files:
            tk.Label(
                list_inner,
                text="（此目錄下沒有 CSV 檔案）",
                font=("Microsoft JhengHei", 10),
                fg=RED_ALERT,
                bg=BG_CARD,
                pady=20,
            ).pack(anchor="center")
            status_label.config(text="此目錄下沒有 CSV 檔案", fg=RED_ALERT)
            return

        row_colors = ["#F1F8E9", "#E8F5E9", "#E0F2F1", "#F9FBE7"]
        for idx, fname in enumerate(files):
            var = tk.BooleanVar(value=True)
            full_path = os.path.join(folder, fname)
            row_bg = row_colors[idx % len(row_colors)]

            item_frame = tk.Frame(list_inner, bg=row_bg, padx=6, pady=3)
            item_frame.pack(fill="x", pady=2, padx=2)

            cb = tk.Checkbutton(
                item_frame,
                text=fname,
                variable=var,
                font=("Microsoft JhengHei", 10),
                bg=row_bg,
                activebackground=row_bg,
                fg="#1E2D24",
                selectcolor="#FFFFFF",
                anchor="w",
            )
            cb.pack(side="left", fill="x", expand=True)
            check_items.append((var, full_path))

        status_label.config(text=f"已載入 {len(files)} 個 CSV 檔案", fg=GREEN_DARK)

    def browse_src_folder():
        selected = filedialog.askdirectory(initialdir=current_dir.get())
        if selected:
            current_dir.set(selected)
            load_csv_list()

    tk.Button(
        src_row,
        text="瀏覽...",
        font=("Microsoft JhengHei", 9, "bold"),
        bg=GREEN_TEAL,
        fg="white",
        activebackground="#004D40",
        activeforeground="white",
        padx=8,
        command=browse_src_folder,
    ).pack(side="left", padx=(0, 4))

    tk.Button(
        src_row,
        text="重新整理",
        font=("Microsoft JhengHei", 9, "bold"),
        bg=GREEN_MEDIUM,
        fg="white",
        activebackground=GREEN_PRIMARY,
        activeforeground="white",
        padx=8,
        command=load_csv_list,
    ).pack(side="left")

    # 輸出 output 目錄列（預設為執行檔所在目錄下的 output）
    out_row = tk.Frame(path_card, bg=BG_CARD)
    out_row.pack(fill="x")

    tk.Label(
        out_row,
        text="輸出目錄：",
        font=("Microsoft JhengHei", 9, "bold"),
        fg=GREEN_DARK,
        bg=BG_CARD,
        width=10,
        anchor="w",
    ).pack(side="left")

    tk.Entry(
        out_row,
        textvariable=output_dir_var,
        font=("Consolas", 10),
        bg="#F4FAF6",
        fg="#1E2D24",
        bd=1,
        relief="solid",
    ).pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=2)

    def browse_out_folder():
        selected = filedialog.askdirectory(initialdir=output_dir_var.get())
        if selected:
            output_dir_var.set(selected)

    def reset_out_folder():
        default_out = os.path.join(get_base_dir(), "output")
        output_dir_var.set(default_out)
        status_label.config(text=f"已重設輸出目錄：{default_out}", fg=GREEN_DARK)

    tk.Button(
        out_row,
        text="瀏覽...",
        font=("Microsoft JhengHei", 9, "bold"),
        bg=GREEN_TEAL,
        fg="white",
        activebackground="#004D40",
        activeforeground="white",
        padx=8,
        command=browse_out_folder,
    ).pack(side="left", padx=(0, 4))

    tk.Button(
        out_row,
        text="預設 output",
        font=("Microsoft JhengHei", 9, "bold"),
        bg="#689F38",
        fg="white",
        activebackground="#558B2F",
        activeforeground="white",
        padx=6,
        command=reset_out_folder,
    ).pack(side="left")

    # --- 3. 全選 / 全不選 / 合併選項 ---
    ctrl_frame = tk.Frame(root, bg=BG_MAIN, padx=15)
    ctrl_frame.pack(fill="x", pady=(0, 2))

    def toggle_all(state):
        for var, _ in check_items:
            var.set(state)

    tk.Button(
        ctrl_frame,
        text="全選",
        width=8,
        font=("Microsoft JhengHei", 9, "bold"),
        bg=GREEN_MEDIUM,
        fg="white",
        activebackground=GREEN_PRIMARY,
        activeforeground="white",
        command=lambda: toggle_all(True),
    ).pack(side="left", padx=2)

    tk.Button(
        ctrl_frame,
        text="全不選",
        width=8,
        font=("Microsoft JhengHei", 9, "bold"),
        bg="#689F38",
        fg="white",
        activebackground="#558B2F",
        activeforeground="white",
        command=lambda: toggle_all(False),
    ).pack(side="left", padx=2)

    tk.Checkbutton(
        ctrl_frame,
        text="合併成單一 Excel（各檔一個分頁）",
        variable=merge_var,
        font=("Microsoft JhengHei", 9, "bold"),
        fg=GREEN_DARK,
        bg=BG_MAIN,
        activebackground=BG_MAIN,
        selectcolor="#FFFFFF",
    ).pack(side="right")

    # --- 4. 可捲動勾選清單（隨視窗寬度自動填滿） ---
    list_card = tk.LabelFrame(
        root,
        text=" 待轉換檔案清單 ",
        font=("Microsoft JhengHei", 10, "bold"),
        fg=GREEN_DARK,
        bg=BG_CARD,
        padx=8,
        pady=5,
        relief="groove",
    )
    list_card.pack(fill="both", expand=True, padx=15, pady=5)

    canvas = tk.Canvas(list_card, borderwidth=0, highlightthickness=0, bg=BG_CARD)
    scrollbar = tk.Scrollbar(list_card, orient="vertical", command=canvas.yview)
    list_inner = tk.Frame(canvas, bg=BG_CARD)

    win_id = canvas.create_window((0, 0), window=list_inner, anchor="nw")

    def on_inner_configure(event):
        canvas.configure(scrollregion=canvas.bbox("all"))

    def on_canvas_configure(event):
        canvas.itemconfig(win_id, width=event.width)

    list_inner.bind("<Configure>", on_inner_configure)
    canvas.bind("<Configure>", on_canvas_configure)
    canvas.configure(yscrollcommand=scrollbar.set)

    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    # --- 5. 狀態列與一鍵轉換按鈕 ---
    bottom_card = tk.Frame(root, bg=BG_MAIN, padx=15, pady=10)
    bottom_card.pack(fill="x")

    status_label = tk.Label(
        bottom_card,
        text=f"預設輸出位置：{output_dir_var.get()}",
        font=("Microsoft JhengHei", 9, "bold"),
        fg=GREEN_DARK,
        bg=BG_MAIN,
        anchor="w",
    )
    status_label.pack(fill="x", pady=(0, 6))

    def run_convert():
        selected_paths = [path for var, path in check_items if var.get()]
        if not selected_paths:
            status_label.config(text="尚未勾選任何 CSV 檔案", fg=RED_ALERT)
            messagebox.showerror("未勾選檔案", "請至少勾選一個 CSV 檔案！")
            return

        out_dir = output_dir_var.get().strip() or os.path.join(get_base_dir(), "output")

        try:
            status_label.config(text="正在轉換中，請稍候...", fg=GREEN_TEAL)
            root.update_idletasks()

            result_path = convert_files_to_excel(
                selected_paths,
                out_dir,
                merge_to_one=merge_var.get(),
                merged_filename="ibon_data.xlsx",
            )

            status_label.config(
                text=f"轉換完成！已儲存至：{result_path}",
                fg=GREEN_DARK,
            )
            messagebox.showinfo(
                "完成",
                f"已成功轉換 {len(selected_paths)} 個檔案！\n\n儲存位置：\n{result_path}",
            )
        except Exception as e:
            status_label.config(text="轉換失敗，請查看錯誤訊息", fg=RED_ALERT)
            messagebox.showerror("轉換失敗", f"發生錯誤：\n{e}")

    tk.Button(
        bottom_card,
        text="一鍵轉換成 Excel",
        font=("Microsoft JhengHei", 12, "bold"),
        bg=GREEN_PRIMARY,
        fg="white",
        activebackground=GREEN_DARK,
        activeforeground="white",
        relief="raised",
        bd=2,
        height=2,
        command=run_convert,
    ).pack(fill="x")

    if os.path.isdir(current_dir.get()):
        load_csv_list()

    root.mainloop()


if __name__ == "__main__":
    main()
