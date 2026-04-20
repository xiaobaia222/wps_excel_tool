import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import os

REQUIRED_COLUMNS = ['值', '耐压', '精度', '材质']


def get_col_value(row, col):
    """获取单元格值"""
    val = str(row[col]).strip()
    return val if val else ''


def merge_skip_empty(row):
    parts = []
    for col in REQUIRED_COLUMNS:
        v = get_col_value(row, col)
        if v:
            parts.append(v)
    return '-'.join(parts)


def extract_footprint(row):
    """从 Footprint 或 封装 列中提取冒号后的值"""
    for col in ('Footprint', '封装'):
        if col in row:
            val = str(row[col]).strip()
            if not val:
                return ''
            if ':' in val:
                return val.split(':', 1)[1].strip()
            return val
    return ''


def is_csv(path):
    return path.lower().endswith('.csv')


def read_csv_file(path):
    return pd.read_csv(path, dtype=str, keep_default_na=False)


def read_excel_file(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    headers = []
    for cell in ws[1]:
        headers.append(str(cell.value) if cell.value is not None else "")

    data = []
    for row in ws.iter_rows(min_row=2, values_only=False):
        row_data = []
        for cell in row:
            val = cell.value
            if val is None:
                row_data.append("")
                continue
            nf = cell.number_format or ""
            # 检测百分比格式并还原显示值
            if '%' in nf and isinstance(val, (int, float)):
                row_data.append(f"{val * 100:g}%")
            else:
                row_data.append(str(val))
        data.append(row_data)

    return pd.DataFrame(data, columns=headers)


def read_file(path):
    if is_csv(path):
        return read_csv_file(path)
    return read_excel_file(path)


def write_file(df, path):
    if is_csv(path):
        df.to_csv(path, index=False, encoding='utf-8-sig')
    else:
        df.to_excel(path, index=False)


def select_input_file():
    path = filedialog.askopenfilename(
        title="选择原文件",
        filetypes=[
            ("Excel files", "*.xlsx *.xls"),
            ("CSV files", "*.csv"),
            ("All files", "*.*")
        ]
    )
    if path:
        entry_input.delete(0, tk.END)
        entry_input.insert(0, path)
        suggest_output(path)


def suggest_output(input_path):
    if not entry_output.get().strip() and input_path:
        base, ext = os.path.splitext(input_path)
        default_output = base + "_merged" + ext
        entry_output.delete(0, tk.END)
        entry_output.insert(0, default_output)


def select_output_file():
    path = filedialog.asksaveasfilename(
        title="保存为",
        defaultextension=".xlsx",
        filetypes=[
            ("Excel files", "*.xlsx"),
            ("CSV files", "*.csv"),
            ("All files", "*.*")
        ]
    )
    if path:
        entry_output.delete(0, tk.END)
        entry_output.insert(0, path)


def log(msg):
    text_log.insert(tk.END, msg + "\n")
    text_log.see(tk.END)
    root.update_idletasks()


def run_merge():
    input_path = entry_input.get().strip()
    output_path = entry_output.get().strip()

    if not input_path:
        messagebox.showwarning("提示", "请先选择原文件")
        return
    if not output_path:
        messagebox.showwarning("提示", "请先选择输出文件位置")
        return

    text_log.delete(1.0, tk.END)
    log(f"读取文件: {input_path}")

    try:
        df = read_file(input_path)
    except Exception as e:
        messagebox.showerror("错误", f"读取文件失败:\n{e}")
        log(f"读取失败: {e}")
        return

    log(f"所有列名: {df.columns.tolist()}")

    for col in REQUIRED_COLUMNS:
        if col not in df.columns:
            messagebox.showerror("错误", f"缺少必要列：'{col}'，请确认文件格式。")
            log(f"缺少必要列: {col}")
            return

    df['merged'] = df.apply(merge_skip_empty, axis=1)

    # 单独提取 Footprint/封装 列
    df['footprint'] = df.apply(extract_footprint, axis=1)

    try:
        write_file(df, output_path)
    except Exception as e:
        messagebox.showerror("错误", f"保存文件失败:\n{e}")
        log(f"保存失败: {e}")
        return

    log(f"合并完成，结果已保存到: {output_path}")
    log("\n合并结果预览（前10行）:")
    preview_cols = REQUIRED_COLUMNS + ['merged']
    if any(c in df.columns for c in ('Footprint', '封装')):
        preview_cols.append('footprint')
    preview = df[preview_cols].head(10).to_string(index=False)
    log(preview)

    messagebox.showinfo("完成", f"合并成功！\n已保存到:\n{output_path}")


# ========== GUI 布局 ==========
root = tk.Tk()
root.title("Excel/CSV列合并工具")
root.geometry("700x550")
root.resizable(True, True)

padx = 15
pady = 10

# 输入文件
frame_input = tk.Frame(root)
frame_input.pack(fill=tk.X, padx=padx, pady=pady)
tk.Label(frame_input, text="原文件:").pack(side=tk.LEFT)
entry_input = tk.Entry(frame_input)
entry_input.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
tk.Button(frame_input, text="浏览...", command=select_input_file).pack(side=tk.LEFT)

# 输出文件
frame_output = tk.Frame(root)
frame_output.pack(fill=tk.X, padx=padx, pady=pady)
tk.Label(frame_output, text="输出文件:").pack(side=tk.LEFT)
entry_output = tk.Entry(frame_output)
entry_output.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
tk.Button(frame_output, text="浏览...", command=select_output_file).pack(side=tk.LEFT)

# 执行按钮
btn_run = tk.Button(root, text="执行合并", command=run_merge, bg="#4CAF50", fg="white", font=("Microsoft YaHei", 11, "bold"))
btn_run.pack(pady=15)

# 日志区域
tk.Label(root, text="运行日志:", anchor=tk.W).pack(fill=tk.X, padx=padx)
text_log = scrolledtext.ScrolledText(root, wrap=tk.WORD, state=tk.NORMAL, height=20)
text_log.pack(fill=tk.BOTH, expand=True, padx=padx, pady=(0, 10))

root.mainloop()
