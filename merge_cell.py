import pandas as pd

# 方便修改的文件名和列名变量
INPUT_FILE = 'WIRELESS_CHARGE_TX001_bom.xlsx'          # 输入Excel文件名
OUTPUT_FILE = 'data_merged.xlsx'  # 输出Excel文件名

# 需要合并的列名列表，按顺序填写
REQUIRED_COLUMNS = ['值', '耐压', '精度', '材质']

def merge_skip_empty(row):
    parts = [str(row[col]).strip() for col in REQUIRED_COLUMNS if col in row and pd.notna(row[col]) and str(row[col]).strip() != '']
    return '-'.join(parts)

def main():
    try:
        df = pd.read_excel(INPUT_FILE)
        # df = pd.read_excel('data.xlsx')
        print("Excel中的所有列名：", df.columns.tolist())
    except FileNotFoundError:
        print(f"文件'{INPUT_FILE}'未找到，请检查路径和文件名！")
        return

    # 校验是否全部需要列存在
    for col in REQUIRED_COLUMNS:
        if col not in df.columns:
            print(f"缺少必要列：'{col}'，请确认Excel文件格式。")
            return

    df['merged'] = df.apply(merge_skip_empty, axis=1)

    df.to_excel(OUTPUT_FILE, index=False)
    print(f"合并完成，结果已保存到 '{OUTPUT_FILE}'。")
    print(df[REQUIRED_COLUMNS + ['merged']])

if __name__ == "__main__":
    main()
