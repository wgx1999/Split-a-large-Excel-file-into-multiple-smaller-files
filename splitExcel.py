import pandas as pd

# 读取原始Excel文件，不指定标题行
df = pd.read_excel('input.xlsx', header=None)

# 保存原始标题行
header_row = df.iloc[0]

# 计算需要分割成多少个文件
num_files = (len(df) - 1) // 9900 + 1

# 分割数据并保存到多个Excel文件
for i in range(num_files):
    start_index = i * 9900
    end_index = min((i + 1) * 9900, len(df))
    new_df = df.iloc[start_index:end_index]

    # 确保每个文件的数据都不重复
    new_df = new_df.drop_duplicates()

    # 保存分割后的Excel文件，保持原始标题行
    new_df.to_excel(f'output_{i + 1}.xlsx', index=False, header=header_row)

print('分割完成，生成了', num_files, '个文件。')
