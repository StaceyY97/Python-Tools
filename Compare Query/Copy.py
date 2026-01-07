import tkinter as tk
from tkinter import filedialog
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, Border, Side
from openpyxl import load_workbook  

def getFileLoc(*files):
    root = tk.Tk()
    root.attributes('-topmost', 1)
    root.withdraw()
    file_paths = []
    for file in files:
        file_path = filedialog.askopenfilename(title=file)
        file_paths.append(file_path)
    return tuple(file_paths)

def fill_merged_cells(df, key_columns):
    df_filled = df.copy()    
    # 对关键列进行前向填充，处理合并单元格
    for col in key_columns:
        df_filled[col] = df_filled[col].fillna(method='ffill')    
    return df_filled

def compare_sheets_and_create_diff(df1, df2):   
    key_columns = df1.columns[:6].tolist() + df1.columns[10:12].tolist()
    
    # 处理合并单元格
    df1_filled = fill_merged_cells(df1, key_columns)
    df2_filled = fill_merged_cells(df2, key_columns)
    
    # 创建合并键
    df1_filled['merge_key'] = df1_filled[key_columns].astype(str).apply('\n'.join, axis=1)
    df2_filled['merge_key'] = df2_filled[key_columns].astype(str).apply('\n'.join, axis=1)
    
    # 合并两个DataFrame
    merged = pd.merge(df1_filled, df2_filled, on='merge_key', how='outer', 
                     suffixes=('_Before', '_After'), indicator=True)
    
    # 获取比较列（A-L之后的列）
    compare_columns = df1.columns[6:10].tolist() + [col for col in df1.columns[12:] if col not in key_columns]
    
    # 使用apply比较每一行
    def compare_row(row):
        differences = []
        
        # 检查是否只存在于一个表中
        if row['_merge'] == 'left_only':
            for col in compare_columns:
                differences.append({
                    'column': col,
                    'Before_value': row[col + '_Before'],
                    'After_value': np.nan,
                    'change_type': 'deleted'
                })
        elif row['_merge'] == 'right_only':
            for col in compare_columns:
                differences.append({
                    'column': col,
                    'Before_value': np.nan,
                    'After_value': row[col + '_After'],
                    'change_type': 'added'
                })
        else:
            # 两个表都存在的行，比较具体值
            for col in compare_columns:
                val1 = row[col + '_Before']
                val2 = row[col + '_After']
                
                # 处理NaN值比较
                if pd.isna(val1) and pd.isna(val2):
                    continue
                elif pd.isna(val1) or pd.isna(val2) or val1 != val2:
                    if pd.isna(val1):
                        change_type = 'Null_Before'
                    elif pd.isna(val2):
                        change_type = 'Null_After'
                    else:
                        change_type = 'modified'
                    differences.append({
                        'column': col,
                        'Before_value': val1,
                        'After_value': val2,
                        'change_type': change_type
                    })
        return differences
    
    # 应用比较函数
    merged['differences'] = merged.apply(compare_row, axis=1)
    
    # 筛选出有差异的行
    diff_rows = merged[merged['differences'].apply(len) > 0]
    
    # 创建差异报告DataFrame
    diff_report = []

    report = pd.DataFrame(df1[1:], columns=df1[0])  # 第一行作为列名
    
    for idx,row in diff_rows.iterrows():
        # 获取键列值
        key_data = {}
        for col in key_columns:
            before_col = col + '_Before'
            after_col = col + '_After'
            if before_col in row and not pd.isna(row[before_col]):
                report[col] = row[before_col]
            elif after_col in row and not pd.isna(row[after_col]):
                report[col] = row[after_col]
            else:
                report[col] = 'MISSING'
        
        # 为每个差异列添加行
        for diff in row['differences']:
            col_name = diff['column']
            change_type = diff.get('change_type', 'modified')
            
            # 根据变更类型决定如何显示
            if change_type == 'deleted':
                # 只显示Before的值
                report = df1.copy()

                report['Source'] = "Before"
                report[col_name] = diff['Before_value']
                report['Change_Type'] = change_type
                diff_report.append(row_data)

                # row_data['Compared_Column'] = col_name
                # row_data['Value_Column'] = diff['Before_value']

            elif change_type == 'added':
                # 只显示After的值
                row_data = key_data.copy()
                row_data['Source'] = "After"
                row_data['Compared_Column'] = col_name
                row_data['Value_Column'] = diff['After_value']
                row_data['Change_Type'] = change_type
                diff_report.append(row_data)
            else:
                # 显示Before和After两行
                row1 = key_data.copy()
                row1['Source'] = "Before"
                row1['Compared_Column'] = col_name
                row1['Value_Column'] = diff['Before_value']
                row1['Change_Type'] = change_type
                
                row2 = key_data.copy()
                row2['Source'] = "After"
                row2['Compared_Column'] = col_name
                row2['Value_Column'] = diff['After_value']
                row2['Change_Type'] = change_type
                
                diff_report.extend([row1, row2])
    
    # 创建最终的差异DataFrame
    if diff_report:
        diff_df = pd.DataFrame(diff_report)
        
        # 重新排列列的顺序
        columns_order = key_columns + ['Source', 'Compared_Column', 'Value_Column', 'Change_Type']
        diff_df = diff_df[columns_order]
        
        # 创建一个临时的排序优先级列
        diff_df['_source_order'] = diff_df['Source'].map({'Before': 0, 'After': 1})

        # 使用包含优先级列的排序键
        sort_columns = key_columns + ['Compared_Column', '_source_order']
        diff_df = diff_df.sort_values(by=sort_columns)

        # 删除临时的排序优先级列
        diff_df = diff_df.drop('_source_order', axis=1)

    else:
        # 如果没有差异，创建空的DataFrame
        columns_order = key_columns + ['Source', 'Compared_Column', 'Value_Column', 'Change_Type']
        diff_df = pd.DataFrame(columns=columns_order)
        diff_df.loc[0] = ['No differences'] * len(columns_order)
    
    return diff_df

def main():
    QR_List = ["Queryies Before", "Queryies After","Result"]
    QR_File_Path = getFileLoc(*QR_List)

    # 读取Excel文件
    df_before = pd.read_excel(QR_File_Path[0], sheet_name="All Query Report")
    df_after = pd.read_excel(QR_File_Path[1], sheet_name="All Query Report")

    # 进行比较
    diff_df = compare_sheets_and_create_diff(df_before, df_after)
    
    # 创建摘要报告
    key_columns = df_before.columns[:12].tolist()
    #summary_df = create_summary_report(diff_df, key_columns)
    
    # 计算实际差异数量
    if len(diff_df) == 1 and diff_df.iloc[0, 0] == 'No differences':
        diff_count = 0
    else:
        # 只计算不同的item，而不是所有行
        unique_items = diff_df[diff_df.iloc[:, 0] != 'No differences'][key_columns].drop_duplicates()
        diff_count = len(unique_items)
    
    # 将结果写入Excel
    with pd.ExcelWriter(QR_File_Path[2], mode='a', if_sheet_exists='replace') as writer:
        diff_df.to_excel(writer, sheet_name='Detailed_Differences', index=False)
        #summary_df.to_excel(writer, sheet_name='Change_Summary', index=False)
    
    print(f" {diff_count} items have differences.")
    print("details can be found in 'Detailed_Differences' sheet")
    #print("Summary can be found in 'Change_Summary' sheet")

    # wb = load_workbook(QR_File_Path[2])  
    # ws = wb["Detailed_Differences"]
    # CombineCells(ws)
    # wb.save(QR_File_Path[2])

    # print("Combine completed.")


if __name__ == "__main__":
    main()