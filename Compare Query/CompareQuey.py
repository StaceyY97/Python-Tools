import tkinter as tk
from tkinter import ttk 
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

def compare_sheets_and_create_diff(df1, df2,key_columns,compare_columns):       
    # 处理合并单元格
    df1_filled = fill_merged_cells(df1, key_columns)
    df2_filled = fill_merged_cells(df2, key_columns)
    
    # 创建合并键
    df1_filled['merge_key'] = df1_filled[key_columns].astype(str).apply('\n'.join, axis=1)
    df2_filled['merge_key'] = df2_filled[key_columns].astype(str).apply('\n'.join, axis=1)
    
    # 合并两个DataFrame
    merged = pd.merge(df1_filled, df2_filled, on='merge_key', how='outer', 
                     suffixes=('_Before', '_After'), indicator=True)
        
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

    for idx, row in diff_rows.iterrows():
        # 获取键列值
        key_data = {}
        for col in key_columns:
            before_col = col + '_Before'
            after_col = col + '_After'
            if before_col in row and not pd.isna(row[before_col]):
                key_data[col] = row[before_col]
            elif after_col in row and not pd.isna(row[after_col]):
                key_data[col] = row[after_col]
            else:
                key_data[col] = 'MISSING'
        
        # 根据变更类型处理
        change_type_overall = row['_merge']
        
        if change_type_overall == 'left_only':  # 只在Before中存在（被删除）
            # 创建Before行
            before_row = {}
            # 填充所有列的值
            for col in df1.columns:
                if col in key_columns:
                    before_row[col] = key_data[col]
                else:
                    before_row[col] = row[col + '_Before'] if col + '_Before' in row else np.nan
            before_row['Change_Type'] = 'Before (deleted)'
            diff_report.append(before_row)
            
        elif change_type_overall == 'right_only':  # 只在After中存在（新增）
            # 创建After行
            after_row = {}
            # 填充所有列的值
            for col in df1.columns:
                if col in key_columns:
                    after_row[col] = key_data[col]
                else:
                    after_row[col] = row[col + '_After'] if col + '_After' in row else np.nan
            after_row['Change_Type'] = 'After (added)'
            diff_report.append(after_row)
            
        else:  # 两个表都存在但有差异
            # 创建Before行
            before_row = {}
            for col in df1.columns:
                if col in key_columns:
                    before_row[col] = key_data[col]
                else:
                    before_row[col] = row[col + '_Before']
            before_row['Change_Type'] = 'Before_Modified'
            diff_report.append(before_row)
            
            # 创建After行
            after_row = {}
            for col in df1.columns:
                if col in key_columns:
                    after_row[col] = key_data[col]  # 键列保持不变
                else:
                    after_row[col] = row[col + '_After']
            after_row['Change_Type'] = 'After_Modified'
            diff_report.append(after_row)
    
    # 创建最终的差异DataFrame
    if diff_report:
        diff_df = pd.DataFrame(diff_report)
        
        # 确保列顺序与原始数据一致，加上Change_Type列
        columns_order = df1.columns.tolist() + ['Change_Type']
        diff_df = diff_df[columns_order]
        
        # 创建一个临时的排序优先级列
        diff_df['_source_order'] = diff_df['Change_Type'].map({
            'Before (deleted)': 0, 
            'Before_Modified': 1, 
            'After_Modified': 2, 
            'After (added)': 3
        })
        
        # 使用包含优先级列的排序键
        sort_columns = key_columns + ['_source_order']
        diff_df = diff_df.sort_values(by=sort_columns)
        
        # 删除临时的排序优先级列
        diff_df = diff_df.drop('_source_order', axis=1)
        
    else:
        # 如果没有差异，创建空的DataFrame
        columns_order = df1.columns.tolist() + ['Change_Type']
        diff_df = pd.DataFrame(columns=columns_order)
        diff_df.loc[0] = ['No differences'] * len(columns_order)
    
    return diff_df

def show_selection_dialog():
    result = {"selected_value": None}
    
    def on_confirm():
        result["selected_value"] = entry_Project.get()
        dialog.destroy()
    
    # 使用 Toplevel 而不是 Tk
    dialog = tk.Toplevel()
    dialog.title("Pick the Report Type")
    dialog.resizable(False, False)
    
    # 设置对话框为模态（可选）
    dialog.transient()
    dialog.grab_set()
    
    label = tk.Label(dialog, text="Select Report Type:")
    label.grid(row=0, column=0, columnspan=2, padx=5, pady=5)
    
    entry_Project = ttk.Combobox(dialog, state='readonly', width=25)
    entry_Project['values'] = ["Query Report Comparison", "Form Status Comparison","Record Status Comparison","Visit Status Comparison"]
    entry_Project.grid(row=1, column=0, columnspan=2, padx=5, pady=5)
    entry_Project.current(0)
    
    confirm_button = ttk.Button(dialog, text="Confirm", command=on_confirm)
    confirm_button.grid(row=2, column=0, padx=5, pady=10)
    
    cancel_button = ttk.Button(dialog, text="Cancel", command=dialog.destroy)
    cancel_button.grid(row=2, column=1, padx=5, pady=10)
    
    # 居中显示
    dialog.update_idletasks()
    x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
    y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
    dialog.geometry(f"+{x}+{y}")
    
    # 等待窗口关闭
    dialog.wait_window(dialog)
    return result["selected_value"]

def main():
    QR_List = ["Queryies Before", "Queryies After","Result"]
    QR_File_Path = getFileLoc(*QR_List)

    if QR_File_Path.count("") > 0:
        print("File selection cancelled. Exiting.")
        return
    
    selected_type = show_selection_dialog()
    if selected_type is None:
        print("No selection made. Exiting.")
        return
    elif selected_type == "Query Report Comparison":
        SheetName = "All Query Report"
    elif selected_type == "Form Status Comparison":
        SheetName = "Form Status Details"
    elif selected_type == "Record Status Comparison":
        SheetName = "Record Status Details"
    elif selected_type == "Visit Status Comparison":
        SheetName = "Visit Status Details"
    
    # 读取Excel文件
    df_before = pd.read_excel(QR_File_Path[0], sheet_name=SheetName)
    df_after = pd.read_excel(QR_File_Path[1], sheet_name=SheetName)

   # 使用方法
    if selected_type == "Query Report Comparison":
        key_columns = df_before.columns[:6].tolist() + df_before.columns[10:12].tolist()
        compare_columns = df_before.columns[6:10].tolist() + [col for col in df_before.columns[12:] if col not in key_columns]
    elif selected_type == "Form Status Comparison" or selected_type == "Visit Status Comparison":
        key_columns = df_before.columns[:4].tolist() 
        compare_columns =[col for col in df_before if col not in key_columns]
    elif selected_type == "Record Status Comparison":
        key_columns = df_before.columns[:5].tolist() 
        compare_columns =[col for col in df_before if col not in key_columns]

    # 进行比较
    diff_df = compare_sheets_and_create_diff(df_before, df_after,key_columns,compare_columns)
        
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
    
    print(f" {diff_count} items have differences.")
    print("details can be found in 'Detailed_Differences' sheet")

if __name__ == "__main__":
    main()