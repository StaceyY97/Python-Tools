import tkinter as tk
from tkinter import ttk 
from tkinter import filedialog, messagebox
import pandas as pd
import numpy as np
import os
import sys
from openpyxl import load_workbook  
from openpyxl.styles import Alignment, Font
import time

def resource_path(relative_path):
    """获取资源的绝对路径，用于PyInstaller打包后定位资源文件"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def getFileLoc(*files):
    root = tk.Tk()
    root.attributes('-topmost', 1)
    root.withdraw()
    file_paths = []
    for file in files:
        file_path = filedialog.askopenfilename(
            title=file,
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if not file_path:  # 用户取消选择
            return None
        file_paths.append(file_path)
    return tuple(file_paths)

def fill_merged_cells(df, key_columns):
    df_filled = df.copy()    
    for col in key_columns:
        df_filled[col] = df_filled[col].fillna(method='ffill')    
    return df_filled

def compare_sheets_and_create_diff(df1, df2, key_columns, compare_columns):       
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
            for col in compare_columns:
                val1 = row[col + '_Before']
                val2 = row[col + '_After']
                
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
    
    merged['differences'] = merged.apply(compare_row, axis=1)
    diff_rows = merged[merged['differences'].apply(len) > 0]
    
    diff_report = []

    for idx, row in diff_rows.iterrows():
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
        
        change_type_overall = row['_merge']
        
        if change_type_overall == 'left_only':
            before_row = {}
            for col in df1.columns:
                if col in key_columns:
                    before_row[col] = key_data[col]
                else:
                    before_row[col] = row[col + '_Before'] if col + '_Before' in row else np.nan
            before_row['Change_Type'] = 'Before (deleted)'
            diff_report.append(before_row)
            
        elif change_type_overall == 'right_only':
            after_row = {}
            for col in df1.columns:
                if col in key_columns:
                    after_row[col] = key_data[col]
                else:
                    after_row[col] = row[col + '_After'] if col + '_After' in row else np.nan
            after_row['Change_Type'] = 'After (added)'
            diff_report.append(after_row)
            
        else:
            before_row = {}
            for col in df1.columns:
                if col in key_columns:
                    before_row[col] = key_data[col]
                else:
                    before_row[col] = row[col + '_Before']
            before_row['Change_Type'] = 'Before_Modified'
            diff_report.append(before_row)
            
            after_row = {}
            for col in df1.columns:
                if col in key_columns:
                    after_row[col] = key_data[col]
                else:
                    after_row[col] = row[col + '_After']
            after_row['Change_Type'] = 'After_Modified'
            diff_report.append(after_row)
    
    if diff_report:
        diff_df = pd.DataFrame(diff_report)
        columns_order = df1.columns.tolist() + ['Change_Type']
        diff_df = diff_df[columns_order]
        
        diff_df['_source_order'] = diff_df['Change_Type'].map({
            'Before (deleted)': 0, 
            'Before_Modified': 1, 
            'After_Modified': 2, 
            'After (added)': 3
        })
        
        sort_columns = key_columns + ['_source_order']
        diff_df = diff_df.sort_values(by=sort_columns)
        diff_df = diff_df.drop('_source_order', axis=1)
        
    else:
        columns_order = df1.columns.tolist() + ['Change_Type']
        diff_df = pd.DataFrame(columns=columns_order)
        diff_df.loc[0] = ['No differences'] * len(columns_order)
    
    return diff_df

def show_selection_dialog():
    result = {"Type": None
              ,"DoFormate": None}
    
    def on_confirm():
        result["Type"] = entry_Project.get()
        result["DoFormate"] = entry_Project_2.get()
        dialog.destroy()
    
    dialog = tk.Toplevel()
    dialog.title("Pick the Report Type")
    dialog.resizable(False, False)
    
    dialog.transient()
    dialog.grab_set()
    
    label = tk.Label(dialog, text="Select Report Type:")
    label.grid(row=0, column=0, columnspan=2, padx=5, pady=5)
    
    entry_Project = ttk.Combobox(dialog, state='readonly', width=25)
    entry_Project['values'] = ["Query Report Comparison", "Form Status Comparison","Record Status Comparison","Visit Status Comparison"]
    entry_Project.grid(row=1, column=0, columnspan=2, padx=5, pady=5)
    entry_Project.current(0)

    label = tk.Label(dialog, text="Do Formate?(Will take 10 mins more if yes)")
    label.grid(row=2, column=0, columnspan=2, padx=5, pady=5)

    entry_Project_2 = ttk.Combobox(dialog, state='readonly', width=25)
    entry_Project_2['values'] = ["Yes", "No"]
    entry_Project_2.grid(row=3, column=0, columnspan=2, padx=5, pady=5)
    entry_Project_2.current(0)
    
    confirm_button = ttk.Button(dialog, text="Confirm", command=on_confirm)
    confirm_button.grid(row=4, column=0, padx=5, pady=10)
    
    cancel_button = ttk.Button(dialog, text="Cancel", command=dialog.destroy)
    cancel_button.grid(row=4, column=1, padx=5, pady=10)
    
    dialog.update_idletasks()
    x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
    y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
    dialog.geometry(f"+{x}+{y}")
    
    dialog.wait_window(dialog)
    return result

def CombineCells(ws):
    if ws.max_row < 2:
        return
    Cols = list(range(1,7))+list(range(11,13))
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        change_type = row[ws.max_column -1].value
        if change_type == "Before_Modified":
            merge_start = row[0].row
            merge_End = merge_start+1
            for Col in Cols:
                ws.merge_cells(start_row=merge_start, start_column=Col, end_row=merge_End, end_column=Col)
                merged_cell = ws.cell(row=merge_start, column=Col)
                merged_cell.alignment = Alignment(vertical='center', horizontal='left')
                # 获取要合并区域的所有单元格值
            cell_values = []
            for Col in range(1, ws.max_column + 1):
                if Col in Cols:
                    continue
                cell_values = [ws.cell(row=merge_start, column=Col).value,ws.cell(row=merge_End, column=Col).value]    
                if all(value == cell_values[0] for value in cell_values):
                    # 所有值相等，进行合并
                    ws.merge_cells(start_row=merge_start, start_column=Col, end_row=merge_End, end_column=Col)
                    merged_cell = ws.cell(row=merge_start, column=Col)
                    merged_cell.alignment = Alignment(vertical='center', horizontal='left')
                else:
                    # 值不相等，将所有单元格字体设置为红色
                    for row in range(merge_start, merge_End + 1):
                        cell = ws.cell(row=row, column=Col)
                        cell.font = Font(color="FF0000")  # 红色

def main():
    try:
        QR_List = ["Before File", "After File", "Compare Result File"]
        QR_File_Path = getFileLoc(*QR_List)

        if not QR_File_Path or any(not path for path in QR_File_Path):
            print("File selection cancelled. Exiting.")
            return
        
        UserValue = show_selection_dialog()
        
        selected_type = UserValue["Type"]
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

        if selected_type == "Query Report Comparison":
            key_columns = df_before.columns[:6].tolist() + df_before.columns[10:12].tolist()
            compare_columns = df_before.columns[6:10].tolist() + [col for col in df_before.columns[12:] if col not in key_columns]
        elif selected_type == "Form Status Comparison" or selected_type == "Visit Status Comparison":
            key_columns = df_before.columns[:4].tolist() 
            compare_columns =[col for col in df_before if col not in key_columns]
        elif selected_type == "Record Status Comparison":
            key_columns = df_before.columns[:5].tolist() 
            compare_columns =[col for col in df_before if col not in key_columns]

        start_time = time.time()
        # 进行比较
        diff_df = compare_sheets_and_create_diff(df_before, df_after, key_columns, compare_columns)
            
        # 计算实际差异数量
        if len(diff_df) == 1 and diff_df.iloc[0, 0] == 'No differences':
            diff_count = 0
        else:
            unique_items = diff_df[diff_df.iloc[:, 0] != 'No differences'][key_columns].drop_duplicates()
            diff_count = len(unique_items)
        
        # 将结果写入Excel
        with pd.ExcelWriter(QR_File_Path[2], mode='a', if_sheet_exists='replace') as writer:
            diff_df.to_excel(writer, sheet_name='Detailed_Differences', index=False)

        end_time = time.time()
        print(f"导出差异耗时 {end_time - start_time:.2f} 秒")

        result_message = f"{diff_count} items have differences.\nDetails can be found in 'Detailed_Differences' sheet"
        print(result_message)
        

        DOFormate = UserValue["DoFormate"]
        if DOFormate == "No":
            messagebox.showinfo("Completed", result_message)            
        elif DOFormate == "Yes":                
            start_time = time.time()
            wb = load_workbook(QR_File_Path[2])  
            ws = wb["Detailed_Differences"]
            CombineCells(ws)
            wb.save(QR_File_Path[2])
            wb.close()
            end_time = time.time()
            print(f"合并单元格耗时 {end_time - start_time:.2f} 秒")

        
    except Exception as e:
        error_message = f"发生错误: {str(e)}"
        print(error_message)
        messagebox.showerror("错误", error_message)

if __name__ == "__main__":
    # 创建根窗口但隐藏
    root = tk.Tk()
    root.withdraw()
    
    main()