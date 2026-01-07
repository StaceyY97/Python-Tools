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
import threading

class ProgressManager:
    """进度管理器"""
    def __init__(self):
        self.current_row = 0
        self.max_row = 100
        self.current_step = 0
        self.total_steps = 2  # 比较 + 格式化
        
    def update_progress(self, current, max_val, step=None):
        """更新进度"""
        self.current_row = current
        self.max_row = max_val
        if step is not None:
            self.current_step = step

progress_manager = ProgressManager()

def resource_path(relative_path):
    """获取资源的绝对路径，用于PyInstaller打包后定位资源文件"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

def getFileLoc(*files):
    """选择文件对话框"""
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

def compare_sheets_and_create_diff(df1, df2, key_columns, compare_columns):       
    """比较两个工作表并创建差异报告"""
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
        diff_df.loc[0] = ['No differences'] + [''] * (len(columns_order) - 1)
    
    return diff_df

def show_selection_dialog():
    """显示选择对话框"""
    result = {"Type": None, "DoFormate": None}
    dialog = None
    
    def on_confirm():
        nonlocal result
        result["Type"] = entry_Project.get()
        result["DoFormate"] = entry_Project_2.get()
        dialog.destroy()
    
    def on_cancel():
        nonlocal result
        result = {"Type": None, "DoFormate": None}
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

    label = tk.Label(dialog, text="Do Format?(Will take more time if yes)")
    label.grid(row=2, column=0, columnspan=2, padx=5, pady=5)

    entry_Project_2 = ttk.Combobox(dialog, state='readonly', width=25)
    entry_Project_2['values'] = ["Yes", "No"]
    entry_Project_2.grid(row=3, column=0, columnspan=2, padx=5, pady=5)
    entry_Project_2.current(0)
    
    confirm_button = ttk.Button(dialog, text="Confirm", command=on_confirm)
    confirm_button.grid(row=4, column=0, padx=5, pady=10)
    
    cancel_button = ttk.Button(dialog, text="Cancel", command=on_cancel)
    cancel_button.grid(row=4, column=1, padx=5, pady=10)
    
    dialog.update_idletasks()
    x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
    y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
    dialog.geometry(f"+{x}+{y}")
    
    dialog.wait_window(dialog)
    return result

def show_progress_dialog():
    """显示进度对话框"""
    dialog = tk.Toplevel()
    dialog.title("Processing")
    dialog.resizable(False, False)
    dialog.transient()
    dialog.grab_set()
    
    # 创建进度标签
    progress_label = tk.Label(dialog, text="处理中，请稍候...")
    progress_label.grid(row=0, column=0, padx=10, pady=5)
    
    # 创建进度条
    progress_bar = ttk.Progressbar(dialog, orient='horizontal', length=300, mode='determinate')
    progress_bar.grid(row=1, column=0, padx=10, pady=5)
    
    # 创建进度百分比标签
    percent_label = tk.Label(dialog, text="0%")
    percent_label.grid(row=2, column=0, padx=10, pady=2)
    
    # 更新进度条的函数
    def update_progress():
        try:
            current = progress_manager.current_row
            max_val = progress_manager.max_row
            
            if max_val > 0:
                progress = (current / max_val) * 100
                progress_bar['value'] = progress
                percent_label.config(text=f"{progress:.1f}%")
                
                # 如果进度完成，关闭对话框
                if progress >= 100:
                    dialog.destroy()
                else:
                    # 继续更新进度
                    dialog.after(100, update_progress)
            else:
                # 继续等待
                dialog.after(100, update_progress)
        except Exception:
            # 如果出现异常，继续更新
            dialog.after(100, update_progress)
    
    dialog.update_idletasks()
    x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
    y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
    dialog.geometry(f"+{x}+{y}")
    
    # 开始更新进度
    dialog.after(100, update_progress)
    
    return dialog

def CombineCells(ws):
    """合并单元格"""
    if ws.max_row < 2:
        return
        
    total_rows = ws.max_row - 2  
    processed_rows = 0
    
    Cols = list(range(1, 7)) + list(range(11, 13))
    
    row_num = 3
    while row_num <= ws.max_row:
        change_type = ws.cell(row=row_num, column=ws.max_column).value
        
        if change_type == "Before_Modified" and row_num + 1 <= ws.max_row:
            merge_start = row_num
            merge_end = merge_start + 1
            
            # 合并关键列
            for col in Cols:
                ws.merge_cells(start_row=merge_start, start_column=col, end_row=merge_end, end_column=col)
                merged_cell = ws.cell(row=merge_start, column=col)
                merged_cell.alignment = Alignment(vertical='center', horizontal='left')
            
            # 检查其他列是否需要合并
            for col in range(1, ws.max_column + 1):
                if col in Cols:
                    continue
                    
                cell1_value = ws.cell(row=merge_start, column=col).value
                cell2_value = ws.cell(row=merge_end, column=col).value
                
                if cell1_value == cell2_value:
                    ws.merge_cells(start_row=merge_start, start_column=col, end_row=merge_end, end_column=col)
                    merged_cell = ws.cell(row=merge_start, column=col)
                    merged_cell.alignment = Alignment(vertical='center', horizontal='left')
                else:
                    # 标记不同的单元格为红色
                    for row in range(merge_start, merge_end + 1):
                        cell = ws.cell(row=row, column=col)
                        cell.font = Font(color="FF0000")
            
            row_num += 2  # 跳过下一行
            processed_rows += 2
        else:
            row_num += 1
            processed_rows += 1
        
        # 更新进度
        if total_rows > 0:
            progress = (processed_rows / total_rows) * 100
            progress_manager.update_progress(progress, 100, 1)

def process_comparison(QR_File_Path, selected_type, DOFormate, progress_dialog):
    """处理比较的主函数"""
    wb = None
    try:
        # 定义工作表名称映射
        sheet_mapping = {
            "Query Report Comparison": "All Query Report",
            "Form Status Comparison": "Form Status Details", 
            "Record Status Comparison": "Record Status Details",
            "Visit Status Comparison": "Visit Status Details"
        }
        
        SheetName = sheet_mapping.get(selected_type)
        if not SheetName:
            raise ValueError(f"未知的报告类型: {selected_type}")
        
        # 更新进度
        progress_manager.update_progress(10, 100)
        
        # 读取Excel文件
        df_before = pd.read_excel(QR_File_Path[0], sheet_name=SheetName)
        df_after = pd.read_excel(QR_File_Path[1], sheet_name=SheetName)

        # 定义关键列和比较列
        if selected_type == "Query Report Comparison":
            key_columns = df_before.columns[:6].tolist() + df_before.columns[10:12].tolist()
            compare_columns = df_before.columns[6:10].tolist() + [col for col in df_before.columns[12:] if col not in key_columns]
        elif selected_type in ["Form Status Comparison", "Visit Status Comparison"]:
            key_columns = df_before.columns[:4].tolist() 
            compare_columns = [col for col in df_before if col not in key_columns]
        elif selected_type == "Record Status Comparison":
            key_columns = df_before.columns[:5].tolist() 
            compare_columns = [col for col in df_before if col not in key_columns]

        # 更新进度
        progress_manager.update_progress(20, 100) 
        
        start_time = time.time()
        # 进行比较
        diff_df = compare_sheets_and_create_diff(df_before, df_after, key_columns, compare_columns)
        # 更新进度
        progress_manager.update_progress(40, 100) 
            
        end_time = time.time()
        print(f"导出差异耗时 {end_time - start_time:.2f} 秒")

        # 计算实际差异数量
        if len(diff_df) == 1 and diff_df.iloc[0, 0] == 'No differences':
            diff_count = 0
        else:
            unique_items = diff_df[diff_df.iloc[:, 0] != 'No differences'][key_columns].drop_duplicates()
            diff_count = len(unique_items)
        
        # 将结果写入Excel - 使用不同的方法避免openpyxl临时文件问题
        output_file = QR_File_Path[2]
        
        # 先检查文件是否存在，如果存在则删除
        if os.path.exists(output_file):
            os.remove(output_file)
        
        # 创建新的Excel文件
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            diff_df.to_excel(writer, sheet_name='Detailed_Differences', index=False)

        # 处理格式化
        if DOFormate == "Yes":                
            start_time = time.time()            
            try:
                # 使用不同的方式处理工作簿
                wb = load_workbook(output_file)
                ws = wb["Detailed_Differences"]
                CombineCells(ws)
                wb.save(output_file)
            finally:
                # 确保工作簿被关闭
                if wb:
                    wb.close()
                    wb = None  # 设置为None，确保垃圾回收
            end_time = time.time()
            print(f"合并单元格耗时 {end_time - start_time:.2f} 秒")
        
        progress_manager.update_progress(100, 100) 
        
        # 使用 after 方法在主线程中关闭进度对话框和显示消息
        progress_dialog.after(0, lambda: close_progress_and_show_message(progress_dialog, diff_count))
        
    except Exception as e:
        # 使用 after 方法在主线程中处理错误
        progress_dialog.after(0, lambda: handle_error(progress_dialog, str(e)))
    finally:
        # 确保工作簿被正确关闭
        if wb:
            try:
                wb.close()
            except:
                pass

def close_progress_and_show_message(progress_dialog, diff_count):
    """关闭进度对话框并显示完成消息"""
    try:
        progress_dialog.destroy()
    except:
        pass
    result_message = f"{diff_count} items have differences.\nDetails can be found in 'Detailed_Differences' sheet"
    messagebox.showinfo("Completed", result_message)

def handle_error(progress_dialog, error_message):
    """处理错误"""
    try:
        progress_dialog.destroy()
    except:
        pass
    print(f"发生错误: {error_message}")
    messagebox.showerror("错误", f"发生错误: {error_message}")

def fill_merged_cells(df, key_columns):
    """填充合并单元格"""
    df_filled = df.copy()    
    for col in key_columns:
        # 使用 ffill() 替代 fillna(method='ffill')
        df_filled[col] = df_filled[col].ffill()    
    return df_filled

def main():
    """主函数"""
    try:
        # 获取文件路径
        QR_List = ["Before File", "After File", "Compare Result File"]
        QR_File_Path = getFileLoc(*QR_List)

        if not QR_File_Path or any(not path for path in QR_File_Path):
            print("File selection cancelled. Exiting.")
            return
        
        # 显示选择对话框
        UserValue = show_selection_dialog()
        
        selected_type = UserValue["Type"]
        if selected_type is None:
            print("No selection made. Exiting.")
            return
        
        DOFormate = UserValue["DoFormate"]
        
        # 显示进度对话框
        progress_dialog = show_progress_dialog()
        
        # 在新线程中执行比较操作
        thread = threading.Thread(
            target=process_comparison, 
            args=(QR_File_Path, selected_type, DOFormate, progress_dialog)
        )
        thread.daemon = True
        thread.start()
        
        # 等待进度对话框关闭
        progress_dialog.wait_window()
        
    except Exception as e:
        error_message = f"发生错误: {str(e)}"
        print(error_message)
        messagebox.showerror("错误", error_message)
    finally:
        # 强制垃圾回收，释放所有资源
        import gc
        gc.collect()

if __name__ == "__main__":
    # 创建根窗口但隐藏
    root = tk.Tk()
    root.withdraw()
    
    main()