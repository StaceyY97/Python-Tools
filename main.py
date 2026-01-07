import tkinter as tk
from tkinter import ttk 
from tkinter import filedialog, messagebox
import pandas as pd
import numpy as np
import os
import sys
from openpyxl import load_workbook  
from openpyxl.styles import Alignment, Font, Border, Side
from openpyxl.utils import get_column_letter
import time
import threading
import gc

class ProgressManager:
    """进度管理器"""
    def __init__(self):
        self.current_row = 0
        self.max_row = 100
        self.current_step = 0
        self.total_steps = 2  # 比较 + 格式化
        self._lock = threading.Lock()
        
    def update_progress(self, current, max_val, step=None):
        """更新进度"""
        with self._lock:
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

def fill_merged_cells(df, key_columns):
    """填充合并单元格"""
    df_filled = df.copy()    
    for col in key_columns:
        df_filled[col] = df_filled[col].ffill()    
    return df_filled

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
                progress = min(current, max_val)  # 确保不超过最大值
                progress_bar['value'] = progress
                percent_label.config(text=f"{progress:.1f}%")
                
                # 如果进度完成，关闭对话框
                if progress >= 100:
                    dialog.after(500, dialog.destroy)  # 延迟500ms关闭，确保完成
                else:
                    # 继续更新进度
                    dialog.after(100, update_progress)
            else:
                # 继续等待
                dialog.after(100, update_progress)
        except Exception as e:
            # 如果出现异常，继续更新
            print(f"Progress update error: {e}")
            dialog.after(100, update_progress)
    
    dialog.update_idletasks()
    x = (dialog.winfo_screenwidth() // 2) - (dialog.winfo_width() // 2)
    y = (dialog.winfo_screenheight() // 2) - (dialog.winfo_height() // 2)
    dialog.geometry(f"+{x}+{y}")
    
    # 开始更新进度
    dialog.after(100, update_progress)
    
    return dialog

def set_column_widths(ws):
    """设置列宽"""
    # 定义列宽映射
    column_widths = {
        'A': 8,
        'B': 20,
        'C': 40,
        'D': 40,
        'E': 10,
        'N': 15
    }
    
    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width

def apply_borders_and_font(ws):
    """应用边框和字体样式"""
    # 定义细边框样式
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # 定义字体样式 - Times New Roman
    times_new_roman_font = Font(name='Times New Roman', size=10)
    
    # 获取工作表的最大行和列
    max_row = ws.max_row
    max_col = ws.max_column
    
    # 遍历所有单元格应用样式
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = thin_border
            cell.font = times_new_roman_font

def GetAllSheetValues(ws): 
    """获取工作表的所有值"""
    data = []
    max_col = ws.max_column
    for row in ws.iter_rows(values_only=True):
        data.append(list(row))
    return data,max_col

def CombineCells(ws, Cols):
    """合并单元格并应用格式"""
    if ws.max_row < 2:
        progress_manager.update_progress(100, 100, 1)  # 如果没有数据，直接完成
        return
    
    allValue, max_col = GetAllSheetValues(ws)

    Modifications = []
    mergePairs = []

    # 第一步：识别需要合并的行对
    progress_manager.update_progress(70, 100, 1)  # 开始合并阶段
    
    for i in range(1, len(allValue)-1):
        if allValue[i][max_col-1] == "Before_Modified" and allValue[i+1][max_col-1] == "After_Modified":
            mergePairs.append((i+1, i+2))  # 记录行号，openpyxl从1开始计数

    # 第二步：收集所有修改操作
    completed_operations = 0
    
    for start, end in mergePairs:
        for col in Cols:
            if col < max_col:
                Modifications.append(("merge", start, end, col))
                completed_operations += 1
                
        for col in range(1, max_col + 1):
            if col in Cols:
                continue
            cell1_value = ws.cell(row=start, column=col).value
            cell2_value = ws.cell(row=end, column=col).value
            
            if cell1_value == cell2_value:
                Modifications.append(("merge", start, end, col))
            else:
                Modifications.append(("color_red", start, col))
                Modifications.append(("color_red", end, col))
            completed_operations += 1
            
        # 每处理完一个合并对就更新进度
        if len(mergePairs) > 0:
            progress = 70 + (completed_operations / (len(mergePairs) * max_col * 2)) * 20  # 70% - 90%
            progress_manager.update_progress(progress, 100, 1)

    # 第三步：执行合并操作
    mergeActions = [mod for mod in Modifications if mod[0] == "merge"]  
    colorActions = [mod for mod in Modifications if mod[0] == "color_red"]
    
    total_actions = len(mergeActions) + len(colorActions)
    completed_actions = 0
    
    # 执行合并操作
    for action in mergeActions:
        _, start_row, end_row, col = action
        ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)
        merged_cell = ws.cell(row=start_row, column=col)
        merged_cell.alignment = Alignment(vertical='center', horizontal='left')
        
        completed_actions += 1
        if total_actions > 0:
            progress = 90 + (completed_actions / total_actions) * 10  # 90% - 100%
            progress_manager.update_progress(progress, 100, 1)
    
   # 执行标红的操作
    for action in colorActions:
        _, row_idx, col = action
        cell = ws.cell(row=row_idx, column=col)
        cell.font = Font(name='Times New Roman', size=10, color="FF0000") 
        
        completed_actions += 1
        if total_actions > 0:
            progress = 90 + (completed_actions / total_actions) * 10  # 90% - 100%
            progress_manager.update_progress(progress, 100, 1)
    
    progress_manager.update_progress(100, 100, 1)  # 确保完成时显示100%

def safe_save_workbook(wb, file_path, max_retries=3):
    for attempt in range(max_retries):
        try:
            wb.save(file_path)
            return True
        except PermissionError:
            if attempt < max_retries - 1:
                time.sleep(0.5)  # 等待0.5秒后重试
            else:
                raise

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
        # df_before = pd.read_excel(QR_File_Path[0], sheet_name=SheetName)
        # df_after = pd.read_excel(QR_File_Path[1], sheet_name=SheetName)
        df_before = pd.read_excel(QR_File_Path[0], sheet_name=SheetName, keep_default_na=False)
        df_after = pd.read_excel(QR_File_Path[1], sheet_name=SheetName, keep_default_na=False)

        # 定义关键列和比较列
        if selected_type == "Query Report Comparison":
            key_columns = df_before.columns[:6].tolist() + df_before.columns[10:12].tolist()
            compare_columns = df_before.columns[6:10].tolist() + [col for col in df_before.columns[12:] if col not in key_columns]
            Cols = list(range(1, 7)) + list(range(11, 13))
        elif selected_type in ["Form Status Comparison", "Visit Status Comparison"]:
            key_columns = df_before.columns[:4].tolist() 
            compare_columns = [col for col in df_before if col not in key_columns]
            Cols = list(range(1, 5))
        elif selected_type == "Record Status Comparison":
            key_columns = df_before.columns[:5].tolist() 
            compare_columns = [col for col in df_before if col not in key_columns]
            Cols = list(range(1, 6))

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
        
        # 将结果写入Excel
        output_file = QR_File_Path[2]
        
        # 先检查文件是否存在，如果存在则删除
        if os.path.exists(output_file):
            try:
                os.remove(output_file)
            except PermissionError:
                # 如果文件被占用，等待一下再试
                time.sleep(1)
                os.remove(output_file)
        
        # 创建新的Excel文件
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            diff_df.to_excel(writer, sheet_name='Detailed_Differences', index=False)
        
        # 更新进度
        progress_manager.update_progress(60, 100)

        # 处理格式化
        if DOFormate == "Yes":                
            start_time = time.time()            
            try:
                # 使用不同的方式处理工作簿
                wb = load_workbook(output_file)
                ws = wb["Detailed_Differences"]
                
                # 设置列宽
                set_column_widths(ws)
                
                # 应用边框和字体
                apply_borders_and_font(ws)

                 # 合并单元格
                CombineCells(ws,Cols)
                
                # 使用安全的保存方法
                safe_save_workbook(wb, output_file)
            finally:
                # 确保工作簿被关闭
                if wb:
                    wb.close()
                    wb = None
                # 强制垃圾回收
                gc.collect()
            end_time = time.time()
            print(f"合并单元格和格式设置耗时 {end_time - start_time:.2f} 秒")
        
        progress_manager.update_progress(100, 100) 
        
        # 在主线程中显示完成消息
        if progress_dialog.winfo_exists():
            progress_dialog.after(0, lambda: close_progress_and_show_message(progress_dialog, diff_count))
        else:
            # 如果进度对话框已关闭，直接显示消息
            root = tk.Tk()
            root.withdraw()
            messagebox.showinfo("Completed", f"{diff_count} items have differences.\nDetails can be found in 'Detailed_Differences' sheet")
            root.destroy()
        
    except Exception as e:
        # 在主线程中处理错误
        error_msg = str(e)
        if progress_dialog.winfo_exists():
            progress_dialog.after(0, lambda: handle_error(progress_dialog, error_msg))
        else:
            # 如果进度对话框已关闭，直接显示错误
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("错误", f"发生错误: {error_msg}")
            root.destroy()
    finally:
        # 确保工作簿被正确关闭
        if wb:
            try:
                wb.close()
            except:
                pass
            gc.collect()

def close_progress_and_show_message(progress_dialog, diff_count):
    """关闭进度对话框并显示完成消息"""
    try:
        if progress_dialog.winfo_exists():
            progress_dialog.destroy()
    except:
        pass
    result_message = f"{diff_count} items have differences.\nDetails can be found in 'Detailed_Differences' sheet"
    messagebox.showinfo("Completed", result_message)

def handle_error(progress_dialog, error_message):
    """处理错误"""
    try:
        if progress_dialog.winfo_exists():
            progress_dialog.destroy()
    except:
        pass
    print(f"发生错误: {error_message}")
    messagebox.showerror("错误", f"发生错误: {error_message}")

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
        gc.collect()

if __name__ == "__main__":
    # 创建根窗口但隐藏
    root = tk.Tk()
    root.withdraw()
    
    main()