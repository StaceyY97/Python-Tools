import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill
from collections import defaultdict, OrderedDict
import datetime
import os
import sys
import re
import unicodedata
import numpy as np
from concurrent.futures import ThreadPoolExecutor
import threading

class VBAConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("疫情监测系统 - 优化版")
        self.root.geometry("800x600")
        
        self.file_path = None
        self.file_path2 = None
        self.wb = None
        self.wb2 = None
        self.analyseSheet = "FA"
        self.required_sheets = {
            "FA": "FA",
            "Source": "Source",
            "Ledger": "Ledger",
            "Database_Ledger": "Database_Ledger",
            "Database_Code": "Database_Code"
        }
        self.sheets_data = {}
        self.sheet_objects = {}
        self.source_sheet = None
        self.fa_sheet = None
        self.code_sheet = None
        self.memory_sheet = None
        
        # 使用DataFrame存储核心数据
        self.fa_df = None
        self.source_df = None
        self.code_df = None
        self.ledger_df = None
        self.memory_df = None
        
        # 存储数据
        self.parameters = {}
        self.dictionaries = {}
        self.code_dict = {}
        self.memory_dict = {}
        self.township_dict = defaultdict(list)
        self.sheet_devided = defaultdict(list)
        
        # 用于线程安全的锁
        self.lock = threading.Lock()
        
        self.setup_ui()
        
    def setup_ui(self):
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 文件选择区域
        file_frame = ttk.LabelFrame(main_frame, text="文件操作", padding="10")
        file_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        ttk.Button(file_frame, text="选择数据库文件", command=self.select_file).grid(row=0, column=0, padx=5)
        self.file_label = ttk.Label(file_frame, text="未选择文件")
        self.file_label.grid(row=0, column=1, padx=10)
        ttk.Button(file_frame, text="选择分析数据文件", command=self.select_file2).grid(row=0, column=2, padx=5)
        self.file_label2 = ttk.Label(file_frame, text="未选择文件")
        self.file_label2.grid(row=0, column=3, padx=10)
        
        # 进度显示区域
        progress_frame = ttk.LabelFrame(main_frame, text="执行进度", padding="10")
        progress_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        
        self.progress_text = tk.Text(progress_frame, height=15, width=70)
        self.progress_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        scrollbar = ttk.Scrollbar(progress_frame, orient=tk.VERTICAL, command=self.progress_text.yview)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.progress_text.config(yscrollcommand=scrollbar.set)
        
        # 按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=2, column=0, columnspan=2, pady=(10, 0))
        
        ttk.Button(button_frame, text="1. 导入原始数据", 
                  command=lambda: threading.Thread(target=self.run_A_DataImport, daemon=True).start()).grid(row=0, column=0, padx=5)
        ttk.Button(button_frame, text="2. 手动编码匹配", 
                  command=lambda: threading.Thread(target=self.run_B_Coding, daemon=True).start()).grid(row=0, column=1, padx=5)
        ttk.Button(button_frame, text="3. 更新乡镇数据库", 
                  command=lambda: threading.Thread(target=self.run_C_UpdateDatabasePerMiss, daemon=True).start()).grid(row=0, column=2, padx=5)
        ttk.Button(button_frame, text="4. 执行监测并拆分", 
                  command=lambda: threading.Thread(target=self.run_D_DoCheckAndDevide, daemon=True).start()).grid(row=0, column=3, padx=5)
        
        ttk.Button(button_frame, text="完整执行所有步骤", 
                  command=lambda: threading.Thread(target=self.run_all_steps, daemon=True).start()).grid(row=1, column=0, columnspan=4, pady=(10, 0), padx=5)
        
        # 添加进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(button_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.grid(row=2, column=0, columnspan=4, sticky=(tk.W, tk.E), pady=(5, 0))
        
        # 状态栏
        self.status_bar = ttk.Label(main_frame, text="就绪", relief=tk.SUNKEN)
        self.status_bar.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(10, 0))
        
        # 配置网格权重
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(1, weight=1)
        progress_frame.columnconfigure(0, weight=1)
        progress_frame.rowconfigure(0, weight=1)
        
    def select_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.file_path = file_path
            self.file_label.config(text=os.path.basename(file_path))
            self.log_message(f"已选择文件: {file_path}")
            self.status_bar.config(text=f"已选择文件: {os.path.basename(file_path)}")

    def select_file2(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.file_path2 = file_path
            self.file_label2.config(text=os.path.basename(file_path))
            self.log_message(f"已选择文件: {file_path}")
            self.status_bar.config(text=f"已选择文件: {os.path.basename(file_path)}")
            
    def log_message(self, message):
        timestamp = datetime.datetime.now().strftime("%H:%M:%S")
        self.progress_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.progress_text.see(tk.END)
        self.root.update()
        
    def update_progress(self, value, total=None):
        if total:
            percentage = (value / total) * 100
        else:
            percentage = value
        self.progress_var.set(percentage)
        self.root.update()
        
    def load_workbook(self):
        if not self.file_path or not self.file_path2:
            messagebox.showerror("错误", "请先选择Excel文件")
            return False
            
        try:
            self.log_message("正在加载Excel文件...")
            
            # 只加载需要的sheet
            self.wb = load_workbook(self.file_path, data_only=True, read_only=False)
            self.wb2 = load_workbook(self.file_path2, data_only=True, read_only=False)
            
            self.sheets_data.clear()
            self.sheet_objects.clear()
            
            # 批量加载数据到DataFrame - 使用pandas直接读取，速度更快
            for sheet_name in self.required_sheets.values():
                if sheet_name in self.wb.sheetnames:
                    self.sheet_objects[sheet_name] = self.wb[sheet_name]
                    # 一次性读取整个sheet到DataFrame
                    data = list(self.sheet_objects[sheet_name].values)
                    if data:
                        df = pd.DataFrame(data[1:], columns=data[0])
                        self.sheets_data[sheet_name] = df
                        self.log_message(f"加载 {sheet_name}: {len(df)} 行")
            
            # 单独处理FA sheet
            if self.wb2.sheetnames:
                self.fa_sheet = self.wb2.active
                self.sheet_objects['FA'] = self.fa_sheet
                # 一次性读取FA数据
                data = list(self.fa_sheet.values)
                if data:
                    self.fa_df = pd.DataFrame(data[1:], columns=data[0])
                    self.log_message(f"加载 FA: {len(self.fa_df)} 行")
            
            # 设置其他sheet的引用
            if 'Source' in self.sheets_data:
                self.source_sheet = self.sheet_objects['Source']
                self.source_df = self.sheets_data['Source']
            
            if 'Database_Code' in self.sheets_data:
                self.code_sheet = self.sheet_objects['Database_Code']
                self.code_df = self.sheets_data['Database_Code']
                
            if 'Ledger' in self.sheets_data:
                self.ledger_df = self.sheets_data['Ledger']
                
            self.log_message("文件加载完成")
            return True
            
        except Exception as e:
            self.log_message(f"加载文件失败: {str(e)}")
            import traceback
            traceback.print_exc()
            return False
    
    def get_cell_color(self, cell):
        """获取单元格颜色"""
        if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb:
            color = cell.fill.fgColor.rgb
            if color.startswith('FF'):
                return color[2:]
            elif color.startswith('00'):
                return color[6:]
            return color
        return 'FFFFFF'
    
    def initialize_all_parameters(self):
        """初始化所有参数 - 优化版"""
        try:
            self.parameters = {
                'type_flu': self.source_sheet['B2'].value or '',
                'type_handfeet': self.source_sheet['B4'].value or '',
                'type_diar': self.source_sheet['B3'].value or '',
                'group_1': self.source_sheet['A2'].value or '',
                'group_2': self.source_sheet['A3'].value or '',
                'finding_types': {
                    1: self.source_sheet['C2'].value or '',
                    2: self.source_sheet['C3'].value or '',
                    3: self.source_sheet['C4'].value or ''
                },
                'colors': {
                    1: self.get_cell_color(self.source_sheet['C2']),
                    2: self.get_cell_color(self.source_sheet['C3']),
                    3: self.get_cell_color(self.source_sheet['C4'])
                },
                'checkColumns': {}
            }
            
            # 通过列名获取列索引 - 使用DataFrame的列名查找
            column_mapping = {
                'class': self.source_sheet['A7'].value or '',
                'population': self.source_sheet['A8'].value or '',
                'onsetDate': self.source_sheet['A9'].value or '',
                'ill': self.source_sheet['A10'].value or ''
            }
            
            for key, col_name in column_mapping.items():
                if col_name and col_name in self.fa_df.columns:
                    self.parameters['checkColumns'][key] = col_name
                else:
                    self.parameters['checkColumns'][key] = self.fa_df.columns[0] if len(self.fa_df.columns) > 0 else ''
                    self.log_message(f"警告: 列 '{col_name}' 不存在，使用第一列")
            
            # 获取开始和结束检查日期
            start_date = self.source_sheet['B7'].value
            end_date = self.source_sheet['C7'].value
            
            if start_date and end_date:
                try:
                    self.start_date_check = pd.to_datetime(start_date)
                    self.end_date_check = pd.to_datetime(end_date)
                    self.log_message(f"检查日期范围: {self.start_date_check} 至 {self.end_date_check}")
                except:
                    self.start_date_check = pd.Timestamp.min
                    self.end_date_check = pd.Timestamp.now()
                    self.log_message("使用默认日期范围")
            else:
                self.start_date_check = pd.Timestamp.min
                self.end_date_check = pd.Timestamp.now()
                self.log_message("未设置日期范围，使用默认")
            
            self.log_message("参数初始化完成")
            return True
            
        except Exception as e:
            self.log_message(f"参数初始化失败: {str(e)}")
            return False
    
    def delete_out_of_window(self):
        """删除日期范围外的数据 - 优化版，使用DataFrame操作"""
        try:
            if self.fa_df is None or self.fa_df.empty:
                self.log_message("警告: FA数据为空")
                return
            
            # 获取日期列
            date_col = self.parameters['checkColumns']['onsetDate']
            if date_col not in self.fa_df.columns:
                self.log_message(f"错误: 日期列 '{date_col}' 不存在")
                return
            
            # 转换为日期类型
            self.fa_df[date_col] = pd.to_datetime(self.fa_df[date_col], errors='coerce')
            
            # 过滤数据
            original_rows = len(self.fa_df)
            mask = (self.fa_df[date_col] >= self.start_date_check) & (self.fa_df[date_col] <= self.end_date_check)
            self.fa_df = self.fa_df[mask].reset_index(drop=True)
            
            deleted_rows = original_rows - len(self.fa_df)
            self.log_message(f"删除了 {deleted_rows} 行日期范围外的数据，保留了 {len(self.fa_df)} 行数据")
            
        except Exception as e:
            self.log_message(f"删除日期范围外数据失败: {str(e)}")
    
    def normalize_numbers_batch(self, texts):
        """批量处理文本规范化"""
        results = []
        
        for text in texts:
            if not isinstance(text, str):
                results.append("")
                continue
                
            # 全角转半角
            def convert_fullwidth(t):
                result_chars = []
                for char in t:
                    if unicodedata.east_asian_width(char) in ('F', 'W'):
                        if '\u4e00' <= char <= '\u9fff':
                            result_chars.append(char)
                        else:
                            normalized = unicodedata.normalize('NFKD', char)
                            normalized = ''.join(c for c in normalized if not unicodedata.combining(c))
                            result_chars.append(normalized)
                    else:
                        result_chars.append(char)
                return ''.join(result_chars)
            
            text = convert_fullwidth(text)
            
            # 中文数字转阿拉伯数字
            chinese_to_arabic = {
                '十': '1',"二十": "2","三十": "3","四十": "4","五十": "5","六十": "6","七十": "7","八十": "8","九十": "9",
                '一': '1', '壹': '1','二': '2', '贰': '2', '三': '3', '叁': '3','四': '4', '肆': '4',
                '五': '5', '伍': '5','六': '6', '陆': '6','七': '7', '柒': '7','八': '8', '捌': '8','九': '9', '玖': '9'
            }
            
            for cn_num, ar_num in chinese_to_arabic.items():
                if cn_num in text and text.index(cn_num) >= 4:
                    text = text.replace(cn_num, ar_num)
            
            # 年级班级转换
            grade_map = {
                '初1': '7年级', '初2': '8年级', '初3': '9年级',
                '初一': '7年级', '初二': '8年级', '初三': '9年级',
                '高1': '高一', '高2': '高二', '高3': '高三',
            }
            
            for junior, grade in grade_map.items():
                text = text.replace(junior, grade)
            
            # 正则替换
            def replace_n_n(match):
                n1 = match.group(1)
                n2 = match.group(2)
                return f"{n1}年级{n2}班"
            
            pattern = r'(?<!\d)([1-9])\.([1-9]|[1-4][0-9]|50)(?!\d)'
            text = re.sub(pattern, replace_n_n, text)
            pattern2 = r'(?<!\d)([1-9])-([1-9]|[1-4][0-9]|50)(?!\d)'
            text = re.sub(pattern2, replace_n_n, text)
            
            text = text.replace("(", "").replace(")", "")
            results.append(text)
        
        return results
    
    def initial_code_data(self):
        """初始化编码数据 - 优化版"""
        try:
            if self.code_df is None:
                self.log_message("警告: 编码数据为空")
                return
            
            # 批量构建字典
            mask = self.code_df.iloc[:, 0].notna() & self.code_df.iloc[:, 1].notna()
            valid_data = self.code_df[mask]
            
            self.code_dict = dict(zip(
                valid_data.iloc[:, 0].astype(str).str.strip(),
                valid_data.iloc[:, 1].astype(str).str.strip()
            ))
            
            self.log_message(f"编码数据初始化完成: {len(self.code_dict)}条记录")
            
        except Exception as e:
            self.log_message(f"编码数据初始化失败: {str(e)}")
    
    def import_code_to_source(self):
        """将编码导入Source表 - 优化版"""
        try:
            # 获取机构名称
            class_col = self.parameters['checkColumns']['class']
            if class_col not in self.fa_df.columns:
                self.log_message(f"错误: 机构名称列 '{class_col}' 不存在")
                return
            
            org_names = self.fa_df[class_col].dropna().astype(str).str.strip().unique()
            sorted_orgs = np.sort(org_names)
            
            # 准备数据
            missed_orgs = []
            data_to_write = []
            
            for i, org in enumerate(sorted_orgs, start=2):
                org_str = str(org).strip()
                if org_str in self.code_dict:
                    code = self.code_dict[org_str]
                else:
                    code = self.normalize_numbers_batch([org_str])[0]
                    self.code_dict[org_str] = code
                    missed_orgs.append(org_str)
                
                data_to_write.append([org_str, code])
            
            # 批量写入Source表
            # 清空E列和F列旧数据
            for row in range(2, self.source_sheet.max_row + 1):
                self.source_sheet.cell(row=row, column=5).value = None
                self.source_sheet.cell(row=row, column=6).value = None
            
            # 写入新数据
            for i, (org, code) in enumerate(data_to_write, start=2):
                self.source_sheet.cell(row=i, column=5, value=org)
                self.source_sheet.cell(row=i, column=6, value=code)
            
            self.log_message(f"本次检测 {len(sorted_orgs)} 个班级名，已导入Source表，其中{len(missed_orgs)} 个班级需手动编码")
            
        except Exception as e:
            self.log_message(f"导入编码到Source表失败: {str(e)}")
    
    def run_A_DataImport(self):
        try:
            self.log_message("开始执行数据导入...")
            
            if not self.load_workbook():
                return
            
            # 初始化所有参数
            self.initialize_all_parameters()
            
            # 删除日期范围外的数据
            self.delete_out_of_window()
            
            # 初始化编码数据
            self.initial_code_data()
            
            # 导入编码
            self.import_code_to_source()
            
            # 保存文件
            self.wb.save(self.file_path)
            self.log_message("数据导入执行完成")
            
            messagebox.showinfo("提示", 
                "第一步完成！请在Source表中更新编码后（F列）点击'手动编码匹配'按钮。")
                
        except Exception as e:
            self.log_message(f"执行数据导入失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def update_codings(self):
        """更新编码 - 优化版"""
        try:
            # 从Source表读取数据
            if self.source_df is None or len(self.source_df) < 2:
                self.log_message("警告: Source数据不足")
                return
            
            # 获取E列和F列数据
            e_col = self.source_df.columns[4] if len(self.source_df.columns) > 4 else None
            f_col = self.source_df.columns[5] if len(self.source_df.columns) > 5 else None
            
            if e_col is None or f_col is None:
                self.log_message("错误: Source表格式不正确")
                return
            
            # 批量更新字典
            mask = self.source_df[e_col].notna() & self.source_df[f_col].notna()
            new_data = self.source_df[mask]
            
            for idx, row in new_data.iterrows():
                key = str(row[e_col]).strip()
                value = str(row[f_col]).strip()
                self.code_dict[key] = value
            
            # 写入Database_Code表
            if self.code_sheet:
                # 清空旧数据
                self.code_sheet.delete_rows(2, self.code_sheet.max_row)
                
                # 批量写入新数据
                for i, (key, value) in enumerate(self.code_dict.items(), start=2):
                    self.code_sheet.cell(row=i, column=1, value=key)
                    self.code_sheet.cell(row=i, column=2, value=value)
            
            self.log_message(f"编码更新完成: 当前数据清理库共{len(self.code_dict)}个编码对")
            
        except Exception as e:
            self.log_message(f"更新编码失败: {str(e)}")
    
    def initial_township_dict(self):
        """初始化乡镇字典 - 优化版"""
        try:
            if self.ledger_df is None or self.ledger_df.empty:
                self.log_message("警告: Ledger数据为空")
                return
            
            self.township_dict.clear()
            
            # 批量处理
            for _, row in self.ledger_df.iterrows():
                if len(row) >= 2:
                    township = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else None
                    org_name = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else None
                    
                    if township and org_name:
                        self.township_dict[township].append(org_name)
            
            self.log_message(f"乡镇字典初始化完成: {len(self.township_dict)}个乡镇")
            
        except Exception as e:
            self.log_message(f"初始化乡镇字典失败: {str(e)}")
    
    def initial_memory(self):
        """初始化记忆库 - 优化版"""
        try:
            if 'Database_Ledger' not in self.wb.sheetnames:
                self.wb.create_sheet(title='Database_Ledger')
                self.memory_sheet = self.wb['Database_Ledger']
                self.memory_sheet['A1'] = "Key"
                self.memory_sheet['B1'] = "Value"
                self.memory_dict = {}
                self.log_message("创建新的Database_Ledger工作表")
                return
            
            self.memory_sheet = self.wb['Database_Ledger']
            self.memory_dict.clear()
            
            # 一次性读取所有数据
            data = list(self.memory_sheet.values)
            if len(data) > 1:
                df = pd.DataFrame(data[1:], columns=data[0])
                for _, row in df.iterrows():
                    if pd.notna(row.iloc[0]):
                        key = str(row.iloc[0]).strip()
                        value = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""
                        self.memory_dict[key] = value
            
            self.log_message(f"乡镇数据库加载完成: 共{len(self.memory_dict)}条匹配记录")
            
        except Exception as e:
            self.log_message(f"初始化记忆库失败: {str(e)}")
    
    def run_B_Coding(self):
        try:
            self.log_message("执行手动编码匹配...")
            
            if not self.load_workbook():
                return
            
            # 更新编码
            self.update_codings()
            
            # 更新乡镇字典
            self.initial_township_dict()
            
            # 初始化记忆库
            self.initial_memory()
            
            # 输入缺失分类
            missing_codes = self.input_missing_class()
            
            # 保存文件
            self.wb.save(self.file_path)
            self.log_message("手动编码匹配执行完成")
            
            if missing_codes:
                pass
            else:
                messagebox.showinfo("提示", "未发现缺失编码，可以直接执行下一步-执行监测并拆分")
                
        except Exception as e:
            self.log_message(f"执行手动编码匹配失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def input_missing_class(self):
        """输入缺失分类 - 优化版"""
        try:
            # 找出缺失的编码
            missing_codes = OrderedDict()
            class_col = self.parameters['checkColumns']['class']
            
            if class_col in self.fa_df.columns:
                org_names = self.fa_df[class_col].dropna().astype(str).str.strip()
                for org in org_names:
                    code = self.code_dict.get(org, "")
                    if code and code not in self.memory_dict:
                        missing_codes[code] = ""
            
            # 批量写入H列
            start_row = 2
            for i, code in enumerate(missing_codes.keys(), start=start_row):
                if i <= self.source_sheet.max_row:
                    self.source_sheet.cell(row=i, column=8, value=code)
            
            # 清空I列
            for row in range(start_row, self.source_sheet.max_row + 1):
                self.source_sheet.cell(row=row, column=9, value=None)
            
            self.log_message(f"发现 {len(missing_codes)} 个缺失乡镇: 请在Source表I列补充乡镇信息后点击'更新乡镇数据库'按钮。")
            return missing_codes
            
        except Exception as e:
            self.log_message(f"输入缺失分类失败: {str(e)}")
            return OrderedDict()
    
    def update_memory_from_source(self):
        """从Source表更新记忆库 - 优化版"""
        try:
            # 确保Database_Ledger表有标题
            if self.memory_sheet.max_row == 0 or self.memory_sheet['A1'].value != "Key":
                self.memory_sheet['A1'] = "Key"
                self.memory_sheet['B1'] = "Value"
            
            # 批量读取H列和I列的数据
            updates = OrderedDict()
            h_values = []
            i_values = []
            
            for row in range(2, self.source_sheet.max_row + 1):
                h_val = self.source_sheet.cell(row=row, column=8).value
                i_val = self.source_sheet.cell(row=row, column=9).value
                h_values.append(h_val)
                i_values.append(i_val)
            
            # 过滤有效数据
            for h_val, i_val in zip(h_values, i_values):
                if h_val and i_val:
                    key = str(h_val).strip()
                    value = str(i_val).strip()
                    if key not in self.memory_dict:
                        updates[key] = value
            
            # 批量更新记忆库
            new_rows = []
            for key, value in updates.items():
                new_rows.append([key, value])
                self.memory_dict[key] = value
            
            # 批量写入
            if new_rows:
                start_row = self.memory_sheet.max_row + 1
                for i, (key, value) in enumerate(new_rows, start=start_row):
                    self.memory_sheet.cell(row=i, column=1, value=key)
                    self.memory_sheet.cell(row=i, column=2, value=value)
            
            self.log_message(f"记忆库更新完成: 新增{len(updates)}条记录")
            
        except Exception as e:
            self.log_message(f"更新记忆库失败: {str(e)}")
    
    def run_C_UpdateDatabasePerMiss(self):
        try:
            self.log_message("开始执行乡镇数据库更新...")
            
            if not self.load_workbook():
                return
            
            # 更新记忆库
            self.update_memory_from_source()
            
            # 保存文件
            self.wb.save(self.file_path)
            self.log_message("乡镇数据库更新执行完成")
            
            messagebox.showinfo("提示", 
                "记忆库已更新！现在可以点击'执行监测并拆分'按钮进行最终处理。")
                
        except Exception as e:
            self.log_message(f"执行乡镇数据库更新失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def run_D_DoCheckAndDevide(self):
        try:
            self.log_message("开始执行监测并拆分工作表...")
            
            if not self.load_workbook():
                return
            
            # 重新加载记忆库
            self.initial_memory()
            
            # 执行检查
            self.check_and_mark_data()
            
            # 拆分工作表
            self.split_by_township()
            
            # 保存最终文件
            output_path = self.save_results("_final")
            self.log_message(f"监测并拆分执行完成，最终结果保存到: {output_path}")
            
            messagebox.showinfo("完成", 
                f"所有处理已完成！\n最终文件已保存为: {output_path}")
                
        except Exception as e:
            self.log_message(f"执行监测并拆分失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def check_and_mark_data(self):
        """执行数据检查和标记 - 优化版"""
        try:
            if self.fa_df is None or self.fa_df.empty:
                self.log_message("警告: FA数据为空")
                return
            
            # 添加Finding列
            if 'Finding' not in self.fa_df.columns:
                self.fa_df['Finding'] = None
            
            # 添加Color列
            self.fa_df['_Color'] = 'FFFFFF'  # 内部使用的颜色列
            
            # 获取相关列
            class_col = self.parameters['checkColumns']['class']
            population_col = self.parameters['checkColumns']['population']
            date_col = self.parameters['checkColumns']['onsetDate']
            ill_col = self.parameters['checkColumns']['ill']
            
            # 批量处理编码
            if class_col in self.fa_df.columns:
                # 应用编码
                self.fa_df['_Encoded'] = self.fa_df[class_col].apply(
                    lambda x: self.code_dict.get(str(x).strip(), str(x).strip()) if pd.notna(x) else ''
                )
                
                # 添加乡镇列
                self.fa_df['_Township'] = self.fa_df['_Encoded'].apply(
                    lambda x: self.memory_dict.get(x, '') if pd.notna(x) else ''
                )
            
            # 按疾病类型分组检查
            self.check_by_disease_type()
            
            # 将标记写回Excel
            self.write_marks_to_excel()
            
        except Exception as e:
            self.log_message(f"数据检查失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def check_by_disease_type(self):
        """按疾病类型检查 - 优化版"""
        try:
            # 获取疾病类型
            flu_type = self.parameters['type_flu']
            handfeet_type = self.parameters['type_handfeet']
            diar_type = self.parameters['type_diar']
            
            ill_col = self.parameters['checkColumns']['ill']
            
            # 流感检查
            flu_mask = self.fa_df[ill_col] == flu_type
            if flu_mask.any():
                self.check_flu_cases(flu_mask)
            
            # 手足口检查
            handfeet_mask = self.fa_df[ill_col] == handfeet_type
            if handfeet_mask.any():
                self.check_handfeet_cases(handfeet_mask)
            
            # 腹泻检查
            diar_mask = self.fa_df[ill_col] == diar_type
            if diar_mask.any():
                self.check_diar_cases(diar_mask)
                
        except Exception as e:
            self.log_message(f"按疾病类型检查失败: {str(e)}")
    
    def check_flu_cases(self, mask):
        """检查流感病例"""
        try:
            flu_df = self.fa_df[mask].copy()
            
            # 按机构和日期分组
            if '_Encoded' in flu_df.columns and self.parameters['checkColumns']['onsetDate'] in flu_df.columns:
                grouped = flu_df.groupby(['_Encoded', self.parameters['checkColumns']['onsetDate']])
                
                for (institution, date), group in grouped:
                    if len(group) >= 3:  # 同一天3例以上
                        idxs = group.index.tolist()
                        for idx in idxs:
                            self.fa_df.at[idx, 'Finding'] = self.parameters['finding_types'][1]
                            self.fa_df.at[idx, '_Color'] = self.parameters['colors'][1]
                
                # 5天内5例以上检查
                for institution, inst_group in flu_df.groupby('_Encoded'):
                    if len(inst_group) >= 5:
                        dates = pd.to_datetime(inst_group[self.parameters['checkColumns']['onsetDate']])
                        sorted_dates = dates.sort_values()
                        
                        for i in range(len(sorted_dates)):
                            start_date = sorted_dates.iloc[i]
                            end_date = start_date + pd.Timedelta(days=3)
                            window_dates = sorted_dates[
                                (sorted_dates >= start_date) & (sorted_dates <= end_date)
                            ]
                            
                            if len(window_dates) >= 5:
                                idxs = inst_group[
                                    pd.to_datetime(inst_group[self.parameters['checkColumns']['onsetDate']]).isin(window_dates)
                                ].index.tolist()
                                
                                for idx in idxs:
                                    if pd.isna(self.fa_df.at[idx, 'Finding']):
                                        self.fa_df.at[idx, 'Finding'] = self.parameters['finding_types'][2]
                                        self.fa_df.at[idx, '_Color'] = self.parameters['colors'][2]
                                        
        except Exception as e:
            self.log_message(f"检查流感病例失败: {str(e)}")
    
    def check_handfeet_cases(self, mask):
        """检查手足口病例"""
        self.check_same_date_cases(mask, self.parameters['finding_types'][3], 
                                  self.parameters['colors'][3], min_count=2)
    
    def check_diar_cases(self, mask):
        """检查腹泻病例"""
        self.check_same_date_cases(mask, self.parameters['finding_types'][3], 
                                  self.parameters['colors'][3], min_count=2)
    
    def check_same_date_cases(self, mask, finding_type, color, min_count=2):
        """检查同一天多例"""
        try:
            df = self.fa_df[mask].copy()
            
            if '_Encoded' in df.columns and self.parameters['checkColumns']['onsetDate'] in df.columns:
                grouped = df.groupby(['_Encoded', self.parameters['checkColumns']['onsetDate']])
                
                for (institution, date), group in grouped:
                    if len(group) >= min_count:
                        idxs = group.index.tolist()
                        for idx in idxs:
                            if pd.isna(self.fa_df.at[idx, 'Finding']):
                                self.fa_df.at[idx, 'Finding'] = finding_type
                                self.fa_df.at[idx, '_Color'] = color
                                
        except Exception as e:
            self.log_message(f"检查同一天多例失败: {str(e)}")
    
    def write_marks_to_excel(self):
        """将标记写入Excel - 优化版"""
        try:
            # 清空原有数据
            self.fa_sheet.delete_rows(2, self.fa_sheet.max_row)
            
            # 写入标题行
            headers = list(self.fa_df.columns)
            for col_idx, header in enumerate(headers, 1):
                if header != '_Color' and header != '_Township' and header != '_Encoded':
                    self.fa_sheet.cell(row=1, column=col_idx, value=header)
            
            # 批量写入数据
            for row_idx, (_, row) in enumerate(self.fa_df.iterrows(), start=2):
                col_idx = 1
                for col_name in headers:
                    if col_name not in ['_Color', '_Township', '_Encoded']:
                        value = row[col_name]
                        self.fa_sheet.cell(row=row_idx, column=col_idx, value=value)
                        col_idx += 1
                
                # 设置颜色
                color = row['_Color'] if '_Color' in row else 'FFFFFF'
                if color != 'FFFFFF':
                    fill = PatternFill(fill_type="solid", start_color=color)
                    for col in range(1, col_idx):
                        self.fa_sheet.cell(row=row_idx, column=col).fill = fill
            
            self.log_message("数据标记完成")
            
        except Exception as e:
            self.log_message(f"写入标记到Excel失败: {str(e)}")
    
    def split_by_township(self):
        """按乡镇拆分工作表 - 优化版"""
        try:
            # 获取乡镇列数据
            if '_Township' not in self.fa_df.columns:
                self.log_message("错误: 缺少乡镇数据")
                return
            
            # 按乡镇分组
            township_groups = self.fa_df.groupby('_Township')
            
            for township, group in township_groups:
                if not township or pd.isna(township):
                    continue
                
                # 创建或获取工作表
                if township in self.wb2.sheetnames:
                    ws = self.wb2[township]
                    # 清空旧数据
                    ws.delete_rows(2, ws.max_row)
                else:
                    ws = self.wb2.create_sheet(title=str(township))
                    # 添加标题行
                    headers = [col for col in self.fa_df.columns 
                             if col not in ['_Color', '_Township', '_Encoded']]
                    for col_idx, header in enumerate(headers, 1):
                        ws.cell(row=1, column=col_idx, value=header)
                
                # 写入数据
                for row_idx, (_, row) in enumerate(group.iterrows(), start=2):
                    col_idx = 1
                    for col_name in headers:
                        value = row[col_name]
                        ws.cell(row=row_idx, column=col_idx, value=value)
                        col_idx += 1
                
                self.log_message(f"  已创建/更新工作表: {township}, 行数: {len(group)}")
            
            # 删除原始的FA工作表
            if 'FA' in self.wb2.sheetnames:
                del self.wb2['FA']
            
        except Exception as e:
            self.log_message(f"拆分工作表失败: {str(e)}")
    
    def save_results(self, suffix=""):
        """保存结果"""
        if not self.file_path2:
            return None
            
        base, ext = os.path.splitext(self.file_path2)
        output_path = f"{base}{suffix}{ext}"
        
        # 如果文件已存在，添加序号
        counter = 1
        while os.path.exists(output_path):
            output_path = f"{base}{suffix}_{counter}{ext}"
            counter += 1
        
        self.wb2.save(output_path)
        return output_path
    
    def run_all_steps(self):
        """执行所有步骤"""
        try:
            self.log_message("开始完整执行所有步骤...")
            
            # 步骤1
            if not self.load_workbook():
                return
                
            response = messagebox.askyesno("确认", "将按顺序执行所有4个步骤。是否继续？")
            if not response:
                return
            
            # 步骤1
            self.run_A_DataImport()
            
            # 等待用户确认
            response = messagebox.askyesno("继续", "第一步已完成。请检查Source表中的F列，\n"
                                             "更新编码值后点击'是'继续第二步。")
            if not response:
                return
            
            # 重新加载文件
            self.load_workbook()
            
            # 步骤2
            self.run_B_Coding()
            
            # 等待用户确认
            response = messagebox.askyesno("继续", "第二步已完成。请检查Source表中的H列和I列，\n"
                                             "补充乡镇信息后点击'是'继续第三步。")
            if not response:
                return
            
            # 重新加载文件
            self.load_workbook()
            
            # 步骤3
            self.run_C_UpdateDatabasePerMiss()
            
            # 步骤4
            response = messagebox.askyesno("继续", "第三步已完成。点击'是'继续第四步。")
            if response:
                self.load_workbook()
                self.run_D_DoCheckAndDevide()
            
        except Exception as e:
            self.log_message(f"执行过程中出错: {str(e)}")
            import traceback
            traceback.print_exc()
            messagebox.showerror("错误", f"执行过程中出错:\n{str(e)}")


def main():
    root = tk.Tk()
    app = VBAConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()