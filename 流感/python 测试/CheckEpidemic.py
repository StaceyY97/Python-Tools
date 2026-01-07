import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import openpyxl as openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from collections import defaultdict, OrderedDict
import datetime
import os
import re
import unicodedata
import numpy as np
from concurrent.futures import ThreadPoolExecutor
import threading
from datetime import datetime, timedelta
import subprocess
import platform

from enum import Enum
from typing import List

class FAColumns(Enum):
    """病例报告列枚举"""
    PATIENT_NAME = '患者姓名'
    GUARDIAN_NAME = '患儿家长姓名'
    ID_NUMBER = '有效证件号'
    GENDER = '性别'
    BIRTH_DATE = '出生日期'
    AGE = '年龄'
    WORK_PLACE = '患者工作单位'
    TOWN = '乡镇街道'
    PHONE = '联系电话'
    ADDRESS = '现住详细地址'
    POPULATION_CATEGORY = '人群分类'
    CASE_CATEGORY = '病例分类'
    ONSET_DATE = '发病日期'
    DIAGNOSIS_TIME = '诊断时间'
    DISEASE_NAME = '疾病名称'
    REPORT_UNIT = '报告单位'
    REPORT_INPUT_TIME = '报告卡录入时间'
    REMARKS = '备注'
    FINDING = 'Finding'
    
    @classmethod
    def get_all_names(cls) -> List[str]:
        """获取所有列名"""
        return [column.value for column in cls]
    
    @classmethod
    def get_index(cls, column_name: str) -> int:
        """获取列索引"""
        names = cls.get_all_names()
        try:
            return names.index(column_name)+1
        except ValueError:
            return -1

class ParamKey(Enum):
    TYPE_FLU = 'type_flu'
    TYPE_HANDFEET = 'type_handfeet'
    TYPE_DIAR = 'type_diar'
    GROUP_1 = 'group_1'
    GROUP_2 = 'group_2'
    FINDING_TYPES = 'finding_types'
    FINDING_MATCH = 'finding_Match'

class Disease(Enum):
    流行性感冒 = '流行性感冒'
    手足口病 = '手足口病'
    其他感染性腹泻病 = '其他感染性腹泻病'

class Group(Enum):
    学生 = '学生'
    幼托儿童 = '幼托儿童'

class CheckType(Enum):
    ONE_DAY_THREE = '一个班级一天三例及以上'
    THREE_DAY_FIVE = '一个班级三天五例及以上'
    ONE_DAY_TWO = '一个班级一天两例及以上'

class Color(Enum):
    INITIAL = 'FFFFFF'
    ONE_DAY_THREE='FFFF00'
    THREE_DAY_FIVE = 'FFC000'
    ONE_DAY_TWO = 'FF0000'

class ReqSheets(Enum):
    FA = "FA"
    Source = "Source"
    Ledger = "Ledger"
    Database_Ledger = "Database_Ledger"
    Database_Code = "Database_Code"

class VBAConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("疫情监测系统")
        self.root.geometry("800x600")
        
        self.dataBase_filepath = None
        self.analyse_filepath = None
        self.dataBase_wb = None
        self.analyse_wb = None
        self.required_sheets =[ReqSheets.FA.value, ReqSheets.Source.value ,ReqSheets.Ledger.value , ReqSheets.Database_Ledger.value ,ReqSheets.Database_Code.value]
        
        self.required_columns = FAColumns.get_all_names()
        self.class_name = FAColumns.WORK_PLACE.value
        self.group = FAColumns.POPULATION_CATEGORY.value
        self.date_name = FAColumns.ONSET_DATE.value
        self.ill_name = FAColumns.DISEASE_NAME.value
        
        self.analyseSheet = "FA"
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
        main_frame = ttk.Frame(self.root, padding="8")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 文件选择区域
        file_frame = ttk.LabelFrame(main_frame, text="文件操作", padding="8")
        file_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        
        ttk.Button(file_frame, text="选择数据库文件", command=self.select_file).grid(row=0, column=0, padx=5)
        self.file_label = ttk.Label(file_frame, text="未选择文件")
        self.file_label.grid(row=0, column=1, padx=10)
        ttk.Button(file_frame, text="选择分析数据文件", command=self.select_file2).grid(row=0, column=2, padx=5)
        self.file_label2 = ttk.Label(file_frame, text="未选择文件")
        self.file_label2.grid(row=0, column=3, padx=10)
        # 添加重启程序按钮
        ttk.Button(file_frame, text="重启", command=self.restart_application).grid(row=0, column=5, padx=5)

        # 进度显示区域
        progress_frame = ttk.LabelFrame(main_frame, text="执行进度", padding="8")
        progress_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        
        self.progress_text = tk.Text(progress_frame, height=12, width=70)
        self.progress_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        scrollbar = ttk.Scrollbar(progress_frame, orient=tk.VERTICAL, command=self.progress_text.yview)
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        self.progress_text.config(yscrollcommand=scrollbar.set)
        
        # 状态栏
        self.status_bar = ttk.Label(main_frame, text="就绪", relief=tk.SUNKEN)
        self.status_bar.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(10, 0))
        
        # 创建侧边选择区框架
        side_frame = ttk.LabelFrame(main_frame, text="分析选项", padding="8")
        side_frame.grid(row=0, column=2, rowspan=4, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(10, 0))
        
        # 疾病选择
        disease_frame = ttk.LabelFrame(side_frame, text="检测疾病选择", padding="5")
        disease_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        self.influenza_var = tk.BooleanVar(value=True)
        self.hfmd_var = tk.BooleanVar(value=True)
        self.diarrhea_var = tk.BooleanVar(value=True)
        
        ttk.Checkbutton(disease_frame, text="流行性感冒", variable=self.influenza_var).grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Checkbutton(disease_frame, text="手足口病", variable=self.hfmd_var).grid(row=1, column=0, sticky=tk.W, pady=2)
        ttk.Checkbutton(disease_frame, text="其他感染性腹泻病", variable=self.diarrhea_var).grid(row=2, column=0, sticky=tk.W, pady=2)
        
        # 人群选择
        population_frame = ttk.LabelFrame(side_frame, text="人群选择", padding="5")
        population_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        self.student_var = tk.BooleanVar(value=True)
        self.child_var = tk.BooleanVar(value=True)
        
        ttk.Checkbutton(population_frame, text="学生", variable=self.student_var).grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Checkbutton(population_frame, text="幼托儿童", variable=self.child_var).grid(row=1, column=0, sticky=tk.W, pady=2)
        
        # 日期选择
        date_frame = ttk.LabelFrame(side_frame, text="日期范围", padding="5")
        date_frame.grid(row=2, column=0, sticky=(tk.W, tk.E))
        
        # 设置默认日期
        end_date = datetime.now()
        start_date = end_date - timedelta(days=7)
        
        ttk.Label(date_frame, text="开始日期:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.start_date_entry = ttk.Entry(date_frame, width=15)
        self.start_date_entry.grid(row=0, column=1, padx=5, pady=2)
        self.start_date_entry.insert(0, start_date.strftime("%Y-%m-%d"))
        
        ttk.Label(date_frame, text="结束日期:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.end_date_entry = ttk.Entry(date_frame, width=15)
        self.end_date_entry.grid(row=1, column=1, padx=5, pady=2)
        self.end_date_entry.insert(0, end_date.strftime("%Y-%m-%d"))
        
        # 按钮区域
        button_frame = ttk.LabelFrame(side_frame,text = '进程')
        button_frame.grid(row=3, column=0, columnspan=2, pady=(10, 0), sticky=(tk.W, tk.E))
        
        # 按钮网格配置
        ttk.Button(button_frame, text="1. 导入原始数据", 
                command=lambda: threading.Thread(target=self.run_A_DataImport, daemon=True).start()).grid(row=0, column=0, padx=5, columnspan=4)
        self.process_lable_A = ttk.Label(button_frame, text="⬇")
        self.process_lable_A.grid(row=1, column=0,  padx=5, columnspan=4)

        ttk.Button(button_frame, text="2. 手动编码匹配", 
                command=lambda: threading.Thread(target=self.run_B_Coding, daemon=True).start()).grid(row=2, column=0, padx=5,columnspan=4)
        self.process_lable_B = ttk.Label(button_frame, text="⬇")
        self.process_lable_B.grid(row=3, column=0,  padx=5, columnspan=4)

        ttk.Button(button_frame, text="3. 更新乡镇数据库", 
                command=lambda: threading.Thread(target=self.run_C_UpdateDatabasePerMiss, daemon=True).start()).grid(row=4, column=0, padx=5,columnspan=4)
        self.process_lable_C = ttk.Label(button_frame, text="⬇")
        self.process_lable_C.grid(row=5, column=0,  padx=5, columnspan=4)

        ttk.Button(button_frame, text="4. 执行监测并拆分", 
                command=lambda: threading.Thread(target=self.run_D_DoCheckAndDevide, daemon=True).start()).grid(row=6, column=0, padx=5,columnspan=4)  
        self.process_lable_D = ttk.Label(button_frame, text=" ")
        self.process_lable_D.grid(row=7, column=0,  padx=5, columnspan=4)      
        
        ttk.Button(button_frame, text="合并所有子表", 
                command=lambda: threading.Thread(target=self.run_E_CombineAllSubSheet, daemon=True).start()).grid(row=8, column=0, columnspan=4, padx=5, sticky=(tk.W, tk.E))
        
        # 配置根窗口
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        
        # 配置主框架
        main_frame.columnconfigure(0, weight=1)  # 功能区列
        main_frame.columnconfigure(2, weight=0)  # 侧边选择区列，不扩展
        main_frame.rowconfigure(1, weight=1)     # 进度区域行扩展
        
        # 配置进度框架
        progress_frame.columnconfigure(0, weight=1)
        progress_frame.rowconfigure(0, weight=1)
        
        # 配置按钮框架
        button_frame.columnconfigure(0, weight=1)
        button_frame.columnconfigure(1, weight=1)
        button_frame.columnconfigure(2, weight=1)
        button_frame.columnconfigure(3, weight=1)
        
        # 配置侧边框架
        side_frame.columnconfigure(0, weight=1)
        
        # 配置疾病选择框架
        disease_frame.columnconfigure(0, weight=1)
        
        # 配置人群选择框架
        population_frame.columnconfigure(0, weight=1)
        
        # 配置日期选择框架
        date_frame.columnconfigure(0, weight=0)
        date_frame.columnconfigure(1, weight=1)

    def restart_application(self):
        """重启应用程序"""
        import sys
        import subprocess
        import os
        
        # 获取当前脚本的路径
        python = sys.executable
        script = sys.argv[0]
        
        # 关闭当前窗口
        self.root.destroy()
        
        # 重启程序
        subprocess.call([python, script] + sys.argv[1:])
        
        # 退出当前进程
        sys.exit(0)

    def select_file(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.dataBase_filepath = file_path
            self.file_label.config(text=os.path.basename(file_path))
            self.log_message(f"已选择文件: {file_path}")
            self.status_bar.config(text=f"已选择文件: {os.path.basename(file_path)}")

    def select_file2(self):
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.analyse_filepath = file_path
            self.file_label2.config(text=os.path.basename(file_path))
            self.log_message(f"已选择文件: {file_path}")
            self.status_bar.config(text=f"已选择文件: {os.path.basename(file_path)}")
            
    def log_message(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.progress_text.insert(tk.END, f"[{timestamp}] {message}\n")
        self.progress_text.see(tk.END)
        self.root.update()
        
    def load_workbook(self,FAOnly = False):
        if not self.dataBase_filepath or not self.analyse_filepath:
            messagebox.showerror("错误", "请先选择Excel文件")
            return False
            
        try:
            self.log_message("正在加载Excel文件...")

            # 只加载需要的sheet
            self.dataBase_wb = load_workbook(self.dataBase_filepath, data_only=True, read_only=False)
            self.analyse_wb = load_workbook(self.analyse_filepath, data_only=True, read_only=False)
            
            self.sheets_data.clear()
            self.sheet_objects.clear()

            # 单独处理FA sheet
            if self.analyse_wb.sheetnames:
                self.fa_sheet = self.analyse_wb.active
                self.sheet_objects[ReqSheets.FA.value] = self.fa_sheet
                # 一次性读取FA数据
                data = list(self.fa_sheet.values)
                if data:
                    self.fa_df = pd.DataFrame(data[1:], columns=data[0])
                    self.log_message(f"加载 FA: {len(self.fa_df)} 行")
            if not FAOnly:
                # 批量加载数据到DataFrame - 使用pandas直接读取，速度更快
                for sheet_name in self.required_sheets:
                    if sheet_name in self.dataBase_wb.sheetnames:
                        self.sheet_objects[sheet_name] = self.dataBase_wb[sheet_name]
                        # 一次性读取整个sheet到DataFrame
                        data = list(self.sheet_objects[sheet_name].values)
                        if data:
                            df = pd.DataFrame(data[1:], columns=data[0])
                            self.sheets_data[sheet_name] = df
                            self.log_message(f"加载 {sheet_name}: {len(df)} 行")
            
                # 设置其他sheet的引用
                if ReqSheets.Source.value in self.sheets_data:
                    self.source_sheet = self.sheet_objects[ReqSheets.Source.value]
                    self.source_df = self.sheets_data[ReqSheets.Source.value]
                
                if ReqSheets.Database_Code.value in self.sheets_data:
                    self.code_sheet = self.sheet_objects[ReqSheets.Database_Code.value]
                    self.code_df = self.sheets_data[ReqSheets.Database_Code.value]
                    
                if ReqSheets.Ledger.value in self.sheets_data:
                    self.ledger_df = self.sheets_data[ReqSheets.Ledger.value]

                if ReqSheets.Database_Ledger.value in self.sheets_data:
                    self.memory_sheet = self.sheet_objects[ReqSheets.Database_Ledger.value]

            self.log_message("文件加载完成")
            return True
            
        except Exception as e:
            self.log_message(f"加载文件失败: {str(e)}")
            import traceback
            traceback.print_exc()
            return False
    
    def initialize_all_parameters(self):
        """初始化所有参数 - 优化版"""
        try:            
            self.parameters = {
                ParamKey.TYPE_FLU: Disease.流行性感冒.value if self.influenza_var.get() else '',
                ParamKey.TYPE_HANDFEET: Disease.手足口病.value if self.hfmd_var.get() else '',
                ParamKey.TYPE_DIAR:Disease.其他感染性腹泻病.value if self.diarrhea_var.get() else '',
                ParamKey.GROUP_1 : Group.学生.value if self.student_var.get() else '', 
                ParamKey.GROUP_2 : Group.幼托儿童.value if self.child_var.get() else '',
                ParamKey.FINDING_TYPES: {
                    1: CheckType.ONE_DAY_THREE.value,
                    2: CheckType.THREE_DAY_FIVE.value,
                    3: CheckType.ONE_DAY_TWO.value,
                },
                ParamKey.FINDING_MATCH:{
                   CheckType.ONE_DAY_THREE.value : Color.ONE_DAY_THREE.value ,
                   CheckType.THREE_DAY_FIVE.value: Color.THREE_DAY_FIVE.value ,
                    CheckType.ONE_DAY_TWO.value :Color.ONE_DAY_TWO.value ,
                }                
            }
            
            # 获取开始和结束检查日期
            start_date = self.start_date_entry.get()
            end_date = self.end_date_entry.get()
            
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
            
            if self.date_name not in self.fa_df.columns:
                self.log_message(f"错误: 日期列 '{self.date_name}' 不存在")
                return
            
            # 过滤数据
            original_rows = len(self.fa_df)
            self.fa_df[self.group]

            
            # 转换为日期类型
            self.fa_df[self.date_name] = pd.to_datetime(self.fa_df[self.date_name], errors='coerce')
            
            mask = (self.fa_df[self.date_name] >= self.start_date_check) & (self.fa_df[self.date_name] <= self.end_date_check)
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
                if cn_num in text and text.index(cn_num) >= 3:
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
            if self.code_sheet is None:
                self.log_message("警告: 编码数据为空")
                return
            
             # 一次性读取所有数据
            data = list(self.code_sheet.values)
            if len(data) > 1:
                df = pd.DataFrame(data[1:], columns=data[0])
                for _, row in df.iterrows():
                    if pd.notna(row.iloc[0]) and pd.notna(row.iloc[1]):
                        key = str(row.iloc[0]).strip()
                        value = str(row.iloc[1]).strip()
                        self.code_dict[key] = value
            
            self.log_message(f"编码数据初始化完成: {len(self.code_dict)}条记录")
            
        except Exception as e:
            self.log_message(f"编码数据初始化失败: {str(e)}")
    
    def import_code_to_source(self):
        """将编码导入Source表 - 优化版"""
        try:
            # 获取机构名称
            if self.class_name not in self.fa_df.columns:
                self.log_message(f"错误: 机构名称列 '{self.class_name}' 不存在")
                return
            
            org_names = self.fa_df[self.class_name].dropna().astype(str).str.strip().unique()
            sorted_orgs = np.sort(org_names)

            # 准备数据
            missed_orgs = OrderedDict()
            
            for org in sorted_orgs:
                org_str = str(org).strip()
                if org_str not in self.code_dict and org_str not in missed_orgs: 
                    missed_orgs[org_str] = self.normalize_numbers_batch([org_str])[0]
            
            start_row = 2
            for key, value in missed_orgs.items():
                self.source_sheet.cell(row=start_row, column=5).value = key
                self.source_sheet.cell(row=start_row, column=6).value = value
                start_row += 1
            
            if start_row < self.source_sheet.max_row:
                for row in range(start_row+1, self.source_sheet.max_row):
                    self.source_sheet.cell(row=row, column=5).value = None
                    self.source_sheet.cell(row=row, column=6).value = None
            
            self.log_message(f"本次检测 {len(sorted_orgs)} 个班级名，已导入Source表，其中{len(missed_orgs)} 个班级需手动编码")
            
        except Exception as e:
            self.log_message(f"导入编码到Source表失败: {str(e)}")
    
    def run_A_DataImport(self):
        try:            
            self.log_message("开始执行数据导入...")
            
            if not self.load_workbook():
                return
            
             # 初始化FA表格结构
            self.initial_FA()
            
            # 初始化所有参数
            self.initialize_all_parameters()
            
            # 删除日期范围外的数据
            self.delete_out_of_window()
            
            # 初始化编码数据
            self.initial_code_data()
            
            # 导入编码
            self.import_code_to_source()
            
            # 保存文件
            self.dataBase_wb.save(self.dataBase_filepath)
            self.log_message("数据导入执行完成")
            
            messagebox.showinfo("提示", 
                "第一步完成！请在Source表中更新编码后（F列）点击'手动编码匹配'按钮。")
            self.open_file_with(self.dataBase_filepath)
            self.status_bar.config(text="已导入原始数据")
                
        except Exception as e:
            self.log_message(f"执行数据导入失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def initial_FA(self):
        """初始化FA表格结构 - 优化版"""
        try:
            if self.fa_df is None or self.fa_df.empty:
                self.log_message("警告: FA数据为空，无法初始化")
                return
                        
            # 检查哪些必需列存在
            missing_columns = [col for col in self.required_columns if col not in self.fa_df.columns]
            
            if missing_columns:
                self.log_message(f"提示: 以下列在FA表中不存在: {missing_columns}")
                self.log_message("这些列将被创建并留空")                
                # 为缺失的列添加空列
                for col in missing_columns:
                    self.fa_df[col] = None
            
            # 只保留需要的列（按指定顺序）
            # 首先确保所有self.required_columns都在DataFrame中
            for col in self.fa_df.columns:
                if col not in self.required_columns:
                    self.fa_df[col] = None
            
            # 重排列顺序
            self.fa_df = self.fa_df[self.required_columns]
             # 过滤空值和空字符串
            def is_valid_value(x):
                if pd.isna(x):
                    return False
                return str(x).strip() != ""            
            self.fa_df = self.fa_df[self.fa_df[self.class_name].apply(is_valid_value)].reset_index(drop=True)

            self.analyse_filepath = self.analyse_filepath.replace(".xlsx", "_final.xlsx")
            self.fa_df.to_excel(self.analyse_filepath, sheet_name='总表', index=False)
            self.log_message('分析数据表初始化完成')
            
        except Exception as e:
            self.log_message(f"初始化FA表格失败: {str(e)}")
            import traceback
            traceback.print_exc()

    def update_codings(self):
        """更新编码 - 优化版"""
        try:
            # 从Source表读取数据
            if self.source_df is None:
                self.log_message("警告: Source数据不足")
                return
            
            flag_NewCodeAdded = False
            for row in range(2, self.source_sheet.max_row + 1):
                e_val = self.source_sheet.cell(row=row, column=5).value
                f_val = self.source_sheet.cell(row=row, column=6).value
                if e_val is None or str(e_val).strip() == "" or f_val is None or str(f_val).strip() == "":
                    continue
                if e_val not in self.code_dict:
                    if not flag_NewCodeAdded:
                        flag_NewCodeAdded = True
                    self.code_dict[e_val] = f_val 
            
            # 写入Database_Code表
            if self.code_sheet and flag_NewCodeAdded:
                # 清空旧数据
                self.code_sheet.delete_rows(2, self.code_sheet.max_row)                
                start_row = 2
                for key,value in self.code_dict.items():
                    self.code_sheet.cell(row=start_row, column=1, value=key)
                    self.code_sheet.cell(row=start_row, column=2, value=value)
                    start_row += 1
            
            self.fa_df[self.class_name] = self.fa_df[self.class_name].apply(lambda x: self.code_dict[x] if pd.notna(x) and x !="" and x in self.code_dict else x)
            self.write_marks_to_excel()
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
            self.memory_dict.clear()
            
            # 一次性读取所有数据
            data = list(self.memory_sheet.values)
            if len(data) > 1:
                df = pd.DataFrame(data[1:], columns=data[0])
                for _, row in df.iterrows():
                    if pd.notna(row.iloc[0]) and pd.notna(row.iloc[1]):
                        key = str(row.iloc[0]).strip()
                        value = str(row.iloc[1]).strip()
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
            self.dataBase_wb.save(self.dataBase_filepath)
            self.analyse_wb.save(self.analyse_filepath)
            self.log_message("手动编码匹配执行完成")
            self.status_bar.config(text="已更新手动编码")
            
            if missing_codes:
                self.open_file_with(self.dataBase_filepath)
            else:
                messagebox.showinfo("提示", "未发现缺失编码，可以直接执行下一步-执行监测并拆分")
                
        except Exception as e:
            self.log_message(f"执行手动编码匹配失败: {str(e)}")
            import traceback
            traceback.print_exc()
            
    def get_downTown(self, classCoded):
        """
        根据编码后的班级获取乡镇
        
        参数:c
            classCoded: 编码后的班级字符串
            
        返回:
            乡镇名称，如果找不到则返回空字符串
        """
        try:
            if not classCoded or not isinstance(classCoded, str):
                return ""
            
            # 去除前后空格
            classCoded = classCoded.strip()
            if not classCoded:
                return ""
            
            # 首先尝试完全匹配
            if classCoded in self.memory_dict:
                return self.memory_dict[classCoded]
            
            # 去掉年级班部分
            # 使用正则表达式匹配各种格式的"年级班"信息
            patterns = [
                # 匹配: 数字年级数字班 (如: 1年级2班)
                r'[\d一二三四五六七八九十]+年级[\d一二三四五六七八九十]+班$',
                # 匹配: 数字年数字班 (如: 1年2班)
                r'[\d一二三四五六七八九十]+年[\d一二三四五六七八九十]+班$',
                # 匹配: 数字级数字班 (如: 1级2班)
                r'[\d一二三四五六七八九十]+级[\d一二三四五六七八九十]+班$',
                # 匹配: 单独的年级班 (如: 3年级、2班)
                r'[\d一二三四五六七八九十]+(年级|年|级|班)$',
            ]
            
            # 获取去掉年级班部分的基础名称
            base_name = classCoded
            for pattern in patterns:
                match = re.search(pattern, classCoded)
                if match:
                    base_name = classCoded[:match.start()].rstrip()
                    break
            
            # 如果去掉后为空，使用原字符串
            if not base_name:
                base_name = classCoded
            
            
            # 遍历memory_dict查找包含基础名称的键
            matched_towns = []
            
            for key, value in self.memory_dict.items():
                if not key or not isinstance(key, str):
                    continue
                
                key_str = str(key).strip()
                
                # 检查键是否包含基础名称
                if base_name in key_str:
                    matched_towns.append((key_str, value))
            
            # 如果有匹配，选择最合适的
            if matched_towns:
                # 优先选择完全匹配的
                for key, value in matched_towns:
                    if key == base_name:
                        return value
                
                # 其次选择以基础名称开头的
                for key, value in matched_towns:
                    if key.startswith(base_name):
                        return value
                
                # 最后返回第一个匹配
                return matched_towns[0][1]
            
            # 如果没有找到，尝试模糊匹配
            return self.fuzzy_match_township(base_name)
            
        except Exception as e:
            self.log_message(f"获取乡镇失败 (classCoded: {classCoded}): {str(e)}")
            return ""

    def fuzzy_match_township(self, base_name):
        """
        模糊匹配乡镇
        
        参数:
            base_name: 基础名称字符串
            
        返回:
            匹配的乡镇名称或空字符串
        """
        try:
            if not base_name or not isinstance(base_name, str):
                return ""
            
            base_name = base_name.strip()
            
            # 尝试去掉常见后缀
            suffixes = ['学校', '小学', '中学', '初中', '高中', '幼儿园', '院', '所', '中心']
            clean_name = base_name
            for suffix in suffixes:
                if base_name.endswith(suffix):
                    clean_name = base_name[:-len(suffix)]
                    break
            
            # 如果清理后的名称不同，尝试再次匹配
            if clean_name != base_name and clean_name:
                for key, value in self.memory_dict.items():
                    if not key or not isinstance(key, str):
                        continue
                    
                    key_str = str(key).strip()
                    
                    # 检查键是否包含清理后的名称
                    if clean_name in key_str:
                        return value
            
            # 尝试部分匹配（仅匹配前几个字符）
            if len(base_name) >= 2:
                for key, value in self.memory_dict.items():
                    if not key or not isinstance(key, str):
                        continue
                    
                    key_str = str(key).strip()
                    
                    # 检查基础名称的前几个字符是否在键中
                    for i in range(len(base_name), 1, -1):
                        partial = base_name[:i]
                        if partial in key_str:
                            return value
            
            return ""
            
        except Exception as e:
            self.log_message(f"模糊匹配失败: {str(e)}")
            return ""
        
    def input_missing_class(self):
        """输入缺失分类 - 优化版"""
        try:
            # 找出缺失的编码
            missing_codes = OrderedDict()
            
            if self.class_name in self.fa_df.columns:
                org_names = self.fa_df[self.class_name].dropna().astype(str).str.strip()                
                for org in org_names:                    
                    #code = self.code_dict.get(org, "")
                    if org !="" and  org not in self.memory_dict:
                        missing_codes[org] = self.get_downTown(org)
            
            # 批量写入H列
            start_row = 2
            for key, value in missing_codes.items():
                if key == "":
                    continue
                self.source_sheet.cell(row=start_row, column=8, value=key)
                self.source_sheet.cell(row=start_row, column=9, value=value)
                start_row += 1
            if start_row < self.source_sheet.max_row:
                for i in range(start_row+1, self.source_sheet.max_row):
                    self.source_sheet.cell(row=i, column=8).value = None
                    self.source_sheet.cell(row=i, column=9).value = None
            
            self.log_message(f"发现 {len(missing_codes)} 个缺失乡镇: 请在Source表I列补充乡镇信息后点击'更新乡镇数据库'按钮。")
            return missing_codes
            
        except Exception as e:
            self.log_message(f"输入缺失分类失败: {str(e)}")
            return OrderedDict()
        
    def update_memory_from_source(self):
        """从Source表更新记忆库 - 优化版"""
        try:
            # 确保Database_Ledger表有标题
            if self.memory_sheet.max_row == 0:
                self.memory_sheet['A1'] = "Key"
                self.memory_sheet['B1'] = "Value"          
            
            flag_NewMemoryAdded = False
            for row in range(2, self.source_sheet.max_row + 1):
                h_val = self.source_sheet.cell(row=row, column=8).value
                i_val = self.source_sheet.cell(row=row, column=9).value
                if i_val is None or str(i_val).strip() == "" or h_val is None or str(h_val).strip() == "":
                    continue
                if h_val not in self.memory_dict:
                    if not flag_NewMemoryAdded:
                        flag_NewMemoryAdded = True  
                    self.memory_dict[h_val] = i_val         
            
            if self.memory_sheet and flag_NewMemoryAdded:
                # 清空旧数据
                self.memory_sheet.delete_rows(2, self.memory_sheet.max_row)

                start_row = 2
                for key, value in self.memory_dict.items():
                    self.memory_sheet.cell(row=start_row, column=1, value=key)
                    self.memory_sheet.cell(row=start_row, column=2, value=value)
                    start_row += 1 

            for row in range(2,self.fa_sheet.max_row + 1):
                class_name_cell = self.fa_sheet.cell(row=row, column=FAColumns.get_index(self.class_name))
                town_cell = self.fa_sheet.cell(row=row, column=FAColumns.get_index(FAColumns.TOWN.value))
                class_name_value = class_name_cell.value
                if class_name_value is not None and class_name_value !="" and class_name_value in self.memory_dict:
                    town_cell.value = self.memory_dict[class_name_value]
            data = list(self.fa_sheet.values)
            if data:
                self.fa_df = pd.DataFrame(data[1:], columns=data[0])

            self.log_message(f"记忆库更新完成: 当前记忆库共{len(self.memory_dict)}条记录")            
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
            self.dataBase_wb.save(self.dataBase_filepath)
            self.analyse_wb.save(self.analyse_filepath)
            self.log_message("乡镇数据库更新执行完成")
            
            messagebox.showinfo("提示", 
                "记忆库已更新！现在可以点击'执行监测并拆分'按钮进行最终处理。")
            self.status_bar.config(text="已更新乡镇数据")
                
        except Exception as e:
            self.log_message(f"执行乡镇数据库更新失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def run_D_DoCheckAndDevide(self):
        try:
            self.log_message("开始执行监测并拆分工作表...")

            if not self.load_workbook(FAOnly=True):
                return
            
            self.check_and_mark_data()
            
            # 拆分工作表
            self.split_by_township()
            
            # 保存最终文件
            self.analyse_wb.save(self.analyse_filepath)
            self.log_message(f"监测并拆分执行完成，最终结果保存到: {self.analyse_filepath}")
            
            messagebox.showinfo("完成", 
                f"所有处理已完成！\n最终文件已保存为: {self.analyse_filepath}")
            self.open_file_with(self.analyse_filepath)
            self.status_bar.config(text="已完成监测并拆分表格")
                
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
            
            # 添加Color列
            self.fa_df['_Color'] = Color.INITIAL.value  # 内部使用的颜色列

            # 按疾病类型分组检查
            self.check_by_disease_type()

             # ============ 新增：按class_name排序 ============
            if self.class_name in self.fa_df.columns:
                # 确保class_name列是字符串类型
                self.fa_df[self.class_name] = self.fa_df[self.class_name].astype(str)
                
                # 按class_name升序排序
                self.fa_df = self.fa_df.sort_values(
                    by=[self.class_name, self.date_name],  # 先按机构名，再按日期排序
                    ascending=[True, True]
                ).reset_index(drop=True)
                
                self.log_message(f"已按'{self.class_name}'列进行升序排序")

            # 将标记写回Excel
            self.write_marks_to_excel()
            
        except Exception as e:
            self.log_message(f"数据检查失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def check_by_disease_type(self):
        """按疾病类型检查 - 优化版"""
        try:                        
            # 流感检查
            flu_mask = self.fa_df[self.ill_name] == ParamKey.TYPE_FLU.value
            if flu_mask.any():
                self.check_flu_cases(flu_mask)
            
            # 手足口检查
            handfeet_mask = self.fa_df[self.ill_name] == ParamKey.TYPE_HANDFEET.value
            if handfeet_mask.any():
                self.check_handfeet_cases(handfeet_mask)
            
            # 腹泻检查
            diar_mask = self.fa_df[self.ill_name] == ParamKey.TYPE_DIAR.value
            if diar_mask.any():
                self.check_diar_cases(diar_mask)
                
        except Exception as e:
            self.log_message(f"按疾病类型检查失败: {str(e)}")
    
    def check_flu_cases(self, mask):
        try:
            flu_df = self.fa_df[mask].copy()
            
            if self.class_name in flu_df.columns and self.date_name in flu_df.columns:
                # 预处理日期列
                flu_df['_date'] = pd.to_datetime(flu_df[self.date_name], errors='coerce')
                flu_df = flu_df.dropna(subset=['_date'])
                
                # 使用向量化操作提高性能
                # 1. 同一天3例以上
                date_counts = flu_df.groupby([self.class_name, '_date']).size()
                daily_outbreaks = date_counts[date_counts >= 3]
                
                for (institution, date), count in daily_outbreaks.items():
                    idxs = flu_df[
                        (flu_df[self.class_name] == institution) & 
                        (flu_df['_date'] == date)
                    ].index
                    
                    for idx in idxs:
                        finding =  self.parameters[ParamKey.FINDING_TYPES][1]
                        self.fa_df.at[idx,  FAColumns.FINDING.value ] = finding                       
                        self.fa_df.at[idx, '_Color'] = self.parameters[ParamKey.FINDING_MATCH][finding]
                
                # 2. 3天内5例以上 - 使用滑动窗口优化
                self.check_3day_window_optimized(flu_df)
            
        except Exception as e:
            self.log_message(f"检查流感病例失败: {str(e)}")

    def check_3day_window_optimized(self, flu_df):
        """优化3天窗口检查"""
        for institution, inst_group in flu_df.groupby(self.class_name):
            if len(inst_group) < 5:
                continue
                
            dates = inst_group['_date'].sort_values().reset_index(drop=True)
            
            # 使用滑动窗口算法
            for i in range(len(dates)):
                start_date = dates.iloc[i]
                end_date = start_date + pd.Timedelta(days=3)
                
                # 使用二分查找提高效率
                count_in_window = dates[(dates >= start_date) & (dates <= end_date)].count()
                
                if count_in_window >= 5:
                    idxs = inst_group[
                        (inst_group['_date'] >= start_date) & 
                        (inst_group['_date'] <= end_date)
                    ].index
                    
                    for idx in idxs:
                        finding =  self.parameters[ParamKey.FINDING_TYPES][2]
                        if pd.isna(self.fa_df.at[idx, FAColumns.FINDING.value]):
                            self.fa_df.at[idx, FAColumns.FINDING.value] = finding
                            self.fa_df.at[idx, '_Color'] = self.parameters[ParamKey.FINDING_MATCH][finding]
    
    def check_handfeet_cases(self, mask):
        """检查手足口病例"""
        self.check_same_date_cases(mask, self.parameters[ParamKey.FINDING_TYPES][3], 
                                  self.parameters[ParamKey.FINDING_MATCH.value][ self.parameters[ParamKey.FINDING_TYPES][3]], min_count=2)
    
    def check_diar_cases(self, mask):
        """检查腹泻病例"""
        self.check_same_date_cases(mask, self.parameters[ParamKey.FINDING_TYPES][3], 
                                  self.parameters[ParamKey.FINDING_MATCH][ self.parameters[ParamKey.FINDING_TYPES][3]], min_count=2)
    
    def check_same_date_cases(self, mask, finding_type, color, min_count=2):
        """检查同一天多例"""
        try:
            df = self.fa_df[mask].copy()
            
            if self.class_name in df.columns and FAColumns.get_index(FAColumns.ONSET_DATE.value) in df.columns:
                grouped = df.groupby([self.class_name, FAColumns.get_index(FAColumns.ONSET_DATE.value)])
                
                for (institution, date), group in grouped:
                    if len(group) >= min_count:
                        idxs = group.index.tolist()
                        for idx in idxs:
                            if pd.isna(self.fa_df.at[idx, FAColumns.FINDING.value]):
                                self.fa_df.at[idx, FAColumns.FINDING.value] = finding_type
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
                if header != '_Color':
                    self.fa_sheet.cell(row=1, column=col_idx, value=header)
            
            # 批量写入数据
            for row_idx, (_, row) in enumerate(self.fa_df.iterrows(), start=2):
                col_idx = 1
                for col_name in headers:
                    if col_name not in ['_Color']:
                        value = row[col_name]
                        self.fa_sheet.cell(row=row_idx, column=col_idx, value=value)
                        col_idx += 1

                # 设置颜色
                color = row['_Color'] if '_Color' in row else Color.INITIAL.value
                if color != Color.INITIAL.value:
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
            if FAColumns.TOWN.value not in self.fa_df.columns:
                self.log_message("错误: 缺少乡镇数据")
                return
            
            # 按乡镇分组
            township_groups = self.fa_df.groupby(FAColumns.TOWN.value)
            
            for township, group in township_groups:
                if not township or pd.isna(township):
                    continue
                
                # 创建或获取工作表
                if township in self.analyse_wb.sheetnames:
                    ws = self.analyse_wb[township]
                    # 清空旧数据
                    ws.delete_rows(2, ws.max_row)
                else:
                    ws = self.analyse_wb.create_sheet(title=str(township))
                    # 添加标题行
                    headers = [col for col in self.fa_df.columns 
                            if col not in ['_Color']]
                    for col_idx, header in enumerate(headers, 1):
                        ws.cell(row=1, column=col_idx, value=header)
                
                # 写入数据
                for row_idx, (original_idx, row) in enumerate(group.iterrows(), start=2):
                    col_idx = 1
                    for col_name in headers:
                        value = row[col_name]
                        ws.cell(row=row_idx, column=col_idx, value=value)
                        col_idx += 1
                    
                    # 设置颜色标记
                    if '_Color' in row and row['_Color'] != Color.INITIAL.value:
                        color = row['_Color']
                        fill = PatternFill(fill_type="solid", start_color=color)
                        
                        # 为整行设置颜色
                        for col in range(1, col_idx):
                            ws.cell(row=row_idx, column=col).fill = fill
                
                self.log_message(f"已创建/更新工作表: {township}, 行数: {len(group)}")
            
            # 保存对总表的修改（如果还没有保存）
            self.analyse_wb.save(self.analyse_filepath)
                
        except Exception as e:
            self.log_message(f"拆分工作表失败: {str(e)}")
            import traceback
            traceback.print_exc()
    
    def run_E_CombineAllSubSheet(self):
        """合并所有子表"""
        try:
            self.log_message("开始合并所有子表...")

            if not self.load_workbook(FAOnly=True):
                return
            
             # 创建一个空的DataFrame用于存储合并结果
            combined_df = pd.DataFrame()

            for sheet_name in self.analyse_wb.sheetnames:
                if sheet_name == '总表':
                    continue
                
                ws = self.analyse_wb[sheet_name]
                data = list(ws.values)
                if len(data) > 1:
                    df = pd.DataFrame(data[1:], columns=data[0])
                    combined_df = pd.concat([combined_df, df], ignore_index=True)
                    combined_df['_color'] = Color.INITIAL.value
                for row_idx, row in combined_df.iterrows():
                    if FAColumns.FINDING.value in row and pd.notna(row[FAColumns.FINDING.value]):
                        finding = row[FAColumns.FINDING.value]
                        if finding in self.parameters[ParamKey.FINDING_MATCH].keys:                            
                            combined_df.at[row_idx, '_Color'] = self.parameters[ParamKey.FINDING_MATCH][finding]
                        else:
                            combined_df.at[row_idx, '_Color'] = Color.INITIAL.value                       
                    else:
                        combined_df.at[row_idx, '_Color'] = Color.INITIAL.value
    
            if not combined_df.empty:
                combined_sheet_name = "总表_Final"
                if combined_sheet_name in self.analyse_wb.sheetnames:
                    combined_ws = self.analyse_wb[combined_sheet_name]
                    combined_ws.delete_rows(2, combined_ws.max_row)
                else:
                    combined_ws = self.analyse_wb.create_sheet(title=combined_sheet_name)

                 # 写入标题行
                headers = list(combined_df.columns)
                for col_idx, header in enumerate(headers, 1):
                    if header != '_Color':
                       combined_ws.cell(row=1, column=col_idx, value=header)
                
                # 批量写入数据
                for row_idx, (_, row) in enumerate(combined_df.iterrows(), start=2):
                    col_idx = 1
                    for col_name in headers:
                        if col_name not in ['_Color']:
                            value = row[col_name]
                            combined_ws.cell(row=row_idx, column=col_idx, value=value)
                            col_idx += 1

                    # 设置颜色
                    color = row['_Color'] if '_Color' in row else Color.INITIAL.value
                    if color != Color.INITIAL.value:
                        fill = PatternFill(fill_type="solid", start_color=color)
                        for col in range(1, col_idx):
                            combined_ws.cell(row=row_idx, column=col).fill = fill
                combined_ws.delete_cols(combined_ws.max_column)  # 删除_Color列
                self.analyse_wb.save(self.analyse_filepath)
                self.log_message(f"合并完成，结果保存在工作表: {combined_sheet_name}")
                messagebox.showinfo("完成", f"合并完成！结果保存在工作表: {combined_sheet_name}")


            else:
                self.log_message("没有子表数据可供合并。")
                messagebox.showinfo("提示", "没有子表数据可供合并。")

        except Exception as e:
            self.log_message(f"合并子表失败: {str(e)}")
            import traceback
            traceback.print_exc()
            messagebox.showerror("错误", f"合并子表失败:\n{str(e)}")

    def open_file_with(self, filepath):
        """使用系统默认程序打开文件"""
        try:
            if platform.system() == 'Darwin':  # macOS
                subprocess.call(['open', filepath])
            elif platform.system() == 'Windows':  # Windows
                os.startfile(filepath)
            else:  # Linux
                subprocess.call(['xdg-open', filepath])
            self.log_message(f"已打开文件: {os.path.basename(filepath)}")
        except Exception as e:
            self.log_message(f"打开文件失败: {str(e)}")
            # 备用方法：使用 Python 的 webbrowser 模块
            import webbrowser
            webbrowser.open(f"file://{os.path.abspath(filepath)}")

def main():
    root = tk.Tk()
    app = VBAConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()