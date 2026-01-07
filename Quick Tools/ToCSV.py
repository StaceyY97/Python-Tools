import os
import pandas as pd
import sas7bdat
 
# 声明路径
lbname = r"E:/1. Work Staff/CTMX/CTMX-2051-101/16Jan2025_Dry Run/Pre/pre"
 
# 遍历目录中的所有文件
for filename in os.listdir(lbname):
    if filename.endswith(".sas7bdat"):
        # 构造完整的文件路径
        file_path = os.path.join(lbname, filename)
        
        # 读取 .sas7bdat 文件
        df = sas7bdat.SAS7BDAT(file_path).to_data_frame()
        
        # 构造 .csv 文件的路径和名称
        csv_file_path = os.path.splitext(file_path)[0] + ".csv"
        
        # 将 DataFrame 保存为 .csv 文件
        df.to_csv(csv_file_path, index=False)
        
        print(f"Converted {file_path} to {csv_file_path}")
 
print("All .sas7bdat files have been converted to .csv files.")