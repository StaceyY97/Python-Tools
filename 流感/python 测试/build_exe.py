import os
import subprocess
import sys
from pathlib import Path

def install_dependencies():
    """安装必要的依赖包"""
    print("正在安装依赖包...")
    
    # 直接安装包，避免requirements.txt编码问题
    packages = ['pandas', 'openpyxl', 'numpy']
    for package in packages:
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", package])
            print(f"✓ 已安装 {package}")
        except subprocess.CalledProcessError as e:
            print(f"✗ 安装 {package} 失败: {e}")
            return False
    return True
    
def create_exe():
    """使用PyInstaller创建exe"""
    print("正在打包应用程序...")
    
    # 先确认脚本文件存在
    script_name = "CheckEpidemic.py"  # 根据您的实际文件名调整
    if not os.path.exists(script_name):
        print(f"错误: 找不到脚本文件 {script_name}")
        print("当前目录下的文件:")
        for f in os.listdir('.'):
            if f.endswith('.py'):
                print(f"  - {f}")
        return False
    
    # PyInstaller配置
    cmd = [
        'pyinstaller',
        '--name=疫情监测系统',
        '--onefile',
        '--windowed',
        # '--icon=app_icon.ico',  # 如果有图标文件
        '--add-data=requirements.txt;.',  # 包含依赖文件
        '--hidden-import=pandas',
        '--hidden-import=openpyxl',
        '--hidden-import=numpy',
        '--hidden-import=tkinter',
        '--hidden-import=concurrent.futures',
        '--hidden-import=threading',
        '--hidden-import=enum',
        '--hidden-import=collections',
        '--hidden-import=datetime',
        '--hidden-import=re',
        '--hidden-import=unicodedata',
        '--hidden-import=os',
        '--hidden-import=sys',
        '--clean',
        script_name
    ]
    
    try:
        print("执行打包命令...")
        subprocess.run(cmd, check=True, capture_output=True, text=True)
        print("打包完成！")
    except subprocess.CalledProcessError as e:
        print(f"打包失败，错误信息:")
        print(f"返回码: {e.returncode}")
        print(f"输出: {e.stdout}")
        print(f"错误: {e.stderr}")
        return False
    
    return True

def main():
    print("=" * 50)
    print("疫情监测系统 - 打包工具")
    print("=" * 50)
    
    # 检查当前目录
    current_dir = Path(__file__).parent
    print(f"工作目录: {current_dir}")
    
    # 检查主程序文件
    possible_names = ["CheckEpidemic.py", "CheckEpidamic.py", "疫情监测系统.py"]
    script_found = None
    
    for script_name in possible_names:
        script_path = current_dir / script_name
        if script_path.exists():
            script_found = script_name
            print(f"找到脚本文件: {script_name}")
            break
    
    if not script_found:
        print("错误: 找不到主程序文件")
        print("当前目录下的Python文件:")
        for f in os.listdir(current_dir):
            if f.endswith('.py'):
                print(f"  - {f}")
        return
    
    # 安装依赖
    print("\n步骤 1/2: 安装依赖")
    try:
        install_dependencies()
    except Exception as e:
        print(f"安装依赖失败，尝试继续打包: {e}")
    
    # 创建exe
    print("\n步骤 2/2: 打包应用程序")
    if create_exe():
        print("\n" + "=" * 50)
        print("打包成功完成！")
        print(f"生成的exe文件在: {current_dir}\\dist\\疫情监测系统.exe")
        print("\n使用说明:")
        print("1. 双击 '疫情监测系统.exe' 运行程序")
        print("2. 首次运行可能需要管理员权限")
        print("3. 确保Excel文件格式正确")
        print("=" * 50)
    else:
        print("打包失败，请检查错误信息")

if __name__ == "__main__":
    main()