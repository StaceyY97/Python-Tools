import os
import subprocess
import sys

def install_dependencies():
    """安装必要的依赖包"""
    packages = [
        'pandas',
        'numpy', 
        'openpyxl',
        'pyinstaller'
    ]
    
    for package in packages:
        try:
            subprocess.check_call([sys.executable, '-m', 'pip', 'install', package])
            print(f"✓ 成功安装 {package}")
        except subprocess.CalledProcessError:
            print(f"✗ 安装 {package} 失败")

def build_executable():
    """使用PyInstaller打包应用"""
    print("开始打包应用...")
    
    # PyInstaller配置
    pyinstaller_cmd = [
        'pyinstaller',
        '--onefile',           # 打包成单个文件
        '--windowed',          # 窗口应用（不显示命令行）
        '--name=PPC Compare',  # 可执行文件名称
        '--icon=NONE',         # 可以添加图标文件路径
        '--clean',             # 清理临时文件
        'main.py'              # 主程序文件
    ]
    
    try:
        subprocess.check_call(pyinstaller_cmd)
        print("✓ 打包成功完成！")
        print(f"可执行文件位置: {os.path.abspath('dist/PPC Compare.exe')}")
    except subprocess.CalledProcessError as e:
        print(f"✗ 打包失败: {e}")

if __name__ == "__main__":
    print("=== PPC Compare打包程序 ===")
    print("1. 安装依赖包...")
    #install_dependencies()
    
    print("\n2. 开始打包...")
    build_executable()
    
    print("\n打包完成！请将 'dist/PPC Compare.exe' 发送给用户使用。")