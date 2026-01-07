from ebooklib import epub
from bs4 import BeautifulSoup
import os

def epub_to_txt(epub_path, output_txt_path):
    # 读取 EPUB 文件
    book = epub.read_epub(epub_path)
    
    # 提取所有文本内容
    text_content = []
    
    for item in book.get_items():
        if item.get_type() == epub.ITEM_DOCUMENT:
            # 使用 BeautifulSoup 解析 HTML 内容
            soup = BeautifulSoup(item.get_content(), 'html.parser')
            # 提取纯文本
            text = soup.get_text()
            text_content.append(text)
    
    # 合并所有文本并写入 TXT 文件
    full_text = "\n".join(text_content)
    
    with open(output_txt_path, 'w', encoding='utf-8') as f:
        f.write(full_text)
    
    print(f"转换完成！TXT 文件已保存至: {output_txt_path}")

# 示例用法
epub_path = r"C:\Users\QianYang\Desktop\Temporory\test.epub"  # 替换为你的 EPUB 文件路径
output_txt_path = r"C:\Users\QianYang\Desktop\Temporory\output.txt"  # 输出的 TXT 文件路径

epub_to_txt(epub_path, output_txt_path)