from tkinter import filedialog
# PDF 文件路径
input_pdf_path =filedialog.askopenfilename(title="PDF_Need_Translate")
output_pdf_path = filedialog.askdirectory(title="out") +'/translated_output.pdf'

import fitz  # PyMuPDF
from googletrans import Translator
# 初始化翻译器
translator = Translator()

# 打开 PDF 文件
pdf_document = fitz.open(input_pdf_path)

# 创建新的 PDF 以保存翻译后的内容
translated_pdf = fitz.open()

for page_num in range(pdf_document.page_count):
    page = pdf_document.load_page(page_num)
    text = page.get_text()
    # 翻译文本
    translated_text = translator.translate(text, src='en', dest='zh-cn').text

    # 创建新的 PDF 页面
    new_page = translated_pdf.new_page(width=page.rect.width, height=page.rect.height)

    # 将翻译后的文本写入新的 PDF 页面
    new_page.insert_text(page.rect.topleft, translated_text, fontsize=12)
    
# 保存翻译后的 PDF 文件
translated_pdf.save(output_pdf_path)
translated_pdf.close()

print(f"翻译后的 PDF 文件已保存到: {output_pdf_path}")