from tkinter import filedialog
from docx import Document 
from googletrans import Translator
import re  

def contains_letter(s):  
    return bool(re.search(r'[a-zA-Z]', s)) 

def translate_text(text):
    translator = Translator()
    if contains_letter(text):
        translated_text = translator.translate(text, src='en', dest='zh-cn').text
    else:
        translated_text = ""
    return translated_text 

input_Word_path =filedialog.askopenfilename(title="Word_Need_Translate")
output_word_path = filedialog.askdirectory(title="out") +'/translated_output.docx'
doc = Document(input_Word_path)
new_doc = Document() 
input_text = ""
all_text = ""
n = 0
for para in doc.paragraphs:  
    if contains_letter(para.text) and "http" not in para.text:
        all_text = all_text + "\n" + para.text
        if len(all_text) > 2000:
            n = n+1
            input_text = translate_text(all_text)        
            new_para = new_doc.add_paragraph() 
            run = new_para.add_run(input_text)
            all_text = ""
            if n>31: 
                break

new_doc.save(output_word_path)


