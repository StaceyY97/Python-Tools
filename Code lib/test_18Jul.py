import CRFChecklistFuncForDoc as func
             
CRF_List = ["aCRF File", "blank CRF File"]
CRF_File_Path = func.getFileLoc(*CRF_List)
page_List = []
for path in CRF_File_Path:
    dic = func.getFormList(path)
    page_List.append(dic)
out_path = func.getFileLoc("Testing_QY",True)

from docx import Document 
new_docx = Document()
import tkinter as tk 
root=tk.Tk()
root.title

window = func.InputApp(root)   
root.mainloop()



