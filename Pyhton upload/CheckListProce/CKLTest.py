import CRFChecklistFunc as func
import tkinter as tk  
from tkinter import ttk
import os

class CalendarApp:  
    def __init__(self, root): 
        self.root = root  
        self.root.title("CKL Builder")  
        
        label_1 = tk.Label(self.root, text="Type")  
        label_1.grid(row=0, column=0) 
        self.entry_Type = ttk.Combobox(self.root,state='readonly')
        self.entry_Type['values'] = ['e-Clinical','Rave']
        self.entry_Type.grid(row=1 ,column=0)

        self.entry_Project = tk.StringVar() 
        label_2 = tk.Label(self.root, text="Project Name：")  
        label_2.grid(row=2, column=0)    
        entry_Project = tk.Entry(self.root, textvariable=self.entry_Project, width=30)  
        entry_Project.grid(row=3, column=0) 

        button_To_select_file = tk.Button(self.root,text="Please Select your files",command=self.on_submit)
        button_To_select_file.grid(row=4,column=0)

    def on_submit(self):  
        trigger = self.entry_Type.get()
        if trigger == "Clinical":
            doEdit = False
        elif trigger == "Rave":
            doEdit = True

        CRF_List = ["aCRF File","blank CRF File"]
        files = func.getFileLoc(CRF_List)
        CRF_File_Path = [files[0],files[1]]
        page_List = []
        for path in CRF_File_Path:
            dic = func.getFormList(path)
            page_List.append(dic)
        if doEdit:
            CKL_Word = ["aCRFWord","CRFWord"]
            word_files = func.getFileLoc(CKL_Word)
            aCRFWord = word_files[0]
            CRFWord = word_files[1]
            projectName = self.entry_Project.get()
        else:
            out_path = func.getFileLoc("out path",True)
        if len(page_List) == 2:
            if out_path:                  
                if projectName:
                    CKLout_path = os.path.join(out_path, projectName + "_CheckList.xlsx")
                else:
                    CKLout_path = os.path.join(out_path, "CheckList.xlsx") 
                func.OutFile(CKLout_path,page_List[0], CRF_List[0],page_List[1], CRF_List[1])
            elif aCRFWord and CRFWord:
                CRF_word_Path = [aCRFWord,CRFWord] 
                func.OutFile_Docx(page_List[0], CRF_word_Path[0],page_List[1], CRF_word_Path[1])
  
if __name__ == "__main__":  
    root = tk.Tk()  
    app = CalendarApp(root)  
    # root.geometry("530x230")
    root.mainloop()

