import tkinter as tk  
from tkcalendar import Calendar
from tkinter import ttk    
import ReportTools

class CalendarApp:  
    def __init__(self, root): 

        # self.managePath = "C:/Users/QianYang/Desktop/Temporory/Team management/人员项目情况 - 副本.xlsx" 

        self.root = root  
        self.root.title("团队管理")  
          
        self.calendar = Calendar(self.root, selectmode='day', date_pattern='yyyy-mm-dd')  
        self.calendar.grid(row=0, column=0, sticky='nsew', padx=30, pady=30, rowspan=7) 
  
        label_1 = tk.Label(self.root, text="团队成员")  
        label_1.grid(row=0, column=1) 
        self.entry_Person = ttk.Combobox(self.root,state='readonly')
        self.entry_Person['values'] = ReportTools.get_list("成员")
        self.entry_Person.grid(row=1 ,column=1)

        label_2 = tk.Label(self.root, text="项目及任务")  
        label_2.grid(row=2, column=1) 
        self.entry_Task = ttk.Combobox(self.root,state='readonly')
        self.entry_Task['values'] = ReportTools.get_list("任务")
        self.entry_Task.grid(row=3 ,column=1)

        button1 = tk.Button(self.root, text="确认开始日期", command=self.on_submit_Start)  
        button1.grid(row=4, column=1,sticky="w")  
  
        button2 = tk.Button(self.root, text="确认结束日期", command=self.on_submit_End)  
        button2.grid(row=4, column=1,sticky="e")  

        # button2 = tk.Button(self.root, text="填充表格", command=self.on_submit_Merge)  
        # button2.grid(row=5, column=1)  
    
        self.match_item = {}

    def on_submit_Start(self):  
        start_date = self.calendar.get_date() 
        person = self.entry_Person.get()
        task = self.entry_Task.get()        
        ReportTools.match_person_task(start_date,person,task,False)

    def on_submit_End(self):
        end_date = self.calendar.get_date() 
        person = self.entry_Person.get()
        task = self.entry_Task.get()
        ReportTools.match_person_task(end_date,person,task,True)

    # def on_submit_Merge(self):
    #     ReportTools.do_fill_and_merge(True)
 
        # ReportTools.input_end_date(self.managePath,end_date,person,task)
  
if __name__ == "__main__":  
    root = tk.Tk()  
    app = CalendarApp(root)  
    root.geometry("530x230")
    root.mainloop()