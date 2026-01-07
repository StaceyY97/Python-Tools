import tkinter as tk  
from tkcalendar import Calendar
from tkinter import ttk    
import ReportTools   
from datetime import datetime
import Timmer

class CalendarApp:  
    def __init__(self, root): 

        self.managePath = "E:/3. Report/1. Weekly record/Work Report/工作汇报-杨茜_2024 - 副本.xlsx" 

        self.root = root  
        self.root.title("Work Report")  
          
        self.calendar = Calendar(self.root, selectmode='day', date_pattern='yyyy-mm-dd')  
        self.calendar.grid(row=0, column=0, sticky='nsew', padx=30, pady=30, rowspan=7) 
  
        label_1 = tk.Label(self.root, text="Project:")  
        label_1.grid(row=0, column=1) 
        self.entry_Project = ttk.Combobox(self.root,state='readonly')
        self.entry_Project['values'] = ReportTools.get_list(self.managePath)
        self.entry_Project.grid(row=1 ,column=1)

        self.entry_Detail = tk.StringVar() 
        label_2 = tk.Label(self.root, text="Work Details：")  
        label_2.grid(row=2, column=1)    
        entry_Detail = tk.Entry(self.root, textvariable=self.entry_Detail, width=30)  
        entry_Detail.grid(row=3, column=1)  
  
        button1 = tk.Button(self.root, text="Select Start Time", command=self.on_submit_Start)  
        button1.grid(row=4, column=1,sticky="w")  
  
        button2 = tk.Button(self.root, text="End", command=self.on_submit_End)  
        button2.grid(row=4, column=1,sticky="e")  
    
        self.work_item = {}

    def get_time_from_class(self,time):
        start_date = self.calendar.get_date() 
        self.datetime_start = ReportTools.convert_to_datetime([start_date,time])
        project = self.entry_Project.get()
        content = self.entry_Detail.get() 
        key = project+"-"+ content
        self.work_item[key] = self.datetime_start


    def on_submit_Start(self):  
        start_date = self.calendar.get_date() 
        if start_date is not None:
            Timmer.TimerDialog(self.root,self.get_time_from_class)
  
    def on_submit_End(self):  
        end_date = self.calendar.get_date()  
        end_time = datetime.now()
        datetime_end = ReportTools.convert_to_datetime([end_date,end_time])

        project = self.entry_Project.get()
        content = self.entry_Detail.get()
        key = project+"-"+ content
        if key in self.work_item:
            if self.work_item[key] is not None and datetime_end is not None:
                timediff = ReportTools.get_timediffer(self.work_item[key],datetime_end)
        if timediff:
            weekday_number = ReportTools.get_weekday(datetime_end)
            input_list = [datetime_end.date(),weekday_number,project,content,timediff]
            form_name = ReportTools.get_month_toStr(end_date)
            ReportTools.fill_in_column(self.managePath,form_name,input_list)
  
if __name__ == "__main__":  
    root = tk.Tk()  
    app = CalendarApp(root)  
    root.geometry("530x230")
    root.mainloop()