import tkinter as tk  
from tkinter import ttk  
from datetime import datetime
  
class TimerApp:  
    def __init__(self, root,output):  
        self.root = root  
        self.output = output 
        root.title("时间选择器")  
        
        self.hour_spinbox = ttk.Spinbox(root, from_=0, to=23, width=5)  
        self.hour_spinbox.pack(side=tk.LEFT, padx=(10, 5))  
        
        self.minute_spinbox = ttk.Spinbox(root, from_=0, to=59, width=5)  
        self.minute_spinbox.pack(side=tk.LEFT, padx=(5, 10))  
        
        self.submit_button = tk.Button(root, text="确定", command=self.update_time)  
        self.submit_button.pack(side=tk.RIGHT, padx=10)  

    def update_time(self):  
        hour = int(self.hour_spinbox.get())
        minute = int(self.minute_spinbox.get()) 
        today = datetime.now().date()
        self.output_time = datetime(today.year,today.month,today.day,hour, minute) 
        self.output(self.output_time)
        self.root.destroy() 
        

def output(time):  
    print(f"选定的时间是: {time}") 

  
root = tk.Tk()  
app = TimerApp(root,output)  
root.mainloop()
