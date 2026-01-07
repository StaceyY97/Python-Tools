import tkinter as tk
from tkinter import ttk
from datetime import datetime
  
class TimerDialog:  
    def __init__(self, parent, callback):  
        self.parent = parent  
        self.callback = callback  
 
        self.top = tk.Toplevel(parent)  
        self.top.title("Start time")  
        self.top.grab_set() 

        # time enter box
        label = tk.Label(self.top, text="Please enter the start time(HH:MM):")  
        label.pack(pady=10)  

        self.hour_spinbox = ttk.Spinbox(self.top, from_=0, to=23, width=5)  
        self.hour_spinbox.pack(side=tk.LEFT, padx=(10, 5))  
        
        self.minute_spinbox = ttk.Spinbox(self.top, from_=0, to=59, width=5)  
        self.minute_spinbox.pack(side=tk.LEFT, padx=(5, 10))  
  
        # botten for confirm 
        def ok():  
            hour = int(self.hour_spinbox.get())
            minute = int(self.minute_spinbox.get()) 
            today = datetime.now().date()
            time = datetime(today.year,today.month,today.day,hour, minute) 
            if self.callback is not None and time:  
                self.callback(time)  
                self.top.destroy()  

        # botten for cancel 
        def cancel():  
            self.top.destroy()  
  
        ok_button = tk.Button(self.top, text="Confirm", command=ok)  
        ok_button.pack(side=tk.RIGHT, padx=5, pady=10)  
  
        cancel_button = tk.Button(self.top, text="Cancel", command=cancel)  
        cancel_button.pack(side=tk.LEFT, padx=5, pady=10)  