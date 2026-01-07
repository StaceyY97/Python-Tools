import tkinter as tk  
  
class InputApp:  
    def __init__(self, root):  
        self.root = root  
        self.root.title("输入值窗体")  
        self.root.geometry("300x150")  
        self.out_value = ""
  
        self.entry_var = tk.StringVar()  
  
        label = tk.Label(self.root, text="请输入内容：")  
        label.pack(pady=(20, 0))  
  
        entry = tk.Entry(self.root, textvariable=self.entry_var)  
        entry.pack()  
  
        button = tk.Button(self.root, text="提交", command=self.on_submit)  
        button.pack(pady=20) 
  
    def on_submit(self):  
        user_input = self.entry_var.get()  
        self.process_input(user_input)
        self.root.destroy()
  
    def process_input(self, input_value):  
        self.out_value = input_value    
  
# 创建主窗口并实例化InputApp  
root = tk.Tk()  
app = InputApp(root)    
# 启动事件循环  
root.mainloop()
a = app.out_value
print(a)