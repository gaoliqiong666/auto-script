import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
from openpyxl import Workbook


# 添加的setup_frame5函数
def setup_frame5(frame, root,update_func):
    def select_folder_a():
        folder_path = filedialog.askdirectory()
        folder_a_var.set(folder_path)

    def select_file_b():
        file_path = filedialog.askopenfilename(filetypes=(("Excel files", "*.xlsx *.xls"), ("All files", "*.*")))
        file_b_var.set(file_path)

    def merge_files():
        folder_a = folder_a_var.get()
        file_b = file_b_var.get()
        add_option = add_option_var.get()

        if not os.path.isdir(folder_a) or not os.path.isfile(file_b):
            messagebox.showerror("错误", "无效的文件夹或文件路径")
            return

        try:
            df_b = pd.read_excel(file_b)

            for file in os.listdir(folder_a):
                if file.endswith('.xlsx') or file.endswith('.xls'):
                    file_path = os.path.join(folder_a, file)
                    df_a = pd.read_excel(file_path)

                    if add_option == "after":
                        combined_df = pd.concat([df_a, df_b], axis=0, ignore_index=True)
                    else:  # add_option == "before"
                        combined_df = pd.concat([df_b, df_a], axis=0, ignore_index=True)

                    combined_df.to_excel(file_path, index=False)

            messagebox.showinfo("成功", "文件已成功合并")
        except Exception as e:
            messagebox.showerror("错误", f"合并失败: {e}")

    def get_excel_filenames(folder):
        excel_files = []
        for root, dirs, files in os.walk(folder):
            for file in files:
                if file.endswith('.xlsx') or file.endswith('.xls'):
                    excel_files.append(os.path.join(file))
        # 清空输出框并显示文件名
        output_text.delete('1.0', tk.END)
        for file in excel_files:
            output_text.insert(tk.END, file + '\n')
        # 同时更新frame1的输出框显示获取到的文件名

    
    def some_action():
        data = ['新数据1', '新数据2']
        update_func(data)



    # 第一个功能区
    func1_frame = ttk.LabelFrame(frame, text="功能1：Excel文件合并")
    func1_frame.grid(row=0, column=0, sticky="ew", padx=5, pady=5)
    

    folder_a_var = tk.StringVar()
    tk.Label(func1_frame, text="请选择文件夹A:").grid(row=0, column=0, sticky="w")
    tk.Entry(func1_frame, textvariable=folder_a_var, width=50).grid(row=0, column=1)
    tk.Button(func1_frame, text="浏览", command=select_folder_a).grid(row=0, column=2)

    # 文件B选择
    file_b_var = tk.StringVar()
    tk.Label(func1_frame, text="请选择Excel文件B:").grid(row=1, column=0, sticky="w")
    tk.Entry(func1_frame, textvariable=file_b_var, width=50).grid(row=1, column=1)
    tk.Button(func1_frame, text="浏览", command=select_file_b).grid(row=1, column=2, padx=5, pady=5) #使用grid布局时，同样可以使用padx和pady参数来设置组件间的间距。此外，grid布局还允许您通过ipadx和ipady参数来设置组件内部的填充，即在组件的内容与其边界之间留出空间

    # 添加选项
    add_option_var = tk.StringVar(value="after")
    tk.Radiobutton(func1_frame, text="excel文件B添加到文件夹A下所有Excel文件前面", variable=add_option_var, value="before").grid(row=2, column=0, sticky="w")
    tk.Radiobutton(func1_frame, text="excel文件B添加到文件夹A下所有Excel文件后面", variable=add_option_var, value="after").grid(row=2, column=1, sticky="w")

    # 合并按钮
    tk.Button(func1_frame, text="合并").grid(row=2, column=2, padx=5, pady=2)



    # 第二个功能区
    func2_frame = ttk.LabelFrame(frame, text="功能2：获取文件名")
    func2_frame.grid(row=1, column=0, sticky="ew", padx=5, pady=5)
    
    folder_var = tk.StringVar()
    tk.Entry(func2_frame, textvariable=folder_var, width=50).grid(row=0, column=0, padx=5, pady=2)
    tk.Button(func2_frame, text="选择文件夹", command=lambda: folder_var.set(filedialog.askdirectory())).grid(row=0, column=1, padx=5, pady=2)
    tk.Button(func2_frame, text="获取文件名", command=lambda: get_excel_filenames(folder_var.get())).grid(row=0, column=2, padx=5, pady=2)



    # 输出框区
    output_frame = ttk.Frame(frame)
    output_frame.grid(row=2, column=0, sticky="nsew", padx=5, pady=5)
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(2, weight=1)
    
    output_text = scrolledtext.ScrolledText(output_frame, width=80, height=10)
    output_text.pack(fill="both", expand=True)