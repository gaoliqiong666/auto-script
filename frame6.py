import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
import glob


def setup_frame6(frame, root):


    # 选择文件的回调函数
    def choose_file():
        file_path = filedialog.askopenfilename(filetypes=[ ("All Files", "*.*"), ("Excel Files", "*.xlsx"),("CSV Files", "*.csv")])
        if file_path:
            entry_file.delete(0, tk.END)
            entry_file.insert(0, file_path)

    # 选择文件夹的回调函数
    def choose_folder():
        folder_path = filedialog.askdirectory()
        if folder_path:
            entry_folder.delete(0, tk.END)
            entry_folder.insert(0, folder_path)

    # 解密单个文件的函数
    def decrypt_file():
        input_file_path = entry_file.get()
        file_name, file_extension = os.path.splitext(input_file_path)
        output_file_path = file_name + '_解密' + file_extension
        encoding = encoding_var.get()

        if input_file_path.endswith('.csv'):
            try:
                df = pd.read_csv(input_file_path, encoding=encoding)
                df.to_csv(output_file_path, index=False, encoding=encoding)
                messagebox.showinfo("成功", f"文件解密成功！输出路径：{output_file_path}")
            except Exception as e:
                messagebox.showerror("错误", f"解密CSV文件时出错：{e}")

        elif input_file_path.endswith('.xlsx'):
            try:
                df = pd.read_excel(input_file_path, sheet_name=None)
                with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
                    for sheet_name, sheet_data in df.items():
                        sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
                messagebox.showinfo("成功", f"文件解密成功！输出路径：{output_file_path}")
            except Exception as e:
                messagebox.showerror("错误", f"解密Excel文件时出错：{e}")

    # 解密文件夹下所有文件的函数
    def decrypt_folder():
        source_folder = entry_folder.get()
        encoding = encoding_var.get()
        
        if not os.path.isdir(source_folder):
            messagebox.showerror("错误", "请选择有效的文件夹！")
            return

        def find_xlsx_files(root_folder):
            xlsx_files = []
            for dirpath, _, filenames in os.walk(root_folder):
                for filename in filenames:
                    if filename.endswith('.xlsx'):
                        xlsx_files.append(os.path.join(dirpath, filename))
            return xlsx_files

        xlsx_files = find_xlsx_files(source_folder)
        
        if not xlsx_files:
            messagebox.showwarning("没有文件", "在选择的文件夹中没有找到任何Excel文件。")
            return

        for filename in xlsx_files:
            output_file_path = filename.split('.')[0] + '_解密.xlsx'
            try:
                df = pd.read_excel(filename, sheet_name=None)
                with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
                    for sheet_name, sheet_data in df.items():
                        sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f"解密完成：{output_file_path}")
            except Exception as e:
                print(f"解密文件 {filename} 时出错：{e}")
        messagebox.showinfo("成功", "文件夹中所有文件已解密完成！")


    # 文件选择框
    tk.Label(frame, text="选择文件：").grid(row=0, column=0, padx=10, pady=10)
    entry_file = tk.Entry(frame, width=50)
    entry_file.grid(row=0, column=1, padx=10, pady=10)
    tk.Button(frame, text="浏览", command=choose_file).grid(row=0, column=2, padx=10, pady=10)

    # 文件夹选择框
    tk.Label(frame, text="选择文件夹：").grid(row=1, column=0, padx=10, pady=10)
    entry_folder = tk.Entry(frame, width=50)
    entry_folder.grid(row=1, column=1, padx=10, pady=10)
    tk.Button(frame, text="浏览", command=choose_folder).grid(row=1, column=2, padx=10, pady=10)

    # 编码选择框
    tk.Label(frame, text="选择编码：").grid(row=2, column=0, padx=10, pady=10)
    encoding_var = tk.StringVar(value="GBK")
    encoding_dropdown = tk.OptionMenu(frame, encoding_var, "GBK", "UTF-8")
    encoding_dropdown.grid(row=2, column=1, padx=10, pady=10)

    # 解密按钮
    tk.Button(frame, text="解密单个文件", command=decrypt_file).grid(row=3, column=0, padx=10, pady=20)
    tk.Button(frame, text="解密整个文件夹", command=decrypt_folder).grid(row=3, column=1, padx=10, pady=20)





