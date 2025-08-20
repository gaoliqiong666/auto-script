# 20250514，增加两个优化：完成后需要给弹出提示；拷贝前，需要将执行文件夹里的文件清空
from tkinter import filedialog
import tkinter as tk
from tkinter import ttk, messagebox  # 添加messagebox的导入
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import re
import shutil
import json
import os


class AppOutput:

    def __init__(self, frame, root):
        self.root = root
        self.channel = None
        self.fetching = False
        self.temp_files = []
        
        # 添加配置文件路径
        self.config_file = "config.json"
        
        # 先创建 StringVar 变量
        self.excel_path = tk.StringVar()
        self.execute_dir = tk.StringVar()
        self.script_dir = tk.StringVar()
        self.run_script_dir = tk.StringVar()
        
        # 然后加载配置
        self.load_config()
        
        # 文件选择框
        self.file_frame = ttk.LabelFrame(frame, text="文件选择")
        self.file_frame.pack(fill='x', padx=5, pady=5)
        
        # Excel文件选择
        excel_container = ttk.Frame(self.file_frame)
        excel_container.pack(fill='x', padx=5, pady=5)
        
        self.excel_label = ttk.Label(excel_container, text="自动化文件:")
        self.excel_label.pack(side='left')
        
        self.excel_entry = ttk.Entry(excel_container, textvariable=self.excel_path, width=50)
        self.excel_entry.pack(side='left', expand=True, fill='x', padx=5)
        
        self.excel_button = ttk.Button(excel_container, text="选择Excel", command=self.select_excel)
        self.excel_button.pack(side='left')

        # 文件夹选择框
        self.folder_frame = ttk.LabelFrame(frame, text="文件夹选择")
        self.folder_frame.pack(fill='x', padx=5, pady=5)
        
        # 执行文件夹选择
        execute_container = ttk.Frame(self.folder_frame)
        execute_container.pack(fill='x', padx=5, pady=5)
        
        self.execute_label = ttk.Label(execute_container, text="执行文件夹:")
        self.execute_label.pack(side='left')
        
        self.execute_entry = ttk.Entry(execute_container, textvariable=self.execute_dir, width=50)
        self.execute_entry.pack(side='left', expand=True, fill='x', padx=5)
        
        self.execute_button = ttk.Button(execute_container, text="选择文件夹", command=self.select_execute_dir)
        self.execute_button.pack(side='left')

        # 脚本库文件夹选择
        script_container = ttk.Frame(self.folder_frame)
        script_container.pack(fill='x', padx=5, pady=5)
        
        self.script_label = ttk.Label(script_container, text="脚本库文件夹:")
        self.script_label.pack(side='left')
        
        self.script_entry = ttk.Entry(script_container, textvariable=self.script_dir, width=50)
        self.script_entry.pack(side='left', expand=True, fill='x', padx=5)
        
        self.script_button = ttk.Button(script_container, text="选择文件夹", command=self.select_script_dir)
        self.script_button.pack(side='left')

        # 执行后文件夹选择
        run_script_container = ttk.Frame(self.folder_frame)
        run_script_container.pack(fill='x', padx=5, pady=5)
        
        self.run_script_label = ttk.Label(run_script_container, text="执行后文件夹:")
        self.run_script_label.pack(side='left')
        
        self.run_script_entry = ttk.Entry(run_script_container, textvariable=self.run_script_dir, width=50)
        self.run_script_entry.pack(side='left', expand=True, fill='x', padx=5)
        
        self.run_script_button = ttk.Button(run_script_container, text="执行完成文件夹", command=self.select_run_script_dir)
        self.run_script_button.pack(side='left')

        # 功能按钮
        self.button_frame = ttk.LabelFrame(frame, text="操作")
        self.button_frame.pack(fill='x', padx=5, pady=5)
        
        button_container = ttk.Frame(self.button_frame)
        button_container.pack(fill='x', padx=5, pady=5)
        
        self.generate_script_button = ttk.Button(button_container, text="生成自动化脚本集", command=self.generate_scripts)
        self.generate_script_button.pack(side='left', expand=True, padx=5)
        
        self.copy_result_button = ttk.Button(button_container, text="复制执行结果", command=self.copy_results)
        self.copy_result_button.pack(side='left', expand=True, padx=5)
        
        self.generate_report_button = ttk.Button(button_container, text="生成报告", command=self.generate_report)
        self.generate_report_button.pack(side='left', expand=True, padx=5)

        # 添加说明文字框架
        self.instruction_frame = ttk.LabelFrame(frame, text="说明")
        self.instruction_frame.pack(fill='x', padx=5, pady=5)
        
        # 添加说明文字
        self.instruction_text = ttk.Label(self.instruction_frame, 
            text='1、点击"生成自动化脚本集"按钮，将根据Excel文件生成对应的脚本文件，【自动化文件】【执行文件夹】【脚本库文件夹】必须有对应路径\n'
                 '2、点击"复制执行结果"按钮，将从执行完成文件夹中读取并复制测试结果，【自动化文件】【执行后文件夹】必须有对应路径\n'
                 '3、点击"生成报告"按钮，将生成最终的测试报告，【自动化文件】必须有对应路径')
        self.instruction_text.pack(fill='x', padx=5, pady=5)
        
        # 绑定窗口大小改变事件
        self.instruction_frame.bind('<Configure>', self.update_wraplength)

    def update_wraplength(self, event):
        """更新文本自动换行宽度"""
        # 获取当前frame的宽度并减去padding
        width = event.width - 10  # 减去左右各5像素的padding
        self.instruction_text.configure(wraplength=width)

    def load_config(self):
        """加载配置文件"""
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    # 不再创建新的StringVar，而是设置现有的值
                    self.excel_path.set(config.get('excel_path', ''))
                    self.execute_dir.set(config.get('execute_dir', ''))
                    self.script_dir.set(config.get('script_dir', ''))
                    self.run_script_dir.set(config.get('run_script_dir', ''))
            else:
                # 如果配置文件不存在，只需将现有的StringVar设置为空
                self.excel_path.set('')
                self.execute_dir.set('')
                self.script_dir.set('')
                self.run_script_dir.set('')
        except Exception as e:
            print(f"加载配置文件失败: {e}")
            # 发生错误时，将现有的StringVar设置为空
            self.excel_path.set('')
            self.execute_dir.set('')
            self.script_dir.set('')
            self.run_script_dir.set('')

    def save_config(self):
        """保存配置到文件"""
        config = {
            'excel_path': self.excel_path.get(),
            'execute_dir': self.execute_dir.get(),
            'script_dir': self.script_dir.get(),
            'run_script_dir': self.run_script_dir.get()
        }
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"保存配置文件失败: {e}")

    def select_excel(self):
        filename = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filename:
            self.excel_path.set(filename)
            self.save_config()
    
    def select_execute_dir(self):
        folder_path = filedialog.askdirectory(title="选择执行文件夹")
        if folder_path:
            self.execute_dir.set(folder_path)
            self.save_config()
    
    def select_script_dir(self):
        folder_path = filedialog.askdirectory(title="选择脚本库文件夹")
        if folder_path:
            self.script_dir.set(folder_path)
            self.save_config()

    def select_run_script_dir(self):
        folder_path = filedialog.askdirectory(title="选择执行完成文件夹")
        if folder_path:
            self.run_script_dir.set(folder_path)
            self.save_config()

    def generate_scripts(self):
        # 清空执行文件夹
        execute_dir = self.execute_dir.get()
        if os.path.exists(execute_dir):
            try:
                # 删除文件夹中的所有文件
                for file in os.listdir(execute_dir):
                    file_path = os.path.join(execute_dir, file)
                    if os.path.isfile(file_path):
                        os.remove(file_path)
            except Exception as e:
                tk.messagebox.showerror("错误", f"清空执行文件夹失败: {e}")
                return

        def find_file(root_dir, target_filename):
            """递归查找文件，返回所有匹配的文件路径"""
            if not target_filename:  # 增加空文件名检查
                return []
                
            matching_files = []
            # 使用os.walk递归遍历所有子目录
            for root, dirs, files in os.walk(root_dir):
                for file in files:
                    # 获取不带扩展名的文件名
                    file_without_ext = os.path.splitext(file)[0]
                    # 检查文件名是否匹配（不考虑扩展名）
                    if file_without_ext.strip() == target_filename.strip():
                        # 构建完整的绝对路径
                        full_path = os.path.abspath(os.path.join(root, file))
                        matching_files.append(full_path)
            return matching_files

      
        # 获取用户选择的路径
        excel_path = self.excel_path.get()
        execute_dir = self.execute_dir.get()
        script_dir = self.script_dir.get()

        # 验证路径是否已选择
        if not excel_path:
            tk.messagebox.showerror("错误", "请选择自动化文件(Excel)")
            return
        if not execute_dir:
            tk.messagebox.showerror("错误", "请选择执行文件夹")
            return
        if not script_dir:
            tk.messagebox.showerror("错误", "请选择脚本库文件夹")
            return

        # 读取Excel文件
        try:
            df = pd.read_excel(excel_path, sheet_name="sheet2")
        except Exception as e:
            tk.messagebox.showerror("错误", f"读取Excel文件失败: {e}")
            return

        # 创建执行文件夹
        try:
            if not os.path.exists(execute_dir):
                os.makedirs(execute_dir)
        except Exception as e:
            tk.messagebox.showerror("错误", f"创建执行文件夹失败: {e}")
            return
        
        # 验证脚本库文件夹是否存在
        if not os.path.exists(script_dir):
            tk.messagebox.showerror("错误", f"脚本文件夹不存在: {script_dir}")
            return
        
        # 计数器用于生成序号
        counter = 1
        
        # 遍历Excel数据
        for index, row in df.iterrows():
            try:
                filename = str(row['自动化文件']).strip()  # 确保文件名是字符串并去除空格
                execute_flag = row['是否执行']
                
                # 添加更详细的日志输出
                print(f"处理第 {index + 2} 行:")
                print(f"  文件名: {filename}")
                print(f"  是否执行: {execute_flag}")
                
                # 检查是否执行标志为1
                if pd.isna(execute_flag) or execute_flag != 1:
                    print(f"  跳过原因: 是否执行不为1")
                    continue
                    
                if not filename:
                    print(f"  跳过原因: 文件名为空")
                    continue
                    
                # 查找所有匹配的文件
                file_paths = find_file(script_dir, filename)
                print(f"  查找路径: {script_dir}")
                print(f"  查找结果: {'找到 ' + str(len(file_paths)) + ' 个文件' if file_paths else '未找到文件'}")
                
                if file_paths:
                    for i, file_path in enumerate(file_paths):
                        # 获取原文件的扩展名
                        _, file_extension = os.path.splitext(file_path)
                        # 生成新的文件名（添加序号前缀和扩展名）
                        new_filename = f"[{counter:04d}]{filename}{file_extension}"
                        new_file_path = os.path.join(execute_dir, new_filename)
                        
                        # 移动并重命名文件
                        shutil.copy2(file_path, new_file_path)
                        counter += 1
                        print(f"已复制文件: {file_path} -> {new_filename}")
                else:
                    print(f"未找到文件: {filename}")
            except Exception as e:
                print(f"处理第 {index + 2} 行数据时出错: {e}")
                continue
            pass
            # 添加成功提示
        messagebox.showinfo("成功", "自动化脚本集生成成功！")
    
    def copy_results(self):
        try:
            # 获取已选择的Excel文件路径
            excel_file = self.excel_path.get()
            
            # 验证是否已选择Excel文件
            if not excel_file:
                messagebox.showerror("错误", "请先选择Excel文件")
                return
                
            # 检查文件是否存在
            if not os.path.exists(excel_file):
                messagebox.showerror("错误", f"Excel文件不存在: {excel_file}")
                return
                
            # 读取Excel文件
            df = pd.read_excel(excel_file, sheet_name='sheet2')
            
            # 确保'执行结果'列为字符串类型，并将'nan'替换为空字符串
            df['执行结果'] = df['执行结果'].astype(str).replace('nan', '')
            
            # 确保'执行结果'为字符串
            if '执行输出' not in df.columns:
                df['执行输出'] = df['执行输出'].astype(str)
            else:
                df['执行输出'] = ""
            
            # 获取执行文件夹中的所有文件
            execute_dir = self.run_script_dir.get()
            if not execute_dir:
                tk.messagebox.showerror("错误", "请选择执行文件夹")
                return
            execute_files = os.listdir(execute_dir)

            # 创建一个字典来存储每个文件的结果
            results = {}

            # 遍历sheet2中的每一行
            for index, row in df.iterrows():
                auto_file = str(row['自动化文件'])
                if pd.isna(auto_file) or not auto_file.strip():
                    continue
                    
                # 在执行文件夹中查找对应的文件
                matching_files = []
                for exec_file in execute_files:
                    # 去掉文件名中的序号前缀 [xxxx]
                    clean_name = re.sub(r'^\[\d+\]', '', exec_file)
                    if auto_file in clean_name:
                        matching_files.append(exec_file)
                
                # 如果找到匹配的文件
                if matching_files:
                    # 读取每个匹配文件的Test_result
                    results_for_file = []
                    remarks_for_file = []
                    for match_file in matching_files:
                        try:
                            file_path = os.path.join(execute_dir, match_file)
                            result_df = pd.read_excel(file_path)
                            
                            if 'Test_result' in result_df.columns:
                                # 获取非空的Test_result值及对应remark
                                for idx, test_result in result_df['Test_result'].dropna().items():
                                    result = test_result
                                    if isinstance(result, str):
                                        result = result.strip().upper()
                                        results_for_file.append(result)
                                        # 获取remark列内容
                                        remark = ""
                                        if 'Remark' in result_df.columns:
                                            remark = str(result_df.at[idx, 'Remark']) if not pd.isna(result_df.at[idx, 'Remark']) else ""
                                        remarks_for_file.append(remark)
                            # if 'Test_result' in result_df.columns:
                            #     # 获取非空的Test_result值
                            #     test_results = result_df['Test_result'].dropna()
                            #     if not test_results.empty:
                            #         result = test_results.iloc[-1]  # 获取最后一个非空值
                                    
                            #         if isinstance(result, str):
                            #             result = result.strip().upper()  # 统一转换为大写并去除空格
                            #             results_for_file.append(result)
                        except Exception as e:
                            print(f"处理文件 {match_file} 时出错: {e}")
                            
                        # 判断结果
                        if results_for_file:
                            if any(result == 'FAIL' for result in results_for_file):
                                df.at[index, '执行结果'] = 'FAIL'
                            elif all(result == 'PASS' for result in results_for_file):
                                df.at[index, '执行结果'] = 'PASS'
                            else:
                                df.at[index, '执行结果'] = ''  # 如果结果既不是PASS也不是FAIL，则设为空字符串
                            # 合并remark内容，按行拼接
                            remark_text = "\n".join([r for r in remarks_for_file if r])
                            print(remark_text)
                            if '执行输出' in df.columns:
                                df.at[index, '执行输出'] = remark_text

            # 读取原始Excel文件中的所有sheet
            with pd.ExcelFile(excel_file) as xls:
                sheets = {}
                for sheet_name in xls.sheet_names:
                    if sheet_name != 'sheet2':  # 跳过sheet2，因为我们已经修改了它
                        sheets[sheet_name] = pd.read_excel(xls, sheet_name=sheet_name)

            # 创建一个新的Excel文件，写入所有sheet
            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                # 首先写入其他sheet
                for sheet_name, sheet_df in sheets.items():
                    sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)
                # 最后写入修改后的sheet2
                df.to_excel(writer, sheet_name='sheet2', index=False)

            print("处理执行结果完成！")
            self.root.clipboard_clear()
            self.root.clipboard_append("执行结果")  # 替换为实际的执行结果
            
            # 添加成功提示
            messagebox.showinfo("成功", "执行结果已复制到剪贴板！")
            
        except Exception as e:
            messagebox.showerror("错误", f"复制结果时发生错误: {str(e)}")

    def generate_report(self):
        # 读取Excel文件
        excel_path = self.excel_path.get()
        df1 = pd.read_excel(excel_path, sheet_name='sheet1')
        df2 = pd.read_excel(excel_path, sheet_name='sheet2')
        # 定义辅助函数
        def get_group_result(group):
            # 如果该组所有的"执行结果"都为空，返回'/'
            if group['执行结果'].isna().all():
                return '/'
            # 如果该组有任何一个fail，返回'fail'
            elif 'FAIL' in group['执行结果'].values:
                return 'FAIL'
            # 如果该组全部都是pass，返回'pass'
            elif (group['执行结果'] == 'PASS').all():
                return 'PASS'
            else:
                return '/'

        # 获取每个序号的结果
        results = {}
        for seq_num, group in df2.groupby('序号'):
            results[seq_num] = get_group_result(group)

        # 更新sheet1中的结果
        for col in ['导出PC', '导出DICOM', '导出系统格式']:
            for idx in df1.index:
                cell_value = df1.at[idx, col]
                if str(cell_value) in results:
                    df1.at[idx, col] = results[str(cell_value)]

        # 保存结果到新的Excel文件
        current_time = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
        output_file = f'导出自动化结果_{current_time}.xlsx'
        with pd.ExcelWriter(output_file) as writer:
            df1.to_excel(writer, sheet_name='sheet1', index=False)
            df2.to_excel(writer, sheet_name='sheet2', index=False)

        # 设置单元格颜色
        wb = load_workbook(output_file)
        ws = wb['sheet1']

        # 创建红色填充样式
        red_fill = PatternFill(start_color='FFFF0000', end_color='FFFF0000', fill_type='solid')

        # 获取列的字母索引
        columns = {'导出PC': 'C', '导出DICOM': 'D', '导出系统格式': 'E'}

        # 为fail的单元格设置红色背景
        for row in range(2, ws.max_row + 1):  # 从第2行开始（跳过标题行）
            for col_name, col_letter in columns.items():
                cell = ws[f'{col_letter}{row}']
                if cell.value == 'FAIL':
                    cell.fill = red_fill

        # 保存修改后的文件
        wb.save(output_file)
            
        # 添加成功提示
        messagebox.showinfo("成功", "报告生成成功！")


# if __name__ == "__main__":
#     root = tk.Tk()
#     app = App(root)
#     root.mainloop()

