# 需要新增个需求，就是压力测试的话，怎么整，或者一个步骤需要进行N次，怎么整
from dataclasses import replace
from tkinter import ttk
from tkinter.scrolledtext import ScrolledText
import tkinter as tk
import os
from numpy import iinfo
import pandas as pd
import subprocess
import glob  # 导入glob模块
import threading
import shutil
import re


import tkinter as tk
from tkinter import ttk


def setup_frame2(frame, root):
    frame.grid_columnconfigure(0, weight=1)
    frame.grid_columnconfigure(1, weight=1)

    # 用例名称下拉菜单
    ttk.Label(frame, text="用例文件名称（不含扩展名）:").grid(row=0, column=0, sticky=tk.W)
    case_name_var = tk.StringVar()
    case_name_combobox = ttk.Combobox(frame, textvariable=case_name_var, state='normal')  # 设置状态为normal
    case_name_combobox.grid(row=0, column=1, sticky=tk.EW)

    # 更新用例名称下拉菜单
    def update_case_names():
        current_dir = os.path.dirname(os.path.abspath(__file__))
        excel_files = glob.glob(os.path.join(current_dir, "功能用例库", "*.xlsx"))
        case_names = [os.path.splitext(os.path.basename(excel_file))[0] for excel_file in excel_files]
        case_name_combobox['values'] = case_names

    update_case_names()

    # 绑定下拉菜单点击事件，更新文件夹内容
    case_name_combobox.bind("<Button-1>", lambda event: update_case_names())

    # 找到所有Excel文件（不含扩展名）并添加到下拉菜单
    current_dir = os.path.dirname(os.path.abspath(__file__))
    excel_files = glob.glob(os.path.join(current_dir, "功能用例库", "*.xlsx"))
    case_names = [os.path.splitext(os.path.basename(excel_file))[0] for excel_file in excel_files]
    case_name_combobox['values'] = case_names

    

    # Sheet页下拉菜单
    ttk.Label(frame, text="选择Sheet页:").grid(row=1, column=0, sticky=tk.W)
    sheet_name_var = tk.StringVar()
    sheet_name_combobox = ttk.Combobox(frame, textvariable=sheet_name_var, state='normal')
    sheet_name_combobox.grid(row=1, column=1, sticky=tk.EW)


    ttk.Label(frame, text="请输入保持的脚本文件夹名称:").grid(row=2, column=0, sticky=tk.W)
    folder_name_var = tk.StringVar()
    folder_name_combobox = ttk.Combobox(frame, textvariable=folder_name_var, state='normal')
    folder_name_combobox.grid(row=2, column=1, sticky=tk.EW)


    
    script_library_dir = os.path.join(current_dir,'脚本库')
    folder_names = [name for name in os.listdir(script_library_dir) if os.path.isdir(os.path.join(script_library_dir,name))]
    folder_name_combobox['values'] = folder_names
    
    folder_name_combobox.set('')


    # 创建输出打印框
    output_text = ScrolledText(frame, width=100, height=10)
    output_text.grid(row=3, column=0, columnspan=2, pady=10, sticky=tk.EW)

    # 设置列的扩展性
    frame.grid_columnconfigure(2, weight=1)

    # 一键执行按钮
    execute_button = ttk.Button(frame, text="一键转换", command=lambda: execute_script())
    execute_button.grid(row=1, column=2, sticky=tk.EW, padx=5)

    # 打开脚本库文件夹按钮
    open_folder_button = ttk.Button(frame, text="打开脚本库文件夹", command=lambda: open_script_lib_folder())
    open_folder_button.grid(row=2, column=2, sticky=tk.EW, padx=5)

    current_dir = os.path.dirname(os.path.abspath(__file__))
    script_lib_path = os.path.join(current_dir, '脚本库')




    def update_sheet_names():
        case_name = case_name_var.get()
        if case_name:
            excel_file_path = os.path.join(current_dir, "功能用例库", case_name + '.xlsx')
            try:
                xl = pd.ExcelFile(excel_file_path)
                sheet_names = xl.sheet_names
                sheet_name_combobox['values'] = sheet_names
                if sheet_names:
                    sheet_name_combobox.set(sheet_names[0])
            except Exception as e:
                sheet_name_combobox['values'] = []
                sheet_name_combobox.set('')
                print_to_output(f"读取Excel文件失败：{e}\n")


    case_name_combobox.bind("<<ComboboxSelected>>", lambda event: update_sheet_names())


    def execute_script():
        def thread_target():
            try:
                # 开始执行脚本
                output_text.insert(tk.END, "开始执行...\n")
                output_text.update_idletasks()  # 更新界面

                current_dir = os.path.dirname(os.path.abspath(__file__))
                xx_folder_path = os.path.join(current_dir, '脚本素材库')
                case_name = case_name_var.get()  # 获取当前下拉菜单选中的值
                sheet_name = sheet_name_var.get()  # 获取当前Sheet页名称

                # 确保使用函数内部定义的`current_dir`变量来构建Excel文件的路径
                excel_file_path = os.path.join(current_dir, "功能用例库", case_name + '.xlsx')
                
                read_excel_and_process(excel_file_path,sheet_name, xx_folder_path, output_text)
        
                
                root.after(0, lambda:output_text.insert(tk.END,  "任务完成..."))
                root.after(0, output_text.update_idletasks)
                
                # output_text.insert(tk.END, "任务完成...")
                # output_text.update_idletasks()  # 更新界面
            except Exception as e:
                root.after(0, lambda:output_text.insert(tk.END, f"发生错误：{e}\n"))
                root.after(0, output_text.update_idletasks)

        thread = threading.Thread(target=thread_target)
        thread.start()

    def print_to_output(text):
        output_text.insert(tk.END, text)
        output_text.see(tk.END)  # 自动滚动到最新的输出
        root.update_idletasks()  # 更新GUI


    def open_script_lib_folder():
        folder_name = folder_name_var.get()
        if folder_name:
            updated_script_lib_path = os.path.join(script_lib_path, folder_name)
        else:
            updated_script_lib_path = script_lib_path
        subprocess.run(['explorer', updated_script_lib_path], check=True)
    

    def merge_files(all_matching_files, output_file_name):
        """根据用户输入的文件夹名保存文件"""
        global save_folder_path
        folder_name = folder_name_var.get().strip()
        if folder_name:
            save_folder_path = os.path.join(script_lib_path, folder_name)
        else:
            save_folder_path = script_lib_path
        
        # 确保文件夹存在，如果不存在则创建
        if not os.path.exists(save_folder_path):
            os.makedirs(save_folder_path)

        combined_df = pd.DataFrame()
        for file in all_matching_files:
            df = pd.read_excel(file)
            combined_df = pd.concat([combined_df, df], ignore_index=True)

        save_path = os.path.join(save_folder_path, output_file_name + '.xlsx')
        combined_df.to_excel(save_path, index=False)
        print(f"合并后的文件已保存为 {save_path}")
        
        # 将消息写入输出打印框
        print_to_output(f"脚本保存路径: {save_path}\n")
        return save_folder_path

  
    def find_file_with_suffix(folder_path, base_name, suffix):
        """根据基础文件名和后缀查找对应的文件"""
        # 首先尝试查找带后缀的文件
        if suffix != "":
            # 有后缀的列：先查找带对应后缀的文件
            target_filename = base_name + suffix + ".xlsx"
            for root, dirs, files in os.walk(folder_path):
                for file in files:
                    if file == target_filename:
                        file_path = os.path.join(root, file)
                        return file_path
            
            # 如果没有找到带后缀的文件，回退到查找没有后缀的文件
            target_filename = base_name + ".xlsx"
            for root, dirs, files in os.walk(folder_path):
                for file in files:
                    if file == target_filename:
                        file_path = os.path.join(root, file)
                        return file_path
        else:
            # 基础列：查找没有后缀的文件
            target_filename = base_name + ".xlsx"
            for root, dirs, files in os.walk(folder_path):
                for file in files:
                    if file == target_filename:
                        file_path = os.path.join(root, file)
                        return file_path
        
        return None

    def get_steps(input_steps):
        """将输入的操作步骤按行拆分"""
        return input_steps.split('；')
    


    def get_files_in_folder(folder_path):
        """获取文件夹及其子文件夹中的所有文件，并去掉后缀.xlsx"""
        files = {}
        for root, dirs, files_list in os.walk(folder_path):
            for file in files_list:
                if file.endswith('.xlsx'):
                    file_key = os.path.splitext(file)[0]
                    file_path = os.path.join(root, file)
                    if file_key in files:
                        files[file_key].append(file_path)
                    else:
                        files[file_key] = [file_path]
        return files

    def match_files(contents, xx_files):
        """根据内容与文件夹及其子文件夹下的文件进行匹配"""
        matching_files = []
        for content in contents:
            if content in xx_files:
                matching_files.extend(xx_files[content])
        return matching_files


    def process_steps(steps, xx_files):
        """
        处理每一个步骤，支持：
        1. 单步重复N次（如“[xxx]，重复5次”或“N=5”），只对当前步骤生效。
        2. 整行循环（如“循环N次”），遇到该标记时，将本行内容整体循环N次（变成多行）。
        3、如有输入文案，则输入内容会被分拆为单字符，逐个匹配文件名并拼接。
        """
        all_matching_files = []
        import re

        expanded_steps = []
        print("原始steps:", steps)  # 调试输出
        for step in steps:
            step = step.strip()
            # 检查是否有“循环N次”标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                # print(f"检测到循环{row_repeat_count}次，原始step: {step}")  # 调试输出
                # 去掉“循环N次”这几个字
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    # print(f"  整行循环: {expanded_steps}")  # 调试输出
                    # print(f"  第{i+1}次整行重复，加入expanded_steps: {step_without_loop}")
                    expanded_steps.append(step_without_loop)
                continue

            # 检查是否有“重复N次”或“N=数字”标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1

            for i in range(repeat_count):
                # print(f"  第{i+1}次单步重复，加入expanded_steps: {step.strip()}")
                expanded_steps.append(step.strip())

        # 下面和原有处理一致
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[“"]([^”"]+)[”"]'
            pos = 0
            matching_files = []
            # 检查是否有“输入”且后面有引号括着字符串
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    matching_files.extend(match_files([text[1:-1]], xx_files))
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        matching_files.extend(match_files([char], xx_files))

                pos = m.end()

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files


    # def match_files_with_suffix(contents, folder_path, suffix):
    #     """根据内容和后缀匹配文件"""
    #     matching_files = []
        
    #     for content in contents:
    #         file_path = find_file_with_suffix(folder_path, content, suffix)
    #         if file_path:
    #             matching_files.append(file_path)
        
    #     return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
    
        return all_matching_files





    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        print(f"\n--- 开始匹配内容（后缀: '{suffix}'）---")
        print(f"待匹配内容: {contents}")
        
        for content in contents:
            print(f"\n正在匹配内容: '{content}'")
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        print(f"匹配结果: {[os.path.basename(f) for f in matching_files]}")
        print(f"--- 内容匹配完成 ---\n")
        return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        print(f"原始steps: {steps}")
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            print(f"\n处理步骤: {step.strip()}")
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            pos = 0
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                    print(f"  提取到内容: '{content}'")
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
                        print(f"  提取到输入字符: '{char}'")
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
            else:
                print(f"  步骤中没有找到可匹配的内容")
    
        return all_matching_files

 



    def get_steps(input_steps):
        """将输入的操作步骤按行拆分"""
        return input_steps.split('；')
    


    def get_files_in_folder(folder_path):
        """获取文件夹及其子文件夹中的所有文件，并去掉后缀.xlsx"""
        files = {}
        for root, dirs, files_list in os.walk(folder_path):
            for file in files_list:
                if file.endswith('.xlsx'):
                    file_key = os.path.splitext(file)[0]
                    file_path = os.path.join(root, file)
                    if file_key in files:
                        files[file_key].append(file_path)
                    else:
                        files[file_key] = [file_path]
        return files

    def match_files(contents, xx_files):
        """根据内容与文件夹及其子文件夹下的文件进行匹配"""
        matching_files = []
        for content in contents:
            if content in xx_files:
                matching_files.extend(xx_files[content])
        return matching_files


    def process_steps(steps, xx_files):
        """
        处理每一个步骤，支持：
        1. 单步重复N次（如“[xxx]，重复5次”或“N=5”），只对当前步骤生效。
        2. 整行循环（如“循环N次”），遇到该标记时，将本行内容整体循环N次（变成多行）。
        3、如有输入文案，则输入内容会被分拆为单字符，逐个匹配文件名并拼接。
        """
        all_matching_files = []
        import re

        expanded_steps = []
        print("原始steps:", steps)  # 调试输出
        for step in steps:
            step = step.strip()
            # 检查是否有“循环N次”标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                # print(f"检测到循环{row_repeat_count}次，原始step: {step}")  # 调试输出
                # 去掉“循环N次”这几个字
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    # print(f"  整行循环: {expanded_steps}")  # 调试输出
                    # print(f"  第{i+1}次整行重复，加入expanded_steps: {step_without_loop}")
                    expanded_steps.append(step_without_loop)
                continue

            # 检查是否有“重复N次”或“N=数字”标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1

            for i in range(repeat_count):
                # print(f"  第{i+1}次单步重复，加入expanded_steps: {step.strip()}")
                expanded_steps.append(step.strip())

        # 下面和原有处理一致
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[“"]([^”"]+)[”"]'
            pos = 0
            matching_files = []
            # 检查是否有“输入”且后面有引号括着字符串
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    matching_files.extend(match_files([text[1:-1]], xx_files))
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        matching_files.extend(match_files([char], xx_files))

                pos = m.end()

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files


    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        print(f"\n--- 开始匹配内容（后缀: '{suffix}'）---")
        print(f"待匹配内容: {contents}")
        
        for content in contents:
            print(f"\n正在匹配内容: '{content}'")
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        print(f"匹配结果: {[os.path.basename(f) for f in matching_files]}")
        print(f"--- 内容匹配完成 ---\n")
        return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        print(f"原始steps: {steps}")
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            print(f"\n处理步骤: {step.strip()}")
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            pos = 0
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                    print(f"  提取到内容: '{content}'")
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
                        print(f"  提取到输入字符: '{char}'")
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
            else:
                print(f"  步骤中没有找到可匹配的内容")
    
        return all_matching_files

    

    def get_steps(input_steps):
        """将输入的操作步骤按行拆分"""
        return input_steps.split('；')
    


    def get_files_in_folder(folder_path):
        """获取文件夹及其子文件夹中的所有文件，并去掉后缀.xlsx"""
        files = {}
        for root, dirs, files_list in os.walk(folder_path):
            for file in files_list:
                if file.endswith('.xlsx'):
                    file_key = os.path.splitext(file)[0]
                    file_path = os.path.join(root, file)
                    if file_key in files:
                        files[file_key].append(file_path)
                    else:
                        files[file_key] = [file_path]
        return files

    def match_files(contents, xx_files):
        """根据内容与文件夹及其子文件夹下的文件进行匹配"""
        matching_files = []
        for content in contents:
            if content in xx_files:
                matching_files.extend(xx_files[content])
        return matching_files


    def process_steps(steps, xx_files):
        """
        处理每一个步骤，支持：
        1. 单步重复N次（如“[xxx]，重复5次”或“N=5”），只对当前步骤生效。
        2. 整行循环（如“循环N次”），遇到该标记时，将本行内容整体循环N次（变成多行）。
        3、如有输入文案，则输入内容会被分拆为单字符，逐个匹配文件名并拼接。
        """
        all_matching_files = []
        import re

        expanded_steps = []
        print("原始steps:", steps)  # 调试输出
        for step in steps:
            step = step.strip()
            # 检查是否有“循环N次”标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                # print(f"检测到循环{row_repeat_count}次，原始step: {step}")  # 调试输出
                # 去掉“循环N次”这几个字
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    # print(f"  整行循环: {expanded_steps}")  # 调试输出
                    # print(f"  第{i+1}次整行重复，加入expanded_steps: {step_without_loop}")
                    expanded_steps.append(step_without_loop)
                continue

            # 检查是否有“重复N次”或“N=数字”标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1

            for i in range(repeat_count):
                # print(f"  第{i+1}次单步重复，加入expanded_steps: {step.strip()}")
                expanded_steps.append(step.strip())

        # 下面和原有处理一致
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[“"]([^”"]+)[”"]'
            pos = 0
            matching_files = []
            # 检查是否有“输入”且后面有引号括着字符串
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    matching_files.extend(match_files([text[1:-1]], xx_files))
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        matching_files.extend(match_files([char], xx_files))

                pos = m.end()

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files


    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        
        for content in contents:
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            print(f"\n处理步骤: {step.strip()}")
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            pos = 0
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
    
        return all_matching_files





    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        print(f"\n--- 开始匹配内容（后缀: '{suffix}'）---")
        print(f"待匹配内容: {contents}")
        
        for content in contents:
            print(f"\n正在匹配内容: '{content}'")
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        print(f"匹配结果: {[os.path.basename(f) for f in matching_files]}")
        print(f"--- 内容匹配完成 ---\n")
        return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        print(f"原始steps: {steps}")
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            print(f"\n处理步骤: {step.strip()}")
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            pos = 0
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                    print(f"  提取到内容: '{content}'")
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
                        print(f"  提取到输入字符: '{char}'")
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
            else:
                print(f"  步骤中没有找到可匹配的内容")
    
        return all_matching_files

    def read_excel_and_process(excel_file_path, sheet_name, xx_folder_path, output_text):
        # 读取Excel文件
        df = pd.read_excel(excel_file_path, sheet_name=sheet_name)
        
        print(f"\n========== 开始处理Excel文件 ===========")
        print(f"文件路径: {excel_file_path}")
        print(f"Sheet页: {sheet_name}")
        print(f"脚本素材库路径: {xx_folder_path}")
        
        # 显示所有列名
        print(f"\nExcel文件中的所有列:")
        for i, col in enumerate(df.columns):
            print(f"  {i+1}. {col}")
    
        for index, row in df.iterrows():
            print(f"\n########## 处理第 {index+1} 行 ##########")
            input_steps = row['操作步骤']
            print(f"操作步骤: {input_steps}")
            
            # 获取所有自动化脚本名称相关的列
            automation_columns = [col for col in df.columns if '自动化脚本名称' in col]
            print(f"\n找到的自动化脚本列: {automation_columns}")
            
            for col in automation_columns:
                print(f"\n========== 处理列: {col} ===========")
                automation_file_name = row[col]
                
                # 跳过空值
                if pd.isna(automation_file_name) or str(automation_file_name).strip() == '':
                    print(f"跳过空值列: {col}")
                    continue
                    
                # 去除不可见字符
                automation_file_name = str(automation_file_name).replace('\n', '').replace('\r', '').strip()
                print(f"自动化脚本名称: {automation_file_name}")
                
                # 确定文件后缀
                suffix = ""
                if "{ROC}" in col:
                    suffix = "{ROC}"
                elif "{SE}" in col:
                    suffix = "{SE}"
                elif "{WE}" in col:
                    suffix = "{WE}"
                # 如果是基础的"自动化脚本名称"列，suffix保持为空
                
                print(f"处理列: {col}, 后缀: {suffix}")
                print("处理操作步骤过程中……")
                
                steps = get_steps(input_steps)
                
                print("处理预期结果过程中……")
                all_matching_files = process_steps_with_suffix(steps, xx_folder_path, suffix)
                
                # 根据automation_file_name保存合并后的文件
                merge_files(all_matching_files, automation_file_name)



    def get_steps(input_steps):
        """将输入的操作步骤按行拆分"""
        return input_steps.split('；')
    


    def get_files_in_folder(folder_path):
        """获取文件夹及其子文件夹中的所有文件，并去掉后缀.xlsx"""
        files = {}
        for root, dirs, files_list in os.walk(folder_path):
            for file in files_list:
                if file.endswith('.xlsx'):
                    file_key = os.path.splitext(file)[0]
                    file_path = os.path.join(root, file)
                    if file_key in files:
                        files[file_key].append(file_path)
                    else:
                        files[file_key] = [file_path]
        return files

    def match_files(contents, xx_files):
        """根据内容与文件夹及其子文件夹下的文件进行匹配"""
        matching_files = []
        for content in contents:
            if content in xx_files:
                matching_files.extend(xx_files[content])
        return matching_files


    def process_steps(steps, xx_files):
        """
        处理每一个步骤，支持：
        1. 单步重复N次（如“[xxx]，重复5次”或“N=5”），只对当前步骤生效。
        2. 整行循环（如“循环N次”），遇到该标记时，将本行内容整体循环N次（变成多行）。
        3、如有输入文案，则输入内容会被分拆为单字符，逐个匹配文件名并拼接。
        """
        all_matching_files = []
        import re

        expanded_steps = []
        print("原始steps:", steps)  # 调试输出
        for step in steps:
            step = step.strip()
            # 检查是否有“循环N次”标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                # print(f"检测到循环{row_repeat_count}次，原始step: {step}")  # 调试输出
                # 去掉“循环N次”这几个字
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    # print(f"  整行循环: {expanded_steps}")  # 调试输出
                    # print(f"  第{i+1}次整行重复，加入expanded_steps: {step_without_loop}")
                    expanded_steps.append(step_without_loop)
                continue

            # 检查是否有“重复N次”或“N=数字”标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1

            for i in range(repeat_count):
                # print(f"  第{i+1}次单步重复，加入expanded_steps: {step.strip()}")
                expanded_steps.append(step.strip())

        # 下面和原有处理一致
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[“"]([^”"]+)[”"]'
            pos = 0
            matching_files = []
            # 检查是否有“输入”且后面有引号括着字符串
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    matching_files.extend(match_files([text[1:-1]], xx_files))
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        matching_files.extend(match_files([char], xx_files))

                pos = m.end()

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files


    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        print(f"\n--- 开始匹配内容（后缀: '{suffix}'）---")
        print(f"待匹配内容: {contents}")
        
        for content in contents:
            print(f"\n正在匹配内容: '{content}'")
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        print(f"匹配结果: {[os.path.basename(f) for f in matching_files]}")
        print(f"--- 内容匹配完成 ---\n")
        return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        print(f"原始steps: {steps}")
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            print(f"\n处理步骤: {step.strip()}")
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            pos = 0
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
    
        return all_matching_files





    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        print(f"\n--- 开始匹配内容（后缀: '{suffix}'）---")
        print(f"待匹配内容: {contents}")
        
        for content in contents:
            print(f"\n正在匹配内容: '{content}'")
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        print(f"匹配结果: {[os.path.basename(f) for f in matching_files]}")
        print(f"--- 内容匹配完成 ---\n")
        return matching_files

    def process_steps_with_suffix(steps, folder_path, suffix):
        """
        处理每一个步骤，根据后缀匹配对应的文件
        """
        all_matching_files = []
        import re
    
        expanded_steps = []
        print(f"原始steps: {steps}")
        
        # 处理重复和循环逻辑（保持原有逻辑）
        for step in steps:
            step = step.strip()
            # 检查是否有"循环N次"标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    expanded_steps.append(step_without_loop)
                continue
    
            # 检查是否有"重复N次"或"N=数字"标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1
    
            for i in range(repeat_count):
                expanded_steps.append(step.strip())
    
        # 处理每个步骤
        for step in expanded_steps:
            print(f"\n处理步骤: {step.strip()}")
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            pos = 0
            step_contents = []
            
            # 提取步骤中的[]内容和输入内容
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    content = text[1:-1]  # 去掉方括号
                    step_contents.append(content)
                    print(f"  提取到内容: '{content}'")
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        step_contents.append(char)
                        print(f"  提取到输入字符: '{char}'")
    
            # 根据后缀匹配文件
            if step_contents:
                matching_files = match_files_with_suffix(step_contents, folder_path, suffix)
                all_matching_files.extend(matching_files)
            else:
                print(f"  步骤中没有找到可匹配的内容")
    
        return all_matching_files

  


    def get_steps(input_steps):
        """将输入的操作步骤按行拆分"""
        return input_steps.split('；')
    


    def get_files_in_folder(folder_path):
        """获取文件夹及其子文件夹中的所有文件，并去掉后缀.xlsx"""
        files = {}
        for root, dirs, files_list in os.walk(folder_path):
            for file in files_list:
                if file.endswith('.xlsx'):
                    file_key = os.path.splitext(file)[0]
                    file_path = os.path.join(root, file)
                    if file_key in files:
                        files[file_key].append(file_path)
                    else:
                        files[file_key] = [file_path]
        return files

    def match_files(contents, xx_files):
        """根据内容与文件夹及其子文件夹下的文件进行匹配"""
        matching_files = []
        for content in contents:
            if content in xx_files:
                matching_files.extend(xx_files[content])
        return matching_files


    def process_steps(steps, xx_files):
        """
        处理每一个步骤，支持：
        1. 单步重复N次（如“[xxx]，重复5次”或“N=5”），只对当前步骤生效。
        2. 整行循环（如“循环N次”），遇到该标记时，将本行内容整体循环N次（变成多行）。
        3、如有输入文案，则输入内容会被分拆为单字符，逐个匹配文件名并拼接。
        """
        all_matching_files = []
        import re

        expanded_steps = []
        print("原始steps:", steps)  # 调试输出
        for step in steps:
            step = step.strip()
            # 检查是否有“循环N次”标记
            row_repeat_match = re.search(r'[，,]?\s*循环(\d+)次$', step)
            if row_repeat_match:
                row_repeat_count = int(row_repeat_match.group(1))
                # print(f"检测到循环{row_repeat_count}次，原始step: {step}")  # 调试输出
                # 去掉“循环N次”这几个字
                step_without_loop = re.sub(r'，?循环\d+次$', '', step)
                for i in range(row_repeat_count):
                    # print(f"  整行循环: {expanded_steps}")  # 调试输出
                    # print(f"  第{i+1}次整行重复，加入expanded_steps: {step_without_loop}")
                    expanded_steps.append(step_without_loop)
                continue

            # 检查是否有“重复N次”或“N=数字”标记
            repeat_count = 1
            repeat_match = re.search(r'(重复|N=)(\d+)', step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step = re.sub(r'(重复|N=)\d+', '', step)
            else:
                repeat_count = 1

            for i in range(repeat_count):
                # print(f"  第{i+1}次单步重复，加入expanded_steps: {step.strip()}")
                expanded_steps.append(step.strip())

        # 下面和原有处理一致
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[“"]([^”"]+)[”"]'
            pos = 0
            matching_files = []
            # 检查是否有“输入”且后面有引号括着字符串
            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith('[') and text.endswith(']'):
                    matching_files.extend(match_files([text[1:-1]], xx_files))
                elif text.startswith('输入'):
                    input_text = m.group(2)
                    for char in input_text:
                        matching_files.extend(match_files([char], xx_files))

                pos = m.end()

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files


    def match_files_with_suffix(contents, folder_path, suffix):
        """根据内容和后缀匹配文件"""
        matching_files = []
        print(f"\n--- 开始匹配内容（后缀: '{suffix}'）---")
        print(f"待匹配内容: {contents}")
        
        for content in contents:
            print(f"\n正在匹配内容: '{content}'")
            file_path = find_file_with_suffix(folder_path, content, suffix)
            if file_path:
                matching_files.append(file_path)
        
        print(f"匹配结果: {[os.path.basename(f) for f in matching_files]}")
        print(f"--- 内容匹配完成 ---\n")
        return matching_files


