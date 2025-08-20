import tkinter as tk
from tkinter import ttk
from tkinter.scrolledtext import ScrolledText
import os
import pandas as pd
import subprocess
import glob
import threading
import shutil
import re

# 全局变量

def setup_frame2(frame, root):
    frame.grid_columnconfigure(0, weight=1)
    frame.grid_columnconfigure(1, weight=1)

    # 用例名称下拉菜单
    ttk.Label(frame, text="用例文件名称（不含扩展名）:").grid(row=0, column=0, sticky=tk.W)
    case_name_var = tk.StringVar()
    case_name_combobox = ttk.Combobox(frame, textvariable=case_name_var, state='normal')
    case_name_combobox.grid(row=0, column=1, sticky=tk.EW)

    # 更新用例名称下拉菜单
    def update_case_names():
        try:
            current_dir = os.path.dirname(os.path.abspath(__file__))
            excel_files = glob.glob(os.path.join(current_dir, "功能用例库", "*.xlsx"))
            case_names = [os.path.splitext(os.path.basename(excel_file))[0] for excel_file in excel_files]
            case_name_combobox['values'] = case_names
        except Exception as e:
            pass

    update_case_names()
    case_name_combobox.bind("<Button-1>", lambda event: update_case_names())

    # Sheet页下拉菜单
    ttk.Label(frame, text="选择Sheet页:").grid(row=1, column=0, sticky=tk.W)
    sheet_name_var = tk.StringVar()
    sheet_name_combobox = ttk.Combobox(frame, textvariable=sheet_name_var, state='normal')
    sheet_name_combobox.grid(row=1, column=1, sticky=tk.EW)

    # 脚本文件夹名称
    ttk.Label(frame, text="请输入保持的脚本文件夹名称:").grid(row=2, column=0, sticky=tk.W)
    folder_name_var = tk.StringVar()
    folder_name_combobox = ttk.Combobox(frame, textvariable=folder_name_var, state='normal')
    folder_name_combobox.grid(row=2, column=1, sticky=tk.EW)

    # 初始化脚本库文件夹列表
    try:
        current_dir = os.path.dirname(os.path.abspath(__file__))
        script_library_dir = os.path.join(current_dir, '脚本库')
        if os.path.exists(script_library_dir):
            folder_names = [name for name in os.listdir(script_library_dir) 
                          if os.path.isdir(os.path.join(script_library_dir, name))]
            folder_name_combobox['values'] = folder_names
    except Exception as e:
        pass
    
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
                xl.close()  # 确保关闭文件
            except Exception as e:
                sheet_name_combobox['values'] = []
                sheet_name_combobox.set('')
                print_to_output(f"读取Excel文件失败：{e}\n")

    case_name_combobox.bind("<<ComboboxSelected>>", lambda event: update_sheet_names())

    def execute_script():
        def thread_target():
            try:
                root.after(0, lambda: output_text.insert(tk.END, "开始执行...\n"))
                root.after(0, output_text.update_idletasks)

                current_dir = os.path.dirname(os.path.abspath(__file__))
                xx_folder_path = os.path.join(current_dir, '脚本素材库')
                case_name = case_name_var.get()
                sheet_name = sheet_name_var.get()

                if not case_name or not sheet_name:
                    root.after(0, lambda: output_text.insert(tk.END, "请选择用例名称和Sheet页\n"))
                    return

                excel_file_path = os.path.join(current_dir, "功能用例库", case_name + '.xlsx')
                
                if not os.path.exists(excel_file_path):
                    root.after(0, lambda: output_text.insert(tk.END, f"文件不存在：{excel_file_path}\n"))
                    return
                    
                read_excel_and_process(excel_file_path, sheet_name, xx_folder_path, output_text)
                
                root.after(0, lambda: output_text.insert(tk.END, "任务完成...\n"))
                root.after(0, output_text.update_idletasks)
                
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"发生错误：{e}\n"))
                root.after(0, output_text.update_idletasks)

        # 在新线程中运行脚本
        script_thread = threading.Thread(target=thread_target)
        script_thread.start()

    def print_to_output(text):
        try:
            output_text.insert(tk.END, text)
            output_text.see(tk.END)
            root.update_idletasks()
        except Exception as e:
            pass

    def open_script_lib_folder():
        try:
            folder_name = folder_name_var.get()
            if folder_name:
                updated_script_lib_path = os.path.join(script_lib_path, folder_name)
                if os.path.exists(updated_script_lib_path):
                    subprocess.Popen(['explorer', updated_script_lib_path])
                else:
                    print_to_output(f"文件夹不存在：{updated_script_lib_path}\n")
            else:
                if os.path.exists(script_lib_path):
                    subprocess.Popen(['explorer', script_lib_path])
                else:
                    print_to_output(f"脚本库文件夹不存在：{script_lib_path}\n")
        except Exception as e:
            print_to_output(f"打开文件夹失败：{e}\n")

    return case_name_combobox, sheet_name_combobox, folder_name_combobox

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

def find_file_with_suffix(folder_path, content, suffix):
    """查找带或不带后缀的Excel文件"""
    print(f"查找文件: 内容='{content}', 后缀='{suffix}', 文件夹='{folder_path}'")
    
    # 首先尝试查找带后缀的文件
    file_with_suffix = os.path.join(folder_path, f"{content}{suffix}.xlsx")
    print(f"尝试查找: {file_with_suffix}")
    if os.path.exists(file_with_suffix):
        print(f"找到文件: {file_with_suffix}")
        return file_with_suffix
    
    # 如果没有找到带后缀的文件，尝试查找不带后缀的文件
    file_without_suffix = os.path.join(folder_path, f"{content}.xlsx")
    print(f"尝试查找: {file_without_suffix}")
    if os.path.exists(file_without_suffix):
        print(f"找到文件: {file_without_suffix}")
        return file_without_suffix
    
    print(f"未找到文件: {content}")
    return None

def get_steps(input_steps):
    """将输入的操作步骤按行拆分"""
    if not input_steps:
        return []
    return [step.strip() for step in str(input_steps).split('；') if step.strip()]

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
    """处理Excel文件，保持原有功能完全一致"""
    try:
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
                
    except Exception as e:
        logging.error(f"Error in read_excel_and_process: {e}")
        print(f"处理Excel文件时发生错误：{e}")
    finally:
        # 清理缓存
        if 'df' in locals():
            del df
        gc.collect()