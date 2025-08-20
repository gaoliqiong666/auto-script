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
                create_expectations(excel_file_path ,sheet_name)
                merge_expectations()
                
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
    

    def read_excel_and_process(excel_file_path, sheet_name, xx_folder_path, output_text):
        # 读取Excel文件
        df = pd.read_excel(excel_file_path, sheet_name=sheet_name)

        for index, row in df.iterrows():
            input_steps = row['操作步骤']
            
            automation_file_names = row['自动化脚本名称']  # 分割自动化脚本名称，生成多个脚本
            # 去除自动化脚本名称不可见字符
            automation_file_names = automation_file_names.replace('\n', '').replace('\r', '').strip()
            automation_file_names = automation_file_names.split('；')  # 全角分号
            
            for automation_file_name in automation_file_names:
                print("处理操作步骤过程中……")
                steps = get_steps(input_steps)
                xx_files = get_files_in_folder(xx_folder_path)
                print("处理预期结果过程中……")
                all_matching_files = process_steps(steps, xx_files)
                # print(f"automation_file_name:-----------{automation_file_name}")
                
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


    # 处理完成预期输出的部分


    def find_file_recursive(folder_path, file_name):
        # 遍历文件夹及其子文件夹中的所有文件
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                if file == file_name:
                    return os.path.join(root, file_name)
        return None


    def process_row(row):
        expected_result = row['期望结果']
        automation_names = row['自动化脚本名称']

        result_lines = expected_result.split('\n')
        lines_with_brackets = [line for line in result_lines if '[' in line]

        if not lines_with_brackets:
            print("跳过行，因为期望结果中没有包含方括号的行。")
            return

        current_dir = os.path.dirname(__file__)
        folder_path = os.path.join(current_dir)

        cleaned_names = automation_names.replace('\n', '').replace('\r', '').strip()
        parts = cleaned_names.split('；')  # 全角分号
        if len(parts) != 2:
            print(f"Invalid format: {cleaned_names}")
            return

        part1, part2 = parts
        print(f"Part 1: {part1}, Part 2: {part2}")

        results_A = []
        results_B = []

        for line in lines_with_brackets:
            line = line.replace('：',':') #全角和半角的区分
            match = re.search(r'\[(.*?)\]', line)
            if not match:
                print("未找到匹配的方括号内容。")
                continue

            result = match.group(1)
            file_name = result + ".xlsx"
            template_file = find_file_recursive(folder_path, file_name)

            if not template_file:
                print(f"未找到文件 {file_name}")
                continue

            part_C = line.split(':')[1].strip() if ':' in line else ''

            part_A = line.split(']')[1].strip() if ']' in line else ''
            part_A = part_A.split('{')[0].strip() if '{' in part_A else ''
            part_A = part_A + ': ' + part_C
            results_A.append(part_A)
            

            part_B = line.split('|')[1].strip() if '|' in line else ''
            part_B = part_B.split('{')[0].strip() if '{' in part_B else ''
            part_B = part_B + ': ' + part_C
            results_B.append(part_B)

        print(f"results_A:{results_A}")

        current_dir = os.path.dirname(os.path.abspath(__file__))
        lin_folder_path = os.path.join(current_dir, '临时文件')

        output_path_A = os.path.join(lin_folder_path , part2.strip() + '.xlsx')
        output_path_B = os.path.join(lin_folder_path , part1.strip() + '.xlsx')
        
        
        all_dfs_A = []
        all_dfs_B = []

        for i, value in enumerate(results_A):
            temp_output_path_A_name = f"{part2.strip()}_{i}.xlsx"
            temp_output_path_A = os.path.join(lin_folder_path , temp_output_path_A_name)
            shutil.copy(template_file, temp_output_path_A)
            df_A = pd.read_excel(temp_output_path_A)
            df_A['Parameter'] = df_A['Parameter'].astype(str)
            df_A.at[0, 'Parameter'] = value  # 从第二行开始写入
            all_dfs_A.append(df_A)
            os.remove(temp_output_path_A)  # 删除临时文件

        for i, value in enumerate(results_B):
            temp_output_path_B_name = f"{part1.strip()}_{i}.xlsx"
            temp_output_path_B = os.path.join(lin_folder_path , temp_output_path_B_name)
            shutil.copy(template_file, temp_output_path_B)
            df_B = pd.read_excel(temp_output_path_B)
            df_B['Parameter'] = df_B['Parameter'].astype(str)
            df_B.at[0, 'Parameter'] = value  # 从第二行开始写入
            all_dfs_B.append(df_B)
        final_df_A = pd.concat(all_dfs_A, ignore_index=True)
        final_df_A.to_excel(output_path_A, index=False)

        final_df_B = pd.concat(all_dfs_B, ignore_index=True)
        final_df_B.to_excel(output_path_B, index=False)



    def create_expectations(file_path ,sheet_name):
        df = pd.read_excel(file_path, sheet_name=sheet_name)

        for index, row in df.iterrows():
            print(f"Processing row {index}...")
            process_row(row)


    def merge_expectations():
        # 将预期结果合并到脚本库中
        import os
        import pandas as pd

        current_dir = os.path.dirname(os.path.abspath(__file__))
        lin_folder_path = os.path.join(current_dir, '临时文件')

        folder_a = save_folder_path  # 文件夹A的路径，操作步骤的内容
        folder_b = lin_folder_path  # 文件夹B的路径，预期结果的内容

        # 获取文件夹B中的所有文件列表
        b_files = os.listdir(folder_b)

        for b_file in b_files:
            b_file_path = os.path.join(folder_b, b_file)
            a_file_path = os.path.join(folder_a, b_file)

            if os.path.exists(a_file_path):
                # 如果文件夹A中存在对应文件，使用pandas合并文件
                df_a = pd.read_excel(a_file_path)
                df_b = pd.read_excel(b_file_path)

                # 将文件B中的数据合并到文件A的末尾
                df_merged = pd.concat([df_a, df_b], ignore_index=True)

                # 保存合并后的数据到文件A
                df_merged.to_excel(a_file_path, index=False)

                # 删除临时文件夹中的该Excel文件
                # os.remove(b_file_path)

            else:
                # 如果文件夹A中不存在对应文件，可以选择复制文件B到文件夹A
                # 或者进行其他处理方式
                print(f"File {b_file} in folder B does not have corresponding file in folder A.")

        print("Merge operation completed successfully.")

    # 页面操作说明
    description = (
        "【操作说明】\n"
        "1. 选择用例文件名称（不含扩展名）和Sheet页。\n"
        "2. 选择或输入要保存的脚本文件夹名称（可选择已有文件夹或新建）。\n"
        "3. 点击“一键转换”按钮，自动读取用例并生成脚本文件，支持批量处理。\n"
        "4. 可通过“打开脚本库文件夹”按钮快速定位生成的脚本文件。\n\n"

        "【脚本说明】\n"
        "1. 操作步骤可支持重复，在用例中使用“重复N次”为最近一个步骤的重复，使用“循环N次”为整行步骤的重复。\n例子：1、[B模式_B增益最大]，重复5次； 或1、[roc激活患者信息]，[B模式_B增益最大]，循环5次\n"
        "2. 操作步骤中按照[]提取文件名，并按照顺序将文件拼接到脚本中。例子：1、[roc激活患者信息]，[roc激活患者信息] \n"
        "3. 操作步骤支持输入“字符串”，可在需要的地方输入对应字符串。例子：1、[roc激活患者信息]，输入\"ab\"\n"
        "4. 预期结果目前支持测量项的脚本添加。例子：1. [测量项和单位]AV{英}\|AV{中}：cm \n"
    )
    desc_label = tk.Label(frame, text=description, justify="left", fg="blue")
    desc_label.grid(row=4, column=0, columnspan=3, sticky="w", padx=10, pady=10)

