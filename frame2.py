from dataclasses import replace
from tkinter import ttk
from tkinter.scrolledtext import ScrolledText
import tkinter as tk
import os
import pandas as pd
import subprocess
import glob  # 导入glob模块
import threading
import shutil
import re


def setup_frame2(frame, root):
    frame.grid_columnconfigure(0, weight=1)
    frame.grid_columnconfigure(1, weight=1)

    # 用例名称下拉菜单
    ttk.Label(frame, text="用例文件名称（不含扩展名）:").grid(
        row=0, column=0, sticky=tk.W
    )
    case_name_var = tk.StringVar()
    case_name_combobox = ttk.Combobox(
        frame, textvariable=case_name_var, state="normal"
    )  # 设置状态为normal
    case_name_combobox.grid(row=0, column=1, sticky=tk.EW)

    # 更新用例名称下拉菜单
    def update_case_names():
        current_dir = os.path.dirname(os.path.abspath(__file__))
        excel_files = glob.glob(os.path.join(current_dir, "功能用例库", "*.xlsx"))
        case_names = [
            os.path.splitext(os.path.basename(excel_file))[0]
            for excel_file in excel_files
        ]
        case_name_combobox["values"] = case_names

    update_case_names()

    # 绑定下拉菜单点击事件，更新文件夹内容
    case_name_combobox.bind("<Button-1>", lambda event: update_case_names())

    # 找到所有Excel文件（不含扩展名）并添加到下拉菜单
    current_dir = os.path.dirname(os.path.abspath(__file__))
    excel_files = glob.glob(os.path.join(current_dir, "功能用例库", "*.xlsx"))
    case_names = [
        os.path.splitext(os.path.basename(excel_file))[0] for excel_file in excel_files
    ]
    case_name_combobox["values"] = case_names

    # Sheet页下拉菜单
    ttk.Label(frame, text="选择Sheet页:").grid(row=1, column=0, sticky=tk.W)
    sheet_name_var = tk.StringVar()
    sheet_name_combobox = ttk.Combobox(
        frame, textvariable=sheet_name_var, state="normal"
    )
    sheet_name_combobox.grid(row=1, column=1, sticky=tk.EW)

    ttk.Label(frame, text="请输入保持的脚本文件夹名称:").grid(
        row=2, column=0, sticky=tk.W
    )
    folder_name_var = tk.StringVar()
    folder_name_combobox = ttk.Combobox(
        frame, textvariable=folder_name_var, state="normal"
    )
    folder_name_combobox.grid(row=2, column=1, sticky=tk.EW)

    script_library_dir = os.path.join(current_dir, "脚本库")
    folder_names = [
        name
        for name in os.listdir(script_library_dir)
        if os.path.isdir(os.path.join(script_library_dir, name))
    ]
    folder_name_combobox["values"] = folder_names

    folder_name_combobox.set("")

    # 创建输出打印框
    output_text = ScrolledText(frame, width=100, height=10)
    output_text.grid(row=3, column=0, columnspan=2, pady=10, sticky=tk.EW)

    # 设置列的扩展性
    frame.grid_columnconfigure(2, weight=1)

    # 一键执行按钮
    execute_button = ttk.Button(
        frame, text="一键转换", command=lambda: execute_script()
    )
    execute_button.grid(row=1, column=2, sticky=tk.EW, padx=5)

    # 打开脚本库文件夹按钮
    open_folder_button = ttk.Button(
        frame, text="打开脚本库文件夹", command=lambda: open_script_lib_folder()
    )
    open_folder_button.grid(row=2, column=2, sticky=tk.EW, padx=5)

    current_dir = os.path.dirname(os.path.abspath(__file__))
    script_lib_path = os.path.join(current_dir, "脚本库")

    def update_sheet_names():
        case_name = case_name_var.get()
        if case_name:
            excel_file_path = os.path.join(
                current_dir, "功能用例库", case_name + ".xlsx"
            )
            try:
                xl = pd.ExcelFile(excel_file_path)
                sheet_names = xl.sheet_names
                sheet_name_combobox["values"] = sheet_names
                if sheet_names:
                    sheet_name_combobox.set(sheet_names[0])
            except Exception as e:
                sheet_name_combobox["values"] = []
                sheet_name_combobox.set("")
                print_to_output(f"读取Excel文件失败：{e}\n")

    case_name_combobox.bind("<<ComboboxSelected>>", lambda event: update_sheet_names())

    def execute_script():
        def thread_target():
            try:
                # 开始执行脚本
                output_text.insert(tk.END, "开始执行...\n")
                output_text.update_idletasks()  # 更新界面

                current_dir = os.path.dirname(os.path.abspath(__file__))
                xx_folder_path = os.path.join(current_dir, "脚本素材库")
                case_name = case_name_var.get()  # 获取当前下拉菜单选中的值
                sheet_name = sheet_name_var.get()  # 获取当前Sheet页名称

                # 确保使用函数内部定义的`current_dir`变量来构建Excel文件的路径
                excel_file_path = os.path.join(
                    current_dir, "功能用例库", case_name + ".xlsx"
                )

                read_excel_and_process(
                    excel_file_path, sheet_name, xx_folder_path, output_text
                )
                create_expectations(excel_file_path, sheet_name)
                merge_expectations()

                root.after(0, lambda: output_text.insert(tk.END, "任务完成..."))
                root.after(0, output_text.update_idletasks)

                # output_text.insert(tk.END, "任务完成...")
                # output_text.update_idletasks()  # 更新界面
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"发生错误：{e}\n"))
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
        subprocess.run(["explorer", updated_script_lib_path], check=True)

    def read_excel_and_process(
        excel_file_path, sheet_name, xx_folder_path, output_text
    ):
        try:
            # 读取Excel文件
            df = pd.read_excel(excel_file_path, sheet_name=sheet_name)

            print(f"\n========== 开始处理Excel文件 ===========")
            print(f"文件路径: {excel_file_path}")
            print(f"Sheet页: {sheet_name}")
            print(f"脚本素材库路径: {xx_folder_path}")

            for index, row in df.iterrows():
                print(f"\n########## 处理第 {index+1} 行 ##########")
                input_steps = row["操作步骤"]
                print(f"操作步骤: {input_steps}")

                automation_file_names = row["自动化脚本名称"]
                # 去除自动化脚本名称不可见字符
                automation_file_names = (
                    automation_file_names.replace("\n", "").replace("\r", "").strip()
                )
                # 支持英文分号和全角分号
                if "；" in automation_file_names:
                    automation_file_names_list = [
                        name.strip()
                        for name in automation_file_names.split("；")
                        if name.strip()
                    ]
                else:
                    automation_file_names_list = [
                        name.strip()
                        for name in automation_file_names.split(";")
                        if name.strip()
                    ]

                for automation_file_name in automation_file_names_list:
                    # 提取后缀
                    suffix_match = re.search(r"(\{[A-Z]+\})", automation_file_name)
                    suffix = suffix_match.group(1) if suffix_match else ""
                    print(f"处理自动化文件: {automation_file_name}, 后缀: {suffix}")

                    print("处理操作步骤过程中……")
                    steps = get_steps(input_steps)
                    # 只匹配对应后缀的素材文件
                    all_matching_files = process_steps(steps, xx_folder_path, suffix)
                    print(f"最终匹配到的素材文件: {all_matching_files}")
                    if not all_matching_files:
                        print(
                            f"警告：没有找到任何素材文件，未生成脚本: {automation_file_name}"
                        )
                        continue

                    # 根据automation_file_name保存合并后的文件
                    merge_files(all_matching_files, automation_file_name)

        except Exception as e:
            print(f"处理Excel文件时发生错误：{e}")
        finally:
            # 清理缓存
            if "df" in locals():
                del df

    def get_steps(input_steps):
        """将输入的操作步骤按行拆分"""
        if not input_steps:
            return []
        return [step.strip() for step in str(input_steps).split("；") if step.strip()]

    def get_files_in_folder(folder_path):
        """获取文件夹及其子文件夹中的所有文件，并去掉后缀.xlsx"""
        files = {}
        for root, dirs, files_list in os.walk(folder_path):
            for file in files_list:
                if file.endswith(".xlsx"):
                    file_key = os.path.splitext(file)[0]
                    file_path = os.path.join(root, file)
                    if file_key in files:
                        files[file_key].append(file_path)
                    else:
                        files[file_key] = [file_path]
        return files

    def add_row_to_output(row, output_data):
        """将行添加到输出数据"""
        output_data.append(
            {
                "Loop": 1,
                "Time_dif": 0.1,
                "Action_type": "Normal",
                "Button_ID": row["按键ID"],
                "Parameter1": row["X坐标"],
                "Parameter2": row["Y坐标"],
                "Parameter3": row["Z坐标"],
                "Parameter4": "",
                "Parameter5": "",
                "Tag": "",
                "Set_method": "",
                "Probe_condition": "",
                "Exam_condition": "",
                "Method": "",
                "Parameter": "",
                "Expect": "",
                "Result": "",
                "Test_result": "",
                "Compare_rect": "",
                "Threshold": "",
                "Remark": row["备注"],
            }
        )

    def generate_output_table(actions, input_df):
        """生成输出表格"""
        output_data = []
        for action_type, param in actions:
            rows = input_df[
                (input_df["操作"] == param) & (input_df["按键ID"] == action_type)
            ]
            for idx, row in rows.iterrows():
                add_row_to_output(row, output_data)
                # 获取下一行，如果下一行的“操作”列为空
                if idx + 1 < len(input_df):
                    next_row = input_df.iloc[idx + 1]
                    if pd.isna(next_row["操作"]) or not next_row["操作"].strip():
                        add_row_to_output(next_row, output_data)
        return pd.DataFrame(output_data)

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

        save_path = os.path.join(save_folder_path, output_file_name + ".xlsx")
        combined_df.to_excel(save_path, index=False)
        print(f"合并后的文件已保存为 {save_path}")

        # 将消息写入输出打印框
        print_to_output(f"脚本保存路径: {save_path}\n")
        return save_folder_path

    def process_steps(steps, folder_path, suffix):
        """处理每一个步骤，根据后缀匹配对应的文件"""
        all_matching_files = []
        import re

        expanded_steps = []
        print(f"原始steps: {steps}")

        # 处理重复和循环逻辑
        for step in steps:
            step = step.strip()
            # 处理“循环N次”，整行所有[]内容循环
            loop_match = re.search(r"[，,]?\s*循环(\d+)次$", step)
            if loop_match:
                loop_count = int(loop_match.group(1))
                step_without_loop = re.sub(r"[，,]?\s*循环\d+次$", "", step)
                bracket_items = re.findall(r"\[(.*?)\]", step_without_loop)
                for _ in range(loop_count):
                    for item in bracket_items:
                        expanded_steps.append(f"[{item}]")
                continue

            # 处理“重复N次”，最近的[]重复，前面的只保留一次
            repeat_match = re.search(r"(重复|N=)(\d+)", step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step_without_repeat = re.sub(r"(重复|N=)\d+", "", step)
                bracket_items = re.findall(r"\[(.*?)\]", step_without_repeat)
                if bracket_items:
                    # 前面的[]只保留一次，最后一个[]重复N次
                    for item in bracket_items[:-1]:
                        expanded_steps.append(f"[{item}]")
                    last_item = bracket_items[-1]
                    for _ in range(repeat_count):
                        expanded_steps.append(f"[{last_item}]")
                else:
                    # 没有[]内容则原样重复
                    for _ in range(repeat_count):
                        expanded_steps.append(step_without_repeat.strip())
                continue

            # 普通步骤
            expanded_steps.append(step.strip())

        # 处理每个步骤
        for step in expanded_steps:
            pattern = r'(\[.*?\])|输入[""]([^""]+)[""]'
            matching_files = []

            for m in re.finditer(pattern, step):
                text = m.group(0)
                if text.startswith("[") and text.endswith("]"):
                    content = text[1:-1]
                    file_path = find_file_with_suffix(folder_path, content, suffix)
                    if file_path:
                        matching_files.append(file_path)
                elif text.startswith("输入"):
                    input_text = m.group(2)
                    for char in input_text:
                        file_path = find_file_with_suffix(folder_path, char, suffix)
                        if file_path:
                            matching_files.append(file_path)

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files

    def find_file_with_suffix(folder_path, content, suffix):
        """递归查找带或不带后缀的Excel文件"""
        print(
            f"递归查找文件: 内容='{content}', 后缀='{suffix}', 文件夹='{folder_path}'"
        )
        # 先查带后缀
        target_names = (
            [f"{content}{suffix}.xlsx", f"{content}.xlsx"]
            if suffix
            else [f"{content}.xlsx"]
        )
        for root, dirs, files in os.walk(folder_path):
            for name in target_names:
                file_path = os.path.join(root, name)
                if os.path.exists(file_path):
                    print(f"找到文件: {file_path}")
                    return file_path
        print(f"未找到文件: {content} (带后缀: {suffix})")

        return None

    # -------------------处理完成预期输出的部分------------------------------------------

    def find_file_recursive(folder_path, file_name):
        # 遍历文件夹及其子文件夹中的所有文件
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                if file == file_name:
                    return os.path.join(root, file_name)
        return None

    def process_row(row):
        expected_result = row["期望结果"]
        automation_names = row["自动化脚本名称"]

        result_lines = expected_result.split("\n")
        lines_with_brackets = [line for line in result_lines if "[" in line]

        if not lines_with_brackets:
            print("跳过行，因为期望结果中没有包含方括号的行。")
            return

        current_dir = os.path.dirname(__file__)
        folder_path = os.path.join(current_dir)

        cleaned_names = automation_names.replace("\n", "").replace("\r", "").strip()
        parts = cleaned_names.split("；")  # 全角分号
        if len(parts) != 2:
            print(f"Invalid format: {cleaned_names}")
            return

        part1, part2 = parts
        print(f"Part 1: {part1}, Part 2: {part2}")

        results_A = []
        results_B = []

        for line in lines_with_brackets:
            line = line.replace("：", ":")  # 全角和半角的区分
            match = re.search(r"\[(.*?)\]", line)
            if not match:
                print("未找到匹配的方括号内容。")
                continue

            result = match.group(1)
            file_name = result + ".xlsx"
            template_file = find_file_recursive(folder_path, file_name)

            if not template_file:
                print(f"未找到文件 {file_name}")
                continue

            part_C = line.split(":")[1].strip() if ":" in line else ""

            part_A = line.split("]")[1].strip() if "]" in line else ""
            part_A = part_A.split("{")[0].strip() if "{" in part_A else ""
            part_A = part_A + ": " + part_C
            results_A.append(part_A)

            part_B = line.split("|")[1].strip() if "|" in line else ""
            part_B = part_B.split("{")[0].strip() if "{" in part_B else ""
            part_B = part_B + ": " + part_C
            results_B.append(part_B)

        print(f"results_A:{results_A}")

        current_dir = os.path.dirname(os.path.abspath(__file__))
        lin_folder_path = os.path.join(current_dir, "临时文件")

        output_path_A = os.path.join(lin_folder_path, part2.strip() + ".xlsx")
        output_path_B = os.path.join(lin_folder_path, part1.strip() + ".xlsx")

        all_dfs_A = []
        all_dfs_B = []

        for i, value in enumerate(results_A):
            temp_output_path_A_name = f"{part2.strip()}_{i}.xlsx"
            temp_output_path_A = os.path.join(lin_folder_path, temp_output_path_A_name)
            shutil.copy(template_file, temp_output_path_A)
            df_A = pd.read_excel(temp_output_path_A)
            df_A["Parameter"] = df_A["Parameter"].astype(str)
            df_A.at[0, "Parameter"] = value  # 从第二行开始写入
            all_dfs_A.append(df_A)
            os.remove(temp_output_path_A)  # 删除临时文件

        for i, value in enumerate(results_B):
            temp_output_path_B_name = f"{part1.strip()}_{i}.xlsx"
            temp_output_path_B = os.path.join(lin_folder_path, temp_output_path_B_name)
            shutil.copy(template_file, temp_output_path_B)
            df_B = pd.read_excel(temp_output_path_B)
            df_B["Parameter"] = df_B["Parameter"].astype(str)
            df_B.at[0, "Parameter"] = value  # 从第二行开始写入
            all_dfs_B.append(df_B)
            os.remove(temp_output_path_B)  # 删除临时文件

        final_df_A = pd.concat(all_dfs_A, ignore_index=True)
        final_df_A.to_excel(output_path_A, index=False)

        final_df_B = pd.concat(all_dfs_B, ignore_index=True)
        final_df_B.to_excel(output_path_B, index=False)

    def create_expectations(file_path, sheet_name):
        df = pd.read_excel(file_path, sheet_name=sheet_name)

        for index, row in df.iterrows():
            print_to_output(f"Processing row {index}...\n")
            process_row(row)

    def merge_expectations():
        # 将预期结果合并到脚本库中
        import os
        import pandas as pd

        current_dir = os.path.dirname(os.path.abspath(__file__))
        lin_folder_path = os.path.join(current_dir, "临时文件")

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

            # else:
            #     # 如果文件夹A中不存在对应文件，可以选择复制文件B到文件夹A
            #     # 或者进行其他处理方式
            #     print(
            #         f"File {b_file} in folder B does not have corresponding file in folder A."
            #     )

        print_to_output("Merge operation completed successfully.")

    # 页面操作说明
    description = (
        "【操作说明】\n"
        "1. 选择用例文件名称和Sheet页。\n"
        "2. 选择或输入脚本文件夹名称。\n"
        "3. 点击“一键转换”自动生成脚本。\n"
        "4. 可通过“打开脚本库文件夹”快速定位生成的脚本。\n"
        "5. 支持批量处理和自动合并预期结果。"
    )
    desc_label = tk.Label(frame, text=description, justify="left", fg="blue")
    desc_label.grid(row=4, column=0, columnspan=3, sticky="w", padx=10, pady=10)

    # 依赖函数：提取方括号内文件名
    def extract_filenames_from_column(column_data):
        filenames = set()
        for cell in column_data:
            if pd.notna(cell):
                matches_en = re.findall(r"\[(.*?)\]", str(cell))
                matches_cn = re.findall(r"【(.*?)】", str(cell))
                filenames.update(matches_en)
                filenames.update(matches_cn)
        return filenames

    # 依赖函数：获取所有Excel文件路径
    def get_all_excel_files(folder):
        excel_files = []
        for root_, _, files in os.walk(folder):
            for file in files:
                if file.endswith((".xlsx", ".xls")):
                    excel_files.append(os.path.join(root_, file))
        return excel_files

    # --------------查找缺失文件功能-------------------------------------

    def find_missing_filenames_in_excel():
        # 直接读取界面已选的用例文件和Sheet页
        case_name = case_name_var.get().strip()
        sheet_name = sheet_name_var.get().strip()
        if not case_name:
            output_text.insert(tk.END, "请先选择用例文件名称\n")
            output_text.see(tk.END)
            return
        if not sheet_name:
            output_text.insert(tk.END, "请先选择Sheet页\n")
            output_text.see(tk.END)
            return

        current_dir = os.path.dirname(os.path.abspath(__file__))
        excel_path = os.path.join(current_dir, "功能用例库", case_name + ".xlsx")

        if not os.path.exists(excel_path):
            output_text.insert(tk.END, f"用例文件不存在: {excel_path}\n")
            output_text.see(tk.END)
            return

        try:
            df = pd.read_excel(excel_path, sheet_name=sheet_name)
            filenames = set()
            for column in ["预期结果", "操作步骤", "前置条件"]:
                if column in df.columns:
                    filenames.update(extract_filenames_from_column(df[column]))
            folder_b = os.path.join(current_dir, "脚本素材库")
            filenames_in_b = set()
            for excel_file in get_all_excel_files(folder_b):
                # 素材库文件名去掉{XX}后缀
                base_name = os.path.splitext(os.path.basename(excel_file))[0]
                cleaned_name = re.sub(r"\{.*?\}", "", base_name).strip()
                if cleaned_name:
                    filenames_in_b.add(cleaned_name)
            # for excel_file in get_all_excel_files(folder_b):
            #     filenames_in_b.add(os.path.splitext(os.path.basename(excel_file))[0])
            missing_filenames = filenames - filenames_in_b
            output_text.insert(
                tk.END,
                f"脚本素材库中不存在的文件名数量: {len(missing_filenames)}\n",
            )
            output_text.insert(
                tk.END, f"脚本素材库中不存在的文件名: {missing_filenames}\n"
            )
            output_text.see(tk.END)
        except Exception as e:
            output_text.insert(tk.END, f"读取Excel或Sheet页失败: {e}\n")
            output_text.see(tk.END)

    # 输出框下方添加按钮
    find_missing_button = ttk.Button(
        frame, text="选择Excel查找缺失文件", command=find_missing_filenames_in_excel
    )
    find_missing_button.grid(row=5, column=0, columnspan=2, pady=5, sticky=tk.EW)
