from tkinter import ttk
from tkinter.scrolledtext import ScrolledText
import tkinter as tk
import os
import pandas as pd
import subprocess
import glob
import threading
import shutil
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from functools import lru_cache
import time


def setup_frame2(frame, root):
    # 提取常量和路径配置
    CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
    CASE_LIBRARY_DIR = os.path.join(CURRENT_DIR, "功能用例库")
    SCRIPT_LIBRARY_DIR = os.path.join(CURRENT_DIR, "脚本库")
    TEMP_DIR = os.path.join(CURRENT_DIR, "临时文件")
    SCRIPT_MATERIAL_DIR = os.path.join(CURRENT_DIR, "脚本素材库")

    # 预编译正则表达式模式
    SUFFIX_PATTERN = re.compile(r"(\{[A-Z]+\})")
    BRACKET_PATTERN = re.compile(r"\[(.*?)\]")
    CLEAN_NAME_PATTERN = re.compile(r"\{.*?\}")
    OPERATION_STEP_PATTERN = re.compile(r"(\[.*?\])|输入[\"']([^\"']+)[\"']")

    # 线程池用于并发处理
    thread_pool = ThreadPoolExecutor(max_workers=min(4, os.cpu_count()))

    frame.grid_columnconfigure(0, weight=1)
    frame.grid_columnconfigure(1, weight=1)

    # 用例名称下拉菜单
    ttk.Label(frame, text="用例文件名称（不含扩展名）:").grid(
        row=0, column=0, sticky=tk.W
    )
    case_name_var = tk.StringVar()
    case_name_combobox = ttk.Combobox(
        frame, textvariable=case_name_var, state="normal"
    )
    case_name_combobox.grid(row=0, column=1, sticky=tk.EW)

    # 更新用例名称下拉菜单
    def update_case_names():
        excel_files = glob.glob(os.path.join(CASE_LIBRARY_DIR, "*.xlsx"))
        case_names = [
            os.path.splitext(os.path.basename(excel_file))[0]
            for excel_file in excel_files
        ]
        case_name_combobox["values"] = case_names

    update_case_names()

    # 绑定下拉菜单点击事件，更新文件夹内容
    case_name_combobox.bind("<Button-1>", lambda event: update_case_names())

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

    # 获取脚本库文件夹列表
    if os.path.exists(SCRIPT_LIBRARY_DIR):
        folder_names = [
            name
            for name in os.listdir(SCRIPT_LIBRARY_DIR)
            if os.path.isdir(os.path.join(SCRIPT_LIBRARY_DIR, name))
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

    # 更新Sheet页名称
    def update_sheet_names():
        case_name = case_name_var.get()
        if case_name:
            excel_file_path = os.path.join(
                CASE_LIBRARY_DIR, case_name + ".xlsx"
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
                output_text.update_idletasks()

                case_name = case_name_var.get()
                sheet_name = sheet_name_var.get()

                excel_file_path = os.path.join(
                    CASE_LIBRARY_DIR, case_name + ".xlsx"
                )

                read_excel_and_process(
                    excel_file_path, sheet_name, SCRIPT_MATERIAL_DIR, output_text
                )
                create_expectations(excel_file_path, sheet_name)
                merge_expectations()

                root.after(0, lambda: output_text.insert(tk.END, "任务完成..."))
                root.after(0, output_text.update_idletasks)
            except Exception as e:
                root.after(0, lambda: output_text.insert(tk.END, f"发生错误：{e}\n"))
                root.after(0, output_text.update_idletasks)

        thread = threading.Thread(target=thread_target)
        thread.start()

    def print_to_output(text):
        output_text.insert(tk.END, text)
        output_text.see(tk.END)
        root.update_idletasks()

    def open_script_lib_folder():
        folder_name = folder_name_var.get()
        if folder_name:
            updated_script_lib_path = os.path.join(SCRIPT_LIBRARY_DIR, folder_name)
        else:
            updated_script_lib_path = SCRIPT_LIBRARY_DIR
        subprocess.run(["explorer", updated_script_lib_path], check=True)

    # =======================性能优化：缓存机制=============================

    @lru_cache(maxsize=128)
    def cached_read_excel(file_path, sheet_name):
        """缓存Excel文件读取结果，避免重复读取"""
        return pd.read_excel(file_path, sheet_name=sheet_name)

    @lru_cache(maxsize=256)
    def cached_read_excel_file(file_path):
        """缓存整个Excel文件读取（所有sheet）"""
        return pd.ExcelFile(file_path)

    def preload_script_materials():
        """预加载脚本素材库文件，提升查找速度"""
        material_cache = {}
        if not os.path.exists(SCRIPT_MATERIAL_DIR):
            return material_cache

        for root, _, files in os.walk(SCRIPT_MATERIAL_DIR):
            for file in files:
                if file.endswith('.xlsx'):
                    file_key = os.path.splitext(file)[0]
                    # 清理后缀
                    clean_key = CLEAN_NAME_PATTERN.sub("", file_key).strip()
                    file_path = os.path.join(root, file)

                    if clean_key not in material_cache:
                        material_cache[clean_key] = []
                    material_cache[clean_key].append(file_path)

        return material_cache

    # 过滤DataFrame中标记为自动化的行
    def filter_automation_rows(df):
        if "是否自动化" in df.columns:
            return df[df["是否自动化"] == "Y"]
        return df

    # 清理自动化脚本名称
    def clean_automation_names(automation_file_names):
        cleaned = automation_file_names.replace("\n", "").replace("\r", "").strip()
        # 支持英文分号和全角分号
        if "；" in cleaned:
            return [name.strip() for name in cleaned.split("；") if name.strip()]
        else:
            return [name.strip() for name in cleaned.split(";") if name.strip()]

    # 提取文件后缀
    def extract_suffix(file_name):
        match = SUFFIX_PATTERN.search(file_name)
        return match.group(1) if match else ""

    def read_excel_and_process(
        excel_file_path, sheet_name, xx_folder_path, output_text
    ):
        start_time = time.time()
        try:
            # 使用缓存读取Excel文件
            df = cached_read_excel(excel_file_path, sheet_name)
            df = filter_automation_rows(df)

            # 预加载脚本素材
            material_cache = preload_script_materials()

            print(f"\n========== 开始处理Excel文件 ===========")
            print(f"文件路径: {excel_file_path}")
            print(f"Sheet页: {sheet_name}")
            print(f"脚本素材库路径: {xx_folder_path}")
            print(f"预处理耗时: {time.time() - start_time:.2f}秒")

            # 并发处理行数据
            tasks = []
            results = []

            for index, row in df.iterrows():
                # 收集所有任务
                tasks.append((index, row, material_cache))

            # 批量处理任务
            batch_size = 10  # 每批处理10行
            for i in range(0, len(tasks), batch_size):
                batch = tasks[i:i + batch_size]
                batch_results = []

                # 并发处理当前批次
                with ThreadPoolExecutor(max_workers=min(4, os.cpu_count())) as executor:
                    future_to_task = {
                        executor.submit(process_single_row, idx, row, material_cache, xx_folder_path): (idx, row)
                        for idx, row, _ in batch
                    }

                    for future in as_completed(future_to_task):
                        try:
                            result = future.result()
                            if result:
                                batch_results.append(result)
                        except Exception as e:
                            print(f"处理行时发生错误: {e}")

                results.extend(batch_results)

                # 更新进度
                progress = min(100, (i + batch_size) / len(tasks) * 100)
                root.after(0, lambda p=progress: output_text.insert(tk.END, f"处理进度: {p:.1f}%\n"))

            print(f"\n========== 处理完成，总耗时: {time.time() - start_time:.2f}秒 ==========")

        except Exception as e:
            print(f"处理Excel文件时发生错误：{e}")

    def process_single_row(index, row, material_cache, xx_folder_path):
        """处理单行数据（用于并发执行）"""
        try:
            print(f"\n########## 处理第 {index+1} 行 ##########")
            input_steps = row["操作步骤"]
            print(f"操作步骤: {input_steps}")

            automation_file_names = row["自动化脚本名称"]
            automation_file_names_list = clean_automation_names(automation_file_names)

            for automation_file_name in automation_file_names_list:
                # 提取后缀
                suffix = extract_suffix(automation_file_name)
                print(f"处理自动化文件: {automation_file_name}, 后缀: {suffix}")

                print("处理操作步骤过程中……")
                steps = get_steps(input_steps)
                # 只匹配对应后缀的素材文件
                all_matching_files = process_steps_with_cache(steps, xx_folder_path, suffix, material_cache)
                print(f"最终匹配到的素材文件: {all_matching_files}")
                if not all_matching_files:
                    print(
                        f"警告：没有找到任何素材文件，未生成脚本: {automation_file_name}"
                    )
                    continue

                # 根据automation_file_name保存合并后的文件
                merge_files(all_matching_files, automation_file_name)

            return True
        except Exception as e:
            print(f"处理第 {index+1} 行时发生错误：{e}")
            return False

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

    # =======================性能优化：缓存查找=============================

    def process_steps_with_cache(steps, folder_path, suffix, material_cache):
        """使用缓存加速的文件处理"""
        all_matching_files = []

        expanded_steps = []
        print(f"原始steps: {steps}")

        # 处理重复和循环逻辑
        for step in steps:
            step = step.strip()
            # 处理"循环N次"，整行所有[]内容循环
            loop_match = re.search(r"[，,]?\s*循环(\d+)次$", step)
            if loop_match:
                loop_count = int(loop_match.group(1))
                step_without_loop = re.sub(r"[，,]?\s*循环\d+次$", "", step)
                bracket_items = BRACKET_PATTERN.findall(step_without_loop)
                for _ in range(loop_count):
                    for item in bracket_items:
                        expanded_steps.append(f"[{item}]")
                continue

            # 处理"重复N次"，最近的[]重复，前面的只保留一次
            repeat_match = re.search(r"(重复|N=)(\d+)", step)
            if repeat_match:
                repeat_count = int(repeat_match.group(2))
                step_without_repeat = re.sub(r"(重复|N=)\d+", "", step)
                bracket_items = BRACKET_PATTERN.findall(step_without_repeat)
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

        # 处理每个步骤（使用缓存加速查找）
        for step in expanded_steps:
            matching_files = []

            for m in OPERATION_STEP_PATTERN.finditer(step):
                text = m.group(0)
                if text.startswith("[") and text.endswith("]"):
                    content = text[1:-1]
                    # 使用缓存快速查找
                    file_path = find_file_with_cache(content, suffix, material_cache)
                    if file_path:
                        matching_files.extend(file_path if isinstance(file_path, list) else [file_path])
                elif text.startswith("输入"):
                    input_text = m.group(2)
                    for char in input_text:
                        file_path = find_file_with_cache(char, suffix, material_cache)
                        if file_path:
                            matching_files.extend(file_path if isinstance(file_path, list) else [file_path])

            print(f"步骤: {step.strip()}")
            print(f"匹配的文件: {matching_files}")
            all_matching_files.extend(matching_files)

        return all_matching_files

    def find_file_with_cache(content, suffix, material_cache):
        """使用缓存快速查找文件"""
        # 先在缓存中查找
        if content in material_cache:
            candidate_files = material_cache[content]
            if suffix:
                # 筛选带后缀的文件
                for file_path in candidate_files:
                    base_name = os.path.splitext(os.path.basename(file_path))[0]
                    if suffix in base_name:
                        return file_path
            return candidate_files[0] if candidate_files else None

        # 缓存中没有则使用原有逻辑
        return find_file_with_suffix(SCRIPT_MATERIAL_DIR, content, suffix)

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

    # 获取保存文件夹路径
    def get_save_folder_path():
        folder_name = folder_name_var.get().strip()
        if folder_name:
            save_path = os.path.join(SCRIPT_LIBRARY_DIR, folder_name)
        else:
            save_path = SCRIPT_LIBRARY_DIR

        # 确保文件夹存在，如果不存在则创建
        if not os.path.exists(save_path):
            os.makedirs(save_path)
        return save_path

    # =======================性能优化：批量合并=============================

    # 缓存合并结果，避免重复写入
    merge_cache = {}
    pending_merges = {}

    def merge_files_cached(all_matching_files, output_file_name):
        """批量合并文件（使用缓存优化）"""
        global pending_merges

        # 检查缓存
        cache_key = tuple(sorted(all_matching_files))
        if cache_key in merge_cache:
            cached_df = merge_cache[cache_key]
            save_path = save_merged_file(cached_df, output_file_name)
            print(f"使用缓存的合并结果: {save_path}")
            return save_path

        # 读取并合并文件
        combined_df = pd.DataFrame()
        for file in all_matching_files:
            df = pd.read_excel(file)
            combined_df = pd.concat([combined_df, df], ignore_index=True)

        # 缓存结果
        merge_cache[cache_key] = combined_df.copy()

        save_path = save_merged_file(combined_df, output_file_name)
        print(f"合并后的文件已保存为 {save_path}")

        # 将消息写入输出打印框
        print_to_output(f"脚本保存路径: {save_path}\n")
        return save_path

    def save_merged_file(df, output_file_name):
        """保存合并后的文件"""
        save_folder_path = get_save_folder_path()
        save_path = os.path.join(save_folder_path, output_file_name + ".xlsx")

        # 使用xlsxwriter引擎提高写入性能
        df.to_excel(save_path, index=False, engine='openpyxl')
        return save_path

    def merge_files(all_matching_files, output_file_name):
        """根据用户输入的文件夹名保存文件（保持兼容性）"""
        return merge_files_cached(all_matching_files, output_file_name)

    def process_steps(steps, folder_path, suffix):
        """处理每一个步骤，根据后缀匹配对应的文件（保持原有逻辑兼容性）"""
        # 使用空缓存调用带缓存的版本
        empty_cache = {}
        return process_steps_with_cache(steps, folder_path, suffix, empty_cache)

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
        """递归查找指定文件"""
        for root, _, files in os.walk(folder_path):
            if file_name in files:
                return os.path.join(root, file_name)
        return None

    def process_row(row):
        """处理单行数据，生成预期结果"""
        # 1. 获取期望结果和自动化脚本名称
        expected_result = row["期望结果"]
        automation_names = row["自动化脚本名称"]

        # 2. 分割期望结果为多行，并筛选包含方括号的行
        result_lines = expected_result.split("\n")
        lines_with_brackets = [line for line in result_lines if "[" in line]

        if not lines_with_brackets:
            print("跳过行，因为期望结果中没有包含方括号的行。")
            return

        # 3. 清理并分割自动化脚本名称
        cleaned_names = automation_names.replace("\n", "").replace("\r", "").strip()
        parts = cleaned_names.split("；")  # 全角分号
        if len(parts) != 2:
            print(f"Invalid format: {cleaned_names}")
            return

        # 期望得到两个部分
        part1, part2 = parts
        print(f"Part 1: {part1}, Part 2: {part2}")

        results_A = []
        results_B = []

        for line in lines_with_brackets:
            # 4. 提取方括号中的内容作为模板文件名
            line = line.replace("：", ":")  # 全角和半角的区分
            match = BRACKET_PATTERN.search(line)
            if not match:
                print("未找到匹配的方括号内容。")
                continue

            result = match.group(1)
            file_name = result + ".xlsx"
            template_file = find_file_recursive(CURRENT_DIR, file_name)

            if not template_file:
                print(f"未找到文件 {file_name}")
                continue

            # 5. 提取冒号后的参数值
            part_C = line.split(":")[1].strip() if ":" in line else ""
            # 6. 提取其他部分作为描述
            part_A = line.split("]")[1].strip() if "]" in line else ""
            part_A = part_A.split("{")[0].strip() if "{" in part_A else ""
            part_A = part_A + ": " + part_C
            results_A.append(part_A)

            part_B = line.split("|")[1].strip() if "|" in line else ""
            part_B = part_B.split("{")[0].strip() if "{" in part_B else ""
            part_B = part_B + ": " + part_C
            results_B.append(part_B)

        print(f"results_A:{results_A}")

        # 确保临时文件夹存在
        if not os.path.exists(TEMP_DIR):
            os.makedirs(TEMP_DIR)

        output_path_A = os.path.join(TEMP_DIR, part2.strip() + ".xlsx")
        output_path_B = os.path.join(TEMP_DIR, part1.strip() + ".xlsx")

        all_dfs_A = []
        all_dfs_B = []

        # 7. 为每个部分创建临时文件并写入数据
        for i, value in enumerate(results_A):
            temp_output_path_A_name = f"{part2.strip()}_{i}.xlsx"
            temp_output_path_A = os.path.join(TEMP_DIR, temp_output_path_A_name)
            shutil.copy(template_file, temp_output_path_A)
            df_A = pd.read_excel(temp_output_path_A)
            df_A["Parameter"] = df_A["Parameter"].astype(str)
            df_A.at[0, "Parameter"] = value  # 从第二行开始写入
            all_dfs_A.append(df_A)
            os.remove(temp_output_path_A)  # 删除临时文件

        for i, value in enumerate(results_B):
            temp_output_path_B_name = f"{part1.strip()}_{i}.xlsx"
            temp_output_path_B = os.path.join(TEMP_DIR, temp_output_path_B_name)
            shutil.copy(template_file, temp_output_path_B)
            df_B = pd.read_excel(temp_output_path_B)
            df_B["Parameter"] = df_B["Parameter"].astype(str)
            df_B.at[0, "Parameter"] = value  # 从第二行开始写入
            all_dfs_B.append(df_B)
            os.remove(temp_output_path_B)  # 删除临时文件

        # 8. 合并所有临时文件为最终文件
        final_df_A = pd.concat(all_dfs_A, ignore_index=True)
        final_df_A.to_excel(output_path_A, index=False)

        final_df_B = pd.concat(all_dfs_B, ignore_index=True)
        final_df_B.to_excel(output_path_B, index=False)

    def create_expectations(file_path, sheet_name):
        """创建预期结果文件"""
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        df = filter_automation_rows(df)
        for index, row in df.iterrows():
            print_to_output(f"Processing row {index}...\n")
            process_row(row)

    def merge_expectations():
        """合并预期结果到脚本库中"""
        folder_a = get_save_folder_path()  # 文件夹A的路径，操作步骤的内容
        folder_b = TEMP_DIR  # 文件夹B的路径，预期结果的内容

        # 确保临时文件夹存在
        if not os.path.exists(folder_b):
            print_to_output("临时文件夹不存在，跳过合并操作。")
            return

        # 获取文件夹B中的所有文件列表
        b_files = [f for f in os.listdir(folder_b) if f.endswith('.xlsx')]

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

        print_to_output("Merge operation completed successfully.")

    # 依赖函数：提取方括号内文件名
    def extract_filenames_from_column(column_data):
        filenames = set()
        for cell in column_data:
            if pd.notna(cell):
                matches_en = BRACKET_PATTERN.findall(str(cell))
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

    # --------------查找缺失文件功能（优化版）-----------------------------

    def find_missing_filenames_in_excel():
        """查找缺失的文件名（使用缓存加速）"""
        # 直接读取界面已选的用例文件和Sheet页
        case_name = case_name_var.get().strip()
        sheet_name = sheet_name_var.get().strip()

        # 验证输入
        if not case_name:
            output_text.insert(tk.END, "请先选择用例文件名称\n")
            output_text.see(tk.END)
            return
        if not sheet_name:
            output_text.insert(tk.END, "请先选择Sheet页\n")
            output_text.see(tk.END)
            return

        excel_path = os.path.join(CASE_LIBRARY_DIR, case_name + ".xlsx")

        if not os.path.exists(excel_path):
            output_text.insert(tk.END, f"用例文件不存在: {excel_path}\n")
            output_text.see(tk.END)
            return

        try:
            start_time = time.time()

            # 使用缓存读取Excel文件
            df = cached_read_excel(excel_path, sheet_name)

            filenames = set()
            for column in ["预期结果", "操作步骤", "前置条件"]:
                if column in df.columns:
                    filenames.update(extract_filenames_from_column(df[column]))

            # 使用预加载的缓存
            material_cache = preload_script_materials()
            filenames_in_b = set(material_cache.keys())

            missing_filenames = filenames - filenames_in_b

            elapsed_time = time.time() - start_time
            output_text.insert(
                tk.END,
                f"脚本素材库中不存在的文件名数量: {len(missing_filenames)}\n",
            )
            output_text.insert(
                tk.END, f"脚本素材库中不存在的文件名: {missing_filenames}\n"
            )
            output_text.insert(
                tk.END, f"查找完成，耗时: {elapsed_time:.2f}秒\n"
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

    # =======================性能监控=============================

    def cleanup_resources():
        """清理缓存资源"""
        cached_read_excel.cache_clear()
        cached_read_excel_file.cache_clear()
        merge_cache.clear()
        print_to_output("缓存已清理\n")

    # 添加性能统计按钮
    perf_button = ttk.Button(
        frame, text="清理缓存", command=cleanup_resources
    )
    perf_button.grid(row=5, column=2, pady=5, sticky=tk.EW)

    # 页面操作说明
    description = (
        "【操作说明】\n"
        "1. 选择用例文件名称和Sheet页。\n"
        "2. 选择或输入脚本文件夹名称。\n"
        "3. 点击\"一键转换\"自动生成脚本。\n"
        "4. 可通过\"打开脚本库文件夹\"快速定位生成的脚本。\n"
        "5. 支持批量处理和自动合并预期结果。\n"
        "【性能优化】\n"
        "- 支持并发处理（多线程）\n"
        "- 文件读取缓存机制\n"
        "- 批量合并优化\n"
        "- 进度实时显示"
    )
    desc_label = tk.Label(frame, text=description, justify="left", fg="blue")
    desc_label.grid(row=6, column=0, columnspan=3, sticky="w", padx=10, pady=10)
