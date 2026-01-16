import os
import pandas as pd
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import xml.etree.ElementTree as ET
import shutil
from lxml import etree



def setup_frame9(frame, root):
    input_file_var = tk.StringVar()
    output_file_var = tk.StringVar()
    id_input_file_var = tk.StringVar()
    id_output_dir_var = tk.StringVar()
    xml_input_file_var = tk.StringVar()  # 新增XML输入变量
    xml_outputid_input_file_var = tk.StringVar()  # 新增变量
    input_dir_var = tk.StringVar() #选择输入文件夹

    def select_input_file():
        filename = filedialog.askopenfilename(
            title="选择输入Excel文件", filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filename:
            input_file_var.set(filename)

    def select_output_dir():
        dirname = filedialog.askdirectory(title="选择输出文件夹")
        if dirname:
            id_output_dir_var.set(dirname)

    def select_id_input_file():
        filename = filedialog.askopenfilename(
            title="选择测量ID输入Excel文件", filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filename:
            id_input_file_var.set(filename)

    def select_xml_input_file():
        filename = filedialog.askopenfilename(
            title="选择测量XML文件", filetypes=[("XML files", "*.xml")]
        )
        if filename:
            xml_input_file_var.set(filename)

    def select_xml_outputid_input_file():
        filename = filedialog.askopenfilename(
            title="选择测量XML文件", filetypes=[("XML files", "*.xml")]
        )
        if filename:
            xml_outputid_input_file_var.set(filename)

    def run_generate():
        in_file = input_file_var.get()
        if not in_file:
            messagebox.showwarning("提示", "请先选择输入文件")
            return
        base, ext = os.path.splitext(in_file)
        out_file = base + "_auto.xlsx"
        output_file_var.set(out_file)
        try:
            generate_test_cases(in_file, out_file)
            messagebox.showinfo("完成", f"功能用例已生成！\n输出文件: {out_file}")
        except Exception as e:
            messagebox.showerror("错误", f"生成失败: {e}")

    def run_measurement_id_library():
        input_file = id_input_file_var.get()
        output_dir = id_output_dir_var.get()
        if not input_file or not output_dir:
            messagebox.showwarning("提示", "请先选择输入文件和输出文件夹")
            return
        try:
            measurement_id_library(input_file, output_dir)
            messagebox.showinfo("完成", "测量ID素材库已生成！")
        except Exception as e:
            messagebox.showerror("错误", f"生成失败: {e}")

    def run_xml_to_excel():
        xml_file = xml_input_file_var.get()
        if not xml_file:
            messagebox.showwarning("提示", "请先选择XML文件")
            return
        try:
            output_file = os.path.splitext(xml_file)[0] + ".xlsx"
            measurement_xml_to_excel(xml_file, output_file)
            messagebox.showinfo("完成", f"已生成: {output_file}")
        except Exception as e:
            messagebox.showerror("错误", f"生成失败: {e}")

    def run_xml_outputid_check():
        xml_file = xml_outputid_input_file_var.get()
        if not xml_file:
            messagebox.showwarning("提示", "请先选择XML文件")
            return
        try:
            output_file = os.path.splitext(xml_file)[0] + "_outputID.xlsx"
            measurement_xml_outputID_check(xml_file, output_file)
            messagebox.showinfo("完成", f"已生成: {output_file}")
        except Exception as e:
            messagebox.showerror("错误", f"生成失败: {e}")


    def select_input_dir():
        dirname = filedialog.askdirectory(title="选择输入文件夹")
        if dirname:
            input_dir_var.set(dirname)

    def split_file_to_folder():
        input_floder = input_dir_var.get()
        if not input_floder:
            messagebox.showwarning("提示", "请先选择文件夹")
            return
        try:
            build_nested_folder(input_floder)
            messagebox.showinfo("完成"," 按分类生成文件夹成功！")
        except Exception as e:
            messagebox.showerror("错误", f"生成失败: {e}")

    # 原功能输入
    ttk.Label(frame, text="输入Excel文件:").grid(
        row=0, column=0, padx=5, pady=5, sticky="e"
    )
    ttk.Entry(frame, textvariable=input_file_var, width=40).grid(
        row=0, column=1, padx=5, pady=5
    )
    ttk.Button(frame, text="选择...", command=select_input_file).grid(
        row=0, column=2, padx=5, pady=5
    )
    ttk.Button(frame, text="生成功能用例", command=run_generate).grid(
        row=2, column=1, pady=15
    )

    # 新增测量ID到素材库输入
    ttk.Label(frame, text="测量ID输入文件:").grid(
        row=3, column=0, padx=5, pady=5, sticky="e"
    )
    ttk.Entry(frame, textvariable=id_input_file_var, width=40).grid(
        row=3, column=1, padx=5, pady=5
    )
    ttk.Button(frame, text="选择...", command=select_id_input_file).grid(
        row=3, column=2, padx=5, pady=5
    )

    ttk.Label(frame, text="输出文件夹:").grid(
        row=4, column=0, padx=5, pady=5, sticky="e"
    )
    ttk.Entry(frame, textvariable=id_output_dir_var, width=40).grid(
        row=4, column=1, padx=5, pady=5
    )
    ttk.Button(frame, text="选择...", command=select_output_dir).grid(
        row=4, column=2, padx=5, pady=5
    )

    ttk.Button(frame, text="测量ID到素材库", command=run_measurement_id_library).grid(
        row=5, column=1, pady=15
    )

    # 新增XML输入和按钮
    ttk.Label(frame, text="测量XML文件:").grid(
        row=6, column=0, padx=5, pady=5, sticky="e"
    )
    ttk.Entry(frame, textvariable=xml_input_file_var, width=40).grid(
        row=6, column=1, padx=5, pady=5
    )
    ttk.Button(frame, text="选择...", command=select_xml_input_file).grid(
        row=6, column=2, padx=5, pady=5
    )
    ttk.Button(
        frame, text="读取测量XML原始格式转自动化ID", command=run_xml_to_excel
    ).grid(row=7, column=1, pady=15)

    # 新增“读取测量XML原始格式检查输出outputID”输入和按钮
    ttk.Label(frame, text="测量XML文件:").grid(
        row=8, column=0, padx=5, pady=5, sticky="e"
    )
    ttk.Entry(frame, textvariable=xml_outputid_input_file_var, width=40).grid(
        row=8, column=1, padx=5, pady=5
    )
    ttk.Button(frame, text="选择...", command=select_xml_outputid_input_file).grid(
        row=8, column=2, padx=5, pady=5
    )
    ttk.Button(
        frame,
        text="读取测量XML原始格式检查输出outputID",
        command=run_xml_outputid_check,
    ).grid(row=9, column=1, pady=15)


    ttk.Label(frame, text="输入文件夹:").grid(
        row=10, column=0, padx=5, pady=5, sticky="e"
    )
    ttk.Entry(frame, textvariable=input_dir_var, width=40).grid(
        row=10, column=1, padx=5, pady=5
    )
    ttk.Button(frame, text="选择...", command=select_input_dir).grid(
        row=10, column=2, padx=5, pady=5
    )

    ttk.Button(frame, text="按照{}分类为文件夹", command=split_file_to_folder).grid(
        row=11, column=1, pady=15
    )


    # 将数字转换为上标的函数
    def convert_to_superscript(match):
        superscript_map = {
            "0": "⁰",
            "1": "¹",
            "2": "²",
            "3": "³",
            "4": "⁴",
            "5": "⁵",
            "6": "⁶",
            "7": "⁷",
            "8": "⁸",
            "9": "⁹",
        }
        # char = match.group(0)
        # return superscript_map.get(char, "")
        return superscript_map.get(match, match)

    # 应用转换函数到单位列
    def process_units(unit):
        if pd.isna(unit):
            return unit
        # 替换所有数字为上标
        # return re.sub(r"\d", convert_to_superscript, unit)
        return re.sub(r'([a-zA-Z])(\d+)', lambda m: m.group(1) + ''.join(convert_to_superscript(d) for d in m.group(2)), unit)

    def add_test_case(
        current_script_name,
        current_measurement_name,
        current_results,
        current_meas_tools,
        script_no,
        model_name,
        test_cases,
        tool_switch_method,
        side,
        phase,
        position,
        partment,
        orig_order,  # 新增
        is_auto,  # 新增参数
    ):
        """
        添加一个测试用例到test_cases列表中。

        Parameters:
        script_name (str): 自动化脚本名称。
        measurement_name (str): 测量项名称。
        results (list): 包含测量结果元组 (英文结果, 中文结果, 默认单位) 的列表。
        meas_tools (str): 测量工具。
        """

        # 构建测试用例的步骤
        if tool_switch_method == "FUNCID_Measure_ChangeTool":
            steps = f"1、[进入{model_name}专业测量],[切换{partment}科室]，测量[{current_measurement_name}]，[切换并使用测量工具{current_meas_tools}], 检查测量项和单位"
        else:
            steps = f"1、[进入{model_name}专业测量],[切换{partment}科室]，测量[{current_measurement_name}]，[使用测量工具{current_meas_tools}], 检查测量项和单位"

        # 构建测试用例的预期结果
        def judge_results(current_results, side, phase, position):
            if not current_results:
                return ""
            # 定义前缀映射
            prefix_map = {
                "side": {
                    "Lt/Rt": ("Rt", "右"),
                },
                "phase": {
                    "Syst./Diast.": ("Syst.", "收缩期"),
                },
                "position": {
                    "Dist/Mid/Prox": ("Prox", "近"),
                },
            }

            # 动态拼接前缀
            def get_prefix():
                prefix_en = []
                prefix_cn = []
                if side in prefix_map["side"]:
                    en, cn = prefix_map["side"][side]
                    prefix_en.append(en)
                    prefix_cn.append(cn)
                if phase in prefix_map["phase"]:
                    en, cn = prefix_map["phase"][phase]
                    prefix_en.append(en)
                    prefix_cn.append(cn)
                if position in prefix_map["position"]:
                    en, cn = prefix_map["position"][position]
                    prefix_en.append(en)
                    prefix_cn.append(cn)
                return " ".join(prefix_en), " ".join(prefix_cn)

            prefix_en, prefix_cn = get_prefix()
            return "\n".join(
                [
                    f"{i+1}. [测量项和单位]{prefix_en} {en}|{prefix_cn} {cn}".strip()
                    + (f"：{unit}" if unit else "")
                    for i, (en, cn, unit) in enumerate(current_results)
                ]
            )




        results_str = judge_results(current_results, side, phase, position)
        keywords = f"{script_no}_{current_script_name}{{中}}；{script_no}_{current_script_name}{{英}}"
        print(f"results_str--------------   {results_str}")

        test_cases.append(
            {
                "用例编号": "",
                "一级模块": partment,
                "二级模块": model_name,
                "三级模块": "测量项和单位",
                "四级模块": "",
                "用例标题": current_script_name,
                "用例等级": "中",
                "执行方式": "手工" if is_auto == "N" else "自动",  # 根据is_auto设置执行方式
                "预置条件": "",
                "操作步骤": steps,
                "期望结果": results_str,
                "自动化脚本名称": keywords,
                "脚本编号": script_no,
                "原始顺序": orig_order,  # 新增
                "是否自动化": is_auto,  # 新增字段
            }
        )

    def generate_test_cases(input_file, output_file):
        # 读取输入Excel文件
        try:
            df = pd.read_excel(input_file)
        except Exception as e:
            print(f"Error reading the Excel file: {e}")
            return

        # 使用前向填充处理自动化脚本名称
        df["自动化脚本名称"].ffill(inplace=True)
        df["原始顺序"] = df.index  # 1. 添加原始顺序列

        # 创建一个新的DataFrame用于存储测试用例
        test_cases = []

        # 使用groupby来分组数据
        grouped = df.groupby("自动化脚本名称")

        # 初始化脚本编号
        # script_number = 1

        for name, group in grouped:
            current_meas_tools = group.iloc[0]["测量工具(测量方法)"]
            current_script_name = name
            current_measurement_name = group.iloc[0]["测量项名称"]
            model_name = group.iloc[0]["模式"]
            tool_switch_method = group.iloc[0]["工具切换方法"]
            side = group.iloc[0]["Side"]
            phase = group.iloc[0]["Phase"]
            position = group.iloc[0]["Position"]
            script_no = str(group.iloc[0]["脚本编号"])
            orig_order = group.iloc[0]["原始顺序"]  # 2. 获取原始顺序
            partment = group.iloc[0]["科室"]

            # 获取是否自动化的值
            is_auto = "N" if group.iloc[0].get("是否自动化") == "N" else "Y"

            # 创建当前结果列表,要做单位转换
            current_results = [
                (
                    row["测量结果(英)"] + "{英}",
                    row["测量结果(中)"] + "{中}",
                    process_units(row["默认单位"]) if pd.notna(row["默认单位"]) else ""
                )
                for _, row in group.iterrows()
                if pd.notna(row["测量结果(英)"]) and pd.notna(row["测量结果(中)"])
            ]

            # 添加测试用例
            add_test_case(
                current_script_name,
                current_measurement_name,
                current_results,
                current_meas_tools,
                script_no,
                model_name,
                test_cases,
                tool_switch_method,
                side,
                phase,
                position,
                partment,
                orig_order,  # 3. 传递原始顺序
                is_auto,  # 新增参数
            )
            # script_number += 1  # 更新脚本编号

        # 将测试用例转换为DataFrame并写入新的Excel文件
        # 4. 排序并去掉原始顺序列
        test_cases_df = pd.DataFrame(test_cases)
        test_cases_df = test_cases_df.sort_values("原始顺序")
        test_cases_df = test_cases_df.drop(columns=["原始顺序"])
        try:
            test_cases_df.to_excel(output_file, index=False)
        except Exception as e:
            print(f"Error writing to the Excel file: {e}")


# 修改measurement_id_library函数，支持输入文件和输出文件夹参数
def measurement_id_library(input_file, output_dir):
    df = pd.read_excel(input_file)
    for index, row in df.iterrows():
        automation_id = row["自动化发送ID"]
        measurement_name = row["测量项名称"]
        if pd.notna(automation_id):
            new_row = {
                "Loop": 1,
                "Time_dif": 1,
                "Action_type": "Normal",
                "Button_ID": automation_id,
                "Parameter1": 0,
                "Parameter2": 0,
                "Parameter3": 0,
                "Parameter4": None,
                "Parameter5": None,
                "Tag": None,
                "Set_method": None,
                "Probe_condition": None,
                "Exam_condition": None,
                "Method": None,
                "Parameter": None,
                "Expect": None,
                "Result": None,
                "Test_result": None,
                "Compare_rect": None,
                "Threshold": None,
                "Remark": measurement_name,
            }
            new_df = pd.DataFrame([new_row])
            output_file = os.path.join(output_dir, f"{measurement_name}.xlsx")
            new_df.to_excel(output_file, index=False)


def extract_ids(element, prefix=""):
    ids = []
    if element.tag == "Output":  # 跳过Output标签
        return ids

    element_id = element.get("id")
    if element_id:
        current_prefix = f"{prefix}:{element_id}" if prefix else element_id
        # ids.append(current_prefix)
    else:
        current_prefix = prefix

    if element.tag == "MenuItem":
        ids.append(current_prefix)
    else:
        for child in element:
            ids.extend(extract_ids(child, current_prefix))

    return ids


# 修改measurement_xml_to_excel函数，支持输入输出参数
# ...前面代码不变...


def measurement_xml_to_excel(xml_file, output_file):
    with open(xml_file, "r", encoding="utf-8") as file:
        content = file.read()
    parser = etree.XMLParser(recover=True, remove_comments=True)
    try:
        root = etree.fromstring(content.encode(),parser=parser)
    except etree.ParseError as e:
        print(e)
        return
        # lines = file.readlines()
        # if lines[0].strip().startswith("<!--"):
        #     lines = lines[1:]
        # content = "".join(lines)
        # content = content.replace("-", "")
    # root = ET.fromstring(content)
    ids = extract_ids(root)
    df = pd.DataFrame(ids, columns=["Id_Path"])
    df.to_excel(output_file, index=False)


# 直接放在文件顶层，不要嵌套
def measurement_xml_outputID_check(xml_file, output_file):
    with open(xml_file, "r", encoding="utf-8") as file:
        lines = file.readlines()
    if lines and lines[0].strip().startswith("<!--"):
        lines = lines[1:]
    xml_content = "".join(lines)
    root = ET.fromstring(xml_content)

    data = []

    def parse_element(element, path=[]):
        if element.tag == "Output" and element.attrib.get("visible") == "1":
            row = path + [element.attrib["id"], element.attrib.get("visible")]
            data.append(row)
        else:
            for child in element:
                parse_element(child, path + [element.attrib.get("id", "")])

    for preset in root:
        parse_element(preset)

    max_depth = max(len(row) for row in data) if data else 0
    columns = ["Menu id " + str(i) for i in range(max_depth - 2)] + [
        "Output id",
        "visible",
    ]

    df = pd.DataFrame(data, columns=columns)
    df.to_excel(output_file, index=False)

    if "Menu id 6" in df.columns:
        df = pd.read_excel(output_file)
        df.loc[df["visible"].isnull(), ["Menu id 6", "Output id", "visible"]] = df.loc[
            df["visible"].isnull(), ["Menu id 6", "Output id", "visible"]
        ].shift(axis=1, fill_value="")
        df.to_excel(output_file, index=False)


def build_nested_folder(folder_path):
    # 定义文件夹A的路径
    # folder_path = 'E:\\autotest\\app_auto_to_script_2025-08-08\\脚本库\\妇科测量项-20250826'

    # 遍历文件夹A中的所有文件
    for filename in os.listdir(folder_path):
        # 判断是否为Excel文件
        if filename.lower().endswith(('.xlsx', '.xls')):        
            parts = re.findall(r'\{(.*?)\}', filename)

            if parts:
                dest_dir = os.path.join(folder_path, *parts)
                os.makedirs(dest_dir, exist_ok=True)
                
                # 移动文件到对应的子文件夹中
                old_file_path = os.path.join(folder_path, filename)
                new_file_path = os.path.join(dest_dir, filename)
                shutil.move(old_file_path, new_file_path)
            else:
                print(f"Filename {filename} does not contain '{{}}'. Skipping.")
        else:
            print(f"File {filename} is not an Excel file. Skipping.")