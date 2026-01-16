"""
ROC面板测量-按键响应测试用例生成工具
根据Excel数据自动生成自动化测试用例和功能测试用例
最后更新: 2024-08-30 14:59:50
"""

import glob
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd


# ==================== 核心函数 ====================
def clean_expect_result(result_text, state_code):
    """清理预期结果文本,移除状态码和特殊字符"""
    cleaned = str(result_text)
    if state_code:
        cleaned = cleaned.replace(state_code, "")
    return cleaned.replace("[", "").replace("]", "").replace("'", "")


def get_state_info(cell_value):
    """从单元格值中提取状态转换信息"""
    # 状态转换配置: {状态码: (图像区变化描述, 按键区变化描述)}
    STATE_TRANSITIONS = {
        "S-S": ("无变化", "无变化"),
        "F-S": ("有变化", "无变化"),
        "S-F": ("无变化", "有变化"),
        "F-F": ("有变化", "有变化"),
    }
    
    for state_code, (image_change, button_change) in STATE_TRANSITIONS.items():
        if state_code in str(cell_value):
            return state_code, image_change, button_change
    return None, "无变化", "无变化"


def build_test_steps(
    preset_condition, button_id, image_change, button_change, include_automation_tags
):
    """构建测试步骤"""
    if include_automation_tags:
        return (
            f"1、{preset_condition},[自动化-截屏1];\n"
            f"2、点击[{button_id}]功能切换,检查界面显示;\n"
            f"3、[自动化-截屏2],[自动化-图像区{image_change}]，[自动化-触摸屏按键区{button_change}]。"
        )
    else:
        return f"1、{preset_condition};\n2、点击[{button_id}]功能切换,检查界面显示;"


def generate_test_case_row(row_data, button_index, button_id, include_automation_tags, button_column_start, button_column_end):
    """生成单个测试用例行数据"""
    EXCEL_HEADER = [
        "用例编号",
        "一级模块",
        "二级模块",
        "三级模块",
        "四级模块",
        "用例名称",
        "关键字",
        "用例等级",
        "执行方式",
        "预置条件",
        "操作步骤",
        "期望结果",
        "对应需求",
        "对应BUG",
        "自动化脚本名称",
    ]
    
    preset_name = row_data["用例标题"]
    preset_condition = row_data["预置条件"]
    script_base_name = row_data["脚本名称"]
    cell_value = row_data.iloc[button_index]

    # 解析状态信息
    state_code, image_change, button_change = get_state_info(cell_value)

    # 构建用例名称
    case_name = f"{preset_name},点击{button_id}"

    # 构建操作步骤
    steps = build_test_steps(
        preset_condition,
        button_id,
        image_change,
        button_change,
        include_automation_tags,
    )

    # 构建预期结果
    expect_result = "1、" + clean_expect_result(cell_value, state_code)

    # 生成脚本名称(仅保留button_id中的英文和数字字符,去掉中文)
    button_id_suffix = "".join(
        char for char in str(button_id) if char.isalnum() and ord(char) < 128
    )
    script_name = f"{script_base_name}_{button_id_suffix}"

    return [
        "",
        "",
        "",
        "",
        "",
        case_name,
        "半自动",
        "2",
        "自动",
        "",
        steps,
        expect_result,
        "",
        "",
        script_name,
    ]


def generate_test_cases_for_row(df, row_index, include_automation_tags, button_column_start, button_column_end):
    """为单行数据生成所有测试用例"""
    EXCEL_HEADER = [
        "用例编号",
        "一级模块",
        "二级模块",
        "三级模块",
        "四级模块",
        "用例名称",
        "关键字",
        "用例等级",
        "执行方式",
        "预置条件",
        "操作步骤",
        "期望结果",
        "对应需求",
        "对应BUG",
        "自动化脚本名称",
    ]
    
    test_cases = pd.DataFrame([EXCEL_HEADER])
    row_data = df.iloc[row_index]

    for col_index in range(button_column_start, button_column_end):
        button_id = df.iloc[0, col_index]  # 第一行是按键ID
        test_case_row = generate_test_case_row(
            row_data, col_index, button_id, include_automation_tags, button_column_start, button_column_end
        )
        test_cases = pd.concat(
            [test_cases, pd.DataFrame([test_case_row])], ignore_index=True
        )

    return test_cases


def save_test_cases(test_cases_df, output_dir, script_name):
    """保存测试用例到Excel文件"""
    output_path = output_dir + script_name
    test_cases_df.to_excel(output_path, header=None, index=False)


def generate_all_test_cases(df, output_dir, include_automation_tags, case_type_name, button_column_start, button_column_end, progress_callback=None):
    """生成所有测试用例"""
    total_rows = len(df)

    for row_index in range(total_rows):
        preset_name = df["用例标题"].iloc[row_index]
        script_name = f"{preset_name}.xlsx"

        # 生成该行的所有测试用例
        test_cases = generate_test_cases_for_row(df, row_index, include_automation_tags, button_column_start, button_column_end)

        # 保存到文件
        save_test_cases(test_cases, output_dir, script_name)

        if progress_callback:
            progress_callback(f"{case_type_name}脚本已完成第{row_index + 1}份(总{total_rows}份)")


def cleanup_template_files(output_dir_automated, output_dir_functional):
    """删除两个输出目录中的'用例标题.xlsx'文件"""
    template_filename = "用例标题.xlsx"
    deleted_count = 0

    for output_dir in [output_dir_automated, output_dir_functional]:
        file_path = os.path.join(output_dir, template_filename)
        if os.path.exists(file_path):
            try:
                os.remove(file_path)
                print(f"已删除: {file_path}")
                deleted_count += 1
            except Exception as e:
                print(f"删除文件失败 {file_path}: {e}")

    if deleted_count == 0:
        print(f"未找到需要删除的'{template_filename}'文件")


def merge_excel_files(directory):
    """合并指定目录下的所有Excel文件为一个文件"""
    # 获取目录名作为输出文件名
    folder_name = os.path.basename(os.path.normpath(directory))
    output_file = os.path.join(directory, f"{folder_name}.xlsx")

    # 查找所有Excel文件
    excel_files = glob.glob(os.path.join(directory, "*.xlsx"))

    # 排除已存在的合并文件
    excel_files = [f for f in excel_files if f != output_file]

    if not excel_files:
        print(f"目录 {directory} 中没有找到Excel文件")
        return

    print(f"找到 {len(excel_files)} 个Excel文件，开始合并...")

    # 读取并合并所有Excel文件
    merged_data = pd.DataFrame()

    for idx, file_path in enumerate(sorted(excel_files), 1):
        try:
            df = pd.read_excel(file_path, header=None)

            # 第一个文件保留表头，后续文件跳过第一行（表头）
            if idx == 1:
                merged_data = df
            else:
                merged_data = pd.concat([merged_data, df.iloc[1:]], ignore_index=True)

            print(f"  [{idx}/{len(excel_files)}] 已合并: {os.path.basename(file_path)}")
        except Exception as e:
            print(f"  读取文件失败 {file_path}: {e}")

    # 保存合并后的文件
    try:
        merged_data.to_excel(output_file, header=None, index=False)
        print(f"✓ 合并完成: {output_file}")
        print(f"  总行数: {len(merged_data)}")
    except Exception as e:
        print(f"✗ 保存合并文件失败: {e}")


def process_test_cases(input_file, input_sheet, output_dir_automated, output_dir_functional, 
                      button_column_start, button_column_end, progress_callback=None):
    """处理测试用例的主函数"""
    try:
        if progress_callback:
            progress_callback("开始读取Excel文件...")
        
        df = pd.read_excel(input_file, input_sheet, dtype=str)

        if progress_callback:
            progress_callback(f"共读取 {len(df)} 行数据")

        # 生成自动化测试用例(包含自动化标签)
        if progress_callback:
            progress_callback("生成自动化测试用例...")
        generate_all_test_cases(
            df, output_dir_automated, include_automation_tags=True, 
            case_type_name="自动化", button_column_start=button_column_start, 
            button_column_end=button_column_end, progress_callback=progress_callback
        )

        # 生成功能测试用例(不包含自动化标签)
        if progress_callback:
            progress_callback("生成功能测试用例...")
        generate_all_test_cases(
            df, output_dir_functional, include_automation_tags=False, 
            case_type_name="功能", button_column_start=button_column_start, 
            button_column_end=button_column_end, progress_callback=progress_callback
        )

        if progress_callback:
            progress_callback("所有测试用例生成完成!")

        # 清理模板文件
        if progress_callback:
            progress_callback("清理临时文件...")
        cleanup_template_files(output_dir_automated, output_dir_functional)

        # 合并Excel文件
        if progress_callback:
            progress_callback("合并自动化测试用例...")
        merge_excel_files(output_dir_automated)

        if progress_callback:
            progress_callback("合并功能测试用例...")
        merge_excel_files(output_dir_functional)

        if progress_callback:
            progress_callback("所有操作已完成!")

        return True
    except Exception as e:
        if progress_callback:
            progress_callback(f"处理过程中出现错误: {str(e)}")
        return False


# ==================== GUI界面 ====================
def setup_frame8(frame, root):
    """设置frame8的GUI界面"""
    
    # 变量存储
    input_file_var = tk.StringVar()
    input_sheet_var = tk.StringVar(value="最小单元_纯数据")
    output_dir_automated_var = tk.StringVar()
    output_dir_functional_var = tk.StringVar()
    button_column_start_var = tk.StringVar(value="12")
    button_column_end_var = tk.StringVar(value="43")
    
    # 进度显示
    progress_text = tk.Text(frame, height=10, width=60)
    progress_text.pack(pady=10)
    
    def update_progress(message):
        """更新进度显示"""
        progress_text.insert(tk.END, message + "\n")
        progress_text.see(tk.END)
        frame.update_idletasks()
    
    def select_input_file():
        """选择输入文件"""
        filename = filedialog.askopenfilename(
            title="选择输入Excel文件", filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filename:
            input_file_var.set(filename)
    
    def select_output_dir_automated():
        """选择自动化输出文件夹"""
        dirname = filedialog.askdirectory(title="选择自动化用例输出文件夹")
        if dirname:
            output_dir_automated_var.set(dirname)
    
    def select_output_dir_functional():
        """选择功能输出文件夹"""
        dirname = filedialog.askdirectory(title="选择功能用例输出文件夹")
        if dirname:
            output_dir_functional_var.set(dirname)
    
    def run_processing():
        """运行处理函数"""
        # 获取输入值
        input_file = input_file_var.get()
        input_sheet = input_sheet_var.get()
        output_dir_automated = output_dir_automated_var.get()
        output_dir_functional = output_dir_functional_var.get()
        
        try:
            button_column_start = int(button_column_start_var.get())
            button_column_end = int(button_column_end_var.get())
        except ValueError:
            messagebox.showerror("错误", "按键列范围必须是数字")
            return
        
        # 验证必填项
        if not input_file:
            messagebox.showwarning("提示", "请先选择输入文件")
            return
        if not output_dir_automated:
            messagebox.showwarning("提示", "请先选择自动化用例输出文件夹")
            return
        if not output_dir_functional:
            messagebox.showwarning("提示", "请先选择功能用例输出文件夹")
            return
        
        # 清空进度显示
        progress_text.delete(1.0, tk.END)
        
        # 创建输出目录（如果不存在）
        os.makedirs(output_dir_automated, exist_ok=True)
        os.makedirs(output_dir_functional, exist_ok=True)
        
        # 运行处理
        success = process_test_cases(
            input_file, input_sheet, output_dir_automated, output_dir_functional,
            button_column_start, button_column_end, update_progress
        )
        
        if success:
            messagebox.showinfo("完成", "测试用例生成完成！")
        else:
            messagebox.showerror("错误", "处理过程中出现错误，请查看进度信息")
    
    # 创建输入区域框架
    input_frame = ttk.LabelFrame(frame, text="输入设置", padding=10)
    input_frame.pack(fill="x", padx=10, pady=5)
    
    # 输入文件选择
    ttk.Label(input_frame, text="输入Excel文件:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
    ttk.Entry(input_frame, textvariable=input_file_var, width=50).grid(row=0, column=1, padx=5, pady=5)
    ttk.Button(input_frame, text="选择...", command=select_input_file).grid(row=0, column=2, padx=5, pady=5)
    
    # 输入Sheet名称
    ttk.Label(input_frame, text="输入Sheet名称:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
    ttk.Entry(input_frame, textvariable=input_sheet_var, width=50).grid(row=1, column=1, padx=5, pady=5)
    
    # 创建输出区域框架
    output_frame = ttk.LabelFrame(frame, text="输出设置", padding=10)
    output_frame.pack(fill="x", padx=10, pady=5)
    
    # 自动化用例输出文件夹
    ttk.Label(output_frame, text="自动化用例输出文件夹:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
    ttk.Entry(output_frame, textvariable=output_dir_automated_var, width=50).grid(row=0, column=1, padx=5, pady=5)
    ttk.Button(output_frame, text="选择...", command=select_output_dir_automated).grid(row=0, column=2, padx=5, pady=5)
    
    # 功能用例输出文件夹
    ttk.Label(output_frame, text="功能用例输出文件夹:").grid(row=1, column=0, padx=5, pady=5, sticky="e")
    ttk.Entry(output_frame, textvariable=output_dir_functional_var, width=50).grid(row=1, column=1, padx=5, pady=5)
    ttk.Button(output_frame, text="选择...", command=select_output_dir_functional).grid(row=1, column=2, padx=5, pady=5)
    
    # 创建高级设置框架
    advanced_frame = ttk.LabelFrame(frame, text="高级设置", padding=10)
    advanced_frame.pack(fill="x", padx=10, pady=5)
    
    # 按键列范围设置
    ttk.Label(advanced_frame, text="按键列开始位置:").grid(row=0, column=0, padx=5, pady=5, sticky="e")
    ttk.Entry(advanced_frame, textvariable=button_column_start_var, width=10).grid(row=0, column=1, padx=5, pady=5, sticky="w")
    
    ttk.Label(advanced_frame, text="按键列结束位置:").grid(row=0, column=2, padx=5, pady=5, sticky="e")
    ttk.Entry(advanced_frame, textvariable=button_column_end_var, width=10).grid(row=0, column=3, padx=5, pady=5, sticky="w")
    
    # 运行按钮
    ttk.Button(frame, text="开始生成测试用例", command=run_processing).pack(pady=20)
    
    # 添加说明文本
    info_text = """
使用说明：
1. 选择输入Excel文件和数据表
2. 设置自动化用例和功能用例的输出文件夹
3. 可选：调整按键列范围（默认12-43）
4. 点击"开始生成测试用例"按钮
5. 程序将自动生成自动化测试用例和功能测试用例，并合并Excel文件
    """
    info_label = ttk.Label(frame, text=info_text, foreground="gray")
    info_label.pack(pady=5)


# 如果直接运行此文件，提供命令行接口（保持向后兼容）
def main():
    """命令行主函数（向后兼容）"""
    print("开始读取Excel文件...")
    df = pd.read_excel(r"D:/meas_to_button/220 测量-按键响应功能用例-2024-09-13.xlsx", "最小单元_纯数据", dtype=str)

    print(f"\n共读取 {len(df)} 行数据")

    # 生成自动化测试用例(包含自动化标签)
    print("\n生成自动化测试用例...")
    generate_all_test_cases(
        df, r"D:/meas_to_button/220 自动化用例-测量/", include_automation_tags=True, case_type_name="自动化", 
        button_column_start=12, button_column_end=43
    )

    # 生成功能测试用例(不包含自动化标签)
    print("\n生成功能测试用例...")
    generate_all_test_cases(
        df, r"D:/meas_to_button/220 功能用例-测量/", include_automation_tags=False, case_type_name="功能", 
        button_column_start=12, button_column_end=43
    )

    print("\n所有测试用例生成完成!")

    # 清理模板文件
    print("\n清理临时文件...")
    cleanup_template_files(r"D:/meas_to_button/220 自动化用例-测量/", r"D:/meas_to_button/220 功能用例-测量/")

    # 合并Excel文件
    print("\n合并自动化测试用例...")
    merge_excel_files(r"D:/meas_to_button/220 自动化用例-测量/")

    print("\n合并功能测试用例...")
    merge_excel_files(r"D:/meas_to_button/220 功能用例-测量/")

    print("\n所有操作已完成!")


if __name__ == "__main__":
    main()
