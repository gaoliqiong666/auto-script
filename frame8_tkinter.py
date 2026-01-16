"""
ROC面板测量-按键响应测试用例生成工具 (GUI版本)
根据Excel数据自动生成自动化测试用例和功能测试用例
基于tkinter框架的图形界面版本
最后更新: 2024-08-30 14:59:50
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import glob
import os
import threading
import pandas as pd


class ROCToolGUI:
    """ROC面板测量工具GUI主类"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("ROC面板测量-按键响应测试用例生成工具")
        self.root.geometry("800x700")
        self.root.resizable(True, True)
        
        # 配置变量
        self.input_file = tk.StringVar(value="")
        self.input_sheet = tk.StringVar(value="最小单元_纯数据")
        self.output_dir_automated = tk.StringVar(value="")
        self.output_dir_functional = tk.StringVar(value="")
        self.button_col_start = tk.IntVar(value=12)
        self.button_col_end = tk.IntVar(value=43)
        
        # 状态转换配置
        self.state_transitions = {
            "S-S": ("无变化", "无变化"),
            "F-S": ("有变化", "无变化"),
            "S-F": ("无变化", "有变化"),
            "F-F": ("有变化", "有变化"),
        }
        
        self.excel_header = [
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
        
        self.setup_ui()
        
    def setup_ui(self):
        """设置用户界面"""
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        row = 0
        
        # 标题
        title_label = ttk.Label(main_frame, text="ROC面板测量-按键响应测试用例生成工具", 
                               font=("Arial", 14, "bold"))
        title_label.grid(row=row, column=0, columnspan=3, pady=(0, 20))
        row += 1
        
        # 输入文件选择区域
        ttk.Label(main_frame, text="输入Excel文件:", font=("Arial", 10, "bold")).grid(
            row=row, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.input_file, width=50).grid(
            row=row, column=1, sticky=(tk.W, tk.E), padx=(10, 5), pady=5)
        ttk.Button(main_frame, text="浏览", command=self.select_input_file).grid(
            row=row, column=2, padx=(5, 0), pady=5)
        row += 1
        
        # 工作表名称
        ttk.Label(main_frame, text="工作表名称:").grid(
            row=row, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.input_sheet, width=50).grid(
            row=row, column=1, sticky=(tk.W, tk.E), padx=(10, 0), pady=5)
        row += 1
        
        # 自动化用例输出目录
        ttk.Label(main_frame, text="自动化用例输出目录:", font=("Arial", 10, "bold")).grid(
            row=row, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.output_dir_automated, width=50).grid(
            row=row, column=1, sticky=(tk.W, tk.E), padx=(10, 5), pady=5)
        ttk.Button(main_frame, text="浏览", command=self.select_output_dir_automated).grid(
            row=row, column=2, padx=(5, 0), pady=5)
        row += 1
        
        # 功能用例输出目录
        ttk.Label(main_frame, text="功能用例输出目录:", font=("Arial", 10, "bold")).grid(
            row=row, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.output_dir_functional, width=50).grid(
            row=row, column=1, sticky=(tk.W, tk.E), padx=(10, 5), pady=5)
        ttk.Button(main_frame, text="浏览", command=self.select_output_dir_functional).grid(
            row=row, column=2, padx=(5, 0), pady=5)
        row += 1
        
        # 按键列范围设置
        ttk.Label(main_frame, text="按键数据列范围:", font=("Arial", 10, "bold")).grid(
            row=row, column=0, sticky=tk.W, pady=5)
        
        range_frame = ttk.Frame(main_frame)
        range_frame.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=(10, 0), pady=5)
        
        ttk.Label(range_frame, text="开始列:").pack(side=tk.LEFT)
        ttk.Entry(range_frame, textvariable=self.button_col_start, width=5).pack(side=tk.LEFT, padx=(5, 15))
        ttk.Label(range_frame, text="结束列:").pack(side=tk.LEFT)
        ttk.Entry(range_frame, textvariable=self.button_col_end, width=5).pack(side=tk.LEFT, padx=(5, 0))
        row += 1
        
        # 分割线
        ttk.Separator(main_frame, orient='horizontal').grid(
            row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=20)
        row += 1
        
        # 执行按钮
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=row, column=0, columnspan=3, pady=10)
        
        self.start_button = ttk.Button(button_frame, text="开始生成测试用例", 
                                      command=self.start_generation, style="Accent.TButton")
        self.start_button.pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(button_frame, text="重置配置", command=self.reset_config).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="退出", command=self.root.quit).pack(side=tk.LEFT)
        row += 1
        
        # 进度显示
        ttk.Label(main_frame, text="处理进度:", font=("Arial", 10, "bold")).grid(
            row=row, column=0, sticky=tk.W, pady=(20, 5))
        
        self.progress_var = tk.StringVar(value="就绪")
        ttk.Label(main_frame, textvariable=self.progress_var).grid(
            row=row, column=1, sticky=tk.W, padx=(10, 0), pady=(20, 5))
        
        self.progress_bar = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress_bar.grid(row=row, column=2, sticky=(tk.W, tk.E), padx=(10, 0), pady=(20, 5))
        row += 1
        
        # 日志输出区域
        ttk.Label(main_frame, text="处理日志:", font=("Arial", 10, "bold")).grid(
            row=row, column=0, sticky=tk.W, pady=10)
        
        self.log_text = scrolledtext.ScrolledText(main_frame, height=15, width=80)
        self.log_text.grid(row=row+1, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        
        # 配置网格权重
        main_frame.rowconfigure(row+1, weight=1)
        
    def log_message(self, message):
        """添加日志消息"""
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
        
    def select_input_file(self):
        """选择输入Excel文件"""
        filename = filedialog.askopenfilename(
            title="选择输入Excel文件",
            filetypes=[("Excel files", "*.xlsx"), ("Excel files", "*.xls"), ("All files", "*.*")]
        )
        if filename:
            self.input_file.set(filename)
            
    def select_output_dir_automated(self):
        """选择自动化用例输出目录"""
        directory = filedialog.askdirectory(title="选择自动化用例输出目录")
        if directory:
            self.output_dir_automated.set(directory)
            
    def select_output_dir_functional(self):
        """选择功能用例输出目录"""
        directory = filedialog.askdirectory(title="选择功能用例输出目录")
        if directory:
            self.output_dir_functional.set(directory)
            
    def reset_config(self):
        """重置配置"""
        self.input_file.set("")
        self.input_sheet.set("最小单元_纯数据")
        self.output_dir_automated.set("")
        self.output_dir_functional.set("")
        self.button_col_start.set(12)
        self.button_col_end.set(43)
        self.log_text.delete(1.0, tk.END)
        self.progress_var.set("就绪")
        
    def start_generation(self):
        """开始生成测试用例"""
        # 验证输入
        if not self.input_file.get():
            messagebox.showerror("错误", "请选择输入Excel文件")
            return
            
        if not self.output_dir_automated.get():
            messagebox.showerror("错误", "请选择自动化用例输出目录")
            return
            
        if not self.output_dir_functional.get():
            messagebox.showerror("错误", "请选择功能用例输出目录")
            return
            
        if self.button_col_start.get() >= self.button_col_end.get():
            messagebox.showerror("错误", "开始列必须小于结束列")
            return
            
        # 创建输出目录
        os.makedirs(self.output_dir_automated.get(), exist_ok=True)
        os.makedirs(self.output_dir_functional.get(), exist_ok=True)
        
        # 禁用开始按钮，启动进度条
        self.start_button.config(state='disabled')
        self.progress_bar.start()
        self.progress_var.set("开始处理...")
        
        # 在新线程中运行生成任务
        thread = threading.Thread(target=self.generate_test_cases)
        thread.daemon = True
        thread.start()
        
    def generate_test_cases(self):
        """生成测试用例的主函数"""
        try:
            self.log_message("开始读取Excel文件...")
            df = pd.read_excel(self.input_file.get(), self.input_sheet.get(), dtype=str)
            
            self.log_message(f"共读取 {len(df)} 行数据")
            
            # 生成自动化测试用例(包含自动化标签)
            self.log_message("\n生成自动化测试用例...")
            self.generate_all_test_cases(
                df, self.output_dir_automated.get(), include_automation_tags=True, case_type_name="自动化"
            )
            
            # 生成功能测试用例(不包含自动化标签)
            self.log_message("\n生成功能测试用例...")
            self.generate_all_test_cases(
                df, self.output_dir_functional.get(), include_automation_tags=False, case_type_name="功能"
            )
            
            self.log_message("\n所有测试用例生成完成!")
            
            # 清理模板文件
            self.log_message("\n清理临时文件...")
            self.cleanup_template_files()
            
            # 合并Excel文件
            self.log_message("\n合并自动化测试用例...")
            self.merge_excel_files(self.output_dir_automated.get())
            
            self.log_message("\n合并功能测试用例...")
            self.merge_excel_files(self.output_dir_functional.get())
            
            self.log_message("\n所有操作已完成!")
            self.progress_var.set("处理完成")
            messagebox.showinfo("完成", "测试用例生成完成!")
            
        except Exception as e:
            error_msg = f"处理过程中出现错误: {str(e)}"
            self.log_message(f"✗ {error_msg}")
            self.progress_var.set("处理失败")
            messagebox.showerror("错误", error_msg)
        finally:
            # 重新启用按钮，停止进度条
            self.start_button.config(state='normal')
            self.progress_bar.stop()
            
    def clean_expect_result(self, result_text, state_code):
        """清理预期结果文本,移除状态码和特殊字符"""
        cleaned = str(result_text)
        if state_code:
            cleaned = cleaned.replace(state_code, "")
        return cleaned.replace("[", "").replace("]", "").replace("'", "")

    def get_state_info(self, cell_value):
        """从单元格值中提取状态转换信息"""
        for state_code, (image_change, button_change) in self.state_transitions.items():
            if state_code in str(cell_value):
                return state_code, image_change, button_change
        return None, "无变化", "无变化"

    def build_test_steps(self, preset_condition, button_id, image_change, button_change, include_automation_tags):
        """构建测试步骤"""
        if include_automation_tags:
            return (
                f"1、{preset_condition},[自动化-截屏1];\n"
                f"2、点击[{button_id}]功能切换,检查界面显示;\n"
                f"3、[自动化-截屏2],[自动化-图像区{image_change}]，[自动化-触摸屏按键区{button_change}]。"
            )
        else:
            return f"1、{preset_condition};\n2、点击[{button_id}]功能切换,检查界面显示;"

    def generate_test_case_row(self, row_data, button_index, button_id, include_automation_tags):
        """生成单个测试用例行数据"""
        preset_name = row_data["用例标题"]
        preset_condition = row_data["预置条件"]
        script_base_name = row_data["脚本名称"]
        cell_value = row_data.iloc[button_index]

        # 解析状态信息
        state_code, image_change, button_change = self.get_state_info(cell_value)

        # 构建用例名称
        case_name = f"{preset_name},点击{button_id}"

        # 构建操作步骤
        steps = self.build_test_steps(
            preset_condition,
            button_id,
            image_change,
            button_change,
            include_automation_tags,
        )

        # 构建预期结果
        expect_result = "1、" + self.clean_expect_result(cell_value, state_code)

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

    def generate_test_cases_for_row(self, df, row_index, include_automation_tags):
        """为单行数据生成所有测试用例"""
        test_cases = pd.DataFrame([self.excel_header])
        row_data = df.iloc[row_index]

        for col_index in range(self.button_col_start.get(), self.button_col_end.get()):
            button_id = df.iloc[0, col_index]  # 第一行是按键ID
            test_case_row = self.generate_test_case_row(
                row_data, col_index, button_id, include_automation_tags
            )
            test_cases = pd.concat(
                [test_cases, pd.DataFrame([test_case_row])], ignore_index=True
            )

        return test_cases

    def save_test_cases(self, test_cases_df, output_dir, script_name):
        """保存测试用例到Excel文件"""
        output_path = os.path.join(output_dir, script_name)
        test_cases_df.to_excel(output_path, header=None, index=False)

    def generate_all_test_cases(self, df, output_dir, include_automation_tags, case_type_name):
        """生成所有测试用例"""
        total_rows = len(df)
        self.progress_var.set(f"正在生成{case_type_name}测试用例...")

        for row_index in range(total_rows):
            preset_name = df["用例标题"].iloc[row_index]
            script_name = f"{preset_name}.xlsx"

            # 生成该行的所有测试用例
            test_cases = self.generate_test_cases_for_row(df, row_index, include_automation_tags)

            # 保存到文件
            self.save_test_cases(test_cases, output_dir, script_name)

            self.log_message(f"{case_type_name}脚本已完成第{row_index + 1}份(总{total_rows}份)")
            
            # 更新进度
            progress_percent = int((row_index + 1) / total_rows * 100)
            self.progress_var.set(f"正在生成{case_type_name}测试用例... {progress_percent}%")

    def cleanup_template_files(self):
        """删除两个输出目录中的'用例标题.xlsx'文件"""
        template_filename = "用例标题.xlsx"
        deleted_count = 0

        for output_dir in [self.output_dir_automated.get(), self.output_dir_functional.get()]:
            file_path = os.path.join(output_dir, template_filename)
            if os.path.exists(file_path):
                try:
                    os.remove(file_path)
                    self.log_message(f"已删除: {file_path}")
                    deleted_count += 1
                except Exception as e:
                    self.log_message(f"删除文件失败 {file_path}: {e}")

        if deleted_count == 0:
            self.log_message(f"未找到需要删除的'{template_filename}'文件")

    def merge_excel_files(self, directory):
        """合并指定目录下的所有Excel文件为一个文件"""
        # 获取目录名作为输出文件名
        folder_name = os.path.basename(os.path.normpath(directory))
        output_file = os.path.join(directory, f"{folder_name}.xlsx")

        # 查找所有Excel文件
        excel_files = glob.glob(os.path.join(directory, "*.xlsx"))

        # 排除已存在的合并文件
        excel_files = [f for f in excel_files if f != output_file]

        if not excel_files:
            self.log_message(f"目录 {directory} 中没有找到Excel文件")
            return

        self.log_message(f"找到 {len(excel_files)} 个Excel文件，开始合并...")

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

                self.log_message(f"  [{idx}/{len(excel_files)}] 已合并: {os.path.basename(file_path)}")
            except Exception as e:
                self.log_message(f"  读取文件失败 {file_path}: {e}")

        # 保存合并后的文件
        try:
            merged_data.to_excel(output_file, header=None, index=False)
            self.log_message(f"✓ 合并完成: {output_file}")
            self.log_message(f"  总行数: {len(merged_data)}")
        except Exception as e:
            self.log_message(f"✗ 保存合并文件失败: {e}")


def main():
    """主函数"""
    root = tk.Tk()
    app = ROCToolGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()