import paramiko
import tkinter as tk
import os
from datetime import datetime
import time
import pandas as pd
import re
from tkinter import ttk
import cv2
import threading

import json
CONFIG_FILE = "config.json"





class App:


    def __init__(self, frame, root):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_columnconfigure(1, weight=1)
        frame.grid_columnconfigure(2, weight=1)

        self.root = root
        self.ssh = None
        self.channel = None
        self.fetching = False
        self.temp_files = []


        
        # 第一个功能区
        func1_frame = ttk.LabelFrame(frame, text="功能1:设置信息")
        func1_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=10)
        
        # SSH连接信息输入框
        ttk.Label(func1_frame, text="请输入SSH连接信息输入框:",foreground='red').grid(row=1, column=0, sticky=tk.W)
        
        self.ssh_host_entry = tk.Entry(func1_frame)
        self.ssh_host_entry.grid(row=2, column=0)
        self.ssh_host_entry.insert(0, '10.0.15.75')

        self.ssh_port_entry = tk.Entry(func1_frame)
        self.ssh_port_entry.grid(row=2, column=1)
        self.ssh_port_entry.insert(0, '22')

        self.ssh_user_entry = tk.Entry(func1_frame)
        self.ssh_user_entry.grid(row=3, column=0)
        self.ssh_user_entry.insert(0, 'krinwave')

        self.ssh_password_entry = tk.Entry(func1_frame)
        self.ssh_password_entry.grid(row=3, column=1)
        self.ssh_password_entry.insert(0, '123456')

        # self.connect_button = tk.Button(frame, text="连接SSH", command=self.ensure_ssh_connection)
        # self.connect_button.grid(row=2, column=2, columnspan=2)
        


        ttk.Label(func1_frame, text="请输入Linux日志地址:",foreground='red').grid(row=4, column=0, sticky=tk.W)
        # self.log_path_entry = tk.Entry(func1_frame, width=70)
        # self.log_path_entry.grid(row=5, column=0)

        config = self.load_config()
        log_path = config.get("log_path", "/home/ubuntu/test/Doppler-1.0.0-Linux/log/Peripheral/Record_Kbd_Mouse.txt")
        self.log_path_entry = tk.Entry(func1_frame, width=70)
        self.log_path_entry.grid(row=5, column=0)
        self.log_path_entry.insert(0, log_path)
        # self.log_path_entry.insert(0, '/home/ubuntu/test/Doppler-1.0.0-Linux/log/Peripheral/Record_Kbd_Mouse.txt')
        self.log_path_entry.bind('<FocusOut>', lambda e: self.on_log_path_change())
        
        self.start_button = tk.Button(func1_frame, text="开始录制", command=self.start)
        self.start_button.grid(row=5, column=1)

        self.stop_button = tk.Button(func1_frame, text="结束录制", command=self.stop)
        self.stop_button.grid(row=6, column=1)
        
        self.stop_button = tk.Button(func1_frame, text="清空录制文件", command=self.clear_folder)
        self.stop_button.grid(row=6, column=2)
        
        self.label = tk.Label(func1_frame, foreground='red')
        self.label.grid(row=6, column=0)



        # 第二个功能区
        func2_frame = ttk.LabelFrame(frame, text="功能2：录制过程中的操作")
        func2_frame.grid(row=1, column=0, sticky="ew", padx=5, pady=5)

        ttk.Label(func2_frame, text="请输入备注:").grid(row=5, column=0, sticky=tk.W)
        self.save_note_entry = tk.Entry(func2_frame, width=70)
        self.save_note_entry.grid(row=5, column=1)

        self.save_note_button = tk.Button(func2_frame, text="添加备注", command=self.add_note)
        self.save_note_button.grid(row=5, column=2, sticky=tk.EW, padx=5)

        # 创建存图和截取检查区域的按钮
        ttk.Label(func2_frame, text="请输入存储图片的英文名称:").grid(row=6, column=0, sticky=tk.W)
        self.image_name_entry = tk.Entry(func2_frame, width=70)
        self.image_name_entry.grid(row=6, column=1, columnspan=1)
        # self.add_default_text(self.image_name_entry, "不可输入中文")  # 默认输入内容
        self.image_name_entry.insert(0, "save_image_name")

        self.image_button = tk.Button(func2_frame, text="存图并选择验证的图片区域", command=self.open_image)
        self.image_button.grid(row=6, column=2, columnspan=1, sticky=tk.EW, padx=5)




        # 存图(暂时不用也行)
        ttk.Label(func2_frame, text="请输入远程存储图片路径:").grid(row=8, column=0, sticky=tk.W)
        self.save_graph_file_entry = tk.Entry(func2_frame, width=70)
        self.save_graph_file_entry.grid(row=8, column=1)
        self.save_graph_file_entry.insert(0, '/home/ubuntu/Documents/auto_pic/')
        
        ttk.Label(func2_frame, text="请输入远程存储图片名称:").grid(row=9, column=0, sticky=tk.W)
        self.save_graph_entry = tk.Entry(func2_frame, width=70)
        self.save_graph_entry.grid(row=9, column=1)

        self.save_graph_button = tk.Button(func2_frame, text="远程存图", command=self.save_graph)
        self.save_graph_button.grid(row=9, column=2, sticky=tk.EW, padx=5)

        
        
        # 第三个功能区
        func3_frame = ttk.LabelFrame(frame, text="功能3：录制结束生成脚本")
        func3_frame.grid(row=2, column=0, sticky="ew", padx=5, pady=5)


        ttk.Label(func3_frame, text="请输入自动化脚本名称:").grid(row=1, column=0, sticky=tk.W)
        self.file_name_entry = tk.Entry(func3_frame, width=70)
        self.file_name_entry.grid(row=1, column=1)

        self.file_name_button = tk.Button(func3_frame, text="合并文件并生成自动化脚本", command=self.merge_files)
        self.file_name_button.grid(row=1, column=2, sticky=tk.EW, padx=5)

        self.label1 = tk.Label(func3_frame, foreground='red')
        self.label1.grid(row=2, column=1)

        # 新增：是否删除MOUSE_MOVE行的单选框
        self.remove_mouse_move_var = tk.BooleanVar(value=False)
        self.remove_mouse_move_checkbox = tk.Checkbutton(
            func3_frame,
            text="生成脚本时删除所有MOUSE_MOVE行",
            variable=self.remove_mouse_move_var
        )
        self.remove_mouse_move_checkbox.grid(row=3, column=1, sticky=tk.W)

        # 页面说明
        description = (
            "说明：\n"
            "1. 先填写SSH连接信息和日志路径，点击“开始录制”开始采集操作日志。\n"
            "2. 录制过程中可添加备注、截图并选择验证区域。\n"
            "3. 录制结束后，点击“合并文件并生成自动化脚本”生成脚本。也可将要转换文件放record_file\Script_log中单独使用“合并文件并生成自动化脚本”\n"
            "4. 可通过“清空录制文件”按钮清理历史数据。"
        )
        self.desc_label = tk.Label(frame, text=description, justify="left", fg="blue")
        self.desc_label.grid(row=3, column=0, sticky="w", padx=10, pady=10, columnspan=3)


    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        return {}

    def save_config(self, config):
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)

    def add_default_text(self, entry, text):
        entry.insert(0, text)

    def on_log_path_change(self):
        config = self.load_config()
        config["log_path"] = self.log_path_entry.get()
        self.save_config(config)

    def ensure_ssh_connection(self):
        if self.ssh is None:
            self.ssh = paramiko.SSHClient()
            self.ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        try:
            if not self.ssh.get_transport() or not self.ssh.get_transport().is_active():
                host = self.ssh_host_entry.get()
                port = int(self.ssh_port_entry.get())
                username = self.ssh_user_entry.get()
                password = self.ssh_password_entry.get()
                self.ssh.connect(host, port, username, password)
                # tk.messagebox.showinfo("SSH Connection", "SSH连接成功")
        except Exception as e:
            print(f"Unable to connect to SSH Server: {e}")
            # tk.messagebox.showerror("SSH Connection Error", "Unable to connect to SSH Server. Please check your network or server settings.")
            return False
        return True

    def add_default_text(self, entry, default_text):
        entry.insert(0, default_text)
        entry.config(fg='grey')
        entry.bind('<FocusIn>', lambda event: self.on_entry_click(event, entry, default_text))
        entry.bind('<FocusOut>', lambda event: self.on_focusout(event, entry, default_text))

    def on_entry_click(self, event, entry, default_text):
        if entry.get() == default_text:
            entry.delete(0, tk.END)
            entry.config(fg='black')

    def on_focusout(self, event, entry, default_text):
        if entry.get() == "":
            entry.insert(0, default_text)
            entry.config(fg='grey')

    def start(self):
        self.ensure_ssh_connection()
        self.label.config(text='录制中')
        log_path = self.log_path_entry.get()
        stdin, stdout, stderr = self.ssh.exec_command("echo \"123456\" | sudo -S chown krinwave.krinwave " + log_path + "&& echo \"\" > " + log_path)
        exit_status = stdout.channel.recv_exit_status()
        if exit_status == 0:
            # print('授权成功')
            self.label.config(text='授权成功')
        else:
            # print('授权失败')
            self.label.config(text='授权失败')

    def get_remote_log(self):
        remote_log_file = self.log_path_entry.get()
        cmd_remote_log_file = "cat " + self.log_path_entry.get()
        print(f"cmd_remote_log_file:{cmd_remote_log_file}")
        stdin, stdout, stderr = self.ssh.exec_command(cmd_remote_log_file)
        content = stdout.read().decode('utf-8')
        print(content)
        time_now = time.strftime('%Y%m%d%H%M%S')
        new_log_name = 'Script_' + time_now + '.txt'
        
        # 获取本地路径
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path = 'record_file/Script_log/'
        local_path = os.path.join(current_dir,relative_path)

        # local_path = self.local_log_path_entry.get()
        local_log_file = local_path + new_log_name
        
        try:
            self.ssh.open_sftp().get(remote_log_file, local_log_file)
        except Exception as e:
            print('错误原因:' + str(e))
        return local_log_file

    def stop(self):
        self.label.config(text='')
        self.get_remote_log()

    def add_note(self):
        local_log_file = self.get_remote_log()
        note = self.save_note_entry.get()
        with open(local_log_file, 'r') as f:
            lines = f.readlines()
        last_line = lines[-1].strip()
        new_last_line = last_line + note
        with open(local_log_file, 'w') as f:
            for line in lines[:-1]:
                f.write(line)
            f.write(new_last_line)
        self.start()


    def clear_folder(self):
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path2 = 'record_file/Script_log/'
        folder_path = os.path.join(current_dir,relative_path2)
        
        try:
            for filename in os.listdir(folder_path):
                file_path = os.path.join(folder_path,filename)
                os.remove(file_path)
                print(f"已删除：{file_path}")
        except Exception as e:
            print(f"清空文件出错：{e}")


    def save_graph(self):
        graph_name = self.save_graph_entry.get()
        screenshot_command = 'export DISPLAY=:0;gnome-screenshot -f ' + '/home/ubuntu/tester-glq/auto_script/' + graph_name + '.png'
        stdin, stdout, stderr = self.ssh.exec_command(screenshot_command)

    def merge_files(self):
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path2 = 'record_file/Script/'
        script_path = os.path.join(current_dir,relative_path2) #设定操作log的所有文件所在位置
                         
        # 合并录制的文件，并删除源文件
        
        merged_content = ""
        merged_file_name = self.file_name_entry.get() + '.txt'
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path1 = 'record_file/Script_log/'
        script_log_path = os.path.join(current_dir,relative_path1)
        
        for root, dirs, files in os.walk(script_log_path):
            for file in files:
                if file.endswith(".txt"):
                    file_path =  os.path.join(root, file)
                    with open(file_path, 'r') as f:
                        merged_content += f.read()
                    os.remove(file_path)
        global output_path
        output_path = os.path.join(script_path + merged_file_name)
        print(output_path)
        with open(output_path, 'w') as f:
            f.write(merged_content)
        
        
        self.script_conversion()


    def script_conversion_thread(self):
        current_dir = os.path.dirname(os.path.abspath(__file__))
        script_path = os.path.join(current_dir, 'record_file/Script/')
        output_path = os.path.join(current_dir, 'record_file/auto_script/')
        merged_file_name = self.file_name_entry.get() + '.txt'
        path = os.path.join(script_path + merged_file_name)
    
        # 统计总行数用于进度显示
        try:
            with open(path, 'r', encoding='utf-8') as f:
                lines = f.readlines()
        except UnicodeDecodeError:
            with open(path, 'r', encoding='gbk', errors='ignore') as f:
                lines = f.readlines()
    
        total_lines = len(lines)
        
        # Excel最大行数限制（留一些余量给表头和后续处理）
        MAX_EXCEL_ROWS = 900000  # 设置为90万行，留出更多安全余量
        
        # 快速预估每行会产生多少Excel行
        estimated_excel_rows = 1  # 表头行
        tag_str = 'Event ID:'
        result_str = 'Result:'
        
        # 使用更快的字符串查找方法
        for line in lines:
            if tag_str in line or result_str in line:
                estimated_excel_rows += 1
        
        self.label1.after(0, lambda: self.label1.config(text=f"预估将生成 {estimated_excel_rows} 行数据"))
        
        # 如果预估行数超过限制，需要分割处理
        if estimated_excel_rows > MAX_EXCEL_ROWS:
            self.label1.after(0, lambda: self.label1.config(text="数据量过大，开始分割处理..."))
            self._process_large_file_with_split_optimized(lines, output_path, merged_file_name, total_lines)
        else:
            self.label1.after(0, lambda: self.label1.config(text="数据量适中，开始正常处理..."))
            self._process_normal_file_optimized(lines, output_path, merged_file_name, total_lines)
    
    def _process_normal_file_optimized(self, lines, output_path, merged_file_name, total_lines):
        """优化的正常文件处理"""
        df1_rows = [
            ["Loop", "Time_dif", "Action_type", "Button_ID", "Parameter1", "Parameter2", "Parameter3",
            "Parameter4", "Parameter5", "Tag", "Set_method", "Probe_condition", "Exam_condition"]
        ]
        df2_rows = [["Method", "Parameter", "Expect", "Result", "Test_result", "Compare_rect", "Threshold"]]
        df3_rows = [["Remark"]]
    
        script_name = merged_file_name.split('.')[0] + '.xlsx'
        tag_str = 'Event ID:'
        last_time = None
        result_str = 'Result:'
    
        # 减少UI更新频率，每处理1000行更新一次
        update_interval = max(1, total_lines // 100)  # 最多更新100次
    
        for idx, line in enumerate(lines):
            if tag_str in line:
                l_idx = line.find('[')
                r_idx = line.find(']')
                if l_idx != -1 and r_idx != -1:
                    time_str = line[l_idx+1:r_idx].replace(',', '.')
                    try:
                        this_time = datetime.strptime(time_str, '%Y-%m-%d %H:%M:%S.%f')
                        if last_time is not None:
                            time_dif = (this_time - last_time).total_seconds()
                        else:
                            time_dif = 0
                        last_time = this_time
                    except ValueError:
                        time_dif = 0
                else:
                    time_dif = 0
    
                cmd = line.split(tag_str, 1)[1]
                button_id = cmd.split('(')[0]
                parameter_all = cmd.split('(')[1]
                parameter_str = parameter_all.split(')')[0].split(',')
                parameter_remark = parameter_all.split(')')[1]
    
                write_str1 = ['1', time_dif, 'Normal', button_id] + parameter_str
                df1_rows.append(write_str1)
                df2_rows.append([''])
                df3_rows.append([parameter_remark])
    
            elif result_str in line:
                cmd = line.split(result_str, 1)[1]
                items = cmd.split(';')
                while len(items) < 9:
                    items.append('')
                Action_type, Method, Parameter, Expect, _, _, Compare_rect, Threshold, Remark = items[:9]
                write_str1 = ['1', '0.5', Action_type]
                df1_rows.append(write_str1)
                df2_rows.append([Method, Parameter, Expect, '', '', Compare_rect, Threshold])
                df3_rows.append([Remark])
    
            # 减少进度更新频率
            if idx % update_interval == 0 or idx == total_lines - 1:
                percent = int((idx + 1) / total_lines * 100)
                self.label1.after(0, lambda p=percent: self.label1.config(text=f"转换中... {p}%"))
    
        self._save_and_process_excel(df1_rows, df2_rows, df3_rows, output_path, script_name)
    
    def _process_large_file_with_split_optimized(self, lines, output_path, merged_file_name, total_lines):
        """优化的大文件分割处理"""
        MAX_EXCEL_ROWS = 900000  # 每个文件的最大行数
        tag_str = 'Event ID:'
        result_str = 'Result:'
        
        # 快速分割文件 - 批量处理而不是逐行处理
        file_parts = []
        current_part_rows = 0
        current_part_lines = []
        
        # 减少UI更新频率
        update_interval = max(1, total_lines // 50)  # 分割阶段最多更新50次
        
        for idx, line in enumerate(lines):
            current_part_lines.append(line)
            
            # 如果是数据行，计数增加
            if tag_str in line or result_str in line:
                current_part_rows += 1
            
            # 如果当前部分达到限制或者是最后一行，保存当前部分
            if current_part_rows >= MAX_EXCEL_ROWS or idx == len(lines) - 1:
                if current_part_lines:  # 确保有内容才保存
                    file_parts.append(current_part_lines.copy())
                    current_part_lines = []
                    current_part_rows = 0
            
            # 减少进度显示频率
            if idx % update_interval == 0 or idx == len(lines) - 1:
                percent = int((idx + 1) / total_lines * 50)  # 分割阶段占50%进度
                self.label1.after(0, lambda p=percent: self.label1.config(text=f"分割文件中... {p}%"))
        
        self.label1.after(0, lambda: self.label1.config(text=f"文件已分割为 {len(file_parts)} 个部分，开始处理..."))
        
        # 处理每个部分并保存为独立的Excel文件
        base_name = merged_file_name.split('.')[0]
        generated_files = []
        
        for part_idx, part_lines in enumerate(file_parts):
            self.label1.after(0, lambda p=part_idx+1, t=len(file_parts): self.label1.config(text=f"处理第 {p}/{t} 部分..."))
            
            df1_rows, df2_rows, df3_rows = self._process_lines_to_dataframe_optimized(part_lines)
            
            # 保存为独立的Excel文件
            if len(file_parts) == 1:
                # 如果只有一个部分，使用原始文件名
                part_filename = f"{base_name}.xlsx"
            else:
                # 如果有多个部分，添加部分编号
                part_filename = f"{base_name}_part_{part_idx+1}.xlsx"
            
            df1 = pd.DataFrame(df1_rows)
            df2 = pd.DataFrame(df2_rows)
            df3 = pd.DataFrame(df3_rows)
            df = pd.concat([df1, df2, df3], axis=1, join='inner')
            
            # 保存Excel文件
            full_path = output_path + part_filename
            df.to_excel(full_path, header=None, index=False)
            
            # 对每个文件进行后续处理 - 修复方法名
            self._post_process_excel(output_path, part_filename)
            
            generated_files.append(part_filename)
        
        # 显示完成信息
        if len(generated_files) == 1:
            self.label1.after(0, lambda: self.label1.config(text=f"自动化脚本生成成功: {output_path + generated_files[0]}"))
        else:
            files_info = ", ".join(generated_files)
            self.label1.after(0, lambda: self.label1.config(text=f"自动化脚本生成成功，共生成 {len(generated_files)} 个文件: {files_info}"))

    def _process_lines_to_dataframe_optimized(self, lines):
        """优化的行数据转换为DataFrame格式"""
        df1_rows = [
            ["Loop", "Time_dif", "Action_type", "Button_ID", "Parameter1", "Parameter2", "Parameter3",
            "Parameter4", "Parameter5", "Tag", "Set_method", "Probe_condition", "Exam_condition"]
        ]
        df2_rows = [["Method", "Parameter", "Expect", "Result", "Test_result", "Compare_rect", "Threshold"]]
        df3_rows = [["Remark"]]
        
        tag_str = 'Event ID:'
        last_time = None
        result_str = 'Result:'
        
        # 批量处理，减少字符串操作
        for line in lines:
            if tag_str in line:
                l_idx = line.find('[')
                r_idx = line.find(']')
                if l_idx != -1 and r_idx != -1:
                    time_str = line[l_idx+1:r_idx].replace(',', '.')
                    try:
                        this_time = datetime.strptime(time_str, '%Y-%m-%d %H:%M:%S.%f')
                        if last_time is not None:
                            time_dif = (this_time - last_time).total_seconds()
                        else:
                            time_dif = 0
                        last_time = this_time
                    except ValueError:
                        time_dif = 0
                else:
                    time_dif = 0

                cmd = line.split(tag_str, 1)[1]
                button_id = cmd.split('(')[0]
                parameter_all = cmd.split('(')[1]
                parameter_str = parameter_all.split(')')[0].split(',')
                parameter_remark = parameter_all.split(')')[1]

                write_str1 = ['1', time_dif, 'Normal', button_id] + parameter_str
                df1_rows.append(write_str1)
                df2_rows.append([''])
                df3_rows.append([parameter_remark])

            elif result_str in line:
                cmd = line.split(result_str, 1)[1]
                items = cmd.split(';')
                while len(items) < 9:
                    items.append('')
                Action_type, Method, Parameter, Expect, _, _, Compare_rect, Threshold, Remark = items[:9]
                write_str1 = ['1', '0.5', Action_type]
                df1_rows.append(write_str1)
                df2_rows.append([Method, Parameter, Expect, '', '', Compare_rect, Threshold])
                df3_rows.append([Remark])
        
        return df1_rows, df2_rows, df3_rows

    def _save_and_process_excel(self, df1_rows, df2_rows, df3_rows, output_path, script_name):
        """保存Excel并进行后续处理"""
        self.label1.after(0, lambda: self.label1.config(text="转换完成，正在保存Excel..."))

        df1 = pd.DataFrame(df1_rows)
        df2 = pd.DataFrame(df2_rows)
        df3 = pd.DataFrame(df3_rows)
        df = pd.concat([df1, df2, df3], axis=1, join='inner')
        df.to_excel(output_path + script_name, header=None, index=False)
        
        self._post_process_excel(output_path, script_name)

    def _post_process_excel(self, output_path, script_name):
        """修复后的Excel后续处理方法"""
        try:
            self.label1.after(0, lambda: self.label1.config(text=f"正在整理脚本 {script_name}..."))
            
            open_script = pd.read_excel(output_path + script_name)

            # 检查列是否存在并进行处理
            if 'Time_dif' in open_script.columns and 'Button_ID' in open_script.columns:
                # 找到 Time_dif == 0 且 Button_ID == 'MOUSE_LEFT' 的行，将 Time_dif 改为 1
                if 'Parameter3' in open_script.columns:
                    mask = (open_script['Time_dif'] == 0) & (open_script['Button_ID'] == 'MOUSE_LEFT') & (open_script['Parameter3'] == 1)
                else:
                    mask = (open_script['Time_dif'] == 0) & (open_script['Button_ID'] == 'MOUSE_LEFT')
                open_script.loc[mask, 'Time_dif'] = 1

                # 根据勾选状态决定是否删除所有MOUSE_MOVE行
                if self.remove_mouse_move_var.get():
                    open_script = open_script[open_script['Button_ID'] != 'MOUSE_MOVE'].reset_index(drop=True)
                else:
                    # 只删除 Time_dif == 0 且 Button_ID == 'MOUSE_MOVE' 的行
                    mask = ~((open_script['Time_dif'] == 0) & (open_script['Button_ID'] == 'MOUSE_MOVE'))
                    open_script = open_script[mask].reset_index(drop=True)

            else:
                # 如果列名不匹配，使用位置索引（兼容性处理）
                if len(open_script.columns) >= 4:
                    # 使用iloc进行位置索引
                    if len(open_script.columns) >= 6:  # 确保Parameter3列存在
                        mask = (open_script.iloc[:,1] == 0) & (open_script.iloc[:,3] == 'MOUSE_LEFT') & (open_script.iloc[:,5] == 1)
                    else:
                        mask = (open_script.iloc[:,1] == 0) & (open_script.iloc[:,3] == 'MOUSE_LEFT')
                    open_script.iloc[mask, 1] = 1

                    if self.remove_mouse_move_var.get():
                        open_script = open_script[open_script.iloc[:,3] != 'MOUSE_MOVE'].reset_index(drop=True)
                    else:
                        mask = ~((open_script.iloc[:,1] == 0) & (open_script.iloc[:,3] == 'MOUSE_MOVE'))
                        open_script = open_script[mask].reset_index(drop=True)

            # 保存处理后的文件
            open_script.to_excel(output_path + script_name, index=False)
            
            self.label1.after(0, lambda: self.label1.config(text=f"脚本 {script_name} 处理完成"))
            
        except Exception as e:
            self.label1.after(0, lambda: self.label1.config(text=f"处理文件 {script_name} 时出错: {str(e)}"))
            print(f"Error processing {script_name}: {e}")

    def script_conversion(self):
        threading.Thread(target=self.script_conversion_thread).start()

    def parse_log_line_to_script(self, line):
        # 解析日志行并生成对应的脚本行
        # 这里需要根据具体的日志格式和脚本需求进行实现
        # 这是一个示例实现，可以根据实际情况进行修改
        match = re.match(r'(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\w+),(.+)', line)
        if match:
            timestamp, action, details = match.groups()
            if action == "click":
                x, y = map(int, details.split(","))
                return f"click({x}, {y})"
            elif action == "type":
                return f"type_text('{details}')"
            # 添加其他动作解析逻辑
        return f"# 未识别的日志行: {line}"


    # 定义存图的全局变量
    ref_point = []
    cropping = False
    compare_rect = ''

    def click_and_crop(self,event, x, y, flags, param):
        # 全局变量声明
        global ref_point, cropping, compare_rect

        if event == cv2.EVENT_LBUTTONDOWN:
            ref_point = [(x, y)]
            cropping = True

        elif event == cv2.EVENT_LBUTTONUP:
            ref_point.append((x, y))
            cropping = False

            # 绘制选择区域的矩形
            cv2.rectangle(image, ref_point[0], ref_point[1], (0, 255, 0), 2)
            cv2.imshow("Image", image)

            # 输出区域大小
            x = min(ref_point[0][0], ref_point[1][0])
            y = min(ref_point[0][1], ref_point[1][1])
            w = abs(ref_point[0][0] - ref_point[1][0])
            h = abs(ref_point[0][1] - ref_point[1][1])
            print("X坐标:", x)
            print("Y坐标:", y)
            print("宽度:", w)
            print("高度:", h)
            compare_rect = str(x) +','+ str(y) +',' + str(w) +',' + str(h)

            print(compare_rect)
            
            # current_dir = os.path.dirname(os.path.abspath(__file__))
            # relative_path4 = '录制文件路径/存储的图片/'
            # local_directory = os.path.join(current_dir,relative_path4)
                
            # time_now = time.strftime('%Y%m%d%H%M%S')
            # new_log_name = 'Script_' + time_now + '.txt'
            # write_script = 'Result:' + "Image;compare_images;True;True"+';'+ self.image_name_entry.get() +';'+ local_directory + self.image_name_entry.get() + 'ori' + '.png' + ';'+ compare_rect + ';' + "0.99"+";"+time_now

            # relative_path4 = '录制文件路径/Script/'
            # local_directory = os.path.join(current_dir,relative_path4)


            # time_now = time.strftime('%Y%m%d%H%M%S')
            # new_log_name = 'Script_' + time_now + '.txt'
            # write_script = 'Result:' + "Image;compare_images;True;True"+';'+ self.image_name_entry.get() +';'+ 'E:/autotest/app_image/' + self.image_name_entry.get() + 'ori' + '.png' + ';'+ compare_rect + ';' + "0.99"+";"+time_now

            # local_log_file = 'F:\\script_log\\' + new_log_name
            # with open(local_log_file, 'w') as f:
            #     f.write(write_script)


    def open_image(self):
        # 打开文件对话框选择图片文件
        #暂停录制
        self.get_remote_log()
        
        image_name = self.image_name_entry.get() + 'ori' + '.png'
        linux_file = self.save_graph_file_entry.get()
        remote_file_path= linux_file +  image_name
        
        print(self.image_name_entry.get())
        # 让Ubuntu进行屏幕截图，并将截图保存到指定的linux文件夹路径中
        screenshot_command = 'export DISPLAY=:0;gnome-screenshot -f '+ remote_file_path
        stdin, stdout, stderr = self.ssh.exec_command(screenshot_command)
        time.sleep(1)
        # 将图片拉回window本地
        sftp = self.ssh.open_sftp()
        
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path4 = 'record_file/record_image/'
        local_directory = os.path.join(current_dir,relative_path4)
        # print("1111111111111111")
        # print(local_directory1)
        
        # local_directory = r"E:\autotest\app_image" # 本地保存的路径
        local_file_path = os.path.join(local_directory,image_name)
        
        sftp.get(remote_file_path, local_file_path)
        sftp.close()
        # 进行图片打开截取区域
        time.sleep(1)
        file_path = local_file_path
        if file_path:
            # 打开图片
            global image
            image = cv2.imread(file_path)
            # 创建窗口并绑定鼠标事件回调函数
            cv2.namedWindow("Image")
            cv2.setMouseCallback("Image", self.click_and_crop)

            # 显示图片
            cv2.imshow("Image", image)
            cv2.waitKey(0)
            cv2.destroyAllWindows()
        
        self.start() # 添加后，重新开始检查
