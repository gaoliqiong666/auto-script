
import time
import json
import socket
import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog
from tkinter import messagebox
import numpy as np
import threading
from concurrent.futures import ThreadPoolExecutor
import asyncio
import queue


def setup_frame10(frame, root):
    # 创建一个标志来控制测试的运行状态
    is_running = {'value': False}
    test_thread = {'thread': None}
    # 记录上次执行位置和文件
    last_position = {'row': None, 'file': None}
    

    # 声明全局变量
    global tree
    
    # 创建IP地址输入部分
    ip_frame = ttk.Frame(frame)
    ip_frame.pack(pady=(10,5), padx=10, fill='x')
    
    ttk.Label(ip_frame, text="主机IP:").pack(side='left', padx=5)
    ip_var = tk.StringVar(value="10.0.15.75")  # 设置默认IP
    ip_entry = ttk.Entry(ip_frame, textvariable=ip_var, width=20)
    ip_entry.pack(side='left', padx=5)
    
    # 创建文件选择部分
    file_frame = ttk.Frame(frame)
    file_frame.pack(pady=5, padx=10, fill='x')
    
    ttk.Label(file_frame, text="Excel文件:").pack(side='left', padx=5)
    file_path_var = tk.StringVar()
    file_entry = ttk.Entry(file_frame, textvariable=file_path_var, width=50)
    file_entry.pack(side='left', padx=5)
    
    def browse_file():
        filename = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if filename:
            # 清除所有运行状态的高亮（切换文件时）
            for item in tree.get_children():
                if tree.item(item)['tags'] and 'running' in tree.item(item)['tags']:
                    tree.item(item, tags=())
                    
            file_path_var.set(filename)
            # 读取并显示Excel内容
            try:
                # 直接读取Excel文件，但在单独的线程中处理UI更新
                df = pd.read_excel(filename)
                # 将NaN值替换为空字符串
                df = df.replace({np.nan: ''})
                
                # 在单独的线程中更新UI
                def update_tree():
                    tree.delete(*tree.get_children())  # 清空现有内容
                    
                    # 添加行号列和其他列
                    columns = ['行号'] + list(df.columns)
                    tree['columns'] = columns
                    
                    # 设置列标题
                    tree.heading('行号', text='行号')
                    tree.column('行号', width=60, anchor='center')
                    
                    batch_size = 100
                    all_rows = []
                    
                    # 批量处理数据
                    for i, row in df.iterrows():
                        values = [str(i + 1)] + [str(val) if pd.notna(val) else '' for val in row]
                        all_rows.append(values)
                        
                        if len(all_rows) >= batch_size:
                            tree.after(0, lambda r=all_rows[:]: [tree.insert('', 'end', values=v) for v in r])
                            all_rows = []
                    
                    if all_rows:
                        tree.after(0, lambda r=all_rows[:]: [tree.insert('', 'end', values=v) for v in r])
                    
                    # 设置列宽
                    for col in df.columns:
                        tree.heading(col, text=col)
                        tree.column(col, width=100)
                
                # 启动更新线程
                threading.Thread(target=update_tree, daemon=True).start()
                
                # 使用update_output函数更新输出信息
            except Exception as e:
                messagebox.showerror("错误", f"无法读取Excel文件: {str(e)}")
    
    browse_btn = ttk.Button(file_frame, text="浏览", command=browse_file)
    browse_btn.pack(side='left', padx=5)
    
    # 创建行号输入部分
    range_frame = ttk.Frame(frame)
    range_frame.pack(pady=10, padx=10, fill='x')
    
    ttk.Label(range_frame, text="起始行:").pack(side='left', padx=5)
    start_row_var = tk.StringVar(value="1")
    start_entry = ttk.Entry(range_frame, textvariable=start_row_var, width=10)
    start_entry.pack(side='left', padx=5)
    
    ttk.Label(range_frame, text="结束行:").pack(side='left', padx=5)
    end_row_var = tk.StringVar(value="1")
    end_entry = ttk.Entry(range_frame, textvariable=end_row_var, width=10)
    end_entry.pack(side='left', padx=5)
    
    def run_test(is_continue=False):
        if is_running['value']:
            messagebox.showinfo("提示", "测试已在运行中")
            return
            
        # 如果不是继续执行，清除所有运行状态的高亮
        if not is_continue:
            for item in tree.get_children():
                if tree.item(item)['tags'] and 'running' in tree.item(item)['tags']:
                    tree.item(item, tags=())
            
        file_path = file_path_var.get()
        try:
            if is_continue and last_position['row'] is not None and last_position['file'] == file_path:
                start = last_position['row']
                end = int(end_row_var.get())
            else:
                # 如果是继续执行但条件不满足，也清除高亮
                if is_continue:
                    for item in tree.get_children():
                        if tree.item(item)['tags'] and 'running' in tree.item(item)['tags']:
                            tree.item(item, tags=())
                start = int(start_row_var.get())
                end = int(end_row_var.get())
            
            if not file_path:
                messagebox.showerror("错误", "请先选择Excel文件")
                return
            df = pd.read_excel(file_path)
            if start < 1 or end > len(df) or start > end:
                messagebox.showerror("错误", "行号范围无效")
                return
                
            # 更新按钮状态
            run_btn.state(['disabled'])
            stop_btn.state(['!disabled'])
            
            # 设置运行标志
            is_running['value'] = True
            
            # 在新线程中执行测试
            def test_thread_func():
                try:
                    next_row = run_test_cases(file_path, start, end, is_running, None, ip_var.get())
                    last_position['row'] = next_row
                    last_position['file'] = file_path
                finally:
                    # 测试完成后重置状态
                    is_running['value'] = False
                    root.after(0, lambda: [
                        run_btn.state(['!disabled']),
                        stop_btn.state(['disabled']),
                        continue_btn.state(['!disabled'] if last_position['row'] and last_position['row'] <= end else ['disabled'])
                    ])
            
            # 启动测试线程
            test_thread['thread'] = threading.Thread(target=test_thread_func)
            test_thread['thread'].daemon = True
            test_thread['thread'].start()
            
        except ValueError:
            messagebox.showerror("错误", "请输入有效的行号")
    
    def stop_test():
        if is_running['value']:
            is_running['value'] = False
            messagebox.showinfo("提示", "正在停止测试...")
            continue_btn.state(['!disabled'])  # 启用继续执行按钮
        else:
            messagebox.showinfo("提示", "当前没有正在运行的测试")
            
    def continue_test():
        if last_position['row'] is None or last_position['file'] != file_path_var.get():
            messagebox.showinfo("提示", "没有可继续执行的位置")
            return
        run_test(True)
    
    def run_all():
        file_path = file_path_var.get()
        if not file_path:
            messagebox.showerror("错误", "请先选择Excel文件")
            return
        try:
            df = pd.read_excel(file_path)
            start_row_var.set("1")
            end_row_var.set(str(len(df)))
            run_test()
        except Exception as e:
            messagebox.showerror("错误", f"执行失败: {str(e)}")
    
    def delete_rows():
        file_path = file_path_var.get()
        try:
            start = int(start_row_var.get())
            end = int(end_row_var.get())
            if not file_path:
                messagebox.showerror("错误", "请先选择Excel文件")
                return
                
            df = pd.read_excel(file_path)
            if start < 1 or end > len(df) or start > end:
                messagebox.showerror("错误", "行号范围无效")
                return
                
            # 确认是否删除
            if not messagebox.askyesno("确认", f"确定要删除第 {start} 到 {end} 行吗？"):
                return
                
            # 删除指定行（注意索引从0开始，所以要减1）
            df = df.drop(df.index[start-1:end])
            
            # 保存文件
            df.to_excel(file_path, index=False)
            
            # 更新显示
            tree.delete(*tree.get_children())  # 清空现有内容
            
            # 将NaN值替换为空字符串
            df = df.replace({np.nan: ''})
            
            # 重新设置列
            columns = ['行号'] + list(df.columns)
            tree['columns'] = columns
            
            # 设置列标题
            tree.heading('行号', text='行号')
            tree.column('行号', width=60, anchor='center')
            
            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=100)
            
            # 添加数据（包含新的行号）
            for i, row in df.iterrows():
                values = [str(i + 1)] + [str(val) if pd.notna(val) else '' for val in row]
                tree.insert('', 'end', values=values)
            
            # 更新输出信息
            # 清空行号输入框
            start_row_var.set("1")
            end_row_var.set("1")
            
        except ValueError:
            messagebox.showerror("错误", "请输入有效的行号")
        except Exception as e:
            messagebox.showerror("错误", f"删除行失败: {str(e)}")
    
    # 创建执行按钮和停止按钮
    button_frame = ttk.Frame(range_frame)
    button_frame.pack(side='left', padx=20)
    
    run_btn = ttk.Button(button_frame, text="执行测试", command=run_test)
    run_btn.pack(side='left', padx=5)
    
    run_all_btn = ttk.Button(button_frame, text="全部执行", command=run_all)
    run_all_btn.pack(side='left', padx=5)
    
    continue_btn = ttk.Button(button_frame, text="继续执行", command=continue_test)
    continue_btn.pack(side='left', padx=5)
    continue_btn.state(['disabled'])  # 初始状态下禁用继续执行按钮
    
    stop_btn = ttk.Button(button_frame, text="停止测试", command=stop_test)
    stop_btn.pack(side='left', padx=5)
    stop_btn.state(['disabled'])  # 初始状态下禁用停止按钮
    
    delete_btn = ttk.Button(button_frame, text="删除选中行", command=delete_rows)
    delete_btn.pack(side='left', padx=5)
    
    # 创建下半部分框架
    content_frame = ttk.Frame(frame)
    content_frame.pack(fill=tk.BOTH, expand=True, padx=10)
    
    # 创建Excel显示区域（上部分）
    excel_frame = ttk.Frame(content_frame)
    excel_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 2))
    
    # Excel显示标签
    excel_label = ttk.Label(excel_frame, text="Excel内容:", font=('Helvetica', 10))
    excel_label.pack(pady=(0, 5))
    
    # 创建带滚动条的表格
    tree_frame = ttk.Frame(excel_frame)
    tree_frame.pack(fill=tk.BOTH, expand=True)
    
    tree = ttk.Treeview(tree_frame, show="headings", height=10)
    
    # 添加tag样式配置
    tree.tag_configure('running', background='lightgreen')  # 正在执行行的颜色
    
    # 垂直滚动条
    scrollbar_y = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
    scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
    
    # 水平滚动条
    scrollbar_x = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
    scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
    
    tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    


def send_jsonrpc_method(method, params, request_id, host_ip):
    payload = {"jsonrpc": "2.0", "method": method, "params": params, "id": request_id}
    host = host_ip
    port = 8086
    jsonrpc_str = json.dumps(payload)
    socket_client = None
    try:
        socket_client = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        socket_client.settimeout(2.0)  # 设置2秒超时，给予更多时间处理
        socket_client.connect((host, port))  # 连接到服务器
        socket_client.sendall((jsonrpc_str + "\r\n").encode("utf-8"))
        
        if request_id == 1:  # 有数据接收
            # 接收数据
            response = b""
            while True:
                part = socket_client.recv(4096)
                response += part
                if "}'" in str(part):  # 以}'结尾的字符串，表示没有数据
                    break

            response_str = response.decode("utf-8")  # 返回解析后的响应
            response_str = response_str.split(f'"jsonrpc":"2.0","result":"')[1][:-2]  # 处理掉前面的
            response_str = response_str.replace("\\n", "").replace('\\"', '"')
            result = json.loads(response_str)
            return result

        if request_id == 2:
            response = socket_client.recv(1024)
            response_str = response.decode("utf-8")  # 返回解析后的响应
            result = json.loads(response_str)
            return result

    except socket.timeout:
        print(f"通信超时: {host}:{port}")
        return None
    except ConnectionRefusedError:
        print(f"连接被拒绝: {host}:{port}")
        return None
    except Exception as e:
        print(f"发生错误: {str(e)}")
        return None
    finally:
        if socket_client:
            try:
                socket_client.close()
            except:
                pass
    return None


# ...existing code...
def check_stop_signal(is_running, ui_root=None):
    """检查停止信号并处理UI事件"""
    if not is_running['value']:
        return True
    # 处理pending的UI事件
    if ui_root:
        try:
            ui_root.update_idletasks()
        except:
            pass
    return False

def run_test_cases(file_path, start_row, end_row, is_running, update_output_func=None, host_ip=None):
    try:
        # 直接读取Excel文件
        df = pd.read_excel(file_path)
        
        if check_stop_signal(is_running, tree.master.master):
            return None
            
        # 优化大文件处理
        total_rows = end_row - start_row + 1
        batch_update = max(1, min(100, total_rows // 1000))  # 动态调整UI更新频率
        
        # 确保开始时清除所有可能的高亮状态
        for item in tree.get_children():
            if tree.item(item)['tags'] and 'running' in tree.item(item)['tags']:
                tree.item(item, tags=())
        
        # 创建UI更新队列
        ui_queue = queue.Queue()
        
        def update_ui():
            try:
                while True:
                    item, tag = ui_queue.get_nowait()
                    tree.item(item, tags=(tag,))
                    if tag == 'running':
                        tree.see(item)
            except queue.Empty:
                if is_running['value']:
                    tree.after(10, update_ui)
        
        # 启动UI更新循环
        tree.after(0, update_ui)
        
        # 确保行号在有效范围内
        if start_row < 1:
            start_row = 1
        if end_row > len(df):
            end_row = len(df)
            
        # 获取所有项目
        all_items = tree.get_children()
        
        # 执行测试用例
        for row_num in range(start_row, end_row + 1):
            if not is_running['value']:
                break
                
            # 清除所有高亮状态
            for item in tree.get_children():
                if tree.item(item)['tags'] and 'running' in tree.item(item)['tags']:
                    ui_queue.put((item, ()))
            
            # 更新当前执行行的高亮
            current_item = all_items[row_num-1]
            tree.item(current_item, tags=('running',))
            tree.see(current_item)  # 确保当前行可见
            
            # 使用iloc访问行数据
            row = df.iloc[row_num - 1]
            
            # 执行命令
            wait_time = float(row.iloc[1])  # 确保转换为浮点数
            event_name = row.iloc[3]
            param1 = int(row.iloc[4])
            param2 = int(row.iloc[5])
            param3 = int(row.iloc[6])
            
            # 记录发送命令前的时间
            cmd_start = time.perf_counter_ns()
            
            result = send_jsonrpc_method("SendEvent", [event_name, param1, param2, param3], 2, host_ip)
            
            # 计算命令执行实际花费的时间（纳秒转秒）
            cmd_time = (time.perf_counter_ns() - cmd_start) / 1e9
            
            # 计算实际需要等待的时间
            actual_wait = max(0, wait_time - cmd_time)
            
            # 检查停止信号
            if check_stop_signal(is_running, tree.master.master):
                return row_num
                
            # 对于等待时间为0的情况，使用短暂等待并检查停止信号
            if actual_wait == 0:
                time.sleep(0.0001)  # 等待0.1ms
                if check_stop_signal(is_running, tree.master.master):
                    return row_num
            else:
                # 使用高精度等待，同时频繁检查停止信号
                target_time = time.perf_counter() + actual_wait
                while time.perf_counter() < target_time:
                    if check_stop_signal(is_running, tree.master.master):
                        return row_num
                    remaining_time = max(0, target_time - time.perf_counter())
                    if remaining_time > 0.001:  # 对于大于1ms的等待
                        time.sleep(min(0.001, remaining_time))  # 最多等待1ms就检查一次停止信号
                    else:
                        time.sleep(0.0001)
            
            # 当前行保持高亮，不清除
            pass
            
        # 只有在完全停止时才清除高亮
        if not is_running['value']:
            if current_item:
                tree.item(current_item, tags=())
            # 如果是被中止的，返回下一行的行号
            return row_num + 1
        
        # 如果是正常完成的，返回None
        return None

    except FileNotFoundError:
        messagebox.showerror("错误", "未找到Excel文件，请确保文件存在")
    except Exception as e:
        messagebox.showerror("错误", f"执行出错：{str(e)}")