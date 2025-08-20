import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import pandas as pd
import re
from sentence_transformers import SentenceTransformer
import numpy as np
from sklearn.metrics.pairwise import cosine_similarity
import threading

# 全局变量
tree = None
embedding_model = None
file_names = []
root_window = None  # 添加全局root变量

def setup_frame8(frame, root):
    """
    设置Excel智能匹配功能界面
    """
    global tree, embedding_model, file_names, root_window
    
    # 保存root到全局变量
    root_window = root
    
    # 初始化语义模型
    try:
        embedding_model = SentenceTransformer('D:\\app_auto_to_script_2025-07-18\\model',local_files_only=True)
        print("语义匹配模型加载成功")
    except Exception as e:
        print(f"模型加载失败，将使用传统匹配方法: {e}")
        embedding_model = None
    
    # 初始化文件名列表
    current_directory = os.path.dirname(os.path.abspath(__file__))
    folder_path = os.path.join(current_directory, '脚本素材库')
    file_names = find_xlsx_files(folder_path)
    
    # 创建界面
    main_frame = tk.Frame(frame)
    main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
    
    # 文件选择区域
    file_frame = tk.Frame(main_frame)
    file_frame.pack(fill=tk.X, pady=(0, 10))
    
    tk.Label(file_frame, text="选择Excel文件:", font=('Helvetica', 10)).pack(side=tk.LEFT)
    
    global file_path_var
    file_path_var = tk.StringVar()
    file_path_entry = tk.Entry(file_frame, textvariable=file_path_var, width=50)
    file_path_entry.pack(side=tk.LEFT, padx=(10, 5), fill=tk.X, expand=True)
    
    browse_button = ttk.Button(file_frame, text="浏览", command=browse_excel_file)
    browse_button.pack(side=tk.RIGHT)
    
    # 按钮区域
    button_frame = tk.Frame(main_frame)
    button_frame.pack(fill=tk.X, pady=(0, 10))
    
    process_button = ttk.Button(button_frame, text="开始智能匹配", command=process_excel_matching)
    process_button.pack(side=tk.LEFT, padx=(0, 10))
    
    save_button = ttk.Button(button_frame, text="保存结果", command=save_excel_result)
    save_button.pack(side=tk.LEFT)
    
    # 进度显示
    global progress_var, progress_bar
    progress_var = tk.StringVar(value="准备就绪")
    progress_label = tk.Label(main_frame, textvariable=progress_var, font=('Helvetica', 9))
    progress_label.pack(pady=(0, 5))
    
    progress_bar = ttk.Progressbar(main_frame, mode='determinate')
    progress_bar.pack(fill=tk.X, pady=(0, 10))
    
    # 结果显示区域
    result_frame = tk.Frame(main_frame)
    result_frame.pack(fill=tk.BOTH, expand=True)
    
    # 创建树形视图显示结果
    tree = ttk.Treeview(result_frame, show="headings", height=15)
    tree_scroll_y = ttk.Scrollbar(result_frame, orient="vertical", command=tree.yview)
    tree_scroll_x = ttk.Scrollbar(result_frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)
    
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    tree_scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
    tree_scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

def find_xlsx_files(directory):
    """
    查找指定目录下的所有xlsx文件
    """
    xlsx_files = []
    for root, dirs, files in os.walk(directory):
        for file in files:
            if file.endswith('.xlsx'):
                xlsx_files.append((os.path.splitext(file)[0], os.path.join(root, file)))
    return xlsx_files

def browse_excel_file():
    """
    浏览选择Excel文件
    """
    file_path = filedialog.askopenfilename(
        title="选择Excel文件",
        filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
    )
    if file_path:
        file_path_var.set(file_path)

def smart_match_single_text(input_text, available_files):
    """
    对单个文本进行智能匹配
    """
    if not input_text or not available_files:
        return ""

    # 定义行为词列表
    action_words = [
        "进入",
        "调节",
        "设置",
        "点击",
        "选择",
        "打开",
        "关闭",
        "启动",
        "停止",
        "切换",
        "激活",
        "使用",
        "测量",
    ]

    # 预处理：保护双引号内的内容
    protected_text = input_text
    quote_contents = []
    quote_pattern = r'\"([^\"]*?)\"'

    def protect_quotes(match):
        quote_contents.append(match.group(0))
        return f"__QUOTE_{len(quote_contents)-1}__"

    protected_text = re.sub(quote_pattern, protect_quotes, protected_text)

    processed_text = protected_text
    replacements = []

    # 查找所有可能的匹配目标（行为词后的内容）
    action_pattern = r'(' + '|'.join(action_words) + r')([^，。、；！？\n]+)'
    action_matches = list(re.finditer(action_pattern, protected_text))

    for match in action_matches:
        action_word = match.group(1)  # 行为词
        target_content = match.group(2).strip()  # 目标内容

        # 跳过过短的内容或包含保护标记的内容
        if len(target_content) < 2 or '__QUOTE_' in target_content:
            continue

        best_match = None
        best_score = 0
        match_type = ""

        # 1. 精确匹配检查
        for file_name in available_files:
            if target_content == file_name:
                best_match = file_name
                best_score = 1.0
                match_type = "精确匹配"
                break

        # 2. 包含匹配检查
        if best_match is None:
            for file_name in available_files:
                if target_content in file_name:
                    score = len(target_content) / len(file_name)
                    if score > best_score:
                        best_match = file_name
                        best_score = score
                        match_type = "包含匹配"

        # 3. 语义相似度匹配
        if best_match is None and embedding_model is not None:
            try:
                target_embedding = embedding_model.encode([target_content])
                file_embeddings = embedding_model.encode(available_files)

                similarities = cosine_similarity(target_embedding, file_embeddings)[0]
                max_similarity_idx = np.argmax(similarities)
                max_similarity = similarities[max_similarity_idx]

                if max_similarity > 0.3:
                    best_match = available_files[max_similarity_idx]
                    best_score = max_similarity
                    match_type = "语义匹配"
            except Exception as e:
                pass  # 语义匹配失败时跳过

        # 添加到替换列表
        if best_match:
            original_phrase = f"{action_word}{target_content}"
            replacement_phrase = f"{action_word}[{best_match}]"

            # 避免重复替换同一个目标
            if not any(r[0] == original_phrase for r in replacements):
                replacements.append((original_phrase, replacement_phrase, target_content, best_match, best_score, match_type))

    # 按匹配得分排序，优先替换得分高的
    replacements.sort(key=lambda x: x[4], reverse=True)

    # 应用替换
    for original, replacement, target, matched_file, score, match_type in replacements:
        if original in processed_text and f'[{matched_file}]' not in processed_text:
            processed_text = processed_text.replace(original, replacement, 1)

    # 恢复双引号内容
    for i, quote_content in enumerate(quote_contents):
        processed_text = processed_text.replace(f"__QUOTE_{i}__", quote_content)

    return processed_text

def process_excel_matching():
    """
    处理Excel文件的智能匹配
    """
    file_path = file_path_var.get().strip()
    if not file_path:
        messagebox.showerror("错误", "请先选择Excel文件")
        return
    
    if not os.path.exists(file_path):
        messagebox.showerror("错误", "文件不存在")
        return
    
    # 在后台线程中处理
    def process_in_background():
        try:
            # 更新进度
            progress_var.set("正在读取Excel文件...")
            progress_bar['value'] = 10
            
            # 读取Excel文件
            df = pd.read_excel(file_path)
            
            # 检查是否存在【操作步骤】列
            if '操作步骤' not in df.columns:
                def show_error():
                    messagebox.showerror("错误", "Excel文件中未找到【操作步骤】列")
                root_window.after(0, show_error)  # 使用全局root_window
                return
            
            # 获取可用文件名
            available_files = [file_name for file_name, _ in file_names]
            
            # 如果不存在【智能匹配】列，则创建
            if '智能匹配' not in df.columns:
                df['智能匹配'] = ''
            
            progress_var.set("正在进行智能匹配...")
            progress_bar['value'] = 30
            
            # 逐行处理
            total_rows = len(df)
            for index, row in df.iterrows():
                operation_step = str(row['操作步骤']) if pd.notna(row['操作步骤']) else ''
                
                if operation_step.strip():
                    # 进行智能匹配
                    matched_result = smart_match_single_text(operation_step, available_files)
                    df.at[index, '智能匹配'] = matched_result
                
                # 更新进度
                progress = 30 + (index + 1) / total_rows * 60
                progress_bar['value'] = progress
                progress_var.set(f"正在处理第 {index + 1}/{total_rows} 行...")
            
            progress_var.set("匹配完成，正在显示结果...")
            progress_bar['value'] = 95
            
            # 在主线程中更新UI
            def update_ui():
                # 清空树形视图
                tree.delete(*tree.get_children())
                
                # 设置列标题
                columns = list(df.columns)
                tree["columns"] = columns
                tree["show"] = "headings"
                
                for col in columns:
                    tree.heading(col, text=col)
                    tree.column(col, width=150, minwidth=100)
                
                # 插入数据
                for _, row in df.iterrows():
                    tree.insert("", "end", values=list(row))
                
                # 保存处理后的数据到全局变量
                global processed_df
                processed_df = df
                
                progress_var.set(f"匹配完成！共处理 {total_rows} 行数据")
                progress_bar['value'] = 100
                
                messagebox.showinfo("完成", f"智能匹配完成！\n共处理 {total_rows} 行数据")
            
            root_window.after(0, update_ui)  # 使用全局root_window
            
        except Exception as e:
            def show_error():
                messagebox.showerror("错误", f"处理过程中出错: {str(e)}")
                progress_var.set("处理失败")
                progress_bar['value'] = 0
            
            root_window.after(0, show_error)  # 使用全局root_window
    
    # 启动后台线程
    thread = threading.Thread(target=process_in_background, daemon=True)
    thread.start()

def save_excel_result():
    """
    保存处理结果到新的Excel文件
    """
    try:
        if 'processed_df' not in globals():
            messagebox.showwarning("警告", "请先进行智能匹配处理")
            return
        
        # 选择保存路径
        save_path = filedialog.asksaveasfilename(
            title="保存匹配结果",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if save_path:
            processed_df.to_excel(save_path, index=False)
            messagebox.showinfo("成功", f"结果已保存到: {save_path}")
    
    except Exception as e:
        messagebox.showerror("错误", f"保存失败: {str(e)}")

# 如果直接运行此文件，创建测试窗口
if __name__ == "__main__":
    root = tk.Tk()
    root.title("Excel智能匹配工具")
    root.geometry("1000x700")
    
    frame = tk.Frame(root)
    frame.pack(fill=tk.BOTH, expand=True)
    
    setup_frame8(frame, root)
    
    root.mainloop()
