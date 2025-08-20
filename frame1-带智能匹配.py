import tkinter as tk
from tkinter import ttk
import os
import pandas as pd
import re
from sentence_transformers import SentenceTransformer
import numpy as np
from sklearn.metrics.pairwise import cosine_similarity

# 在文件顶部添加线程导入
import threading

# 全局变量，用于存储树形视图组件
tree = None

def update_treeview(data):
    """
    更新树形视图的数据
    
    Args:
        data: 要显示的数据列表
    """
    global tree
    tree.delete(*tree.get_children())  # 清空现有数据
    for item in data:
        tree.insert('', 'end', values=item)

def setup_frame1(frame, root):
    """
    设置第一个框架的界面和功能
    
    Args:
        frame: 父框架组件
        root: 根窗口组件
    """
    global tree, output_text, embedding_model
    tree = ttk.Treeview(frame)
    
    # 先创建输出文本框（临时创建，后面会重新布局）
    output_text = tk.Text(frame, height=10, width=100, font=('Helvetica', 10))
    output_text.configure(state='disabled')  # 设置为只读模式
    
    # 初始化轻量级中文语义模型
    try:
        # 使用轻量级的中文语义模型
        embedding_model = SentenceTransformer('paraphrase-multilingual-MiniLM-L12-v2')
        output_text.configure(state='normal')
        output_text.insert(tk.END, "语义匹配模型加载成功\n")
        output_text.configure(state='disabled')
    except Exception as e:
        output_text.configure(state='normal')
        output_text.insert(tk.END, f"模型加载失败，将使用传统匹配方法: {e}\n")
        output_text.configure(state='disabled')
        embedding_model = None

    def find_xlsx_files(directory):
        """
        查找指定目录下的所有xlsx文件
        
        Args:
            directory: 要搜索的目录路径
            
        Returns:
            list: 包含(文件名, 文件路径)元组的列表
        """
        xlsx_files = []
        for root, dirs, files in os.walk(directory):
            for file in files:
                if file.endswith('.xlsx'):
                    xlsx_files.append((os.path.splitext(file)[0], os.path.join(root, file)))
        return xlsx_files

    def on_key_release(event):
        """
        处理输入框按键释放事件，实现文件名模糊搜索功能
        支持英文方括号[和中文方括号【，中文方括号会被自动转换为英文方括号
        
        Args:
            event: 键盘事件对象
        """
        typed_text = entry.get("1.0", tk.END).strip()
        
        # 将中文方括号【转换为英文方括号[
        if '【' in typed_text:
            typed_text = typed_text.replace('【', '[')
            entry.delete("1.0", tk.END)
            entry.insert("1.0", typed_text)
        
        listbox.delete(0, tk.END)

        last_bracket_pos = typed_text.rfind('[')
        if last_bracket_pos != -1:
            search_text = typed_text[last_bracket_pos + 1:]
            if search_text and ']' not in search_text:
                matching_files = [file_name for file_name, file_path in file_names if search_text in file_name]
                for file_name in matching_files:
                    listbox.insert(tk.END, file_name)

    def on_listbox_select(event):
        """
        处理列表框选择事件，自动填充选中的文件名
        
        Args:
            event: 选择事件对象
        """
        if not listbox.curselection():
            return
        selected_file_name = listbox.get(listbox.curselection())

        typed_text = entry.get("1.0", tk.END).strip()
        last_bracket_pos = typed_text.rfind('[')
        if last_bracket_pos != -1:
            before_cursor = typed_text[:last_bracket_pos + 1]
        new_text = before_cursor + selected_file_name + ']'
        entry.delete("1.0", tk.END)
        entry.insert("1.0", new_text)

        # 寻找完整的文件路径并显示Excel内容
        full_path = next((file_path for file_name, file_path in file_names if file_name == selected_file_name), None)
        if full_path:
            display_excel(full_path)

    def display_excel(file_path):
        """
        在树形视图中显示Excel文件内容
        
        Args:
            file_path: Excel文件的完整路径
        """
        try:
            df = pd.read_excel(file_path)
            tree.delete(*tree.get_children())

            # 设置列标题
            tree["columns"] = list(df.columns)
            for column in tree["columns"]:
                tree.heading(column, text=column)
                tree.column(column, width=100)

            # 插入数据行
            for _, row in df.iterrows():
                tree.insert("", "end", values=list(row))

            tree_scroll.configure(command=tree.xview)
        except Exception as e:
            output_text.configure(state='normal')  # 设置为可编辑模式
            output_text.insert(tk.END, f"Error reading file: {e}\n")
            output_text.configure(state='disabled')  # 设置为只读模式

    def extract_filenames_from_column(column_data):
        """
        从Excel列数据中提取方括号内的文件名
        支持英文方括号[]和中文方括号【】
        
        Args:
            column_data: 列数据
            
        Returns:
            set: 提取到的文件名集合
        """
        filenames = set()
        for cell in column_data:
            if pd.notna(cell):
                # 匹配英文方括号和中文方括号
                matches_en = re.findall(r'\[(.*?)\]', str(cell))
                matches_cn = re.findall(r'【(.*?)】', str(cell))
                filenames.update(matches_en)
                filenames.update(matches_cn)
        return filenames

    def get_all_excel_files(folder):
        """
        获取文件夹中所有Excel文件的路径
        
        Args:
            folder: 文件夹路径
            
        Returns:
            list: Excel文件路径列表
        """
        excel_files = []
        for root, _, files in os.walk(folder):
            for file in files:
                if file.endswith(('.xlsx', '.xls')):
                    excel_files.append(os.path.join(root, file))
        return excel_files

    def extract_filenames_from_excel_files(folder):
        """
        从文件夹中所有Excel文件的指定列中提取文件名
        
        Args:
            folder: 文件夹路径
            
        Returns:
            set: 提取到的文件名集合
        """
        filenames = set()
        excel_files = get_all_excel_files(folder)
        for excel_file in excel_files:
            try:
                df = pd.read_excel(excel_file)
                # 从指定列中提取文件名
                for column in ['预期结果', '操作步骤', '前置条件']:
                    if column in df.columns:
                        filenames.update(extract_filenames_from_column(df[column]))
            except Exception as e:
                output_text.configure(state='normal')  # 设置为可编辑模式
                output_text.insert(tk.END, f"Error reading {excel_file}: {e}\n")
                output_text.configure(state='disabled')  # 设置为只读模式
        return filenames

    def compare_filenames(folder_a, folder_b):
        """
        比较两个文件夹中的文件名，找出缺失的文件
        
        Args:
            folder_a: 功能用例库文件夹路径
            folder_b: 脚本素材库文件夹路径
            
        Returns:
            set: 在folder_a中存在但在folder_b中不存在的文件名集合
        """
        filenames_in_a = extract_filenames_from_excel_files(folder_a)
        filenames_in_b = set()
        
        for excel_file in get_all_excel_files(folder_b):
            filenames_in_b.add(os.path.splitext(os.path.basename(excel_file))[0])
        
        missing_filenames = filenames_in_a - filenames_in_b
        return missing_filenames

    def search_extract_filenames():
        """
        查找脚本素材库中缺失的文件名
        """
        current_dir = os.path.dirname(os.path.abspath(__file__))
        folder_a = os.path.join(current_dir, '功能用例库')
        folder_b = os.path.join(current_dir, '脚本素材库')

        missing_filenames = compare_filenames(folder_a, folder_b)
        output_text.configure(state='normal')  # 设置为可编辑模式
        output_text.insert(tk.END, f"脚本素材库中不存在的文件名数量: {len(missing_filenames)}\n")
        output_text.insert(tk.END, f"脚本素材库中不存在的文件名: {missing_filenames}\n")
        output_text.configure(state='disabled')  # 设置为只读模式

    def insert_bracket():
        """
        在输入框当前光标位置插入英文方括号[
        """
        entry.insert(tk.INSERT, "[")

    def copy_text():
        """
        复制输入框中的所有文本到剪贴板
        """
        entry.tag_add(tk.SEL, "1.0", tk.END)
        root.clipboard_clear()
        root.clipboard_append(entry.get(tk.SEL_FIRST, tk.SEL_LAST))
        entry.tag_remove(tk.SEL, "1.0", tk.END)

    def jump_to_selected_file():
        """
        打开当前选中的文件
        """
        if not listbox.curselection():
            output_text.configure(state='normal')  # 设置为可编辑模式
            output_text.insert(tk.END, "No selection\n")
            output_text.configure(state='disabled')  # 设置为只读模式
            return
        selected_file_name = listbox.get(listbox.curselection())
        full_path = next((file_path for file_name, file_path in file_names if file_name == selected_file_name), None)
        if full_path:
            try:
                os.startfile(full_path)
            except Exception as e:
                output_text.configure(state='normal')  # 设置为可编辑模式
                output_text.insert(tk.END, f"Error opening file: {e}\n")
                output_text.configure(state='disabled')  # 设置为只读模式

    def clear_entry():
        """
        清空输入框内容
        """
        entry.delete("1.0", tk.END)

    # 初始化文件路径和文件名列表
    current_directory = os.path.dirname(os.path.abspath(__file__))
    folder_path = os.path.join(current_directory, '脚本素材库')
    file_names = find_xlsx_files(folder_path)

    # 创建主要布局框架
    top_frame = tk.Frame(frame)
    top_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

    bottom_frame = tk.Frame(frame)
    bottom_frame.pack(side=tk.BOTTOM, fill=tk.BOTH, expand=True)

    # 创建输入提示标签
    label = ttk.Label(top_frame, text="输入步骤，请以 '[' 或 '【' 开始输入: ", font=('Helvetica', 10))
    label.pack(pady=5)

    # 创建输入框和滚动条
    entry_scrollbar = ttk.Scrollbar(top_frame)
    entry = tk.Text(top_frame, height=10, width=50, yscrollcommand=entry_scrollbar.set, font=('Helvetica', 10))
    entry_scrollbar.config(command=entry.yview)
    entry_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    entry.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=5)
    entry.bind('<KeyRelease>', on_key_release)  # 绑定按键释放事件

    # 创建文件列表框和滚动条
    listbox_scrollbar = ttk.Scrollbar(top_frame)
    listbox = tk.Listbox(top_frame, yscrollcommand=listbox_scrollbar.set, font=('Helvetica', 10))
    listbox_scrollbar.config(command=listbox.yview)
    listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=5)
    listbox_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    listbox.bind('<<ListboxSelect>>', on_listbox_select)  # 绑定选择事件

    # 创建树形视图和水平滚动条
    tree = ttk.Treeview(frame, show="headings", height=10)
    tree_scroll = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(xscrollcommand=tree_scroll.set)
    tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
    tree_scroll.pack(side=tk.BOTTOM, fill=tk.X)

    # 创建按钮框架和各种功能按钮
    buttons_frame = tk.Frame(top_frame)
    buttons_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5)


    # 复制输入按钮
    copy_button = ttk.Button(buttons_frame, text='复制输入', command=copy_text)
    copy_button.pack(side=tk.TOP, pady=2)

    # 清空输入按钮
    clear_button = ttk.Button(buttons_frame, text='清空输入', command=clear_entry)
    clear_button.pack(side=tk.TOP, pady=2)

    # 跳转到文件按钮
    jump_button = ttk.Button(buttons_frame, text='跳转到文件', command=jump_to_selected_file)
    jump_button.pack(side=tk.TOP, pady=2)

    # 查找缺失文件按钮
    search_extract_filenames_button = ttk.Button(buttons_frame, text='查找缺失的文件', command=search_extract_filenames)
    search_extract_filenames_button.pack(side=tk.TOP, pady=2)

    # 创建输出信息框架
    output_frame = tk.Frame(frame)
    output_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

    # 输出信息标签
    output_label = ttk.Label(output_frame, text="输出信息:", font=('Helvetica', 10))
    output_label.pack(pady=5)

    # 输出文本框和滚动条
    output_text_scrollbar = ttk.Scrollbar(output_frame)
    output_text = tk.Text(output_frame, height=10, width=100, yscrollcommand=output_text_scrollbar.set, font=('Helvetica', 10))
    output_text_scrollbar.config(command=output_text.yview)
    output_text_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    output_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=5)
    output_text.configure(state='disabled')  # 设置为只读模式

    # 定义智能语义匹配函数（在按钮创建之前）
    def semantic_match_filenames():
        """
        优化的智能文件名匹配算法 - 使用线程处理避免界面卡顿
        - 将匹配结果显示在独立的输出框中
        - 保护双引号内容不被匹配
        - 优先级：精确匹配 > 包含匹配 > 语义匹配
        """
        input_text = entry.get("1.0", tk.END).strip()
        if not input_text:
            output_text.configure(state='normal')
            output_text.insert(tk.END, "请先输入内容\n")
            output_text.configure(state='disabled')
            return
        
        # 禁用按钮，显示处理状态
        semantic_match_button.configure(state='disabled', text='处理中...')
        
        def process_matching():
            """
            在后台线程中执行匹配处理
            """
            try:
                # 获取所有可用的文件名
                available_files = [file_name for file_name, _ in file_names]
                
                if not available_files:
                    def update_ui_no_files():
                        output_text.configure(state='normal')
                        output_text.insert(tk.END, "未找到可用的脚本文件\n")
                        output_text.configure(state='disabled')
                        semantic_match_button.configure(state='normal', text='智能语义匹配')
                    
                    frame.after(0, update_ui_no_files)
                    return
                
                import re
                
                # 定义行为词列表
                action_words = ['进入', '调节', '设置', '点击', '选择', '打开', '关闭', '启动', '停止', '切换', '激活']
                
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
                
                # 应用替换（从后往前替换，避免位置偏移）
                for original, replacement, target, matched_file, score, match_type in replacements:
                    # 确保不会重复替换已经加了方括号的内容
                    if original in processed_text and f'[{matched_file}]' not in processed_text:
                        processed_text = processed_text.replace(original, replacement, 1)
                
                # 恢复双引号内容
                for i, quote_content in enumerate(quote_contents):
                    processed_text = processed_text.replace(f"__QUOTE_{i}__", quote_content)
                
                # 在主线程中更新UI
                def update_ui():
                    # 在输出框中显示匹配结果
                    output_text.configure(state='normal')
                    output_text.insert(tk.END, "\n=== 智能匹配结果 ===\n")
                    output_text.insert(tk.END, f"原始输入：\n{input_text}\n\n")
                    output_text.insert(tk.END, f"匹配结果：\n{processed_text}\n\n")
                    
                    if replacements:
                        output_text.insert(tk.END, f"匹配详情（共 {len(replacements)} 个片段）：\n")
                        for original, replacement, target, matched_file, score, match_type in replacements:
                            output_text.insert(tk.END, f"  '{target}' -> '[{matched_file}]' ({match_type}, 得分: {score:.3f})\n")
                    else:
                        output_text.insert(tk.END, "未找到可匹配的内容\n")
                    
                    output_text.insert(tk.END, "=" * 50 + "\n")
                    output_text.configure(state='disabled')
                    
                    # 自动滚动到底部
                    output_text.see(tk.END)
                    
                    # 恢复按钮状态
                    semantic_match_button.configure(state='normal', text='智能语义匹配')
                
                frame.after(0, update_ui)
                
            except Exception as e:
                def update_ui_error():
                    output_text.configure(state='normal')
                    output_text.insert(tk.END, f"匹配过程中出错: {e}\n")
                    output_text.configure(state='disabled')
                    semantic_match_button.configure(state='normal', text='智能语义匹配')
                
                frame.after(0, update_ui_error)
        
        # 在后台线程中启动处理
        thread = threading.Thread(target=process_matching, daemon=True)
        thread.start()

    # 智能语义匹配按钮（现在函数已经定义）
    semantic_match_button = ttk.Button(buttons_frame, text='智能语义匹配', command=semantic_match_filenames)
    semantic_match_button.pack(side=tk.TOP, pady=2)
    
    # 复制匹配结果按钮
    def copy_match_result():
        """复制匹配结果到剪贴板（完整的匹配结果文本）"""
        # 从output_text获取所有内容
        content = output_text.get("1.0", tk.END).strip()
        if content:
            # 查找最后一次匹配结果
            lines = content.split('\n')
            
            # 找到最后一个"匹配结果："的位置
            match_result_start = -1
            match_detail_start = -1
            
            for i in range(len(lines) - 1, -1, -1):
                line = lines[i].strip()
                if line.startswith('匹配详情（共') and match_detail_start == -1:
                    match_detail_start = i
                elif line.startswith('匹配结果：') and match_result_start == -1:
                    match_result_start = i
                    break
            
            if match_result_start != -1:
                # 确定结束位置
                end_pos = match_detail_start if match_detail_start != -1 else len(lines)
                
                # 提取匹配结果内容（跳过"匹配结果："标题行）
                result_lines = []
                for i in range(match_result_start + 1, end_pos):
                    line = lines[i].strip()
                    if line and not line.startswith('='):
                        result_lines.append(line)
                
                if result_lines:
                    # 合并为完整文本
                    processed_text = '\n'.join(result_lines).strip()
                    
                    # 复制到剪贴板
                    try:
                        frame.clipboard_clear()
                        frame.clipboard_append(processed_text)
                        output_text.configure(state='normal')
                        output_text.insert(tk.END, f"已复制匹配结果到剪贴板\n")
                        output_text.configure(state='disabled')
                        output_text.see(tk.END)
                    except Exception as e:
                        output_text.configure(state='normal')
                        output_text.insert(tk.END, f"复制失败: {e}\n")
                        output_text.configure(state='disabled')
                else:
                    output_text.configure(state='normal')
                    output_text.insert(tk.END, "未找到可复制的匹配结果内容\n")
                    output_text.configure(state='disabled')
            else:
                output_text.configure(state='normal')
                output_text.insert(tk.END, "未找到匹配结果标记\n")
                output_text.configure(state='disabled')
        else:
            output_text.configure(state='normal')
            output_text.insert(tk.END, "输出框为空，无内容可复制\n")
            output_text.configure(state='disabled')
    
    copy_match_result_button = ttk.Button(buttons_frame, text='复制匹配结果', command=copy_match_result)
    copy_match_result_button.pack(side=tk.TOP, pady=2)
