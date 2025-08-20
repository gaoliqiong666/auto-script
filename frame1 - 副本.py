import tkinter as tk
from tkinter import ttk
import os
import pandas as pd
import re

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
    global tree, output_text  # 使用global声明，表明我们接下来要修改的是全局变量tree和output_text
    tree = ttk.Treeview(frame)
    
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

    # 插入方括号按钮
    bracket_button = ttk.Button(buttons_frame, text='[', command=insert_bracket)
    bracket_button.pack(side=tk.TOP, pady=2)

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
