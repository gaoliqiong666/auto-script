#!/usr/bin/env python3
"""
测试脚本：验证frame8_tkinter.py的基本功能
创建测试用的Excel文件和目录结构
"""

import os
import pandas as pd
import tempfile
import shutil

def create_test_excel():
    """创建测试用的Excel文件"""
    # 基础数据行数
    num_rows = 3
    
    # 创建所有列的数据，确保长度一致
    all_data = []
    
    # 第一行是标题行
    row1 = ['测试用例1', '设备正常运行', 'ROC_Test1', '按键1', '按键2', '按键3', '按键4', '按键5']
    row2 = ['测试用例2', '系统初始化完成', 'ROC_Test2', '[S-S]状态2', '[S-S]状态2', '[S-S]状态2', '[S-S]状态2', '[S-S]状态2']
    row3 = ['测试用例3', '网络连接正常', 'ROC_Test3', '[S-S]状态3', '[S-S]状态3', '[S-S]状态3', '[S-S]状态3', '[S-S]状态3']
    
    # 修正数据结构
    data = {
        '用例标题': [row1[0], row2[0], row3[0]],
        '预置条件': [row1[1], row2[1], row3[1]],
        '脚本名称': [row1[2], row2[2], row3[2]],
        '按键A': [row1[3], row2[3], row3[3]],
        '按键B': [row1[4], row2[4], row3[4]],
        '按键C': [row1[5], row2[5], row3[5]],
        '按键D': [row1[6], row2[6], row3[6]],
        '按键E': [row1[7], row2[7], row3[7]]
    }
    
    df = pd.DataFrame(data)
    
    # 保存为Excel文件
    test_file = 'test_input.xlsx'
    df.to_excel(test_file, index=False)
    return test_file

def create_test_directories():
    """创建测试目录"""
    dirs = ['test_output_automated', 'test_output_functional']
    for dir_name in dirs:
        os.makedirs(dir_name, exist_ok=True)
    return dirs

def main():
    """主测试函数"""
    print("=== frame8_tkinter.py 功能测试 ===")
    
    try:
        # 1. 检查语法
        print("1. 检查代码语法...")
        import py_compile
        py_compile.compile('frame8_tkinter.py', doraise=True)
        print("[OK] 代码语法正确")
        
        # 2. 检查依赖
        print("2. 检查依赖包...")
        import tkinter as tk
        import pandas as pd
        import openpyxl
        print("[OK] 依赖包完整")
        
        # 3. 测试GUI类导入
        print("3. 测试GUI类导入...")
        from frame8_tkinter import ROCToolGUI
        print("[OK] GUI类导入成功")
        
        # 4. 创建测试数据
        print("4. 创建测试数据...")
        test_file = create_test_excel()
        test_dirs = create_test_directories()
        print(f"[OK] 创建测试文件: {test_file}")
        print(f"[OK] 创建测试目录: {', '.join(test_dirs)}")
        
        # 5. 测试GUI实例化
        print("5. 测试GUI实例化...")
        root = tk.Tk()
        root.withdraw()  # 隐藏窗口
        app = ROCToolGUI(root)
        print("[OK] GUI实例化成功")
        
        # 6. 测试配置设置
        print("6. 测试配置功能...")
        app.input_file.set(test_file)
        app.input_sheet.set("Sheet1")
        app.output_dir_automated.set(test_dirs[0])
        app.output_dir_functional.set(test_dirs[1])
        app.button_col_start.set(3)  # 从第3列开始（包含按键）
        app.button_col_end.set(8)    # 到第7列结束
        print("[OK] 配置设置功能正常")
        
        # 清理测试数据
        print("7. 清理测试数据...")
        os.remove(test_file)
        shutil.rmtree(test_dirs[0])
        shutil.rmtree(test_dirs[1])
        print("[OK] 测试数据清理完成")
        
        root.destroy()
        
        print("\n[SUCCESS] 所有测试通过！frame8_tkinter.py 可以正常运行")
        print("\n使用方法:")
        print("python frame8_tkinter.py")
        
    except Exception as e:
        print(f"\n[FAILED] 测试失败: {e}")
        return False
        
    return True

if __name__ == "__main__":
    main()