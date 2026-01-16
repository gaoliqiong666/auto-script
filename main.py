import os
import sys
import tkinter as tk
from tkinter import TOP, ttk

import ttkbootstrap as ttkb

# from matplotlib.docstring import copy
from frame1 import setup_frame1, update_treeview
from frame2 import setup_frame2
from frame3 import App
from frame4 import Function
from frame5 import setup_frame5
from frame6 import setup_frame6
from frame7 import AppOutput
from frame8 import setup_frame8
from frame9 import setup_frame9
from frame10 import setup_frame10

style = ttkb.Style(theme="cerculean")
root = style.master

# Total themes: 18
# Available themes: ['cosmo', 'flatly', 'litera', 'minty', 'lumen', 'sandstone', 'yeti', 'pulse', 'united', 'morph', 'journal',
#  'darkly', 'superhero', 'solar', 'cyborg', 'vapor', 'simplex', 'cerculean']

root.title("自动化快捷程序")


def on_close():
    # app_instance.cleanup()
    root.destroy()  # 销毁窗口
    sys.exit()  # 完全退出程序


# root.attributes("-topmost", True)  # 窗口置顶


# 在这里设置窗口的最大宽度为1500像素
root.maxsize(1500, 9999)
root.protocol("WM_DELETE_WINDOW", on_close)

# 创建Notebook
notebook = ttk.Notebook(root)
notebook.pack(pady=10, expand=True)

# 创建两个Frame，分别对应两个不同的程序
frame1 = ttk.Frame(notebook, width=400, height=400)
frame1.pack(fill="both", expand=True)

frame2 = ttk.Frame(notebook, width=400, height=400)
frame2.pack(fill="both", expand=True)

frame3 = ttk.Frame(notebook, width=400, height=400)
frame3.pack(fill="both", expand=True)

frame4 = ttk.Frame(notebook, width=400, height=400)
frame4.pack(fill="both", expand=True)


frame5 = ttk.Frame(notebook, width=400, height=400)
frame5.pack(fill="both", expand=True)

frame6 = ttk.Frame(notebook, width=400, height=400)
frame6.pack(fill="both", expand=True)

frame7 = ttk.Frame(notebook, width=400, height=400)
frame7.pack(fill="both", expand=True)

frame8 = ttk.Frame(notebook, width=400, height=400)
frame8.pack(fill="both", expand=True)

frame9 = ttk.Frame(notebook, width=400, height=400)
frame9.pack(fill="both", expand=True)

frame10 = ttk.Frame(notebook, width=400, height=400)
frame10.pack(fill="both", expand=True)

# 将Frame添加到notebook作为页签
notebook.add(frame1, text="自动化脚本编写")
notebook.add(frame2, text="功能转自动脚本")
notebook.add(frame3, text="远程自动化录制")
notebook.add(frame4, text="本地导出工具")
notebook.add(frame5, text="Excel文件合并工具")
notebook.add(frame6, text="解密csv和xlsx文件")
notebook.add(frame7, text="导出报告自动化")
notebook.add(frame8, text="智能匹配")
notebook.add(frame9, text="测量库到功能用例")
notebook.add(frame10, text="远程接口调用测试")


setup_frame1(frame1, root)
setup_frame2(frame2, root)

setup_frame3 = App(frame3, root)
setup_frame4 = Function(frame4, root)

setup_frame5(frame5, root, update_treeview)
setup_frame6(frame6, root)
setup_frame7 = AppOutput(frame7, root)
setup_frame8(frame8, root)
setup_frame9(frame9, root)
setup_frame10(frame10, root)

# 启动主循环
root.mainloop()
