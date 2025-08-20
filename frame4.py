
import paramiko
import tkinter as tk
import os
import uuid
from datetime import datetime
import time
import pandas as pd
import re
from tkinter import ttk
from tkinter import filedialog
import subprocess
import cv2
import shutil
from os.path import isdir
from PIL import Image
import numpy as np
import logging

class Function:

    def __init__(self, frame, root):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_columnconfigure(1, weight=1)
        frame.grid_columnconfigure(2, weight=1)

        self.root = root

        self.channel = None
        self.fetching = False
        self.temp_files = []
        
        
        # 第一个功能区
        func1_frame = ttk.LabelFrame(frame, text="功能1：Record_Kbd_Mouse文件生成自动化脚本")
        func1_frame.grid(row=0, column=0, sticky="ew", padx=5, pady=5)
        
        self.file_name_entry = tk.Entry(func1_frame, width=70)
        self.file_name_entry.grid(row=1, column=0, sticky=tk.EW, padx=5)
        self.add_default_text(self.file_name_entry,"输入自动化脚本名称") # 默认输入内容

        self.file_name_button = tk.Button(func1_frame, text="合并文件并生成自动化脚本", command=self.merge_files)
        self.file_name_button.grid(row=1, column=1)
        
        self.label1 = tk.Label(func1_frame, foreground='blue')
        self.label1.grid(row=1, column=2)
        
        
        # 第一个功能区
        func2_frame = ttk.LabelFrame(frame, text="功能2：删除Record_Kbd_Mouse前X行")
        func2_frame.grid(row=1, column=0, sticky="ew", padx=5, pady=5)
        
        # 常用的功能，放这里一起用（2023-09-06添加）
        self.del_rows_entry = tk.Entry(func2_frame, width=70)
        self.del_rows_entry.grid(row=2, column=0)
        self.add_default_text(self.del_rows_entry,"输入X-1的数字") # 默认输入内容

        self.del_rows_button = tk.Button(func2_frame, text="删除txt日志中的0-X行", command=self.delete_lines)
        self.del_rows_button.grid(row=2, column=1, sticky=tk.EW, padx=5)
        
        # 删除后X行
        self.del_rows_after_entry = tk.Entry(func2_frame, width=70)
        self.del_rows_after_entry.grid(row=3, column=0)
        self.add_default_text(self.del_rows_after_entry,"输入X的数字") # 默认输入内容

        self.del_rows_after_button = tk.Button(func2_frame, text="删除txt日志中的X行后的内容", command=self.delete_lines_after_x)
        self.del_rows_after_button.grid(row=3, column=1, sticky=tk.EW, padx=5)
        
        
        # 第三个功能区
        func3_frame = ttk.LabelFrame(frame, text="功能3：视频切片为每一帧")
        func3_frame.grid(row=2, column=0, sticky="ew", padx=5, pady=5)
        
        self.video_path_entry = tk.Entry(func3_frame, width=70)
        self.video_path_entry.grid(row=3, column=0)
        self.add_default_text(self.video_path_entry,"视频路径为英文") # 默认输入内容
        
        self.video_path_button = tk.Button(func3_frame, text="视频切为图片", command=self.video_to_image)
        self.video_path_button.grid(row=3, column=1, sticky=tk.EW, padx=5)
        
        self.video_path_label = tk.Label(func3_frame, foreground='blue')
        self.video_path_label.grid(row=3, column=2)
        
        
        # 第四个功能区
        func4_frame = ttk.LabelFrame(frame, text="功能4：导出自动化的设置和回传判断")
        func4_frame.grid(row=4, column=0, sticky="ew", padx=5, pady=5)
        
        ttk.Label(func4_frame, text="输入自动化源文件路径和自动化执行路径（老脚本调试用）").grid(row=1, column=0, sticky=tk.W)
        # 自动化执行的文件
        self.open_file_entry = tk.Entry(func4_frame, width=70)
        self.open_file_entry.grid(row=2, column=0)
        # self.add_default_text(self.open_file_entry,"执行的excel文件路径") # 默认输入内容
        self.open_file_entry.insert(0,"E:/autotest/app-autotest-不带回调的导出.xlsx")
        
        self.save_file_entry = tk.Entry(func4_frame, width=70)
        self.save_file_entry.grid(row=3, column=0)
        # self.add_default_text(self.save_file_entry,"自动化文件夹路径") # 默认输入内容
        self.save_file_entry.insert(0,"E:/autotest/0 doppler_2022-12-12/test_script")

        self.save_graph_button = tk.Button(func4_frame, text="excel转自动执行文件", command=self.autotest_file)
        self.save_graph_button.grid(row=3, column=1, sticky=tk.EW, padx=5)
        
        
        ttk.Label(func4_frame, text="输入自动化文件路径和自动化报告路径（老脚本调试用）").grid(row=5, column=0, sticky=tk.W)
        # 自动化完成后的报告填写
        self.autotest_file_entry = tk.Entry(func4_frame, width=70)
        self.autotest_file_entry.grid(row=6, column=0)
        self.autotest_file_entry.insert(0,"E:/autotest/导出自动化_20240320.xlsx")
        
        self.autotest_floder_entry = tk.Entry(func4_frame, width=70)
        self.autotest_floder_entry.grid(row=6, column=0)
        self.autotest_floder_entry.insert(0,"E:/autotest/0 doppler_2022-12-12/report/2023-11-17_14-06-04/probe0")

        self.save_graph_button = tk.Button(func4_frame, text="自动化完成后转excel报告", command=self.autotest_result_file)
        self.save_graph_button.grid(row=6, column=1, sticky=tk.EW, padx=5)
  
        ttk.Label(func4_frame, text="请输入导出结果路径和导出合并检查的保存路径").grid(row=8, column=0, sticky=tk.W)       
        # 自动化导出后的图片做拼接，方便结果对比
        self.output_file_entry = tk.Entry(func4_frame, width=70)
        self.output_file_entry.grid(row=9, column=0)
        self.add_default_text(self.output_file_entry,"USB复制到本地的//路径") # 默认输入内容
        
        self.concat_images_floder_entry = tk.Entry(func4_frame, width=70)
        self.concat_images_floder_entry.grid(row=10, column=0)
        self.add_default_text(self.concat_images_floder_entry,"导出图片拼接//路径") # 默认输入内容

        self.save_graph_button = tk.Button(func4_frame, text="自动化导出图片拼接验证", command=self.concat_images)
        self.save_graph_button.grid(row=10, column=1, sticky=tk.EW, padx=5)
        
        
        
        # # 调整位置

        # self.save_graph_button.grid_configure(padx= 20, pady= 15)
        # self.file_name_entry.grid_configure(padx= 10, pady= 20)
        # self.file_name_button.grid_configure(padx= 20, pady= 20)


        

      
    def add_default_text(self, entry, default_text):
        # 设置默认提示文本
        entry.insert(0, default_text)  
        entry.config(fg='grey')
        
        # 根据提示信息的长度动态调整输入框的大小
        # entry.config(width = len(default_text))
        
        # 绑定事件
        entry.bind('<FocusIn>',lambda event: self.on_entry_click(event, entry,default_text))
        entry.bind('<FocusOut>',lambda event: self.on_focusout(event, entry,default_text))    
      
    def on_entry_click(self,event,entry,default_text):
        # 清除默认提示文本
        if entry.get() == default_text:
            entry.delete(0,tk.END)
            entry.config(fg='black')
    
    def on_focusout(self, event,entry,default_text):
        # 为空时恢复默认文本
        if entry.get() == "":
            entry.insert(0,default_text)
            entry.config(fg='grey')  
     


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


    def script_conversion(self):
        # 将生成的脚本写入文件
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path2 = 'record_file/Script/'
        script_path = os.path.join(current_dir,relative_path2) #设定操作log的所有文件所在位置
        
        current_dir = os.path.dirname(os.path.abspath(__file__))
        relative_path4 = 'record_file/auto_script/'
        output_path = os.path.join(current_dir,relative_path4)
        

        merged_file_name = self.file_name_entry.get() + '.txt'
        path = os.path.join(script_path + merged_file_name) 

        f = open(path, 'r') # 一个一个的打开所有文件
        
        df1 = pd.DataFrame(
            [["Loop", "Time_dif", "Action_type", "Button_ID", "Parameter1", "Parameter2", "Parameter3",
            "Parameter4", "Parameter5","Tag", "Set_method", "Probe_condition", "Exam_condition"]])
        df2 = pd.DataFrame([["Method", "Parameter", "Expect", "Result", "Test_result", "Compare_rect", "Threshold"]])
        df3 = pd.DataFrame([["Remark"]])

        script_name = merged_file_name.split('.')[0] + '.xlsx' # 用Log名字去掉后缀做为script的名字

        tag_str = 'Event ID:'
        last_time = '0'
        time_dif = 0
        result_str = 'Result:'

        for line in f:
            if tag_str in line:
                # continue  # 如果没有需要提取的，就跳过该行
                get_time_str = re.findall(r'[[](.*?)[]]', line)  # 提取中括号的内容
                time_str = get_time_str[0].replace(',', '.')  # 选择第一个中括号内容，并把,替换成.

                this_time = datetime.strptime(time_str, '%Y-%m-%d %H:%M:%S.%f')  # 字符串转换时间格式

                if last_time != '0':
                    time_dif = (this_time - last_time).seconds + (this_time - last_time).microseconds / 1000000  # 相减后转换成秒
                last_time = this_time

                cmd = line.split(tag_str)[1]
                button_id = cmd.split('(')[0]
                parameter_all = cmd.split('(')[1]
                parameter_str = parameter_all.split(')')[0].split(',')
                parameter_remark = parameter_all.split(')')[1]

                # 第一个表
                write_str1 = ['1', time_dif, 'Normal', button_id]  # 第一个1是把loop值默认设置为1
                write_str1.extend(parameter_str)
                ds1 = pd.DataFrame([write_str1])
                df1 = pd.concat([df1, ds1], ignore_index=True)

                # 第二个以Tag开始的表
                write_str2 = ['']
                ds2 = pd.DataFrame([write_str2])
                df2 = pd.concat([df2, ds2], ignore_index=True)
                
                # 第三个表
                ds3 = pd.DataFrame([parameter_remark])
                df3 = pd.concat([df3, ds3], ignore_index=True)
                
            if result_str in line:
                cmd = line.split(result_str)[1]
                list = cmd.split(';')
                Action_type = list[0]
                Method=list[1]
                Parameter=list[2]
                Expect=list[3]
                # Image_name=list[4]
                # ImageA_path=list[5]
                Compare_rect=list[6]
                Threshold=list[7]
                Remark=list[8]           
                
                # 第一个表
                write_str1 = ['1', '0.5', Action_type]  # 第一个1是把loop值默认设置为1
                # write_str1.extend(parameter_str)
                ds1 = pd.DataFrame([write_str1])
                df1 = pd.concat([df1, ds1], ignore_index=True)
                # 第二个以Tag开始的表
                write_str2 = [Method,Parameter,Expect,'','',Compare_rect,Threshold]
                print(write_str2)
                ds2 = pd.DataFrame([write_str2])
                df2 = pd.concat([df2, ds2], ignore_index=True)
                
                # 第三个表
                write_str3 = [Remark]
                ds3 = pd.DataFrame([write_str3])
                df3 = pd.concat([df3, ds3], ignore_index=True)
        
            else:
                continue

        # 把三个表数据合并，写入并保存到script文件夹下
        df = pd.concat([df1, df2, df3], axis=1, join='inner')
        df.to_excel(output_path+script_name, header=None, index=False)
        
        # 整理脚本,删除无意义的鼠标移动
        open_script = pd.read_excel(output_path+script_name)
        to_be_deleted = []         
        for index,row in open_script.iterrows():
        # 判断鼠标移动时间是不是为0或该行鼠标坐标和下一行一致
            if row[1] == 0 and row[3] == 'MOUSE_MOVE':
                to_be_deleted.append(index)
            elif row[1] != 0 and row[3] == 'MOUSE_MOVE' and open_script.iloc[index + 1, 3] == 'MOUSE_MOVE' and row[4] == open_script.iloc[index + 1, 4] and  row[5] == open_script.iloc[index + 1, 5]:
                to_be_deleted.append(index+1)
        open_script.drop(to_be_deleted, inplace=True)
        open_script.reset_index(drop=True, inplace=True)
        open_script.to_excel(output_path+script_name, index=False)
        
        self.label1.config(text=f"自动化脚本生成成功: {output_path+script_name}")
        f.close()
        
                    
    def delete_lines(self):
        
        del_rows_number = int(self.del_rows_entry.get())
        file_path='F:\\script_log\\Record_Kbd_Mouse.txt'
        # 读取文件内容
        with open(file_path, 'r', encoding='utf-8') as file:
            lines = file.readlines()

        # 删除指定列
        
        del lines[:del_rows_number]

            # 将修改后的内容写回文件
        with open(file_path, 'w', encoding='utf-8') as file:
            file.writelines(lines)

    def delete_lines_after_x(self):
        del_rows_number = int(self.del_rows_after_entry.get())
        file_path='F:\\script_log\\Record_Kbd_Mouse.txt'
        with open(file_path,'r', encoding='utf-8') as file:
            lines = file.readlines()
            
        if del_rows_number<=len(lines):
            new_lines = lines[:del_rows_number]
        else:
            new_lines = lines
            
            
        # 将修改后的内容写回文件
        with open(file_path, 'w', encoding='utf-8') as file:
            file.writelines(new_lines)
            


    def video_to_image(self):

        video_path = (self.video_path_entry.get())
        # 打开视频文件
        video_capture = cv2.VideoCapture(video_path)

        # 获取视频的帧数
        frame_counts = int(video_capture.get(cv2.CAP_PROP_FRAME_COUNT))

        print(frame_counts)

        image_path = video_path.split('.')[0]+'-frame/'
        print(image_path)

        # 创建一个文件夹用于存储截图
        if not os.path.exists(image_path):
            os.makedirs(image_path)

        # 初始化帧计数器
        frame_count = 1

        # 循环遍历视频的每一帧
        while True:
            # 读取一帧
            success, frame = video_capture.read()
            
            # 如果成功读取了一帧，则进行处理
            if success:
                # 截取的图片的文件名
                filename = os.path.join(image_path, 'frame_{}.jpg'.format(frame_count))
                print(filename)
                # 保存截取的图片到文件夹中
                cv2.imwrite(filename, frame)
                
                # 更新帧计数器
                frame_count += 1
                
            # 如果读取失败，则退出循环
            else:
                break
        self.video_path_label.config(text='导出路径为：'+ image_path)
        # 释放 VideoCapture 对象
        video_capture.release()

    def autotest_file(self):

        # 要执行的文件路径
        app_path = self.open_file_entry.get()

        # 保存目标文件的文件夹路径，即自动化路径
        target_folder_path = self.save_file_entry.get()
        
        # 新的文件名
        app_new_path = os.path.dirname(app_path)
        time_now = time.strftime('%Y%m%d')
        new_file_name = '导出自动化_' + time_now + '.xlsx'
        new_app_path = os.path.join(app_new_path,new_file_name)

        # 清空自动化文件夹的内容
        if os.path.exists(target_folder_path):
            shutil.rmtree(target_folder_path)

        # 打开app-autotest.xlsx文件
        df = pd.read_excel(app_path)
        
        # 复制表
        df_copy = df[df['是否执行'] == 1].copy()
        
        count = 0

        # 遍历每一行
        for i,row in df.iterrows():
            # 获取勾选列的值
            checked = row["是否执行"]
            
            if checked == 1:
                count += 1 
                # 获取文件路径列的值
                folder_name = str(row["自动化文件夹"])
                file_name = str(row["自动化文件"])
                # 组合成完整的文件路径
                file_path = os.path.join(folder_name, file_name)

                num_str = str(count).zfill(4)

                # 新文件
                new_file_name = "[{}]{}".format(num_str,file_name)

                # 新文件路径
                new_file_path = os.path.join(target_folder_path, new_file_name)

                # 拷贝文件到目标路径
                try:
                    os.makedirs(target_folder_path, exist_ok=True)
                    shutil.copyfile(file_path, new_file_path)
                    print("文件复制成功！新文件路径：", new_file_path)
                    
                    # 将新文件名回填
                    df_copy.at[i,'自动化文件'] = new_file_name
                except Exception as e:
                    print("文件复制失败:", str(e))
              
        df_copy.to_excel(new_app_path, index = False)


    def autotest_result_file(self):
        excelA_path = self.autotest_file_entry.get()
        df_A = pd.read_excel(excelA_path)

        # 读取 autotest_path 文件中的数据
        autotest_path = self.autotest_floder_entry.get()
        autotest_files = []
        for filename in os.listdir(autotest_path):
            if filename.endswith('.xlsx'):
                autotest_files.append(os.path.join(autotest_path,filename))

        remark = ''

        # 遍历 ExcelA 表格的每一行
        for index, row in df_A.iterrows():
            filename = row['自动化文件']
            test_result = None

            # 查找 autotest_path 文件中的对应文件
            for file in autotest_files:
                if filename in file:
                    test_result_df = pd.read_excel(file)
                    test_result = pd.read_excel(file)['Test_result'].tolist()
                    remark = pd.read_excel(file)['Remark'].tolist()
                    
                
                    action_type = test_result_df['Action_type'].tolist()
                    
                    # 遍历测试结果
                    for i in range(len(test_result)):
                        if action_type[i] == "Check":
                            df_A.at[index, '执行结果'] = str(test_result[i])
                            df_A.at[index, '执行输出'] = str(remark[i])
                            break
                    break


        # 保存结果到 ExcelA 表格
        df_A.to_excel(excelA_path, index=False)
        
        
        
#---将文件夹下所有的图片和视频第一帧拼接-----#
    # 获取视频的第一帧图片
    def extract_first_frame(self,video_path, output_path):
        cap = cv2.VideoCapture(video_path)
        while True:
            ret, frame = cap.read()
            if not ret:
                break 
            cv2.imwrite(output_path, frame)
            break
        cap.release()
        
    # 获取文件夹下所有文件最底层的文件路径
    def get_last_level_folders(self,folder_path):
        last_level_folders = []
        if os.path.exists(folder_path):
            print("文件路径存在")
        else:
            print("文件路径不存在")
        for root,dirs,files in os.walk(folder_path):
            if len(dirs) == 1 and len(files) == 0:
                last_level_folders.append(os.path.join(root,dirs[0]))
        return last_level_folders


    def concat_images(self):
        folder_path_A = self.output_file_entry.get()
        folder_path_B = self.concat_images_floder_entry.get()
        # 获取文件夹A下的所有子文件夹
        last_level_folders= self.get_last_level_folders(folder_path_A)
        for folder in last_level_folders:

            # 遍历子文件夹下的所有子文件,file到最底层的avi文件
            for root, dirs, files in os.walk(folder):
                for file in files:
                    try:
                        # 检查文件是否为视频文件
                        if file.endswith((".avi")):
                            video_path = os.path.join(folder,file)
                            new_vedio_frame = file.split('.')[0] + "_frame.jpg"
                            frame_output_path = os.path.join(folder, new_vedio_frame)
                            
                            # 提取视频文件的第一帧图像
                            self.extract_first_frame(video_path, frame_output_path)
                        
                        new_file_name = folder.split('\\')[-2]+'.jpg'
                        print(new_file_name)
                        
                        new_folder_path_B = os.path.join(folder_path_B,new_file_name)
                        print(f'新图片路径是：{new_folder_path_B}')
                        self.concat_images_folder(folder, new_folder_path_B, direction="horizontal")

                    except (IOError, cv2.error):
                        # 忽略非图像文件和视频文件处理错误
                        continue

                
    # 给不满足1920*1080的图片建一个背景，方便合并不改变大小
    def place_images_on_backgroud(self,image_path):
        # 创建白色背景图像
        background_color = (255, 255, 255)  # 白色背景
        background_size=(1920, 1080)
        background = np.ones((background_size[1], background_size[0], 3), dtype=np.uint8) * background_color
        
        # 将图片放置在背景中
        img = cv2.imread(image_path)
        x_offset = int((background_size[0] - img.shape[1]) / 2)
        y_offset = int((background_size[1] - img.shape[0]) / 2)
        background[y_offset:y_offset+img.shape[0], x_offset:x_offset+img.shape[1]] = img

        cv2.imwrite(image_path, background)

    def concat_images_folder(self,folder_path, output_path, direction="horizontal"):
        # 读取文件夹中的所有图片路径
        image_paths = [os.path.join(folder_path, f) for f in os.listdir(folder_path) if f.endswith(('.jpg', '.jpeg', '.png'))]
        
        # 读取所有图片
        images = []
        for path in image_paths:
            img = cv2.imread(path)
            if img is not None:
                if img.shape[0] != 1080 or img.shape[1] != 1920:
                    self.place_images_on_backgroud(path)
                    images.append(img)
                else:
                    images.append(img)
            time.sleep(0.5)
                
        # 检查是否找到任何图片
        if len(images) == 0:
            print("无法找到任何图片")
            return

        
        # 拼接所有图片
        if direction == "horizontal":
            concatenated = cv2.hconcat(images)
        elif direction == "vertical":
            concatenated = cv2.vconcat(images)
        else:
            print("无效的拼接方向")
            return
        
        # 保存拼接后的图片
        cv2.imwrite(output_path, concatenated)
        print("拼接完成，保存为", output_path)

#------------功能用例转自动化用例---------------------#
    def merge_excels(self, base_path, file_names):
        """ 按行合并多个Excel文件，处理列数不一致的情况。 """
        dataframes = []
        for file_name in file_names:
            file_path = os.path.join(base_path, file_name + '.xlsx')
            if os.path.exists(file_path):
                try:
                    df = pd.read_excel(file_path)
                    dataframes.append(df)
                except Exception as e:
                    logging.warning(f"读取或合并文件 {file_name} 失败: {e}")
            else:
                logging.warning(f"文件不存在: {file_path}")
        if dataframes:
            merged_df = pd.concat(dataframes, axis=0, ignore_index=True)
            return merged_df
        else:
            return pd.DataFrame()

    def update_excel_with_key_value(self, base_path, key_value_pair):
        """ 更新Excel文件中的except列的值。 """
        key, value = key_value_pair.split(':')
        file_path = os.path.join(base_path, key + '.xlsx')
        updated_df = pd.DataFrame()
        if os.path.exists(file_path):
            try:
                df = pd.read_excel(file_path)
                df['Expect'] = value  # 假设需要更新的列名为'except'
                df.to_excel(file_path, index=False)
                updated_df = df
            except Exception as e:
                logging.warning(f"更新文件 {key} 失败: {e}")
        else:
            logging.warning(f"文件不存在: {file_path}")
            
        return updated_df




    def cleanup(self):
        cv2.destroyAllWindows()
       