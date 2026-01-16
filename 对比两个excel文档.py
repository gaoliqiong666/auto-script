# D:\measument_autotest\测量排布标准自动化库和D:\measument_autotest\Measure对比
# 2025年10月24日17:52:16 --已完成

import pandas as pd

# 文件路径
excel1_path = 'D:\\measument_autotest\\Measure\\Menu_OB-1.xlsx'
excel2_path = 'D:\\measument_autotest\\测量排布标准自动化库\\OB-标准自动化出厂库.xlsx'

# 读取Excel文件
excel1 = pd.read_excel(excel1_path)
excel2 = pd.read_excel(excel2_path)

# 定义核对标准的列
excel1_cols = ['Menu id 0', 'Menu id 2', 'Menu id 3', 'Menu id 4', 'Menu id 5', 'Element id', '发送ID']
excel2_cols = ['模式', '科室', '类别', '测量组及测量项', '测量组及测量项.1', '预期ID']

# 在Excel2中新增两列
excel2['结果'] = ''
excel2['发送ID'] = ''

# 逐行比较
for i, row2 in excel2.iterrows():
    match_row = excel1[
        (excel1['Menu id 0'] == row2['科室']) & 
        (excel1['Menu id 2'] == row2['模式'])
    ]
    
    for _, row1 in match_row.iterrows():
        # 获取Excel1中的列值，考虑列缺失的情况
        menu_id_3 = row1.get('Menu id 3', None)
        menu_id_4 = row1.get('Menu id 4', None)
        menu_id_5 = row1.get('Menu id 5', None)
        element_id = row1.get('Element id', None)
        
        # 获取Excel2中的列值
        category = row2.get('类别', None)
        meas_group = row2.get('测量组及测量项', None)
        meas_group_1 = row2.get('测量组及测量项.1', None)
        expected_id = row2.get('预期ID', None)
        
        # 判断'测量项'列是否有值
        if pd.isna(meas_group) and pd.isna(meas_group_1):  # '测量项'和'测量组及测量项.1'都为空
            if element_id == expected_id:  # 只判断'预期ID'
                excel2.at[i, '结果'] = '匹配'
                excel2.at[i, '发送ID'] = row1['发送ID']
                break
            else:
                excel2.at[i, '结果'] = '不匹配'
        elif not pd.isna(meas_group_1):  # 如果'测量组及测量项.1'有值
            if element_id == expected_id:  # 直接比较'预期ID'
                excel2.at[i, '结果'] = '匹配'
                excel2.at[i, '发送ID'] = row1['发送ID']
                break
            else:
                excel2.at[i, '结果'] = '不匹配'
        elif not pd.isna(meas_group):  # 如果'测量组及测量项'有值
            if element_id == expected_id:  # 直接比较'预期ID'
                excel2.at[i, '结果'] = '匹配'
                excel2.at[i, '发送ID'] = row1['发送ID']
                break
            else:
                excel2.at[i, '结果'] = '不匹配'

# 保存更新后的Excel2文件
excel2.to_excel('D:\\measument_autotest\\OB_updated.xlsx', index=False)

print("核对完成，更新后的文件已保存为 OB_updated.xlsx")


