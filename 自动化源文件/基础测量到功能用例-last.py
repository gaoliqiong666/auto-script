import pandas as pd

def generate_test_cases(input_file, output_file):
    """
    从输入的Excel文件中生成测试用例，并将结果保存到输出的Excel文件中。

    Parameters:
    input_file (str): 输入的Excel文件路径。
    output_file (str): 输出的Excel文件路径。
    """
    # 读取输入Excel文件
    df = pd.read_excel(input_file)

    # 创建一个新的DataFrame用于存储测试用例
    test_cases = []

    # 初始化当前用例信息
    current_script_name = None
    current_measurement_name = None
    current_results = []
    script_number = 1

    def add_test_case(script_name, measurement_name, results, meas_tools):
        """
        添加一个测试用例到test_cases列表中。

        Parameters:
        script_name (str): 自动化脚本名称。
        measurement_name (str): 测量项名称。
        results (list): 包含测量结果元组 (英文结果, 中文结果, 默认单位) 的列表。
        meas_tools (str): 测量工具。
        """
        nonlocal script_number
        model_name = row['模式']
        steps = f"1、[{model_name}冻结]下，[激活测量]，测量[{measurement_name}]，使用测量工具[{meas_tools}], 检查测量项和单位"
        results_str = '\n'.join([f"{i+1}. [测量项和单位]{en}|{cn}" + (f'：{unit}' if unit else '') for i, (en, cn, unit) in enumerate(results)])
        keywords = f"200_{script_number:03d}_{script_name}{{中}}；200_{script_number:03d}_{script_name}{{英}}"
        script_no = f"200_{script_number:03d}_"
        
        test_cases.append({
            '用例编号': '',
            '一级模块': '基础测量',
            '二级模块': model_name,
            '三级模块': '测量项和单位',
            '四级模块': '',
            '用例标题': script_name,
            '用例等级': '中',
            '执行方式': '自动',
            '预置条件': '',
            '操作步骤': steps,
            '期望结果': results_str,
            '自动化脚本名称': keywords,
            '脚本编号': script_no
        })
        script_number += 1

    # 遍历DataFrame的每一行
    for index, row in df.iterrows():
        measurement_en = row['测量结果(英)'] + "{英}"
        measurement_cn = row['测量结果(中)'] + "{中}"
        default_unit = row['默认单位']
        meas_tools = row['测量工具(测量方法)']
        print(f"Index: {index}, Measurement (EN): {measurement_en}, Measurement (CN): {measurement_cn}, Default Unit: {default_unit}, Measurement Tools: {meas_tools}")

        # 检查测量结果是否有效，创建当前结果列表
        if pd.notna(measurement_en) and pd.notna(measurement_cn):
            current_results.append((measurement_en, measurement_cn, default_unit))

        if pd.notna(row['自动化脚本名称']):
            # 如果当前有累积的步骤和结果，先添加到测试用例中
            if current_script_name:
                add_test_case(current_script_name, current_measurement_name, current_results, current_meas_tools)
             
            # 开始一个新的用例
            current_script_name = row['自动化脚本名称']
            current_measurement_name = row['测量项名称']
            current_results = []
            current_meas_tools = meas_tools  # 更新current_meas_tools

    # 处理最后一个用例
    if current_script_name:
        add_test_case(current_script_name, current_measurement_name, current_results, current_meas_tools)

    # 将测试用例转换为DataFrame并写入新的Excel文件
    test_cases_df = pd.DataFrame(test_cases)
    test_cases_df.to_excel(output_file, index=False)

generate_test_cases('D:\\Downloads\\measument_autotest\\测量相关的代码\\2022-12-05 基础测量+自动化.xlsx', 'D:\\Downloads\\measument_autotest\\测量相关的代码\\基础测量1.xlsx')
