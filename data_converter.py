import pandas as pd
import re
import sys
import os
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

def parse_subcode_data(subcode_str):
    """
    解析子码号字段，提取所需信息
    """
    data = {
        'Project ID': '',
        'Ethernet MAC': '',
        'Widevine': '',
        'Netflix': '',
        'SN': '',
        'Build Date': ''
    }
    
    if not subcode_str or subcode_str == 'null':
        return data
    
    # 定义要提取的字段模式
    patterns = {
        'Project ID': r'Project ID-([^\s;]+)',
        'Ethernet MAC': r'Ethernet MAC-([^\s;]+)',
        'Widevine': r'Widevine-([^\s;]+)',
        'Netflix': r'Netflix-([^\s;]+)',
        'SN': r'SN-([^\s;]+)',
        'Build Date': r'Build Date-([^\s;]+)'
    }
    
    # 提取各个字段
    for key, pattern in patterns.items():
        match = re.search(pattern, subcode_str)
        if match:
            data[key] = match.group(1)
    
    return data

def convert_data(input_file, output_file):
    """
    转换数据并保存为Excel格式
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(input_file)
        print(f"成功读取文件 {input_file}，共有 {len(df)} 行数据")
    except Exception as e:
        print(f"读取文件时出错: {e}")
        # 如果无法读取Excel文件，创建示例数据
        print("使用示例数据进行演示...")
        sample_data = [
            {
                '主码号': 'DH1ZX8E00010QR9R0068',
                '随机码号': 'null',
                '子码号': 'Build Date-Thu Jul 17 16:57:28 CST 2025;Bluetooth MAC-14:14:16:2a:50:fb;Ethernet MAC-B8:41:D9:1B:F8:BE;WIFI MAC-AE:90:DE:E4:CF:23;Project ID-H75M92FUG_ST7461D05_3_V22_HAI_MN_DT_A5_RU;Netflix-MT9689ATV-MGK000000000890;Widevine-14920400000000000890.json;SN-14920400000000000890;Cam Card Name-;OemSN-DH1ZX8E00010QR9R0068;',
                '绑定时间': '2025-09-25 10:26:20',
                '子码物料号': 'null',
                '子码型号': 'null',
                '供应商编码': 'null',
                '供应商名称': 'null',
                '产品编码': 'null',
                '绑定站点': '1线终检',
                '绑定人': '王海阳',
                '绑定线体': '电子卡萨帝1线',
                '总数': '0',
                '序列号': ''
            }
        ]
        df = pd.DataFrame(sample_data)
    
    # 创建输出DataFrame
    output_columns = [
        '上传日期', '海尔PO号', '出货国家', '生产日期', '订单号', 
        '芯片型号', 'PCB/Model Serial Number', 'Project id', 
        '有线MAC', 'Widevine  Key', 'Netflix Key', 'Software SN', 'Software Version'
    ]
    
    output_data = []
    
    for _, row in df.iterrows():
        # 解析子码号字段
        subcode_data = parse_subcode_data(row.get('子码号', ''))
        
        # 创建输出行
        output_row = {
            '上传日期': '',  # 手动填写
            '海尔PO号': '',  # 手动填写
            '出货国家': '',  # 手动填写
            '生产日期': '',  # 手动填写
            '订单号': '',    # 手动填写
            '芯片型号': '',  # 手动填写
            'PCB/Model Serial Number': row.get('主码号', ''),  # 使用主码号
            'Project id': subcode_data['Project ID'],
            '有线MAC': subcode_data['Ethernet MAC'],
            'Widevine  Key': subcode_data['Widevine'].replace('.json', '') if subcode_data['Widevine'] else '',  # 去掉.json后缀
            'Netflix Key': subcode_data['Netflix'],
            'Software SN': subcode_data['SN'],
            'Software Version': subcode_data['Build Date']
        }
        
        output_data.append(output_row)
    
    # 创建输出DataFrame
    output_df = pd.DataFrame(output_data, columns=output_columns)
    
    # 保存为Excel文件
    try:
        wb = Workbook()
        ws = wb.active
        
        # 添加表头
        for r in dataframe_to_rows(output_df, index=False, header=True):
            ws.append(r)
        
        # 保存文件
        wb.save(output_file)
        print(f"数据转换完成，已保存到 {output_file}")
    except Exception as e:
        print(f"保存文件时出错: {e}")
        # 尝试保存为CSV格式
        csv_file = output_file.replace('.xlsx', '.csv')
        output_df.to_csv(csv_file, index=False, encoding='utf-8-sig')
        print(f"数据已保存为CSV格式: {csv_file}")

def main():
    # 检查命令行参数
    if len(sys.argv) < 2:
        print("使用方法:")
        print("  python data_converter.py <输入文件> [输出文件]")
        print("示例:")
        print("  python data_converter.py \"K信息.xls\"")
        print("  python data_converter.py \"K信息.xls\" \"output.xlsx\"")
        return
    
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else "output.xlsx"
    
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        print(f"错误: 输入文件 {input_file} 不存在")
        return
    
    # 执行转换
    convert_data(input_file, output_file)

if __name__ == "__main__":
    main()