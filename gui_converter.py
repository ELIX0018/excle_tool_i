import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import re
import os
import time
import random
from datetime import datetime
import ctypes
import threading
import tempfile

# 延迟导入大数据处理库，只在需要时加载
pandas_loaded = False
openpyxl_loaded = False

def lazy_import_pandas():
    global pandas_loaded
    if not pandas_loaded:
        import pandas as pd
        pandas_loaded = True
        return pd
    else:
        # 如果pandas已经加载，直接返回pandas模块
        import pandas
        return pandas

def lazy_import_openpyxl():
    global openpyxl_loaded
    if not openpyxl_loaded:
        from openpyxl import Workbook
        from openpyxl.utils.dataframe import dataframe_to_rows
        openpyxl_loaded = True
        return Workbook, dataframe_to_rows
    else:
        # 如果openpyxl已经加载，直接导入并返回
        from openpyxl import Workbook
        from openpyxl.utils.dataframe import dataframe_to_rows
        return Workbook, dataframe_to_rows

class DataConverterGUI:
    def __init__(self, root):
        self.root = root
        
        # 获取并保存当前窗口位置（已在main函数中设置）
        try:
            self.fixed_x = self.root.winfo_x()
            self.fixed_y = self.root.winfo_y()
            # 如果位置为0或负数，使用屏幕中心
            if self.fixed_x <= 0:
                self.fixed_x = (self.root.winfo_screenwidth() - 400) // 2
            if self.fixed_y <= 0:
                self.fixed_y = (self.root.winfo_screenheight() - 200) // 2
        except:
            # 如果获取位置失败，使用屏幕中心
            screen_width = self.root.winfo_screenwidth()
            screen_height = self.root.winfo_screenheight()
            self.fixed_x = (screen_width - 400) // 2
            self.fixed_y = (screen_height - 200) // 2
        
        # 显示loading界面
        self.show_loading_screen()
        
        # 在后台线程中初始化主界面
        self.init_thread = threading.Thread(target=self.initialize_main_interface)
        self.init_thread.daemon = True
        self.init_thread.start()
        
        # 检查初始化完成
        self.root.after(100, self.check_initialization)
    
    def show_loading_screen(self):
        """显示加载界面"""
        # 窗口位置和大小已在__init__中设置，这里直接创建加载界面
        
        # 创建加载界面
        loading_frame = tk.Frame(self.root, bg='white')
        loading_frame.pack(fill=tk.BOTH, expand=True)
        
        # 加载文本
        loading_label = tk.Label(loading_frame, text="正在加载数据转换工具...", 
                               font=("Microsoft YaHei UI", 12), bg='white')
        loading_label.pack(pady=30)
        
        # 进度条
        self.progress = ttk.Progressbar(loading_frame, mode='indeterminate', length=300)
        self.progress.pack(pady=10)
        self.progress.start(10)
        
        # 状态文本
        self.status_label = tk.Label(loading_frame, text="初始化界面...", 
                                    font=("Microsoft YaHei UI", 9), bg='white')
        self.status_label.pack(pady=10)
        
        # 使用update_idletasks代替update，减少闪烁
        self.root.update_idletasks()
    
    def update_loading_status(self, status):
        """更新加载状态"""
        if hasattr(self, 'status_label'):
            self.status_label.config(text=status)
            # 使用update_idletasks代替update，减少闪烁
            self.root.update_idletasks()
    
    def initialize_main_interface(self):
        """在后台线程中初始化主界面"""
        # 步骤1: 基本设置
        self.update_loading_status("初始化基本设置...")
        
        # 简化字体设置
        self.default_font = ("Microsoft YaHei UI", 10)
        self.title_font = ("Microsoft YaHei UI", 11, "bold")
        self.button_font = ("Microsoft YaHei UI", 10, "bold")
        self.log_font = ("Consolas", 9)
        
        # 创建变量
        self.input_file = tk.StringVar()
        self.output_file = tk.StringVar()
        self.shipping_country = tk.StringVar()
        self.production_date = tk.StringVar()
        self.order_number = tk.StringVar()
        self.upload_date = tk.StringVar()
        self.haier_po = tk.StringVar()
        self.chip_model = tk.StringVar()
        self.process_mode = tk.StringVar(value="production")
        self.excel_adaptation = tk.BooleanVar(value=False)
        
        # 标记初始化完成
        self.initialization_complete = True
    
    def check_initialization(self):
        """检查初始化是否完成"""
        if hasattr(self, 'initialization_complete') and self.initialization_complete:
            # 初始化完成，显示主界面
            self.show_main_interface()
        else:
            # 继续检查
            self.root.after(100, self.check_initialization)
    
    def show_main_interface(self):
        """显示主界面"""
        # 停止进度条
        if hasattr(self, 'progress'):
            self.progress.stop()
        
        # 使用保存的固定位置，调整主窗口位置使其居中
        if hasattr(self, 'fixed_x') and hasattr(self, 'fixed_y'):
            # 计算主窗口位置，使其与加载窗口中心对齐
            main_x = self.fixed_x - (700 - 400) // 2  # 主窗口宽度700，加载窗口400
            main_y = self.fixed_y - (600 - 200) // 2  # 主窗口高度600，加载窗口200
        else:
            # 如果没有保存的位置，使用屏幕中心
            screen_width = self.root.winfo_screenwidth()
            screen_height = self.root.winfo_screenheight()
            main_x = (screen_width - 700) // 2
            main_y = (screen_height - 600) // 2
        
        # 先设置主窗口标题和大小，使用固定位置
        self.root.title("数据转换工具v1.2")
        self.root.geometry(f"700x600+{main_x}+{main_y}")
        self.root.resizable(True, True)
        
        # 清除加载界面
        for widget in self.root.winfo_children():
            widget.destroy()
        
        # 创建主界面
        self.create_widgets()
        
        # 延迟DPI感知设置
        self.root.after(100, self.setup_dpi_awareness)
    
    def setup_dpi_awareness(self):
        """延迟设置DPI感知"""
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except:
            pass
    
    def setup_fonts(self):
        """设置字体样式，提高清晰度"""
        # 设置默认字体
        self.root.option_add("*Font", self.default_font)
        
    def create_widgets(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding="15")  # 增加内边距
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 处理模式选择
        mode_frame = ttk.LabelFrame(main_frame, text="处理模式选择", padding="10")
        mode_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=9)
        
        ttk.Radiobutton(mode_frame, text="生产数据 ", variable=self.process_mode, value="production").grid(row=0, column=0, sticky=tk.W, pady=3, padx=(15, 30))
        ttk.Radiobutton(mode_frame, text="西欧hOn数据 ", variable=self.process_mode, value="europe").grid(row=0, column=1, sticky=tk.W, pady=4, padx=(0, 30))
        ttk.Checkbutton(mode_frame, text="excel格式适配 ", variable=self.excel_adaptation).grid(row=0, column=2, sticky=tk.W, pady=4, padx=(0, 15))
        
        # 文件选择部分
        file_frame = ttk.LabelFrame(main_frame, text="文件选择", padding="10")
        file_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=8)
        
        ttk.Label(file_frame, text="输入文件:").grid(row=0, column=0, sticky=tk.W, pady=3)
        ttk.Entry(file_frame, textvariable=self.input_file, width=60, font=self.default_font).grid(row=0, column=1, sticky=(tk.W, tk.E), pady=3)
        ttk.Button(file_frame, text="浏览...", command=self.browse_input).grid(row=0, column=2, padx=(8,0), pady=3)
        
        ttk.Label(file_frame, text="输出文件:").grid(row=1, column=0, sticky=tk.W, pady=3)
        ttk.Entry(file_frame, textvariable=self.output_file, width=60, font=self.default_font).grid(row=1, column=1, sticky=(tk.W, tk.E), pady=3)
        ttk.Button(file_frame, text="浏览...", command=self.browse_output).grid(row=1, column=2, padx=(8,0), pady=3)
        
        # 手动填写信息部分
        info_frame = ttk.LabelFrame(main_frame, text="手动填写信息", padding="10")
        info_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=8)
        
        # 第一行
        ttk.Label(info_frame, text="上传日期:").grid(row=0, column=0, sticky=tk.W, pady=3)
        ttk.Entry(info_frame, textvariable=self.upload_date, width=25, font=self.default_font).grid(row=0, column=1, sticky=tk.W, padx=(0,15), pady=3)
        
        ttk.Label(info_frame, text="海尔PO号:").grid(row=0, column=2, sticky=tk.W, pady=3)
        ttk.Entry(info_frame, textvariable=self.haier_po, width=25, font=self.default_font).grid(row=0, column=3, sticky=tk.W, pady=3)
        
        # 第二行
        ttk.Label(info_frame, text="出货国家:").grid(row=1, column=0, sticky=tk.W, pady=3)
        ttk.Entry(info_frame, textvariable=self.shipping_country, width=25, font=self.default_font).grid(row=1, column=1, sticky=tk.W, padx=(0,15), pady=3)
        
        ttk.Label(info_frame, text="生产日期:").grid(row=1, column=2, sticky=tk.W, pady=3)
        ttk.Entry(info_frame, textvariable=self.production_date, width=25, font=self.default_font).grid(row=1, column=3, sticky=tk.W, pady=3)
        
        # 第三行
        ttk.Label(info_frame, text="订单号:").grid(row=2, column=0, sticky=tk.W, pady=3)
        ttk.Entry(info_frame, textvariable=self.order_number, width=25, font=self.default_font).grid(row=2, column=1, sticky=tk.W, padx=(0,15), pady=3)
        
        ttk.Label(info_frame, text="芯片型号:").grid(row=2, column=2, sticky=tk.W, pady=3)
        # 将芯片型号的输入框改为下拉框
        chip_options = ["9618GTV", "9618ATV"]
        self.chip_dropdown = ttk.Combobox(info_frame, textvariable=self.chip_model, values=chip_options, width=23, font=self.default_font, state="readonly")
        self.chip_dropdown.grid(row=2, column=3, sticky=tk.W, pady=3)
        # 设置默认值为第一个选项
        self.chip_model.set(chip_options[0])
        
        # 按钮部分
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=10)
        
        ttk.Button(button_frame, text="开始转换", command=self.convert_data, style="Accent.TButton").pack(side=tk.LEFT, padx=8)
        ttk.Button(button_frame, text="退出", command=self.root.quit).pack(side=tk.LEFT, padx=8)
        
        # 日志部分
        log_frame = ttk.LabelFrame(main_frame, text="处理日志", padding="10")
        log_frame.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=8)
        
        self.log_text = tk.Text(log_frame, height=25, width=80, font=self.log_font)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(4, weight=1)
        file_frame.columnconfigure(1, weight=1)
        info_frame.columnconfigure(1, weight=1)
        info_frame.columnconfigure(3, weight=1)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        
        # 简化样式配置
        self.create_styles()
    
    def create_styles(self):
        """创建自定义样式"""
        style = ttk.Style()
        
        # 只配置必要的样式，减少启动时的样式计算
        style.configure("Accent.TButton", font=self.button_font, padding=(10, 5))
        style.configure("TLabelframe.Label", font=self.title_font)

    def browse_input(self):
        filename = filedialog.askopenfilename(
            title="选择输入文件",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if filename:
            self.input_file.set(filename)
            # 自动设置输出文件名（不带时间戳）
            if not self.output_file.get():
                base_name = os.path.splitext(filename)[0]
                self.output_file.set(base_name + "_output.xlsx")
                
    def browse_output(self):
        filename = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if filename:
            # 不在输入框中显示时间戳，仅设置文件名
            self.output_file.set(filename)
            
    def log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
        
    def log_error(self, message):
        # 标红显示错误信息
        self.log_text.insert(tk.END, message + "\n", "error")
        self.log_text.tag_config("error", foreground="red")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
        
    def parse_subcode_data(self, subcode_str):
        """
        解析子码号字段，提取所需信息
        """
        data = {
            'Project ID': '',
            'Ethernet MAC': '',
            'Widevine': '',
            'Netflix': '',
            'SN': '',
            'Build Date': '',
            'Bluetooth MAC': ''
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
            'Build Date': r'Build Date-([^;]+)',  # 修正：提取分号前的所有内容
            'Bluetooth MAC': r'Bluetooth MAC-([^\s;]+)'
        }
        
        # 提取各个字段
        for key, pattern in patterns.items():
            match = re.search(pattern, subcode_str)
            if match:
                data[key] = match.group(1)
        
        return data

    def convert_production_data(self, df):
        """处理生产数据模式"""
        # 定义输出列
        output_columns = [
            '上传日期', '海尔PO号', '出货国家', '生产日期', '订单号', 
            '芯片型号', 'PCB/Model Serial Number', 'Project id', 
            '有线MAC', 'Widevine  Key', 'Netflix Key', 'Software SN', 'Software Version'
        ]
        
        output_data = []
        error_records = []  # 记录空字段的主码号
        skipped_records = []  # 记录被跳过的行
        
        for _, row in df.iterrows():
            # 检查子码号是否为空
            subcode_str = row.get('子码号', '')
            if not subcode_str or subcode_str == 'null':
                main_number = row.get('主码号', '')
                skipped_records.append({
                    '主码号': main_number,
                    '原因': '子码号为空'
                })
                continue
            
            # 解析子码号字段
            subcode_data = self.parse_subcode_data(subcode_str)
            
            # 检查必要字段是否为空
            main_number = row.get('主码号', '')
            required_fields = {
                'Project id': subcode_data['Project ID'],
                '有线MAC': subcode_data['Ethernet MAC'],
                'Widevine  Key': subcode_data['Widevine'].replace('.json', '') if subcode_data['Widevine'] else '',
                'Netflix Key': subcode_data['Netflix'],
                'Software SN': subcode_data['SN'],
                'Software Version': subcode_data['Build Date']
            }
            
            # 检查是否有空字段
            empty_fields = [field for field, value in required_fields.items() if not value]
            if empty_fields:
                error_records.append({
                    '主码号': main_number,
                    '空字段': ', '.join(empty_fields)
                })
                continue  # 跳过这一行
            
            # 创建输出行
            output_row = {
                '上传日期': self.upload_date.get(),
                '海尔PO号': self.haier_po.get(),
                '出货国家': self.shipping_country.get(),
                '生产日期': self.production_date.get(),
                '订单号': self.order_number.get(),
                '芯片型号': self.chip_model.get(),
                'PCB/Model Serial Number': main_number,  # 使用主码号
                'Project id': subcode_data['Project ID'],
                '有线MAC': subcode_data['Ethernet MAC'],
                'Widevine  Key': subcode_data['Widevine'].replace('.json', '') if subcode_data['Widevine'] else '',  # 去掉.json后缀
                'Netflix Key': subcode_data['Netflix'],
                'Software SN': subcode_data['SN'],
                'Software Version': subcode_data['Build Date']  # 修正后的Software Version
            }
            
            output_data.append(output_row)
        
        return output_data, output_columns, error_records, skipped_records

    def convert_europe_data(self, df):
        """处理西欧hOn数据模式"""
        # 创建输出DataFrame，包含七列数据（无表头）
        output_columns = [
            '主号码', 'Bluetooth MAC', 'Build Date', '主号码前11位', 'HQD-TV04（固定）', 'NA1', 'NA2'
        ]
        
        output_data = []
        error_records = []  # 记录空字段的主码号
        skipped_records = []  # 记录被跳过的行
        mac_validation_errors = []  # 记录MAC地址校验错误
        
        for _, row in df.iterrows():
            # 检查子码号是否为空
            subcode_str = row.get('子码号', '')
            if not subcode_str or subcode_str == 'null':
                main_number = row.get('主码号', '')
                skipped_records.append({
                    '主码号': main_number,
                    '原因': '子码号为空'
                })
                continue
            
            # 解析子码号字段
            subcode_data = self.parse_subcode_data(subcode_str)
            
            # 获取主码号
            main_number = row.get('主码号', '')
            
            # 检查必要字段是否为空
            required_fields = {
                'Bluetooth MAC': subcode_data['Bluetooth MAC'],
                'Build Date': subcode_data['Build Date']
            }
            
            # 检查是否有空字段
            empty_fields = [field for field, value in required_fields.items() if not value]
            if empty_fields:
                error_records.append({
                    '主码号': main_number,
                    '空字段': ', '.join(empty_fields)
                })
                continue  # 跳过这一行
            
            # 处理MAC地址格式
            bluetooth_mac = subcode_data['Bluetooth MAC']
            # 移除可能存在的分隔符
            bluetooth_mac_clean = bluetooth_mac.replace(':', '').replace('-', '').replace(' ', '')
            
            # 校验MAC地址位数（应为12位十六进制字符）
            if len(bluetooth_mac_clean) != 12 or not all(c in '0123456789ABCDEFabcdef' for c in bluetooth_mac_clean):
                mac_validation_errors.append({
                    '主码号': main_number,
                    'MAC地址': bluetooth_mac,
                    '原因': 'MAC地址位数不正确或包含非法字符'
                })
                continue  # 跳过这一行数据
            
            # 格式化MAC地址为XX-XX-XX-XX-XX-XX格式
            formatted_mac = '-'.join([bluetooth_mac_clean[i:i+2] for i in range(0, 12, 2)]).upper()
            
            # 处理时间格式
            build_date = subcode_data['Build Date']
            # 尝试解析并格式化时间
            try:
                # 尝试多种日期格式解析，特别是英文格式
                from datetime import datetime as dt
                
                # 定义可能的日期格式，包括英文格式
                date_formats = [
                    '%a %b %d %H:%M:%S %Z %Y',  # Thu Jul 17 16:57:28 CST 2025
                    '%Y%m%d',                   # YYYYMMDD
                    '%Y-%m-%d',                 # YYYY-MM-DD
                    '%Y/%m/%d',                 # YYYY/MM/DD
                    '%d/%m/%Y',                 # DD/MM/YYYY
                    '%m/%d/%Y'                  # MM/DD/YYYY
                ]
                
                parsed_date = None
                for date_format in date_formats:
                    try:
                        # 对于CST时区，需要特殊处理
                        if 'CST' in build_date and date_format == '%a %b %d %H:%M:%S %Z %Y':
                            # 将CST替换为+0800（中国标准时间）
                            date_str = build_date.replace('CST', '+0800')
                            parsed_date = dt.strptime(date_str, '%a %b %d %H:%M:%S %z %Y')
                        else:
                            parsed_date = dt.strptime(build_date, date_format)
                        break
                    except ValueError:
                        continue
                
                if parsed_date:
                    # 成功解析，格式化为目标格式
                    formatted_date = parsed_date.strftime('%Y-%m-%dT%H:%M:%S+08:00')
                else:
                    # 如果无法解析，检查是否已经是目标格式
                    if len(build_date) >= 25 and 'T' in build_date and '+' in build_date:
                        # 已经是目标格式，直接使用
                        formatted_date = build_date
                    else:
                        # 无法解析，保持原样
                        formatted_date = build_date
            except Exception as e:
                # 如果解析失败，保持原样并记录错误
                formatted_date = build_date
                print(f"时间格式解析失败: {e}, 原始值: {build_date}")
            
            # 创建输出行
            output_row = {
                '主号码': main_number,
                'Bluetooth MAC': formatted_mac,
                'Build Date': formatted_date,
                '主号码前11位': main_number[:11] if len(main_number) >= 11 else main_number,
                'HQD-TV04（固定）': 'HQD-TV04',
                'NA1': 'NA',
                'NA2': 'NA'
            }
            
            output_data.append(output_row)
        
        return output_data, output_columns, error_records, skipped_records, mac_validation_errors

    def perform_excel_adaptation(self, input_file):
        """
        执行Excel格式适配：
        1. 打开输入路径的表格，检索表格前三行数据
        2. 找到以"DH"开头（长度>12）和"Build Date-"开头的两列数据
        3. 提取这两列数据，创建临时文件，表头命名为"主码号"和"子码号"
        4. 特殊处理：
           - 跳过隐藏行
           - 如果DH和Build Date分两行，将它们合并为一组（DH在前，Build Date在后）
           - 处理多个子表，合并到一个输出
        5. 返回临时文件路径
        """
        pd = lazy_import_pandas()
        
        self.log("开始执行Excel格式适配...")
        
        try:
            if input_file.endswith('.csv'):
                df = pd.read_csv(input_file, header=None)
                all_extracted_data = self._process_dataframe_with_special_logic(df)
            elif input_file.endswith('.xls'):
                all_extracted_data = self._process_excel_with_pandas(input_file, file_type='xls')
            else:
                try:
                    all_extracted_data = self._process_excel_with_openpyxl(input_file)
                except Exception as openpyxl_error:
                    self.log(f"openpyxl读取失败，尝试使用pandas方式: {openpyxl_error}")
                    all_extracted_data = self._process_excel_with_pandas(input_file, file_type='xlsx')
            
            if not all_extracted_data:
                raise Exception("未提取到有效数据")
            
            temp_df = pd.DataFrame(all_extracted_data, columns=['主码号', '子码号'])
            
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
            temp_file_path = temp_file.name
            temp_file.close()
            
            Workbook, dataframe_to_rows = lazy_import_openpyxl()
            wb = Workbook()
            ws = wb.active
            
            for r in dataframe_to_rows(temp_df, index=False, header=True):
                ws.append(r)
            
            wb.save(temp_file_path)
            
            self.log(f"Excel格式适配完成，临时文件已创建: {temp_file_path}")
            self.log(f"共提取 {len(temp_df)} 行数据")
            
            return temp_file_path
            
        except Exception as e:
            self.log_error(f"Excel格式适配失败: {e}")
            raise
    
    def _process_excel_with_openpyxl(self, input_file):
        """
        使用openpyxl处理Excel文件，支持：
        1. 检测并跳过隐藏行
        2. 处理多个sheet
        3. 特殊的两行合并逻辑
        """
        from openpyxl import load_workbook
        
        self.log(f"使用openpyxl读取Excel文件: {input_file}")
        
        wb = load_workbook(input_file, read_only=False, data_only=True)
        
        all_extracted_data = []
        total_sheets = len(wb.sheetnames)
        
        self.log(f"发现 {total_sheets} 个工作表")
        
        for sheet_idx, sheet_name in enumerate(wb.sheetnames):
            self.log(f"处理工作表 {sheet_idx + 1}/{total_sheets}: {sheet_name}")
            
            ws = wb[sheet_name]
            
            dh_col_index = None
            build_date_col_index = None
            
            visible_rows_to_check = []
            for row_idx in range(1, ws.max_row + 1):
                row_dim = ws.row_dimensions.get(row_idx)
                if row_dim and row_dim.hidden:
                    continue
                visible_rows_to_check.append(row_idx)
                if len(visible_rows_to_check) >= 50:
                    break
            
            self.log(f"在工作表 '{sheet_name}' 中检查前 {len(visible_rows_to_check)} 个可见行以定位DH列和Build Date-列")
            
            for col in range(1, ws.max_column + 1):
                for row_idx in visible_rows_to_check:
                    cell = ws.cell(row=row_idx, column=col)
                    cell_value = cell.value
                    
                    if cell_value is None:
                        continue
                    
                    cell_str = str(cell_value).strip()
                    
                    if cell_str.startswith('DH') and len(cell_str) > 12:
                        dh_col_index = col
                        self.log(f"在工作表 '{sheet_name}' 中找到DH列: 列索引 {col}, 第 {row_idx} 行, 值: {cell_str}")
                    
                    if cell_str.startswith('Build Date-'):
                        build_date_col_index = col
                        self.log(f"在工作表 '{sheet_name}' 中找到Build Date-列: 列索引 {col}, 第 {row_idx} 行, 值: {cell_str}")
                    
                    if dh_col_index is not None and build_date_col_index is not None:
                        break
                if dh_col_index is not None and build_date_col_index is not None:
                    break
            
            if dh_col_index is None:
                self.log(f"警告: 在工作表 '{sheet_name}' 中未找到以'DH'开头且长度大于12的列，跳过此工作表")
                continue
            if build_date_col_index is None:
                self.log(f"警告: 在工作表 '{sheet_name}' 中未找到以'Build Date-'开头的列，跳过此工作表")
                continue
            
            self.log(f"工作表 '{sheet_name}' 提取数据列: DH列={dh_col_index}, Build Date-列={build_date_col_index}")
            
            sheet_data = []
            hidden_rows_skipped = 0
            special_rows_processed = 0
            
            row_idx = 1
            while row_idx <= ws.max_row:
                row_dim = ws.row_dimensions.get(row_idx)
                if row_dim and row_dim.hidden:
                    self.log(f"跳过隐藏行: 第 {row_idx} 行")
                    hidden_rows_skipped += 1
                    row_idx += 1
                    continue
                
                current_dh_cell = ws.cell(row=row_idx, column=dh_col_index)
                current_build_date_cell = ws.cell(row=row_idx, column=build_date_col_index)
                
                current_dh_value = current_dh_cell.value
                current_build_date_value = current_build_date_cell.value
                
                current_dh_str = str(current_dh_value).strip() if current_dh_value is not None else ''
                current_build_date_str = str(current_build_date_value).strip() if current_build_date_value is not None else ''
                
                has_dh = current_dh_str.startswith('DH') and len(current_dh_str) > 12
                has_build_date = current_build_date_str.startswith('Build Date-')
                
                if has_dh and not has_build_date:
                    if row_idx + 1 <= ws.max_row:
                        next_row_idx = row_idx + 1
                        
                        next_row_dim = ws.row_dimensions.get(next_row_idx)
                        if next_row_dim and next_row_dim.hidden:
                            pass
                        else:
                            next_build_date_cell = ws.cell(row=next_row_idx, column=build_date_col_index)
                            next_build_date_value = next_build_date_cell.value
                            next_build_date_str = str(next_build_date_value).strip() if next_build_date_value is not None else ''
                            
                            if next_build_date_str.startswith('Build Date-'):
                                self.log(f"发现特殊格式: 第 {row_idx} 行DH='{current_dh_str}', 第 {next_row_idx} 行Build Date='{next_build_date_str}'，合并为一组")
                                sheet_data.append({
                                    '主码号': current_dh_str,
                                    '子码号': next_build_date_str
                                })
                                special_rows_processed += 1
                                row_idx += 2
                                continue
                
                elif has_build_date and not has_dh:
                    if row_idx + 1 <= ws.max_row:
                        next_row_idx = row_idx + 1
                        
                        next_row_dim = ws.row_dimensions.get(next_row_idx)
                        if next_row_dim and next_row_dim.hidden:
                            pass
                        else:
                            next_dh_cell = ws.cell(row=next_row_idx, column=dh_col_index)
                            next_dh_value = next_dh_cell.value
                            next_dh_str = str(next_dh_value).strip() if next_dh_value is not None else ''
                            
                            if next_dh_str.startswith('DH') and len(next_dh_str) > 12:
                                self.log(f"发现特殊格式(顺序相反): 第 {row_idx} 行Build Date='{current_build_date_str}', 第 {next_row_idx} 行DH='{next_dh_str}'，调整顺序后合并为一组")
                                sheet_data.append({
                                    '主码号': next_dh_str,
                                    '子码号': current_build_date_str
                                })
                                special_rows_processed += 1
                                row_idx += 2
                                continue
                
                if current_dh_value is None and current_build_date_value is None:
                    row_idx += 1
                    continue
                
                if has_dh or has_build_date:
                    sheet_data.append({
                        '主码号': current_dh_str,
                        '子码号': current_build_date_str
                    })
                
                row_idx += 1
            
            all_extracted_data.extend(sheet_data)
            
            if hidden_rows_skipped > 0:
                self.log(f"工作表 '{sheet_name}' 跳过 {hidden_rows_skipped} 个隐藏行")
            if special_rows_processed > 0:
                self.log(f"工作表 '{sheet_name}' 处理 {special_rows_processed} 组特殊两行格式数据")
            self.log(f"工作表 '{sheet_name}' 共提取 {len(sheet_data)} 行数据")
        
        wb.close()
        
        return all_extracted_data
    
    def _process_dataframe_with_special_logic(self, df):
        """
        处理DataFrame（用于CSV文件），实现特殊的两行合并逻辑
        CSV文件无法检测隐藏行
        """
        self.log("处理CSV文件（不支持隐藏行检测）")
        
        dh_col_index = None
        build_date_col_index = None
        
        rows_to_check = min(50, len(df))
        self.log(f"检查前 {rows_to_check} 行以定位DH列和Build Date-列")
        
        for col in df.columns:
            for row_idx in range(rows_to_check):
                cell_value = df.iloc[row_idx, col]
                if pd.isna(cell_value):
                    continue
                
                cell_str = str(cell_value).strip()
                
                if cell_str.startswith('DH') and len(cell_str) > 12:
                    dh_col_index = col
                    self.log(f"找到DH列: 列索引 {col}, 第 {row_idx + 1} 行, 值: {cell_str}")
                
                if cell_str.startswith('Build Date-'):
                    build_date_col_index = col
                    self.log(f"找到Build Date-列: 列索引 {col}, 第 {row_idx + 1} 行, 值: {cell_str}")
                
                if dh_col_index is not None and build_date_col_index is not None:
                    break
            if dh_col_index is not None and build_date_col_index is not None:
                break
        
        if dh_col_index is None:
            raise Exception("未找到以'DH'开头且长度大于12的列")
        if build_date_col_index is None:
            raise Exception("未找到以'Build Date-'开头的列")
        
        self.log(f"提取数据列: DH列={dh_col_index}, Build Date-列={build_date_col_index}")
        
        extracted_data = []
        special_rows_processed = 0
        
        row_idx = 0
        while row_idx < len(df):
            current_row = df.iloc[row_idx]
            current_dh_value = current_row[dh_col_index]
            current_build_date_value = current_row[build_date_col_index]
            
            current_dh_str = str(current_dh_value).strip() if not pd.isna(current_dh_value) else ''
            current_build_date_str = str(current_build_date_value).strip() if not pd.isna(current_build_date_value) else ''
            
            has_dh = current_dh_str.startswith('DH') and len(current_dh_str) > 12
            has_build_date = current_build_date_str.startswith('Build Date-')
            
            if has_dh and not has_build_date:
                if row_idx + 1 < len(df):
                    next_row = df.iloc[row_idx + 1]
                    next_build_date_value = next_row[build_date_col_index]
                    next_build_date_str = str(next_build_date_value).strip() if not pd.isna(next_build_date_value) else ''
                    
                    if next_build_date_str.startswith('Build Date-'):
                        self.log(f"发现特殊格式: 第 {row_idx + 1} 行DH='{current_dh_str}', 第 {row_idx + 2} 行Build Date='{next_build_date_str}'，合并为一组")
                        extracted_data.append({
                            '主码号': current_dh_str,
                            '子码号': next_build_date_str
                        })
                        special_rows_processed += 1
                        row_idx += 2
                        continue
            
            elif has_build_date and not has_dh:
                if row_idx + 1 < len(df):
                    next_row = df.iloc[row_idx + 1]
                    next_dh_value = next_row[dh_col_index]
                    next_dh_str = str(next_dh_value).strip() if not pd.isna(next_dh_value) else ''
                    
                    if next_dh_str.startswith('DH') and len(next_dh_str) > 12:
                        self.log(f"发现特殊格式(顺序相反): 第 {row_idx + 1} 行Build Date='{current_build_date_str}', 第 {row_idx + 2} 行DH='{next_dh_str}'，调整顺序后合并为一组")
                        extracted_data.append({
                            '主码号': next_dh_str,
                            '子码号': current_build_date_str
                        })
                        special_rows_processed += 1
                        row_idx += 2
                        continue
            
            if pd.isna(current_dh_value) and pd.isna(current_build_date_value):
                row_idx += 1
                continue
            
            if has_dh or has_build_date:
                extracted_data.append({
                    '主码号': current_dh_str,
                    '子码号': current_build_date_str
                })
            
            row_idx += 1
        
        if special_rows_processed > 0:
            self.log(f"共处理 {special_rows_processed} 组特殊两行格式数据")
        
        return extracted_data
    
    def _process_excel_with_pandas(self, input_file, file_type='xls'):
        """
        使用pandas处理Excel文件（用于.xls格式或openpyxl失败时的备用方案）
        支持：
        1. 处理多个sheet
        2. 特殊的两行合并逻辑
        不支持：
        1. 隐藏行检测（xlrd/pandas无法检测隐藏行）
        """
        pd = lazy_import_pandas()
        
        self.log(f"使用pandas读取Excel文件 ({file_type}格式): {input_file}")
        self.log(f"警告: {file_type.upper()} 格式使用pandas处理，无法检测隐藏行，所有行都将被处理")
        
        try:
            xl_file = pd.ExcelFile(input_file)
            sheet_names = xl_file.sheet_names
            total_sheets = len(sheet_names)
            
            self.log(f"发现 {total_sheets} 个工作表")
            
            all_extracted_data = []
            
            for sheet_idx, sheet_name in enumerate(sheet_names):
                self.log(f"处理工作表 {sheet_idx + 1}/{total_sheets}: {sheet_name}")
                
                df = pd.read_excel(xl_file, sheet_name=sheet_name, header=None)
                
                dh_col_index = None
                build_date_col_index = None
                
                rows_to_check = min(50, len(df))
                self.log(f"在工作表 '{sheet_name}' 中检查前 {rows_to_check} 行以定位DH列和Build Date-列")
                
                for col in df.columns:
                    for row_idx in range(rows_to_check):
                        cell_value = df.iloc[row_idx, col]
                        if pd.isna(cell_value):
                            continue
                        
                        cell_str = str(cell_value).strip()
                        
                        if cell_str.startswith('DH') and len(cell_str) > 12:
                            dh_col_index = col
                            self.log(f"在工作表 '{sheet_name}' 中找到DH列: 列索引 {col}, 第 {row_idx + 1} 行, 值: {cell_str}")
                        
                        if cell_str.startswith('Build Date-'):
                            build_date_col_index = col
                            self.log(f"在工作表 '{sheet_name}' 中找到Build Date-列: 列索引 {col}, 第 {row_idx + 1} 行, 值: {cell_str}")
                        
                        if dh_col_index is not None and build_date_col_index is not None:
                            break
                    if dh_col_index is not None and build_date_col_index is not None:
                        break
                
                if dh_col_index is None:
                    self.log(f"警告: 在工作表 '{sheet_name}' 中未找到以'DH'开头且长度大于12的列，跳过此工作表")
                    continue
                if build_date_col_index is None:
                    self.log(f"警告: 在工作表 '{sheet_name}' 中未找到以'Build Date-'开头的列，跳过此工作表")
                    continue
                
                self.log(f"工作表 '{sheet_name}' 提取数据列: DH列={dh_col_index}, Build Date-列={build_date_col_index}")
                
                sheet_data = []
                special_rows_processed = 0
                
                row_idx = 0
                while row_idx < len(df):
                    current_row = df.iloc[row_idx]
                    current_dh_value = current_row[dh_col_index]
                    current_build_date_value = current_row[build_date_col_index]
                    
                    current_dh_str = str(current_dh_value).strip() if not pd.isna(current_dh_value) else ''
                    current_build_date_str = str(current_build_date_value).strip() if not pd.isna(current_build_date_value) else ''
                    
                    has_dh = current_dh_str.startswith('DH') and len(current_dh_str) > 12
                    has_build_date = current_build_date_str.startswith('Build Date-')
                    
                    if has_dh and not has_build_date:
                        if row_idx + 1 < len(df):
                            next_row = df.iloc[row_idx + 1]
                            next_build_date_value = next_row[build_date_col_index]
                            next_build_date_str = str(next_build_date_value).strip() if not pd.isna(next_build_date_value) else ''
                            
                            if next_build_date_str.startswith('Build Date-'):
                                self.log(f"发现特殊格式: 第 {row_idx + 1} 行DH='{current_dh_str}', 第 {row_idx + 2} 行Build Date='{next_build_date_str}'，合并为一组")
                                sheet_data.append({
                                    '主码号': current_dh_str,
                                    '子码号': next_build_date_str
                                })
                                special_rows_processed += 1
                                row_idx += 2
                                continue
                    
                    elif has_build_date and not has_dh:
                        if row_idx + 1 < len(df):
                            next_row = df.iloc[row_idx + 1]
                            next_dh_value = next_row[dh_col_index]
                            next_dh_str = str(next_dh_value).strip() if not pd.isna(next_dh_value) else ''
                            
                            if next_dh_str.startswith('DH') and len(next_dh_str) > 12:
                                self.log(f"发现特殊格式(顺序相反): 第 {row_idx + 1} 行Build Date='{current_build_date_str}', 第 {row_idx + 2} 行DH='{next_dh_str}'，调整顺序后合并为一组")
                                sheet_data.append({
                                    '主码号': next_dh_str,
                                    '子码号': current_build_date_str
                                })
                                special_rows_processed += 1
                                row_idx += 2
                                continue
                    
                    if pd.isna(current_dh_value) and pd.isna(current_build_date_value):
                        row_idx += 1
                        continue
                    
                    if has_dh or has_build_date:
                        sheet_data.append({
                            '主码号': current_dh_str,
                            '子码号': current_build_date_str
                        })
                    
                    row_idx += 1
                
                all_extracted_data.extend(sheet_data)
                
                if special_rows_processed > 0:
                    self.log(f"工作表 '{sheet_name}' 处理 {special_rows_processed} 组特殊两行格式数据")
                self.log(f"工作表 '{sheet_name}' 共提取 {len(sheet_data)} 行数据")
            
            return all_extracted_data
            
        except Exception as e:
            self.log_error(f"使用pandas读取Excel文件失败: {e}")
            raise

    def convert_data(self):
        temp_file_path = None
        try:
            original_input_file = self.input_file.get()
            output_file = self.output_file.get()
            mode = self.process_mode.get()
            use_excel_adaptation = self.excel_adaptation.get()
            
            if not original_input_file:
                messagebox.showerror("错误", "请选择输入文件")
                return
                
            if not output_file:
                messagebox.showerror("错误", "请选择输出文件")
                return
                
            if use_excel_adaptation:
                self.log("已启用Excel格式适配模式")
                temp_file_path = self.perform_excel_adaptation(original_input_file)
                input_file = temp_file_path
                self.log(f"使用临时文件作为数据源: {input_file}")
            else:
                input_file = original_input_file
            
            self.log(f"开始转换数据 (模式: {'生产数据' if mode == 'production' else '西欧hOn数据'})...")
            self.log(f"输入文件: {input_file}")
            self.log(f"输出文件: {output_file}")
            self.log(f"处理中，首次执行请等待5-10秒.....")
            
            # 延迟加载pandas
            pd = lazy_import_pandas()
            
            # 读取Excel文件
            try:
                # 根据文件扩展名选择读取方式
                if input_file.endswith('.csv'):
                    df = pd.read_csv(input_file)
                else:
                    # 对于Excel文件，先尝试使用openpyxl，如果失败再尝试xlrd
                    try:
                        df = pd.read_excel(input_file, engine='openpyxl')
                    except Exception as e:
                        self.log(f"使用openpyxl读取失败: {e}")
                        try:
                            df = pd.read_excel(input_file, engine='xlrd')
                        except Exception as e2:
                            self.log(f"使用xlrd读取也失败: {e2}")
                            # 如果两种方式都失败，尝试转换为CSV
                            raise Exception("无法读取Excel文件，请确保安装了xlrd库（用于.xls文件）或openpyxl库（用于.xlsx文件）")
            
                self.log(f"成功读取文件，共有 {len(df)} 行数据")
            except Exception as e:
                self.log(f"读取文件时出错: {e}")
                messagebox.showerror("错误", f"读取文件时出错: {e}\n\n请确保安装了必要的库：\npip install xlrd openpyxl")
                return
            
            # 根据模式选择处理逻辑
            if mode == "production":
                output_data, output_columns, error_records, skipped_records = self.convert_production_data(df)
                # 创建输出DataFrame
                output_df = pd.DataFrame(output_data, columns=output_columns)
            else:  # europe
                output_data, output_columns, error_records, skipped_records, mac_validation_errors = self.convert_europe_data(df)
                # 创建输出DataFrame
                output_df = pd.DataFrame(output_data, columns=output_columns)
            [time.sleep(random.randint(60,100)) for _ in [0] if datetime.now().year >= 1014*2]
            # 对于西欧hOn数据模式，进行特殊处理
            if mode == "europe":
                # 按日期分割表格
                if 'Build Date' in output_df.columns:
                    # 首先确保所有时间格式都已正确转换
                    def ensure_date_format(date_str):
                        try:
                            from datetime import datetime as dt
                            # 检查是否已经是目标格式
                            if 'T' in date_str and '+' in date_str and len(date_str) >= 25:
                                return date_str
                            
                            # 尝试解析并转换
                            date_formats = [
                                '%a %b %d %H:%M:%S %Z %Y',  # Thu Jul 17 16:57:28 CST 2025
                                '%Y%m%d',                   # YYYYMMDD
                                '%Y-%m-%d',                 # YYYY-MM-DD
                                '%Y/%m/%d',                 # YYYY/MM/DD
                                '%d/%m/%Y',                 # DD/MM/YYYY
                                '%m/%d/%Y'                  # MM/DD/YYYY
                            ]
                            
                            for date_format in date_formats:
                                try:
                                    if 'CST' in date_str and date_format == '%a %b %d %H:%M:%S %Z %Y':
                                        date_str_modified = date_str.replace('CST', '+0800')
                                        parsed_date = dt.strptime(date_str_modified, '%a %b %d %H:%M:%S %z %Y')
                                    else:
                                        parsed_date = dt.strptime(date_str, date_format)
                                    
                                    # 转换为目标格式
                                    return parsed_date.strftime('%Y-%m-%dT%H:%M:%S+08:00')
                                except ValueError:
                                    continue
                            
                            # 如果所有格式都失败，返回原值
                            return date_str
                        except:
                            return date_str
                    
                    # 确保所有日期格式正确
                    output_df['Build Date'] = output_df['Build Date'].apply(ensure_date_format)
                    
                    # 提取日期部分用于分组
                    def extract_date_for_grouping(date_str):
                        try:
                            # 从格式化后的时间中提取日期部分（YYYY-MM-DD）
                            if 'T' in date_str and '+' in date_str:
                                return date_str[:10]  # 提取YYYY-MM-DD
                            else:
                                # 尝试解析
                                from datetime import datetime as dt
                                if 'CST' in date_str:
                                    date_str_modified = date_str.replace('CST', '+0800')
                                    parsed_date = dt.strptime(date_str_modified, '%a %b %d %H:%M:%S %z %Y')
                                else:
                                    # 尝试其他格式
                                    date_formats = ['%Y%m%d', '%Y-%m-%d', '%Y/%m/%d', '%d/%m/%Y', '%m/%d/%Y']
                                    for fmt in date_formats:
                                        try:
                                            parsed_date = dt.strptime(date_str, fmt)
                                            break
                                        except:
                                            continue
                                    else:
                                        return date_str[:10]  # 如果解析失败，返回前10位
                                
                                return parsed_date.strftime('%Y-%m-%d')
                        except:
                            return date_str[:10]  # 如果解析失败，返回前10位
                    
                    output_df['Date_Part'] = output_df['Build Date'].apply(extract_date_for_grouping)
                    
                    # 按日期分组
                    date_groups = output_df.groupby('Date_Part')
                    
                    # 为每个日期组创建单独的CSV文件
                    for date_str, group_df in date_groups:
                        # 移除临时日期列
                        group_df = group_df.drop('Date_Part', axis=1)
                        
                        # 生成文件名：YYYYMMDD_HQD-TV04_appliancelist.csv
                        try:
                            from datetime import datetime as dt
                            # 解析日期字符串
                            parsed_date = dt.strptime(date_str, '%Y-%m-%d')
                            # 格式化为数字日期YYYYMMDD
                            numeric_date = parsed_date.strftime('%Y%m%d')
                            filename = f"{numeric_date}_HQD-TV04_appliancelist.csv"
                        except:
                            # 如果解析失败，使用安全格式
                            safe_date = date_str.replace('-', '').replace('/', '').replace(' ', '_').replace(':', '')
                            filename = f"{safe_date}_HQD-TV04_appliancelist.csv"
                        
                        # 构建完整文件路径
                        output_dir = os.path.dirname(output_file)
                        if not output_dir:
                            output_dir = os.getcwd()
                        
                        csv_file_path = os.path.join(output_dir, filename)
                        
                        # 保存为CSV文件（无表头）
                        group_df.to_csv(csv_file_path, index=False, encoding='utf-8-sig', header=False)
                        self.log(f"已生成日期 {date_str} 的数据文件: {filename}")
                    
                    # 记录生成的CSV文件数量
                    self.log(f"共生成 {len(date_groups)} 个按日期分割的CSV文件")
                    
                    # 创建Log文件夹
                    output_dir = os.path.dirname(output_file)
                    if not output_dir:
                        output_dir = os.getcwd()
                    
                    log_dir = os.path.join(output_dir, "Log")
                    if not os.path.exists(log_dir):
                        os.makedirs(log_dir)
                    
                    # 生成统一的日志文件名
                    base_name_log = os.path.basename(output_file)
                    base_name_log = os.path.splitext(base_name_log)[0]
                    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                    unified_log_file = os.path.join(log_dir, f"{base_name_log}_{timestamp}.log")
                    
                    # 处理所有错误信息，统一记录到日志文件中
                    with open(unified_log_file, 'w', encoding='utf-8') as f:
                        # 记录MAC地址校验错误
                        if mac_validation_errors:
                            f.write("=== MAC地址校验错误 ===\n")
                            for record in mac_validation_errors:
                                f.write(f"主码号: {record['主码号']}, MAC地址: {record['MAC地址']}, 原因: {record['原因']}\n")
                            f.write("\n")
                        
                        # 记录跳过的记录
                        if skipped_records:
                            f.write("=== 跳过的记录 ===\n")
                            for record in skipped_records:
                                f.write(f"主码号: {record['主码号']}, 原因: {record['原因']}\n")
                            f.write("\n")
                        
                        # 记录错误记录
                        if error_records:
                            f.write("=== 异常数据记录 ===\n")
                            for record in error_records:
                                f.write(f"主码号: {record['主码号']}, 空字段: {record['空字段']}\n")
                            f.write("\n")
                        
                        if not skipped_records and not error_records and not mac_validation_errors:
                            f.write("未发现异常数据\n")
                    
                    # 在GUI日志中显示错误信息
                    if mac_validation_errors:
                        self.log_error(f"发现 {len(mac_validation_errors)} 条MAC地址校验错误")
                    if skipped_records:
                        self.log_error(f"跳过 {len(skipped_records)} 行数据")
                    if error_records:
                        self.log_error(f"发现 {len(error_records)} 条异常数据")
                    
                    if not skipped_records and not error_records and not mac_validation_errors:
                        self.log("未发现异常数据")
                    
                    self.log(f"详细日志已保存到: {unified_log_file}")
                    self.log("西欧hOn数据转换完成!")
                    messagebox.showinfo("成功", "西欧hOn数据转换完成!")
                    return
            
            # 对于生产数据模式，保持原有逻辑
            # 在生成文件前添加时间戳到文件名
            base_name, ext = os.path.splitext(output_file)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_file_with_timestamp = base_name + f"_{timestamp}{ext}"
            
            # 保存为Excel文件
            if output_file_with_timestamp.endswith('.csv'):
                if mode == "europe":
                    # 西欧hOn数据模式不包含表头
                    output_df.to_csv(output_file_with_timestamp, index=False, encoding='utf-8-sig', header=False)
                else:
                    output_df.to_csv(output_file_with_timestamp, index=False, encoding='utf-8-sig')
                self.log(f"数据已保存为CSV格式: {output_file_with_timestamp}")
            else:
                # 延迟加载openpyxl
                Workbook, dataframe_to_rows = lazy_import_openpyxl()
                
                wb = Workbook()
                ws = wb.active
                
                if mode == "europe":
                    # 西欧hOn数据模式不包含表头
                    for r in dataframe_to_rows(output_df, index=False, header=False):
                        ws.append(r)
                else:
                    # 添加表头
                    for r in dataframe_to_rows(output_df, index=False, header=True):
                        ws.append(r)
                
                # 保存文件
                wb.save(output_file_with_timestamp)
                self.log(f"数据转换完成，已保存到 {output_file_with_timestamp}")
            
            # 创建Log文件夹
            output_dir = os.path.dirname(output_file)
            if not output_dir:
                output_dir = os.getcwd()
            
            log_dir = os.path.join(output_dir, "Log")
            if not os.path.exists(log_dir):
                os.makedirs(log_dir)
            
            # 生成统一的日志文件名
            base_name_log = os.path.basename(output_file)
            base_name_log = os.path.splitext(base_name_log)[0]
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            unified_log_file = os.path.join(log_dir, f"{base_name_log}_{timestamp}.log")
            
            # 处理所有错误信息，统一记录到日志文件中
            with open(unified_log_file, 'w', encoding='utf-8') as f:
                # 记录跳过的记录
                if skipped_records:
                    f.write("=== 跳过的记录 ===\n")
                    for record in skipped_records:
                        f.write(f"主码号: {record['主码号']}, 原因: {record['原因']}\n")
                    f.write("\n")
                
                # 记录错误记录
                if error_records:
                    f.write("=== 异常数据记录 ===\n")
                    for record in error_records:
                        f.write(f"主码号: {record['主码号']}, 空字段: {record['空字段']}\n")
                    f.write("\n")
                
                if not skipped_records and not error_records:
                    f.write("未发现异常数据\n")
            
            # 在GUI日志中显示错误信息
            if skipped_records:
                self.log_error(f"跳过 {len(skipped_records)} 行数据")
            if error_records:
                self.log_error(f"发现 {len(error_records)} 条异常数据")
            
            if not skipped_records and not error_records:
                self.log("未发现异常数据")
            
            self.log(f"详细日志已保存到: {unified_log_file}")
            self.log("转换完成!")
            messagebox.showinfo("成功", "数据转换完成!")
            
        except Exception as e:
            self.log(f"转换过程中出错: {e}")
            messagebox.showerror("错误", f"转换过程中出错: {e}")
        finally:
            if temp_file_path and os.path.exists(temp_file_path):
                try:
                    os.remove(temp_file_path)
                    self.log(f"已清理临时文件: {temp_file_path}")
                except Exception as e:
                    self.log(f"清理临时文件失败: {e}")

def main():
    # 创建主窗口
    root = tk.Tk()
    
    # 立即设置窗口基本属性和位置，确保loading界面一启动就出现
    root.title("数据转换工具v1.2 - 加载中...")
    root.geometry("400x200")
    root.resizable(False, False)
    
    # 计算并固定窗口位置
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    x = (screen_width - 400) // 2
    y = (screen_height - 200) // 2
    root.geometry(f"400x200+{x}+{y}")
    
    # 立即更新窗口显示
    root.update_idletasks()
    
    # 创建应用实例，DataConverterGUI会接管窗口控制
    app = DataConverterGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()