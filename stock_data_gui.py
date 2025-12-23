import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import baostock as bs
import pandas as pd
from datetime import datetime
import os
import mplfinance as mpf
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import numpy as np

class StockDataGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("A股历史K线数据导出工具")
        self.root.geometry("800x600")
        
        # 保存数据的变量
        self.result_data = None
        self.result_data_chinese = None
        
        # 创建主框架
        self.main_frame = ttk.Frame(root, padding="20")
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 状态栏
        self.status_var = tk.StringVar()
        self.status_var.set("就绪")
        self.status_bar = ttk.Label(self.main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(fill=tk.X, side=tk.BOTTOM, pady=(10, 0))
        
        # 创建一个笔记本控件来切换不同的功能（这是主要内容区域）
        self.notebook = ttk.Notebook(self.main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # 1. 数据下载标签页
        self.download_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.download_tab, text="数据下载")
        
        # 查询参数区域
        self.query_frame = ttk.LabelFrame(self.download_tab, text="查询参数", padding="10")
        self.query_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 股票代码输入
        ttk.Label(self.query_frame, text="股票代码:").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        self.stock_code = ttk.Entry(self.query_frame, width=15)
        self.stock_code.grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        self.stock_code.insert(0, "sh.600000")  # 默认值
        
        # 开始时间输入
        ttk.Label(self.query_frame, text="开始日期:").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        self.start_date = ttk.Entry(self.query_frame, width=15)
        self.start_date.grid(row=0, column=3, padx=5, pady=5, sticky=tk.W)
        self.start_date.insert(0, "2024-07-01")  # 默认值
        
        # 结束时间输入
        ttk.Label(self.query_frame, text="结束日期:").grid(row=0, column=4, padx=5, pady=5, sticky=tk.W)
        self.end_date = ttk.Entry(self.query_frame, width=15)
        self.end_date.grid(row=0, column=5, padx=5, pady=5, sticky=tk.W)
        self.end_date.insert(0, "2024-12-31")  # 默认值
        
        # 日期范围计算区域
        self.date_calc_frame = ttk.LabelFrame(self.download_tab, text="日期范围计算", padding="10")
        self.date_calc_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 基准日期
        ttk.Label(self.date_calc_frame, text="基准日期:").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        self.base_date = ttk.Entry(self.date_calc_frame, width=15)
        self.base_date.grid(row=0, column=1, padx=5, pady=5, sticky=tk.W)
        self.base_date.insert(0, "2024-12-31")  # 默认值
        
        # 交易日天数
        ttk.Label(self.date_calc_frame, text="交易日天数:").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        self.trading_days = ttk.Entry(self.date_calc_frame, width=10)
        self.trading_days.grid(row=0, column=3, padx=5, pady=5, sticky=tk.W)
        self.trading_days.insert(0, "30")  # 默认值
        
        # 方向选择
        ttk.Label(self.date_calc_frame, text="方向:").grid(row=0, column=4, padx=5, pady=5, sticky=tk.W)
        self.direction = tk.StringVar(value="before")  # 默认值为"before"（之前）
        self.before_radio = ttk.Radiobutton(self.date_calc_frame, text="之前", variable=self.direction, value="before")
        self.before_radio.grid(row=0, column=5, padx=5, pady=5, sticky=tk.W)
        self.after_radio = ttk.Radiobutton(self.date_calc_frame, text="之后", variable=self.direction, value="after")
        self.after_radio.grid(row=0, column=6, padx=5, pady=5, sticky=tk.W)
        
        # 计算按钮
        self.calc_btn = ttk.Button(self.date_calc_frame, text="计算日期范围", command=self.calculate_date_range)
        self.calc_btn.grid(row=0, column=7, padx=5, pady=5, sticky=tk.W)
        
        # 数据操作按钮区域
        self.data_action_frame = ttk.Frame(self.download_tab)
        self.data_action_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 预览数据按钮
        self.preview_btn = ttk.Button(self.data_action_frame, text="预览数据", command=self.preview_data)
        self.preview_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 导出Excel按钮
        self.export_excel_btn = ttk.Button(self.data_action_frame, text="导出Excel", command=self.export_excel)
        self.export_excel_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 数据预览区域
        self.preview_frame = ttk.LabelFrame(self.download_tab, text="数据预览", padding="10")
        self.preview_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建滚动文本框用于预览
        self.preview_text = scrolledtext.ScrolledText(self.preview_frame, wrap=tk.WORD, width=90, height=20)
        self.preview_text.pack(fill=tk.BOTH, expand=True)
        
        # 2. 数据拟合标签页
        self.fitting_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.fitting_tab, text="数据拟合")
        
        # 数据拟合控制区域
        self.fitting_control_frame = ttk.LabelFrame(self.fitting_tab, text="多股票数据拟合", padding="10")
        self.fitting_control_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 拟合文件选择
        self.fitting_file_path = tk.StringVar()
        self.fitting_file_label = ttk.Label(self.fitting_control_frame, text="选择多股票Excel文件:")
        self.fitting_file_label.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.fitting_file_entry = ttk.Entry(self.fitting_control_frame, textvariable=self.fitting_file_path, width=50)
        self.fitting_file_entry.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.fitting_browse_btn = ttk.Button(self.fitting_control_frame, text="浏览", command=self.browse_fitting_file)
        self.fitting_browse_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 拟合按钮
        self.fitting_btn = ttk.Button(self.fitting_control_frame, text="拟合数据", command=self.fit_data)
        self.fitting_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 保存拟合结果按钮
        self.save_fitting_btn = ttk.Button(self.fitting_control_frame, text="保存结果", command=self.save_fitting_result)
        self.save_fitting_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 拟合结果预览区域
        self.fitting_preview_frame = ttk.LabelFrame(self.fitting_tab, text="拟合结果预览", padding="10")
        self.fitting_preview_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建滚动文本框用于预览拟合结果
        self.fitting_preview_text = scrolledtext.ScrolledText(self.fitting_preview_frame, wrap=tk.WORD, width=90, height=20)
        self.fitting_preview_text.pack(fill=tk.BOTH, expand=True)
        
        # 3. 图表分析标签页
        self.chart_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.chart_tab, text="图表分析")
        
        # 图表分析控制区域
        self.chart_control_frame = ttk.LabelFrame(self.chart_tab, text="Excel文件分析", padding="10")
        self.chart_control_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 文件选择按钮
        self.excel_file_path = tk.StringVar()
        self.file_label = ttk.Label(self.chart_control_frame, text="选择Excel文件:")
        self.file_label.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.file_entry = ttk.Entry(self.chart_control_frame, textvariable=self.excel_file_path, width=50)
        self.file_entry.pack(side=tk.LEFT, padx=5, pady=5)
        
        self.browse_btn = ttk.Button(self.chart_control_frame, text="浏览", command=self.browse_excel_file)
        self.browse_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 预览数据按钮
        self.analyze_btn = ttk.Button(self.chart_control_frame, text="预览数据", command=self.analyze_excel_data)
        self.analyze_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 下载图片按钮
        self.download_btn = ttk.Button(self.chart_control_frame, text="下载图片", command=self.download_chart)
        self.download_btn.pack(side=tk.LEFT, padx=5, pady=5)
        
        # 图表显示区域
        self.chart_frame = ttk.LabelFrame(self.chart_tab, text="K线图和成交量", padding="10")
        self.chart_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建 matplotlib 图形
        self.fig = Figure(figsize=(10, 6), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.chart_frame)
        self.canvas.draw()
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
    
    def set_status(self, message):
        """更新状态栏消息"""
        self.status_var.set(message)
        self.root.update_idletasks()
    
    def validate_date(self, date_str):
        """验证日期格式是否正确"""
        try:
            datetime.strptime(date_str, "%Y-%m-%d")
            return True
        except ValueError:
            return False
    
    def _complete_stock_code(self, code):
        """根据股票数字编号自动补全sh.和sz.前缀"""
        code = code.strip()
        
        # 如果已经包含前缀，直接返回
        if code.startswith('sh.') or code.startswith('sz.'):
            return code
        
        # 验证是否为6位数字
        if not code.isdigit() or len(code) != 6:
            return code  # 不是6位数字，不补全
        
        # 根据开头数字判断交易所
        first_char = code[0]
        if first_char == '6':
            # 上海证券交易所：6开头
            return f'sh.{code}'
        elif first_char in ['0', '3']:
            # 深圳证券交易所：0或3开头
            return f'sz.{code}'
        else:
            # 其他情况不补全
            return code
    
    def browse_excel_file(self):
        """浏览选择Excel文件"""
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
            initialdir=os.path.join(os.path.expanduser("~"), "Desktop")
        )
        if file_path:
            self.excel_file_path.set(file_path)
    
    def browse_fitting_file(self):
        """浏览选择用于拟合的Excel文件"""
        file_path = filedialog.askopenfilename(
            title="选择多股票Excel文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
            initialdir=os.path.join(os.path.expanduser("~"), "Desktop")
        )
        if file_path:
            self.fitting_file_path.set(file_path)
    
    def analyze_excel_data(self):
        """分析Excel数据并绘制K线图和成交量图"""
        file_path = self.excel_file_path.get().strip()
        
        if not file_path:
            messagebox.showerror("错误", "请先选择Excel文件")
            return
        
        if not os.path.exists(file_path):
            messagebox.showerror("错误", "选择的文件不存在")
            return
        
        try:
            self.set_status("正在读取Excel文件...")
            
            # 读取Excel文件
            df = pd.read_excel(file_path)
            
            # 检查数据格式是否正确
            required_columns = ['日期', '开盘价', '最高价', '最低价', '收盘价', '成交量']
            for col in required_columns:
                if col not in df.columns:
                    messagebox.showerror("错误", f"Excel文件缺少必要的列: {col}")
                    self.set_status("分析失败")
                    return
            
            # 准备数据用于绘制K线图
            self.set_status("正在准备数据...")
            
            # 将日期列转换为datetime类型
            df['日期'] = pd.to_datetime(df['日期'])
            
            # 设置日期为索引
            df.set_index('日期', inplace=True)
            
            # 转换数据类型为float
            numeric_columns = ['开盘价', '最高价', '最低价', '收盘价', '成交量']
            for col in numeric_columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
            
            # 检查是否有转换失败的数据
            if df.isnull().any().any():
                messagebox.showerror("错误", "Excel文件中包含无效的数值数据")
                self.set_status("分析失败")
                return
            
            # 绘制K线图和成交量图
            self.set_status("正在绘制图表...")
            self.plot_kline_with_volume(df)
            
            self.set_status("图表绘制成功")
            messagebox.showinfo("成功", "图表绘制成功")
            
        except Exception as e:
            messagebox.showerror("错误", f"分析失败: {str(e)}")
            self.set_status("分析失败")
    
    def download_chart(self):
        """下载当前绘制的图表"""
        try:
            # 获取桌面路径作为默认保存位置
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
            
            # 弹出文件选择对话框
            file_path = filedialog.asksaveasfilename(
                title="保存图表",
                defaultextension=".png",
                filetypes=[
                    ("PNG图片", "*.png"),
                    ("JPG图片", "*.jpg"),
                    ("PDF文档", "*.pdf"),
                    ("所有文件", "*.*")
                ],
                initialdir=desktop_path,
                initialfile="kline_chart.png"
            )
            
            if not file_path:
                return  # 用户取消了保存
            
            self.set_status("正在保存图表...")
            
            # 使用mplfinance直接保存高质量图表
            # 首先检查是否有Excel文件被加载
            if hasattr(self, 'last_df'):
                # 将中文列名转换为英文列名
                df_english = self.last_df.rename(columns={
                    '开盘价': 'Open',
                    '最高价': 'High',
                    '最低价': 'Low',
                    '收盘价': 'Close',
                    '成交量': 'Volume'
                })
                
                # 创建自定义样式，设置成交量柱状图颜色：上涨红色，下跌绿色
                # 使用marketcolors参数来设置颜色
                mc = mpf.make_marketcolors(
                    up='#FF0000',  # 上涨K线颜色
                    down='#00FF00',  # 下跌K线颜色
                    volume={'up': '#FF0000', 'down': '#00FF00'}  # 成交量颜色，上涨红色，下跌绿色
                )
                
                custom_style = mpf.make_mpf_style(
                    base_mpf_style='charles',
                    marketcolors=mc
                )
                
                # 保存图表
                mpf.plot(
                    df_english,
                    type='candle',
                    volume=True,
                    figratio=(10, 6),
                    figscale=2.0,  # 高分辨率
                    title='K线图和成交量',
                    ylabel='价格',
                    ylabel_lower='成交量',
                    style=custom_style,  # 使用自定义样式
                    savefig=dict(fname=file_path, dpi=300)  # 高DPI
                )
            else:
                # 如果没有数据，直接保存当前画布
                self.fig.savefig(file_path, dpi=300, bbox_inches='tight')
            
            self.set_status(f"图表已保存: {os.path.basename(file_path)}")
            messagebox.showinfo("成功", f"图表已保存到: {file_path}")
            
        except Exception as e:
            messagebox.showerror("错误", f"保存图表失败: {str(e)}")
            self.set_status("保存失败")
    
    def fit_data(self):
        """拟合多支股票的数据，生成每交易日最可能的数据"""
        file_path = self.fitting_file_path.get().strip()
        
        if not file_path:
            messagebox.showerror("错误", "请先选择Excel文件")
            return
        
        if not os.path.exists(file_path):
            messagebox.showerror("错误", "选择的文件不存在")
            return
        
        try:
            self.set_status("正在读取Excel文件...")
            
            # 读取Excel文件
            df = pd.read_excel(file_path)
            
            # 检查必要的列
            required_columns = ['日期', '股票代码', '开盘价', '最高价', '最低价', '收盘价', '成交量']
            for col in required_columns:
                if col not in df.columns:
                    messagebox.showerror("错误", f"Excel文件缺少必要的列: {col}")
                    self.set_status("拟合失败")
                    return
            
            # 检查多支股票
            stock_codes = df['股票代码'].unique()
            if len(stock_codes) < 2:
                messagebox.showerror("错误", "Excel文件至少需要包含2支股票的数据")
                self.set_status("拟合失败")
                return
            
            self.set_status("正在检查数据一致性...")
            
            # 按股票代码分组，并对每组数据按日期排序
            stock_data_dict = {}
            for code in stock_codes:
                stock_data = df[df['股票代码'] == code].sort_values('日期')
                stock_data_dict[code] = stock_data
            
            # 检查多支股票的交易日数据条数是否一致
            trading_days_count = {}
            for code in stock_codes:
                stock_data = stock_data_dict[code]
                trading_days_count[code] = len(stock_data)
            
            # 获取交易日数量集合
            counts = set(trading_days_count.values())
            if len(counts) != 1:
                messagebox.showerror("错误", f"各股票的交易日数量不一致: {trading_days_count}")
                self.set_status("拟合失败")
                return
            
            trading_days = list(counts)[0]
            
            self.set_status("正在进行数据拟合...")
            
            # 需要拟合的字段
            fields = ['开盘价', '最高价', '最低价', '收盘价', '成交量']
            
            # 存储拟合结果
            fitting_results = []
            
            # 对每个交易日位置进行拟合（第1天、第2天...）
            for day_idx in range(trading_days):
                # 收集所有股票在该位置的数据
                day_data_list = []
                # 收集该位置的日期
                day_dates = []
                
                for code in stock_codes:
                    stock_data = stock_data_dict[code]
                    if day_idx < len(stock_data):
                        day_data = stock_data.iloc[day_idx]
                        day_data_list.append(day_data)
                        day_dates.append(day_data['日期'])
                
                # 准备该交易日的拟合结果
                # 使用第一个股票的日期作为拟合结果的日期
                day_result = {'日期': day_dates[0]}
                
                # Step 1: 数据预处理 - 确保数据有效性
                valid_data = []
                for data in day_data_list:
                    # 检查数据有效性：最高价 >= 最低价
                    if float(data['最高价']) >= float(data['最低价']) and float(data['成交量']) >= 0:
                        valid_data.append(data)
                
                if not valid_data:
                    messagebox.showerror("错误", "该交易日没有有效的股票数据")
                    continue
                
                # Step 2: 计算股票权重 - 使用1/方差作为权重（方差越小，权重越大）
                # 首先计算每支股票的价格数据（收盘价）
                closing_prices = np.array([float(data['收盘价']) for data in valid_data])
                
                # 计算每支股票的方差（为了避免单支股票的情况，这里计算所有股票的整体方差）
                # 对于多支股票，我们需要先计算每支股票的历史方差
                # 这里简化处理，计算当前交易日所有股票收盘价的方差
                overall_variance = np.var(closing_prices)
                
                # 为了避免方差为0的情况，添加一个小的常数
                min_variance = 1e-10
                
                if overall_variance < min_variance:
                    # 方差接近0时，使用等权重
                    weights = np.ones_like(closing_prices) / len(closing_prices)
                else:
                    # 计算每支股票的相对权重：1/方差
                    # 这里使用每支股票与平均价格的偏差的平方作为相对方差
                    avg_price = np.mean(closing_prices)
                    relative_variances = (closing_prices - avg_price) ** 2 + min_variance
                    weights = 1 / relative_variances
                    
                    # 归一化权重
                    total_weight = np.sum(weights)
                    if total_weight == 0:
                        weights = np.ones_like(relative_variances) / len(relative_variances)
                    else:
                        weights = weights / total_weight
                
                # Step 3: 加权计算基础数据
                # 对每字段进行独立的加权平均计算，各个字段互相独立，不互相影响
                weighted_data = {}
                for field in fields:
                    values = np.array([float(data[field]) for data in valid_data])
                    weighted_avg = np.sum(values * weights)
                    weighted_data[field] = weighted_avg
                
                # Step 4: 对每个字段单独应用简单约束，确保数据有效性
                # 各字段之间互相独立，不使用其他字段的值进行调整
                open_price = weighted_data['开盘价']
                high_price = weighted_data['最高价']
                low_price = weighted_data['最低价']
                close_price = weighted_data['收盘价']
                volume = max(weighted_data['成交量'], 0)  # 成交量确保非负
                
                # 对每个价格字段单独确保合理性，不与其他价格字段关联
                # 开盘价、最高价、最低价、收盘价各自独立，不互相影响
                open_price = max(0.01, open_price)  # 确保价格为正
                high_price = max(0.01, high_price)
                low_price = max(0.01, low_price)
                close_price = max(0.01, close_price)
                
                # Step 5: 最终确定拟合结果
                day_result['开盘价'] = open_price
                day_result['最高价'] = high_price
                day_result['最低价'] = low_price
                day_result['收盘价'] = close_price
                day_result['成交量'] = volume
                
                # 添加该交易日的结果
                fitting_results.append(day_result)
            
            # 转换为DataFrame
            self.fitting_result_df = pd.DataFrame(fitting_results)
            
            # 预览拟合结果
            self.set_status("正在预览拟合结果...")
            
            # 清空之前的预览
            self.fitting_preview_text.delete(1.0, tk.END)
            
            # 显示拟合结果的前20行
            self.fitting_preview_text.insert(tk.END, "数据拟合结果预览\n\n")
            self.fitting_preview_text.insert(tk.END, f"共拟合了 {len(self.fitting_result_df)} 个交易日的数据\n")
            self.fitting_preview_text.insert(tk.END, f"涉及 {len(stock_codes)} 支股票\n\n")
            self.fitting_preview_text.insert(tk.END, "拟合结果特点：\n")
            self.fitting_preview_text.insert(tk.END, "1. 使用1/方差作为权重（方差越小，权重越大）\n")
            self.fitting_preview_text.insert(tk.END, "2. 应用基本的股票数据约束条件\n")
            self.fitting_preview_text.insert(tk.END, "3. 保持数据的原始特征\n\n")
            self.fitting_preview_text.insert(tk.END, "前10行拟合结果：\n")
            self.fitting_preview_text.insert(tk.END, self.fitting_result_df.head(10).to_string(index=False))
            
            self.set_status("数据拟合成功")
            messagebox.showinfo("成功", f"数据拟合成功，共拟合了 {len(self.fitting_result_df)} 个交易日的数据")
            
        except Exception as e:
            messagebox.showerror("错误", f"数据拟合失败: {str(e)}")
            self.set_status("拟合失败")
            import traceback
            traceback.print_exc()
    
    def save_fitting_result(self):
        """保存拟合结果到Excel文件"""
        if not hasattr(self, 'fitting_result_df') or self.fitting_result_df is None:
            messagebox.showwarning("提示", "请先进行数据拟合")
            return
        
        try:
            self.set_status("正在准备保存...")
            
            # 获取桌面路径作为默认保存位置
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
            
            # 弹出文件选择对话框
            file_path = filedialog.asksaveasfilename(
                title="保存拟合结果",
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
                initialdir=desktop_path,
                initialfile="fitting_result.xlsx"
            )
            
            if not file_path:
                return  # 用户取消了保存
            
            self.set_status("正在保存拟合结果...")
            
            # 保存到Excel文件
            self.fitting_result_df.to_excel(file_path, index=False)
            
            self.set_status(f"拟合结果已保存: {os.path.basename(file_path)}")
            messagebox.showinfo("成功", f"拟合结果已保存到: {file_path}")
            
        except Exception as e:
            messagebox.showerror("错误", f"保存拟合结果失败: {str(e)}")
            self.set_status("保存失败")
    
    def preview_data(self):
        """预览数据"""
        # 获取输入值
        code = self.stock_code.get().strip()
        start = self.start_date.get().strip()
        end = self.end_date.get().strip()
        
        # 自动补全股票代码前缀
        code = self._complete_stock_code(code)
        
        # 验证输入
        if not code:
            messagebox.showerror("错误", "请输入股票代码")
            return
        
        if not self.validate_date(start):
            messagebox.showerror("错误", "开始日期格式错误，应为YYYY-MM-DD")
            return
        
        if not self.validate_date(end):
            messagebox.showerror("错误", "结束日期格式错误，应为YYYY-MM-DD")
            return
        
        if start > end:
            messagebox.showerror("错误", "开始日期不能晚于结束日期")
            return
        
        try:
            # 清空预览区域
            self.preview_text.delete(1.0, tk.END)
            self.set_status("正在登录系统...")
            
            # 登录baostock
            lg = bs.login()
            if lg.error_code != '0':
                messagebox.showerror("错误", f"登录失败: {lg.error_msg}")
                bs.logout()
                return
            
            self.set_status("正在查询数据...")
            
            # 查询历史K线数据
            rs = bs.query_history_k_data_plus(
                code,
                "date,code,open,high,low,close,preclose,volume,amount,adjustflag,turn,tradestatus,pctChg,isST",
                start_date=start, end_date=end,
                frequency="d", adjustflag="2"
            )
            
            if rs.error_code != '0':
                messagebox.showerror("错误", f"查询失败: {rs.error_msg}")
                bs.logout()
                return
            
            # 处理数据
            self.set_status("正在处理数据...")
            data_list = []
            while rs.next():
                data_list.append(rs.get_row_data())
            
            if not data_list:
                self.preview_text.insert(tk.END, "未查询到数据")
                self.set_status("未查询到数据")
                bs.logout()
                return
            
            # 创建DataFrame
            result = pd.DataFrame(data_list, columns=rs.fields)
            
            # 列名翻译
            column_translation = {
                'date': '日期',
                'code': '股票代码',
                'open': '开盘价',
                'high': '最高价',
                'low': '最低价',
                'close': '收盘价',
                'preclose': '前收盘价',
                'volume': '成交量',
                'amount': '成交额',
                'adjustflag': '复权类型',
                'turn': '换手率',
                'tradestatus': '交易状态',
                'pctChg': '涨跌幅',
                'isST': '是否ST'
            }
            
            result_chinese = result.rename(columns=column_translation)
            
            # 保存数据供导出使用
            self.result_data = result
            self.result_data_chinese = result_chinese
            
            # 显示前10行数据
            self.preview_text.insert(tk.END, f"共查询到 {len(result)} 条记录\n\n")
            self.preview_text.insert(tk.END, result_chinese.head(10).to_string(index=False))
            
            self.set_status(f"查询完成，共 {len(result)} 条记录")
            
        except Exception as e:
            messagebox.showerror("错误", f"发生异常: {str(e)}")
            self.set_status("发生错误")
        finally:
            bs.logout()
    
    def plot_kline_with_volume(self, df):
        """使用mplfinance绘制K线图和成交量图"""
        # 保存当前数据帧，用于后续下载功能
        self.last_df = df
        
        # 清空之前的图表
        self.fig.clear()
        
        # 将中文列名转换为mplfinance需要的英文列名
        df_english = df.rename(columns={
            '开盘价': 'Open',
            '最高价': 'High',
            '最低价': 'Low',
            '收盘价': 'Close',
            '成交量': 'Volume'
        })
        
        # 创建自定义样式，设置成交量柱状图颜色：上涨红色，下跌绿色
        # 使用marketcolors参数来设置颜色
        mc = mpf.make_marketcolors(
            up='#FF0000',  # 上涨K线颜色
            down='#00FF00',  # 下跌K线颜色
            volume={'up': '#FF0000', 'down': '#00FF00'}  # 成交量颜色，上涨红色，下跌绿色
        )
        
        custom_style = mpf.make_mpf_style(
            base_mpf_style='charles',
            marketcolors=mc
        )
        
        # 使用mplfinance绘制K线图和成交量图
        # 不使用ax参数，让mplfinance自己创建图表布局
        mpf.plot(
            df_english,
            type='candle',  # 蜡烛图（K线图）
            volume=True,     # 显示成交量
            figratio=(10, 6),  # 图表比例
            figscale=1.0,    # 图表缩放
            title='K线图和成交量',  # 图表标题
            ylabel='价格',   # Y轴标签（价格）
            ylabel_lower='成交量',  # 成交量图的Y轴标签
            style=custom_style,  # 使用自定义样式
            savefig=dict(fname='temp_chart.png', dpi=100)  # 先保存为临时文件
        )
        
        # 重新加载临时文件并显示在matplotlib画布上
        from matplotlib.image import imread
        img = imread('temp_chart.png')
        ax = self.fig.add_subplot(111)
        ax.imshow(img)
        ax.axis('off')  # 隐藏坐标轴
        
        # 更新画布
        self.canvas.draw()
        
        # 删除临时文件
        import os
        if os.path.exists('temp_chart.png'):
            os.remove('temp_chart.png')
    
    def calculate_date_range(self):
        """根据基准日期和交易日天数计算日期范围"""
        # 获取输入值
        base_date = self.base_date.get().strip()
        days_str = self.trading_days.get().strip()
        direction = self.direction.get()
        
        # 验证输入
        if not base_date:
            messagebox.showerror("错误", "请输入基准日期")
            return
        
        if not self.validate_date(base_date):
            messagebox.showerror("错误", "基准日期格式错误，应为YYYY-MM-DD")
            return
        
        try:
            days = int(days_str)
            if days <= 0:
                messagebox.showerror("错误", "交易日天数必须为正整数")
                return
        except ValueError:
            messagebox.showerror("错误", "交易日天数必须为整数")
            return
        
        try:
            self.set_status("正在计算日期范围...")
            
            # 登录baostock
            lg = bs.login()
            if lg.error_code != '0':
                messagebox.showerror("错误", f"登录失败: {lg.error_msg}")
                bs.logout()
                return
            
            # 定义查询的时间范围，需要足够大以包含所需的交易日
            # 对于之前的交易日，我们需要查询更早的日期
            # 对于之后的交易日，我们需要查询更晚的日期
            import datetime
            base_dt = datetime.datetime.strptime(base_date, "%Y-%m-%d")
            
            if direction == "before":
                # 查询基准日期之前的足够多的交易日
                # 保守估计，设置为3倍天数，确保包含足够的交易日
                start_query = (base_dt - datetime.timedelta(days=days*3)).strftime("%Y-%m-%d")
                end_query = base_date
            else:  # after
                # 查询基准日期之后的足够多的交易日
                start_query = base_date
                end_query = (base_dt + datetime.timedelta(days=days*3)).strftime("%Y-%m-%d")
            
            # 使用上证指数(000001.sh)来获取交易日数据，因为它的交易日最完整
            rs = bs.query_history_k_data_plus(
                "sh.000001",
                "date",
                start_date=start_query,
                end_date=end_query,
                frequency="d",
                adjustflag="1"
            )
            
            if rs.error_code != '0':
                messagebox.showerror("错误", f"查询交易日数据失败: {rs.error_msg}")
                bs.logout()
                return
            
            # 收集所有交易日
            trading_dates = []
            while rs.next():
                trading_dates.append(rs.get_row_data()[0])
            
            if not trading_dates:
                messagebox.showerror("错误", "未查询到交易日数据")
                bs.logout()
                return
            
            # 找到基准日期在交易日列表中的位置
            if base_date not in trading_dates:
                # 基准日期不是交易日，尝试找最近的交易日
                import datetime
                base_dt = datetime.datetime.strptime(base_date, "%Y-%m-%d")
                
                # 转换所有交易日为datetime对象
                trading_dts = [datetime.datetime.strptime(date, "%Y-%m-%d") for date in trading_dates]
                
                # 找到最接近的交易日
                closest_dt = min(trading_dts, key=lambda dt: abs(dt - base_dt))
                closest_date = closest_dt.strftime("%Y-%m-%d")
                
                # 询问用户是否使用最近的交易日
                if messagebox.askyesno("提示", f"基准日期 {base_date} 不是交易日，是否使用最近的交易日 {closest_date}？"):
                    base_date = closest_date
                    base_index = trading_dates.index(base_date)
                    # 更新基准日期输入框
                    self.base_date.delete(0, tk.END)
                    self.base_date.insert(0, base_date)
                else:
                    bs.logout()
                    return
            else:
                base_index = trading_dates.index(base_date)
            
            # 计算目标日期
            if direction == "before":
                # 需要找到基准日期之前的days个交易日
                # 开始日期 = 基准日期 - days个交易日
                # 结束日期 = 基准日期
                if base_index < days:
                    messagebox.showerror("错误", f"基准日期前没有足够的交易日，仅找到{base_index}个")
                    bs.logout()
                    return
                
                start_date = trading_dates[base_index - days]
                end_date = base_date
            else:  # after
                # 需要找到基准日期之后的days个交易日
                # 开始日期 = 基准日期
                # 结束日期 = 基准日期 + days个交易日
                if (base_index + days) >= len(trading_dates):
                    available_days = len(trading_dates) - base_index - 1
                    messagebox.showerror("错误", f"基准日期后没有足够的交易日，仅找到{available_days}个")
                    bs.logout()
                    return
                
                start_date = base_date
                end_date = trading_dates[base_index + days]
            
            # 更新GUI中的开始和结束日期
            self.start_date.delete(0, tk.END)
            self.start_date.insert(0, start_date)
            
            self.end_date.delete(0, tk.END)
            self.end_date.insert(0, end_date)
            
            self.set_status(f"日期范围计算成功: {start_date} 至 {end_date}")
            messagebox.showinfo("成功", f"日期范围计算成功: {start_date} 至 {end_date}")
            
        except Exception as e:
            messagebox.showerror("错误", f"计算日期范围失败: {str(e)}")
            self.set_status("计算日期范围失败")
        finally:
            bs.logout()
    
    def export_excel(self):
        """导出Excel文件"""
        if self.result_data_chinese is None:
            messagebox.showwarning("提示", "请先预览数据")
            return
        
        try:
            self.set_status("正在准备导出...")
            
            # 使用股票代码和日期范围作为默认文件名
            code = self._complete_stock_code(self.stock_code.get().strip())
            start = self.start_date.get().strip()
            end = self.end_date.get().strip()
            
            # 获取桌面路径作为默认保存位置
            desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
            
            # 生成默认文件名
            default_filename = f"{code}_{start}_{end}_历史K线数据.xlsx"
            default_filepath = os.path.join(desktop_path, default_filename)
            
            # 弹出文件选择对话框
            file_path = filedialog.asksaveasfilename(
                title="选择Excel文件保存位置",
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
                initialdir=desktop_path,
                initialfile=default_filename
            )
            
            # 如果用户取消选择，直接返回
            if not file_path:
                self.set_status("导出已取消")
                return
            
            self.set_status("正在导出Excel...")
            
            # 导出Excel
            self.result_data_chinese.to_excel(file_path, index=False)
            
            self.set_status(f"Excel导出成功: {os.path.basename(file_path)}")
            messagebox.showinfo("成功", f"Excel导出成功: {file_path}")
            
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")
            self.set_status("导出失败")

if __name__ == "__main__":
    root = tk.Tk()
    app = StockDataGUI(root)
    root.mainloop()