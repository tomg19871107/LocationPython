import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter import font as tkFont
import pandas as pd
import pymysql
import datetime
import threading
import os


class SalesOrderExporter:
    def __init__(self, root):
        self.root = root
        self.root.title("销售订单导出工具")
        self.root.geometry("800x600")
        self.root.resizable(True, True)
        
        # 设置窗口图标和样式
        self.setup_styles()
        
        # 创建界面
        self.create_widgets()
        
        # 居中窗口
        self.center_window()
    
    def setup_styles(self):
        """设置界面样式"""
        style = ttk.Style()
        style.theme_use('clam')
        
        # 配置样式
        style.configure('Title.TLabel', font=('Arial', 16, 'bold'))
        style.configure('Header.TLabel', font=('Arial', 12, 'bold'))
        style.configure('Info.TLabel', font=('Arial', 10))
        
    def center_window(self):
        """居中显示窗口"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        """创建界面组件"""
        # 主框架
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # 标题
        title_label = ttk.Label(main_frame, text="销售订单数据导出工具", style='Title.TLabel')
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # 时间选择区域
        time_frame = ttk.LabelFrame(main_frame, text="时间范围设置", padding="15")
        time_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 20))
        time_frame.columnconfigure(1, weight=1)
        time_frame.columnconfigure(3, weight=1)
        
        # 开始时间
        ttk.Label(time_frame, text="开始时间:", style='Header.TLabel').grid(row=0, column=0, padx=(0, 10), sticky=tk.W)
        
        start_date_frame = ttk.Frame(time_frame)
        start_date_frame.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=(0, 20))
        
        self.start_date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        self.start_date_entry = ttk.Entry(start_date_frame, textvariable=self.start_date_var, width=12)
        self.start_date_entry.grid(row=0, column=0, padx=(0, 5))
        
        self.start_time_var = tk.StringVar(value="00:00:00")
        self.start_time_entry = ttk.Entry(start_date_frame, textvariable=self.start_time_var, width=10)
        self.start_time_entry.grid(row=0, column=1)
        
        # 结束时间
        ttk.Label(time_frame, text="结束时间:", style='Header.TLabel').grid(row=0, column=2, padx=(0, 10), sticky=tk.W)
        
        end_date_frame = ttk.Frame(time_frame)
        end_date_frame.grid(row=0, column=3, sticky=(tk.W, tk.E))
        
        self.end_date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        self.end_date_entry = ttk.Entry(end_date_frame, textvariable=self.end_date_var, width=12)
        self.end_date_entry.grid(row=0, column=0, padx=(0, 5))
        
        self.end_time_var = tk.StringVar(value="23:59:59")
        self.end_time_entry = ttk.Entry(end_date_frame, textvariable=self.end_time_var, width=10)
        self.end_time_entry.grid(row=0, column=1)
        
        # 快捷时间选择
        quick_time_frame = ttk.Frame(time_frame)
        quick_time_frame.grid(row=1, column=0, columnspan=4, pady=(10, 0))
        
        ttk.Label(quick_time_frame, text="快捷选择:", style='Info.TLabel').grid(row=0, column=0, padx=(0, 10))
        
        ttk.Button(quick_time_frame, text="今天", command=self.set_today).grid(row=0, column=1, padx=2)
        ttk.Button(quick_time_frame, text="昨天", command=self.set_yesterday).grid(row=0, column=2, padx=2)
        ttk.Button(quick_time_frame, text="本周", command=self.set_this_week).grid(row=0, column=3, padx=2)
        ttk.Button(quick_time_frame, text="本月", command=self.set_this_month).grid(row=0, column=4, padx=2)
        
        # 导出设置区域
        export_frame = ttk.LabelFrame(main_frame, text="导出设置", padding="15")
        export_frame.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 20))
        export_frame.columnconfigure(1, weight=1)
        
        # 输出路径
        ttk.Label(export_frame, text="输出路径:", style='Header.TLabel').grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        
        path_frame = ttk.Frame(export_frame)
        path_frame.grid(row=0, column=1, sticky=(tk.W, tk.E), columnspan=2)
        path_frame.columnconfigure(0, weight=1)
        
        # 根据操作系统设置默认路径
        import platform
        if platform.system() == "Windows":
            default_path = os.path.expanduser("~/Desktop")
        else:
            default_path = os.path.expanduser("~/Desktop")
        
        self.output_path_var = tk.StringVar(value=default_path)
        self.output_path_entry = ttk.Entry(path_frame, textvariable=self.output_path_var, width=50)
        self.output_path_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        
        ttk.Button(path_frame, text="浏览", command=self.browse_output_path).grid(row=0, column=1)
        
        # 文件名设置
        ttk.Label(export_frame, text="文件名:", style='Header.TLabel').grid(row=1, column=0, sticky=tk.W, padx=(0, 10), pady=(10, 0))
        
        filename_frame = ttk.Frame(export_frame)
        filename_frame.grid(row=1, column=1, sticky=(tk.W, tk.E), columnspan=2, pady=(10, 0))
        filename_frame.columnconfigure(0, weight=1)
        
        self.filename_var = tk.StringVar(value="销售订单")
        self.filename_entry = ttk.Entry(filename_frame, textvariable=self.filename_var, width=30)
        self.filename_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))
        
        ttk.Label(filename_frame, text=".csv", style='Info.TLabel').grid(row=0, column=1)
        
        # 自动添加时间戳选项
        self.add_timestamp_var = tk.BooleanVar(value=True)
        timestamp_check = ttk.Checkbutton(
            export_frame, 
            text="自动添加时间戳 (格式: 文件名_YYYYMMDDHHMMSS.csv)", 
            variable=self.add_timestamp_var
        )
        timestamp_check.grid(row=2, column=0, columnspan=3, sticky=tk.W, pady=(10, 0))
        
        # 操作按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=3, pady=(0, 20))
        
        # 测试连接按钮
        self.test_btn = ttk.Button(button_frame, text="测试数据库连接", command=self.test_connection)
        self.test_btn.grid(row=0, column=0, padx=(0, 10))
        
        # 导出按钮
        self.export_btn = ttk.Button(button_frame, text="开始导出", command=self.start_export, style='Accent.TButton')
        self.export_btn.grid(row=0, column=1, padx=(0, 10))
        
        # 打开文件夹按钮
        self.open_folder_btn = ttk.Button(button_frame, text="打开输出文件夹", command=self.open_output_folder)
        self.open_folder_btn.grid(row=0, column=2)
        
        # 进度条区域
        progress_frame = ttk.LabelFrame(main_frame, text="导出进度", padding="15")
        progress_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 20))
        progress_frame.columnconfigure(0, weight=1)
        
        self.progress_var = tk.StringVar(value="准备就绪")
        self.progress_label = ttk.Label(progress_frame, textvariable=self.progress_var, style='Info.TLabel')
        self.progress_label.grid(row=0, column=0, sticky=tk.W)
        
        self.progress_bar = ttk.Progressbar(progress_frame, mode='indeterminate')
        self.progress_bar.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(5, 0))
        
        # 日志区域
        log_frame = ttk.LabelFrame(main_frame, text="操作日志", padding="15")
        log_frame.grid(row=5, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S))
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        main_frame.rowconfigure(5, weight=1)
        
        # 创建文本框和滚动条
        text_frame = ttk.Frame(log_frame)
        text_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)
        
        self.log_text = tk.Text(text_frame, height=8, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(text_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # 清空日志按钮
        ttk.Button(log_frame, text="清空日志", command=self.clear_log).grid(row=1, column=0, pady=(10, 0))
        
        # 初始化日志
        self.log_message("程序启动成功，准备就绪...")
    
    def log_message(self, message):
        """添加日志消息"""
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = f"[{timestamp}] {message}\n"
        
        self.log_text.insert(tk.END, log_entry)
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def clear_log(self):
        """清空日志"""
        self.log_text.delete(1.0, tk.END)
        self.log_message("日志已清空")
    
    def set_today(self):
        """设置为今天"""
        today = datetime.date.today().strftime("%Y-%m-%d")
        self.start_date_var.set(today)
        self.end_date_var.set(today)
        self.start_time_var.set("00:00:00")
        self.end_time_var.set("23:59:59")
    
    def set_yesterday(self):
        """设置为昨天"""
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
        self.start_date_var.set(yesterday)
        self.end_date_var.set(yesterday)
        self.start_time_var.set("00:00:00")
        self.end_time_var.set("23:59:59")
    
    def set_this_week(self):
        """设置为本周"""
        today = datetime.date.today()
        start_week = today - datetime.timedelta(days=today.weekday())
        self.start_date_var.set(start_week.strftime("%Y-%m-%d"))
        self.end_date_var.set(today.strftime("%Y-%m-%d"))
        self.start_time_var.set("00:00:00")
        self.end_time_var.set("23:59:59")
    
    def set_this_month(self):
        """设置为本月"""
        today = datetime.date.today()
        start_month = today.replace(day=1)
        self.start_date_var.set(start_month.strftime("%Y-%m-%d"))
        self.end_date_var.set(today.strftime("%Y-%m-%d"))
        self.start_time_var.set("00:00:00")
        self.end_time_var.set("23:59:59")
    
    def browse_output_path(self):
        """浏览输出路径"""
        folder_path = filedialog.askdirectory(initialdir=self.output_path_var.get())
        if folder_path:
            self.output_path_var.set(folder_path)
    
    def open_output_folder(self):
        """打开输出文件夹"""
        output_path = self.output_path_var.get()
        if os.path.exists(output_path):
            import platform
            system = platform.system()
            try:
                if system == "Windows":
                    os.startfile(output_path)
                elif system == "Darwin":  # macOS
                    os.system(f"open '{output_path}'")
                else:  # Linux
                    os.system(f"xdg-open '{output_path}'")
            except Exception as e:
                messagebox.showinfo("提示", f"无法打开文件夹，请手动打开：\n{output_path}")
        else:
            messagebox.showwarning("警告", "输出路径不存在！")
    
    def mysql_db(self, sql, params):
        """数据库连接和查询"""
        con = pymysql.connect(
            host='rm-bp1g883u94v9900g2lo.mysql.rds.aliyuncs.com',
            port=3306,
            database='f3admin',
            charset='utf8',
            user='f3',
            password='Win@400820'
        )
        try:
            data = pd.read_sql_query(sql, con, params=params)
            return data
        finally:
            con.close()
    
    def getSalesOrderSql(self):
        """获取销售订单SQL"""
        sql = '''
        SELECT
          sc.NAME,
          (
            case
              when t1.ORDER_SOURCE = 0 then '平台'
              else '仓库自建'
            end
          ) AS ORDER_SOURCE,
          t1.`ORDER_NO`,
          DATE_FORMAT(t1.`ORDER_DATE`, '%Y-%m-%d %H:%i:%s') as 'ORDER_CREATE',
          bd.`DRIVER_NAME`,
          case
            when t9.`SOURCE_ORDER_NO` is not null then '外仓'
            else ifnull(bs.SUPPLIER_NAME, '退货')
          end SUPPLIER_NAME,
          t1.BD_NAME BD_NAME,
          (
            case bs.DEF1
              WHEN 0 THEN '代销'
              WHEN 1 THEN '自营'
              else '未维护'
            END
          ) as IS_SEIF,
          DATE_FORMAT(t6.FINISH_TIME, '%Y-%m-%d %H:%i:%s') as 'FINISH_TIME',
          t3.`GOODS_NO`,
          t4.`GOODS_NAME`,
          t3.`GOODS_SPECIFICATION`,
          t7.`GOODS_NUM` NUMS,
          t8.`AVG_PRICE`,
          t8.WI_NO,
          t9.GOODS_PRICE,
          (t9.GOODS_PRICE * t7.`GOODS_NUM`) AS TOTAL_PRICE,
          t9.FULL_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) FULL_DISCOUNT,
          t9.DECREMENT_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) DECREMENT_DISCOUNT,
          t9.RED_ENVELOPE_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) RED_ENVELOPE_DISCOUNT,
          t9.GOODS_COUPON_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) GOODS_COUPON_DISCOUNT,
          t9.SELLER_COUPON_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) SELLER_COUPON_DISCOUNT,
          sd.`DICT_NAME`,
          ROUND(
            (t9.GOODS_PRICE * t7.`GOODS_NUM`) / (1 + t3.DEF5),
            2
          ) WSXSZJ,
          ROUND(t9.GOODS_PRICE / (1 + t3.DEF5), 2) WSXSDJ,
          ROUND((t8.AVG_PRICE * t7.GOODS_NUM), 2) CBZJ,
          ROUND((t8.AVG_PRICE * t7.GOODS_NUM) / (1 + t3.DEF5), 2) WSCBZJ,
          ROUND((t8.AVG_PRICE) / (1 + t3.DEF5), 2) AS WS_AVG_PRICE,
          (
            (t9.GOODS_PRICE * t7.`GOODS_NUM`) - t9.FULL_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.DECREMENT_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.RED_ENVELOPE_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.GOODS_COUPON_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.SELLER_COUPON_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM)
          ) as HSJYHZJ,
          ROUND(
            (
              (t9.GOODS_PRICE * t7.`GOODS_NUM`) - t9.FULL_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.DECREMENT_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.RED_ENVELOPE_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.GOODS_COUPON_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM) - t9.SELLER_COUPON_DISCOUNT * (t7.`GOODS_NUM` / t9.GOODS_NUM)
            ) / (1 + t3.DEF5),
            2
          ) as WSJYHZJ,
          t3.DEF1,
          t3.DEF2,
          t3.DEF3,
          t3.DEF4,
          t3.DEF5,
          t3.DEF6,
          t3.DEF7,
          t3.DEF8,
          t3.DEF9,
          t3.DEF10,
          t3.DEF11,
          t3.DEF12,
          zm.shop_name,
          zm.true_name,
          zm.`msn`,
          zm.`user_id`,
          IFNULL(zm.`msn`, CONCAT('TMM', zm.`user_id`)) CUST_NO,
          DATE_FORMAT(t1.DELIVERY_TIME, '%Y-%m-%d %H:%i:%s') as 'DELIVERY_TIME',
          CASE
            WHEN t1.`PAY_WAY` = '1601'
            and t1.RECEIVER_ONLINE = 0 THEN '货到付款'
            WHEN t1.`PAY_WAY` = '1601'
            and t1.RECEIVER_ONLINE > 0 THEN '货到付款-POS'
            WHEN t1.`PAY_WAY` = '1608' THEN '货到付款-环迅'
            WHEN t1.`PAY_WAY` = '1602' THEN '支付宝'
            WHEN t1.`PAY_WAY` = '1603' THEN '微信'
            WHEN t1.`PAY_WAY` = '1604' THEN 'DLB-支付宝'
            WHEN t1.`PAY_WAY` = '1605' THEN 'DLB-微信'
            WHEN t1.`PAY_WAY` = '1610' THEN '支付宝付款-环迅'
            WHEN t1.`PAY_WAY` = '1609' THEN '微信付款-环迅'
            WHEN t1.`PAY_WAY` = '1607' THEN '账期付款'
            WHEN t1.`PAY_WAY` = '1611' THEN '微信支付-连连'
            WHEN t1.`PAY_WAY` = '1612' THEN '支付宝支付-连连'
            WHEN t1.`PAY_WAY` = '1613' THEN '货到付款-连连'
            WHEN t1.`PAY_WAY` = '1614' THEN '支付宝-拉卡拉'
            WHEN t1.`PAY_WAY` = '1615' THEN '微信-拉卡拉'
            WHEN t1.`PAY_WAY` = '1616' THEN '货到付款-拉卡拉'
            ELSE '货到付款'
          END PAY_WAY,
          CASE
            WHEN json_extract(t1.EXTEND_MARK, '$.is_first') = '1'
            or json_extract(t1.EXTEND_MARK, '$.is_first') = 1 THEN '平台首单'
            ELSE ''
          END FIRST_ORDER,
          CASE
            WHEN zm.in_out = 0 THEN '外部'
            ELSE '内部'
          END IN_OUT,
          CASE
            WHEN t3.DEF6 = 1 THEN '自营'
            ELSE '代销'
          END GOODS_SALE_TYPE,
          (
            case
              WHEN (t1.`ORDER_STATUS` = '5100') THEN '待审核'
              WHEN (t1.`ORDER_STATUS` = '5200') THEN '异常待处理'
              WHEN (t1.`ORDER_STATUS` = '5300') THEN '待发货'
              WHEN (t1.`ORDER_STATUS` = '5400') THEN '未退回'
              WHEN (t1.`ORDER_STATUS` = '5410') THEN '已领单'
              WHEN (t1.`ORDER_STATUS` = '5420') THEN '已取货'
              WHEN (t1.`ORDER_STATUS` = '5500') THEN '部分退回'
              WHEN (t1.`ORDER_STATUS` = '5600') THEN '已退回'
              WHEN (t1.`ORDER_STATUS` = '5700') THEN '已赔付退回'
              WHEN (t1.`ORDER_STATUS` = '5800') THEN '已作废'
              WHEN (t1.`ORDER_STATUS` = '6100') THEN '待配货'
              WHEN (t1.`ORDER_STATUS` = '6200') THEN '待拣货'
              WHEN (t1.`ORDER_STATUS` = '6300') THEN '配货失败'
              WHEN (t1.`ORDER_STATUS` = '6400') THEN '拣货中'
              WHEN (t1.`ORDER_STATUS` = '6500') THEN '拣货完成'
              WHEN (t1.`ORDER_STATUS` = '6510') THEN '待复核'
              WHEN (t1.`ORDER_STATUS` = '6520') THEN '已复核'
              WHEN (t1.`ORDER_STATUS` = '6600') THEN '待出库'
              WHEN (t1.`ORDER_STATUS` = '6700') THEN '已出库'
              WHEN (t1.`ORDER_STATUS` = '6800') THEN '已标记'
              WHEN (t1.`ORDER_STATUS` = '6900') THEN '已作废'
              WHEN (t1.`ORDER_STATUS` = '7100') THEN '待领货'
              WHEN (t1.`ORDER_STATUS` = '7200') THEN '待送货'
              WHEN (t1.`ORDER_STATUS` = '7300') THEN '已收货'
              WHEN (t1.`ORDER_STATUS` = '7400') THEN '部分收货'
              WHEN (t1.`ORDER_STATUS` = '7500') THEN '已拒收'
              ELSE t1.`ORDER_STATUS`
            END
          ) ORDER_DATA_STATUS,
          DATE_FORMAT(t8.PRODUCED_TIME, '%Y-%m-%d') as 'PRODUCED_TIME',
          t8.GOODS_OWNCODE,
          CASE
            WHEN t3.PACKAGE_TYPE = 'L' THEN '大包装'
            ELSE '小包装'
          END PACKAGE_TYPE,
          case
            when t9.`SOURCE_ORDER_NO` is not null then '外仓'
            else IFNULL(bs.SUPPLIER_CODE, '退')
          end SHOP_CODE,
          datediff(IFNULL(t6.FINISH_TIME, t1.order_date), t8.IN_TIME) WAIT_TIME,
          t3.CONVERT_NUM,
          goodsd.`DICT_NAME` GOODS_STATUS_NAME,
          t8.CUST_BATCH,
          oplu.`NAME` `PICKUP_USER`,
          bguser.`NAME` `PICKUP_BIG_USER`,
          smuser.`NAME` `PICKUP_SMALL_USER`,
          IFNULL(T1.SPACKNUMS, 0) SPACKNUMS,
          owh.warehouse_name orderWarehouseName,
          gwh.warehouse_name goodsWarehouseName
        FROM
          op_order t1
          left join b_wh_warehouse owh on t1.warehouse_id = owh.id
          LEFT JOIN user_zds_member zm ON
        REPLACE
          (t1.`BUYER_CODE`, 'tmm', '') = zm.user_id
          LEFT JOIN b_driver bd ON t1.`DRIVER_ID` = bd.`ID`,
          b_goods_child t3,
          b_goods_info t4
          LEFT JOIN sys_dictionaries sd ON sd.DICT_CODE = t4.SYSCODE_ID
          AND sd.PARENT_ID = '27d0cd96f8097f86e055000000000002',
          sys_dictionaries t5,
          sys_dictionaries goodsd,
          op_out_warehouse t6,
          op_out_detail t9,
          op_pick_detail t7,
          `op_pick_list` opl
          left join `sys_user` oplu on opl.`PICKUP_USER` = oplu.`ID`
          left join `sys_user` bguser on opl.`PICKUP_BIG_USER` = bguser.`ID`
          left join `sys_user` smuser on opl.`PICKUP_SMALL_USER` = smuser.`ID`,
          op_wh_inventory t8
          left join op_wi_header w on t8.WI_ID = w.ID
          LEFT JOIN b_supplier bs ON w.`SUPPLIER_ID` = bs.id
          left join b_wh_warehouse gwh on t8.warehouse_id = gwh.id,
          sys_company sc
        WHERE
          t3.`GOODS_ID` = t4.`ID`
          AND t4.`SYSCODE_ID` = t5.`DICT_CODE`
          AND t8.`GOODS_STATUS` = goodsd.`DICT_CODE`
          AND t1.`ORDER_NO` = t6.`ORDER_NO`
          AND t9.`OUT_ID` = t6.`ID`
          AND t7.`PICK_ID` = opl.`ID`
          AND t9.id = t7.items_id
          AND t6.`ID` = t7.`OUT_ID`
          AND t3.`ID` = t7.`GOODS_ID`
          AND t1.company_id = sc.id
          AND t7.`INVENTORY_ID` = t8.`ID`
          AND t7.`PICK_ID` IS NOT NULL
          and t1.`ORDER_NO` not like 'SJXS%'
          AND t1.COMPANY_ID = 'b7662838552c481db7bcbd0dc5f2003f'
          and t6.`FINISH_TIME` >= %(starttime)s
          and t6.`FINISH_TIME` <= %(endtime)s
          AND t7.`STATUS` = '1'
          and opl.`PICK_TYPE` != 3
        '''
        return sql
    
    def test_connection(self):
        """测试数据库连接"""
        def test_db():
            try:
                self.progress_var.set("正在测试数据库连接...")
                self.log_message("开始测试数据库连接...")
                
                # 简单的连接测试
                con = pymysql.connect(
                    host='rm-bp1g883u94v9900g2lo.mysql.rds.aliyuncs.com',
                    port=3306,
                    database='f3admin',
                    charset='utf8',
                    user='f3',
                    password='Win@400820',
                    connect_timeout=10
                )
                con.close()
                
                self.progress_var.set("数据库连接测试成功")
                self.log_message("✓ 数据库连接测试成功")
                messagebox.showinfo("成功", "数据库连接测试成功！")
                
            except Exception as e:
                self.progress_var.set("数据库连接测试失败")
                self.log_message(f"✗ 数据库连接测试失败: {str(e)}")
                messagebox.showerror("错误", f"数据库连接失败：\n{str(e)}")
        
        # 在新线程中执行测试
        threading.Thread(target=test_db, daemon=True).start()
    
    def validate_inputs(self):
        """验证输入"""
        try:
            # 验证时间格式
            start_datetime = f"{self.start_date_var.get()} {self.start_time_var.get()}"
            end_datetime = f"{self.end_date_var.get()} {self.end_time_var.get()}"
            
            datetime.datetime.strptime(start_datetime, "%Y-%m-%d %H:%M:%S")
            datetime.datetime.strptime(end_datetime, "%Y-%m-%d %H:%M:%S")
            
            # 验证时间逻辑
            if start_datetime >= end_datetime:
                raise ValueError("开始时间必须早于结束时间")
            
            # 验证输出路径
            output_path = self.output_path_var.get().strip()
            if not output_path:
                raise ValueError("请选择输出路径")
            
            if not os.path.exists(output_path):
                raise ValueError("输出路径不存在")
            
            # 验证文件名
            filename = self.filename_var.get().strip()
            if not filename:
                raise ValueError("请输入文件名")
            
            return True
            
        except ValueError as e:
            messagebox.showerror("输入错误", str(e))
            return False
        except Exception as e:
            messagebox.showerror("验证错误", f"输入验证失败：{str(e)}")
            return False
    
    def start_export(self):
        """开始导出"""
        if not self.validate_inputs():
            return
        
        # 禁用导出按钮
        self.export_btn.config(state='disabled')
        self.progress_bar.start()
        
        # 在新线程中执行导出
        threading.Thread(target=self.export_data, daemon=True).start()
    
    def export_data(self):
        """导出数据的主要逻辑"""
        try:
            # 字段映射关系
            field_mapping = {
                "NAME": "公司名称",
                "ORDER_SOURCE": "订单来源",
                "ORDER_NO": "销售订单号",
                "orderWarehouseName": "配送仓",
                "ORDER_DATA_STATUS": "销售订单状态",
                "ORDER_CREATE": "下单时间",
                "FINISH_TIME": "出库时间",
                "DELIVERY_TIME": "发货时间",
                "BD_NAME": "BD名称",
                "DRIVER_NAME": "配送司机",
                "SUPPLIER_NAME": "商品供应商",
                "SHOP_CODE": "商品供应商编码",
                "IS_SEIF": "供应商业务类型",
                "GOODS_SALE_TYPE": "商品属性",
                "goodsWarehouseName": "配货仓",
                "GOODS_NO": "商品编码",
                "GOODS_OWNCODE": "商品自编码",
                "GOODS_STATUS_NAME": "配货商品状态",
                "GOODS_NAME": "商品名称",
                "DICT_NAME": "商品种类",
                "PACKAGE_TYPE": "商品包装",
                "CONVERT_NUM": "商品物流系数",
                "GOODS_SPECIFICATION": "规格",
                "NUMS": "数量",
                "WI_NO": "入库批次",
                "WAIT_TIME": "在库时长",
                "PRODUCED_TIME": "生产日期",
                "CUST_BATCH": "客户批次号",
                "PAY_WAY": "付款方式",
                "GOODS_PRICE": "销售单价",
                "TOTAL_PRICE": "销售总价",
                "HSJYHZJ": "实收总价",
                "WSJYHZJ": "未税实收总价",
                "WSXSDJ": "未税销售单价",
                "WSXSZJ": "未税销售总价",
                "FULL_DISCOUNT": "满减",
                "DECREMENT_DISCOUNT": "立减",
                "RED_ENVELOPE_DISCOUNT": "红包",
                "GOODS_COUPON_DISCOUNT": "礼券",
                "SELLER_COUPON_DISCOUNT": "供应商券",
                "DEF1": "是否PV产品",
                "DEF2": "NC品牌",
                "DEF3": "NC类型",
                "DEF5": "NC税率",
                "DEF4": "NC编号",
                "shop_name": "小店名字",
                "true_name": "店主真实姓名",
                "CUST_NO": "NC小店编号",
                "user_id": "TMM编号",
                "FIRST_ORDER": "平台首单",
                "IN_OUT": "交易类型",
                "PICKUP_USER": "拣货人",
                "PICKUP_BIG_USER": "整件拣货人",
                "PICKUP_SMALL_USER": "散件拣货人",
                "SPACKNUMS": "散货打包",
                "AVG_PRICE": "成本单价",
                "CBZJ": "成本总价",
                "WS_AVG_PRICE": "未税成本单价",
                "WSCBZJ": "未税成本总价"
            }
            
            # 构建时间参数
            start_time = f"{self.start_date_var.get()} {self.start_time_var.get()}"
            end_time = f"{self.end_date_var.get()} {self.end_time_var.get()}"
            
            self.progress_var.set("正在查询数据...")
            self.log_message(f"开始查询销售订单数据...")
            self.log_message(f"查询时间范围: {start_time} 至 {end_time}")
            
            # 执行查询
            sql = self.getSalesOrderSql()
            params = {
                'starttime': start_time,
                'endtime': end_time
            }
            
            data = self.mysql_db(sql, params)
            
            if data is None or data.empty:
                self.progress_var.set("未查询到数据")
                self.log_message("未查询到任何数据")
                messagebox.showwarning("提示", "在指定的时间范围内未查询到任何数据")
                return
            
            self.progress_var.set(f"查询到 {len(data)} 条记录，正在处理...")
            self.log_message(f"查询到 {len(data)} 条记录")
            
            # 重命名列名
            data_renamed = data.rename(columns=field_mapping)
            
            # 生成文件名
            filename = self.filename_var.get().strip()
            if self.add_timestamp_var.get():
                timestamp = datetime.datetime.now().strftime("%Y%m%d%H%M%S")
                filename = f"{filename}_{timestamp}"
            
            output_file = os.path.join(self.output_path_var.get(), f"{filename}.csv")
            
            self.progress_var.set("正在保存文件...")
            self.log_message(f"正在保存到: {output_file}")
            
            # 保存为CSV文件
            data_renamed.to_csv(output_file, index=False, encoding='utf-8-sig')
            
            self.progress_var.set("导出完成")
            self.log_message(f"✓ 导出成功: {output_file}")
            self.log_message(f"共导出 {len(data_renamed)} 条记录")
            
            # 询问是否打开文件
            result = messagebox.askyesno(
                "导出成功", 
                f"数据导出成功！\n文件路径: {output_file}\n共导出 {len(data_renamed)} 条记录\n\n是否打开文件所在文件夹？"
            )
            
            if result:
                self.open_output_folder()
                
        except Exception as e:
            self.progress_var.set("导出失败")
            self.log_message(f"✗ 导出失败: {str(e)}")
            messagebox.showerror("错误", f"导出失败：\n{str(e)}")
            
        finally:
            # 恢复界面状态
            self.export_btn.config(state='normal')
            self.progress_bar.stop()


def main():
    """主函数"""
    root = tk.Tk()
    app = SalesOrderExporter(root)
    
    # 设置窗口关闭事件
    def on_closing():
        if messagebox.askokcancel("退出", "确定要退出程序吗？"):
            root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    root.mainloop()


if __name__ == "__main__":
    main()
