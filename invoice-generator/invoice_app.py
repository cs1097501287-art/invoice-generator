#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
万兴集团发票生成系统
桌面应用程序 - 使用 tkinter
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import json
import os
from datetime import datetime
from pathlib import Path

# 尝试导入 openpyxl
try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# 尝试导入 docx
try:
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False
    print("提示：安装 python-docx 可启用 Word 导出功能：pip3 install python-docx")


class InvoiceGeneratorApp:
    """发票生成系统主应用"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("万兴集团发票生成系统")
        self.root.geometry("1200x800")
        
        # 数据
        self.invoices = []
        self.settings = {
            'default_exporter': 'LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD.',
            'default_address': 'NO.8,WANXING ROAD,YANGZHUANG LAIWU SHANDONG,CHINA',
            'default_port': 'QINGDAO'
        }
        self.uploaded_files = []
        self.selected_invoice = None
        
        # 数据目录
        self.data_dir = Path.home() / ".wanxing_invoice"
        self.data_dir.mkdir(exist_ok=True)
        self.data_file = self.data_dir / "invoices.json"
        self.settings_file = self.data_dir / "settings.json"
        
        # 加载数据
        self.load_data()
        
        # 创建 UI
        self.create_ui()
        
    def create_ui(self):
        """创建用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 左侧导航
        nav_frame = ttk.LabelFrame(main_frame, text="导航", padding=10)
        nav_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        self.nav_buttons = {}
        nav_items = [
            ("dashboard", "📊 仪表盘"),
            ("upload", "📁 上传计划表"),
            ("invoices", "📄 发票列表"),
            ("generate", "✏️ 生成文档"),
            ("settings", "⚙️ 设置")
        ]
        
        for key, text in nav_items:
            btn = ttk.Button(nav_frame, text=text, command=lambda k=key: self.show_view(k))
            btn.pack(fill=tk.X, pady=5)
            self.nav_buttons[key] = btn
        
        # 右侧内容区
        self.content_frame = ttk.Frame(main_frame)
        self.content_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        # 创建各个视图
        self.views = {}
        self.create_dashboard_view()
        self.create_upload_view()
        self.create_invoices_view()
        self.create_generate_view()
        self.create_settings_view()
        
        # 显示默认视图
        self.show_view("dashboard")
        
        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        
    def create_dashboard_view(self):
        """创建仪表盘视图"""
        frame = ttk.Frame(self.content_frame)
        self.views["dashboard"] = frame
        
        # 标题
        title_label = ttk.Label(frame, text="仪表盘", font=("", 16, "bold"))
        title_label.pack(pady=10)
        
        # 统计卡片
        stats_frame = ttk.Frame(frame)
        stats_frame.pack(fill=tk.X, pady=20)
        
        self.stat_labels = {}
        stats = [
            ("total_invoices", "总发票数", "0"),
            ("total_countries", "出口国家", "0"),
            ("total_quantity", "总数量 (MT)", "0"),
            ("total_amount", "总金额 (USD)", "$0")
        ]
        
        for i, (key, label, value) in enumerate(stats):
            card = ttk.LabelFrame(stats_frame, text=label, padding=10)
            card.grid(row=0, column=i, padx=10, sticky="nsew")
            stats_frame.columnconfigure(i, weight=1)
            
            value_label = ttk.Label(card, text=value, font=("", 20, "bold"), foreground="blue")
            value_label.pack()
            self.stat_labels[key] = value_label
        
        # 最近文件
        files_frame = ttk.LabelFrame(frame, text="最近上传的文件", padding=10)
        files_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        self.recent_files_text = scrolledtext.ScrolledText(files_frame, height=10, wrap=tk.WORD)
        self.recent_files_text.pack(fill=tk.BOTH, expand=True)
        
        # 刷新按钮
        refresh_btn = ttk.Button(frame, text="刷新统计", command=self.update_dashboard)
        refresh_btn.pack(pady=10)
        
    def create_upload_view(self):
        """创建上传视图"""
        frame = ttk.Frame(self.content_frame)
        self.views["upload"] = frame
        
        # 标题
        title_label = ttk.Label(frame, text="上传计划表", font=("", 16, "bold"))
        title_label.pack(pady=10)
        
        # 上传区域
        upload_frame = ttk.LabelFrame(frame, text="Excel 文件上传", padding=20)
        upload_frame.pack(fill=tk.X, pady=10)
        
        info_label = ttk.Label(upload_frame, text="请选择 2026 年生姜三公司计划表 Excel 文件 (.xlsx)")
        info_label.pack(pady=10)
        
        select_btn = ttk.Button(upload_frame, text="选择文件", command=self.select_file)
        select_btn.pack(pady=10)
        
        self.file_path_var = tk.StringVar()
        path_entry = ttk.Entry(upload_frame, textvariable=self.file_path_var, width=80)
        path_entry.pack(pady=5, fill=tk.X)
        
        upload_btn = ttk.Button(upload_frame, text="开始上传并解析", command=self.upload_file)
        upload_btn.pack(pady=10)
        
        # 说明
        tips_frame = ttk.LabelFrame(frame, text="使用说明", padding=10)
        tips_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        tips_text = scrolledtext.ScrolledText(tips_frame, height=15, wrap=tk.WORD)
        tips_text.pack(fill=tk.BOTH, expand=True)
        
        tips = """
1. 支持上传 2026 年生姜三公司计划表 Excel 文件 (.xlsx 格式)
2. 系统会自动识别发票号 (ALMH 开头)
3. 上传后可在发票列表中查看和管理
4. 数据会保存在本地计算机中

支持的列名:
- 发票号：ALMH 开头的发票号
- 买方代码：客户代码
- SC/LC NO: 销售合同号/信用证号
- 发货公司：山万/莱万/华聚等
- 周：第几周
- 品名：保鲜姜/风干姜等
- 国家：出口国家
- 目的港：目的港口
- 客户名称：客户简称
- 收货人：收货人全称
- 规格：如 200G+
- 包装：包装方式
- 数量 CTN/MT: 箱数/吨数
- 单价：美元单价
- 金额：总金额
        """
        tips_text.insert(tk.END, tips.strip())
        tips_text.config(state=tk.DISABLED)
        
    def create_invoices_view(self):
        """创建发票列表视图"""
        frame = ttk.Frame(self.content_frame)
        self.views["invoices"] = frame
        
        # 标题
        title_label = ttk.Label(frame, text="发票列表", font=("", 16, "bold"))
        title_label.pack(pady=10)
        
        # 工具栏
        toolbar = ttk.Frame(frame)
        toolbar.pack(fill=tk.X, pady=10)
        
        ttk.Label(toolbar, text="搜索:").pack(side=tk.LEFT, padx=5)
        self.search_var = tk.StringVar()
        self.search_var.trace('w', lambda *args: self.filter_invoices())
        search_entry = ttk.Entry(toolbar, textvariable=self.search_var, width=30)
        search_entry.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(toolbar, text="国家:").pack(side=tk.LEFT, padx=5)
        self.country_var = tk.StringVar(value="")
        self.country_var.trace('w', lambda *args: self.filter_invoices())
        self.country_combo = ttk.Combobox(toolbar, textvariable=self.country_var, width=15)
        self.country_combo.pack(side=tk.LEFT, padx=5)
        
        export_btn = ttk.Button(toolbar, text="导出数据", command=self.export_data)
        export_btn.pack(side=tk.LEFT, padx=10)
        
        # 发票表格
        table_frame = ttk.Frame(frame)
        table_frame.pack(fill=tk.BOTH, expand=True)
        
        columns = ("invoice_no", "country", "customer", "product", "qty_mt", "price", "amount")
        self.invoice_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=20)
        
        self.invoice_tree.heading("invoice_no", text="发票号")
        self.invoice_tree.heading("country", text="国家")
        self.invoice_tree.heading("customer", text="客户")
        self.invoice_tree.heading("product", text="品名")
        self.invoice_tree.heading("qty_mt", text="数量 (MT)")
        self.invoice_tree.heading("price", text="单价")
        self.invoice_tree.heading("amount", text="金额")
        
        self.invoice_tree.column("invoice_no", width=120)
        self.invoice_tree.column("country", width=80)
        self.invoice_tree.column("customer", width=100)
        self.invoice_tree.column("product", width=100)
        self.invoice_tree.column("qty_mt", width=80)
        self.invoice_tree.column("price", width=80)
        self.invoice_tree.column("amount", width=100)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.invoice_tree.yview)
        self.invoice_tree.configure(yscrollcommand=scrollbar.set)
        
        self.invoice_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 按钮
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=10)
        
        view_btn = ttk.Button(btn_frame, text="查看详情", command=self.view_invoice)
        view_btn.pack(side=tk.LEFT, padx=5)
        
        generate_btn = ttk.Button(btn_frame, text="生成文档", command=self.go_to_generate)
        generate_btn.pack(side=tk.LEFT, padx=5)
        
        delete_btn = ttk.Button(btn_frame, text="删除选中", command=self.delete_invoice)
        delete_btn.pack(side=tk.LEFT, padx=5)
        
    def create_generate_view(self):
        """创建生成文档视图"""
        frame = ttk.Frame(self.content_frame)
        self.views["generate"] = frame
        
        # 标题
        title_label = ttk.Label(frame, text="生成文档", font=("", 16, "bold"))
        title_label.pack(pady=10)
        
        # 左侧发票选择
        left_frame = ttk.Frame(frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        
        ttk.Label(left_frame, text="选择发票:").pack(anchor=tk.W)
        
        search_frame = ttk.Frame(left_frame)
        search_frame.pack(fill=tk.X, pady=5)
        
        self.gen_search_var = tk.StringVar()
        self.gen_search_var.trace('w', lambda *args: self.update_invoice_list())
        search_entry = ttk.Entry(search_frame, textvariable=self.gen_search_var)
        search_entry.pack(fill=tk.X)
        
        # 发票列表框
        list_frame = ttk.Frame(left_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        self.invoice_listbox = tk.Listbox(list_frame, height=20)
        self.invoice_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.invoice_listbox.bind('<<ListboxSelect>>', self.on_invoice_select)
        
        list_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.invoice_listbox.yview)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.invoice_listbox.config(yscrollcommand=list_scroll.set)
        
        # 右侧选项
        right_frame = ttk.Frame(frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(10, 0))
        
        options_frame = ttk.LabelFrame(right_frame, text="文档选项", padding=10)
        options_frame.pack(fill=tk.X, pady=10)
        
        self.gen_ci_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame, text="商业发票 (Commercial Invoice)", 
                       variable=self.gen_ci_var).pack(anchor=tk.W)
        
        self.gen_pl_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(options_frame, text="装箱单 (Packing List)", 
                       variable=self.gen_pl_var).pack(anchor=tk.W)
        
        # 公司选择
        company_frame = ttk.LabelFrame(right_frame, text="发货公司", padding=10)
        company_frame.pack(fill=tk.X, pady=10)
        
        self.company_var = tk.StringVar(value="manhing")
        ttk.Radiobutton(company_frame, text="万兴果蔬", 
                       variable=self.company_var, value="manhing").pack(anchor=tk.W)
        ttk.Radiobutton(company_frame, text="万兴集团", 
                       variable=self.company_var, value="corporation").pack(anchor=tk.W)
        
        # 地址
        address_frame = ttk.LabelFrame(right_frame, text="公司地址", padding=10)
        address_frame.pack(fill=tk.X, pady=10)
        
        self.address_var = tk.StringVar(value=self.settings['default_address'])
        address_entry = ttk.Entry(address_frame, textvariable=self.address_var)
        address_entry.pack(fill=tk.X)
        
        # 生成按钮
        generate_btn = ttk.Button(right_frame, text="生成文档", command=self.generate_documents)
        generate_btn.pack(pady=20, fill=tk.X)
        
        # 预览区域
        preview_frame = ttk.LabelFrame(frame, text="预览", padding=10)
        preview_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        
        self.preview_text = scrolledtext.ScrolledText(preview_frame, height=20, wrap=tk.WORD)
        self.preview_text.pack(fill=tk.BOTH, expand=True)
        
        # 导出按钮
        export_btn_frame = ttk.Frame(frame)
        export_btn_frame.pack(fill=tk.X, pady=10)
        
        save_word_btn = ttk.Button(export_btn_frame, text="保存为 Word", command=self.save_as_word)
        save_word_btn.pack(side=tk.LEFT, padx=5)
        
        save_txt_btn = ttk.Button(export_btn_frame, text="保存为文本", command=self.save_as_text)
        save_txt_btn.pack(side=tk.LEFT, padx=5)
        
    def create_settings_view(self):
        """创建设置视图"""
        frame = ttk.Frame(self.content_frame)
        self.views["settings"] = frame
        
        # 标题
        title_label = ttk.Label(frame, text="设置", font=("", 16, "bold"))
        title_label.pack(pady=10)
        
        # 设置表单
        form_frame = ttk.Frame(frame)
        form_frame.pack(fill=tk.X, pady=20)
        
        # 出口商名称
        ttk.Label(form_frame, text="默认出口商名称:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.exporter_var = tk.StringVar(value=self.settings['default_exporter'])
        exporter_entry = ttk.Entry(form_frame, textvariable=self.exporter_var, width=60)
        exporter_entry.grid(row=0, column=1, padx=10, pady=5)
        
        # 地址
        ttk.Label(form_frame, text="默认地址:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.address_setting_var = tk.StringVar(value=self.settings['default_address'])
        address_entry = ttk.Entry(form_frame, textvariable=self.address_setting_var, width=60)
        address_entry.grid(row=1, column=1, padx=10, pady=5)
        
        # 装运港
        ttk.Label(form_frame, text="默认装运港:").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.port_var = tk.StringVar(value=self.settings['default_port'])
        port_entry = ttk.Entry(form_frame, textvariable=self.port_var, width=60)
        port_entry.grid(row=2, column=1, padx=10, pady=5)
        
        # 保存按钮
        save_btn = ttk.Button(form_frame, text="保存设置", command=self.save_settings)
        save_btn.grid(row=3, column=1, sticky=tk.E, pady=20)
        
        # 数据管理
        data_frame = ttk.LabelFrame(frame, text="数据管理", padding=10)
        data_frame.pack(fill=tk.X, pady=20)
        
        btn_frame = ttk.Frame(data_frame)
        btn_frame.pack()
        
        backup_btn = ttk.Button(btn_frame, text="备份数据", command=self.backup_data)
        backup_btn.pack(side=tk.LEFT, padx=5)
        
        import_btn = ttk.Button(btn_frame, text="导入数据", command=self.import_data)
        import_btn.pack(side=tk.LEFT, padx=5)
        
        clear_btn = ttk.Button(btn_frame, text="清空数据", command=self.clear_data)
        clear_btn.pack(side=tk.LEFT, padx=5)
        
    def show_view(self, view_name):
        """显示指定视图"""
        # 隐藏所有视图
        for view in self.views.values():
            view.pack_forget()
        
        # 显示选中视图
        self.views[view_name].pack(fill=tk.BOTH, expand=True)
        
        # 更新导航按钮状态
        for key, btn in self.nav_buttons.items():
            if key == view_name:
                btn.state(['pressed'])
            else:
                btn.state(['!pressed'])
        
        # 视图特定更新
        if view_name == "dashboard":
            self.update_dashboard()
        elif view_name == "invoices":
            self.update_invoices_table()
            self.update_country_filter()
        elif view_name == "generate":
            self.update_invoice_list()
            
    def update_dashboard(self):
        """更新仪表盘"""
        # 统计
        total = len(self.invoices)
        countries = len(set(inv.get('country', '') for inv in self.invoices if inv.get('country')))
        total_qty = sum(inv.get('qty_mt', 0) or 0 for inv in self.invoices)
        total_amount = sum(inv.get('amount', 0) or 0 for inv in self.invoices)
        
        self.stat_labels["total_invoices"].config(text=str(total))
        self.stat_labels["total_countries"].config(text=str(countries))
        self.stat_labels["total_quantity"].config(text=f"{total_qty:.2f}")
        self.stat_labels["total_amount"].config(text=f"${total_amount:,.0f}")
        
        # 最近文件
        self.recent_files_text.config(state=tk.NORMAL)
        self.recent_files_text.delete(1.0, tk.END)
        for f in self.uploaded_files[:10]:
            self.recent_files_text.insert(tk.END, f"{f['name']} - {f['invoice_count']}条发票 - {f['date']}\n")
        self.recent_files_text.config(state=tk.DISABLED)
        
        self.status_var.set("仪表盘已更新")
        
    def select_file(self):
        """选择文件"""
        filename = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filename:
            self.file_path_var.set(filename)
            
    def upload_file(self):
        """上传并解析文件"""
        filepath = self.file_path_var.get()
        if not filepath:
            messagebox.showwarning("警告", "请先选择文件")
            return
            
        if not HAS_OPENPYXL:
            messagebox.showerror("错误", "未安装 openpyxl 库，请运行：pip install openpyxl")
            return
            
        try:
            self.status_var.set(f"正在解析：{filepath}")
            self.root.update()
            
            # 解析 Excel
            invoices = self.parse_excel(filepath)
            
            if not invoices:
                messagebox.showwarning("警告", "未在文件中找到发票数据")
                return
                
            # 添加新发票
            added = 0
            for inv in invoices:
                exists = any(i['invoice_no'] == inv['invoice_no'] for i in self.invoices)
                if not exists:
                    self.invoices.append(inv)
                    added += 1
                    
            # 记录上传文件
            self.uploaded_files.insert(0, {
                'name': os.path.basename(filepath),
                'date': datetime.now().strftime("%Y-%m-%d"),
                'invoice_count': len(invoices)
            })
            
            # 保存数据
            self.save_data()
            
            messagebox.showinfo("成功", f"成功导入 {added} 条发票数据")
            self.status_var.set(f"已导入 {added} 条数据")
            
            # 清空路径
            self.file_path_var.set("")
            
        except Exception as e:
            messagebox.showerror("错误", f"解析失败：{str(e)}")
            self.status_var.set("解析失败")
            
    def parse_excel(self, filepath):
        """解析 Excel 文件"""
        invoices = []
        
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        
        # 读取所有行
        rows = list(ws.iter_rows(values_only=True))
        
        # 查找表头
        header_idx = -1
        for i, row in enumerate(rows[:10]):
            if row and any('发票号' in str(c) for c in row if c):
                header_idx = i
                break
                
        if header_idx >= 0:
            headers = [str(c) if c else '' for c in rows[header_idx]]
            
            # 查找列索引
            def find_col(*names):
                for i, h in enumerate(headers):
                    if any(n in h for n in names):
                        return i
                return -1
                
            col_invoice = find_col('发票号')
            col_buyer = find_col('买方代码')
            col_sc = find_col('SC', 'LC')
            col_company = find_col('发货公司')
            col_week = find_col('周')
            col_product = find_col('品名')
            col_country = find_col('国家')
            col_port = find_col('目的港')
            col_customer = find_col('客户名称')
            col_consignee = find_col('收货人')
            col_spec = find_col('规格')
            col_packing = find_col('包装')
            col_qty_ctn = find_col('CTN')
            col_qty_mt = find_col('MT')
            col_price = find_col('单价')
            col_amount = find_col('金额')
            
            # 解析数据
            for row in rows[header_idx+1:]:
                if not row or len(row) <= col_invoice:
                    continue
                    
                invoice_no = str(row[col_invoice]) if row[col_invoice] else ''
                if not invoice_no.startswith('ALMH'):
                    continue
                if '交单日期' in invoice_no or '发票号' in invoice_no:
                    continue
                    
                def get_val(col):
                    if col < 0 or col >= len(row):
                        return None
                    v = row[col]
                    if v is None:
                        return None
                    return str(v).strip()
                    
                def get_num(col):
                    v = get_val(col)
                    if not v:
                        return None
                    try:
                        return float(v.replace(',', ''))
                    except:
                        return None
                        
                invoice = {
                    'invoice_no': invoice_no.replace('改为', '-').replace('此发票号锁定', '').strip(),
                    'buyer_code': get_val(col_buyer),
                    'sc_no': get_val(col_sc),
                    'company': get_val(col_company),
                    'week': get_val(col_week),
                    'product': get_val(col_product),
                    'country': get_val(col_country),
                    'port': get_val(col_port),
                    'customer': get_val(col_customer),
                    'consignee': get_val(col_consignee),
                    'spec': get_val(col_spec),
                    'packing': get_val(col_packing),
                    'qty_ctn': get_num(col_qty_ctn),
                    'qty_mt': get_num(col_qty_mt),
                    'price': get_num(col_price),
                    'amount': get_num(col_amount)
                }
                
                # 计算金额
                if not invoice['amount'] and invoice['qty_mt'] and invoice['price']:
                    invoice['amount'] = invoice['qty_mt'] * invoice['price']
                    
                invoices.append(invoice)
        else:
            # 使用固定列位置
            for row in rows[4:]:
                if not row or len(row) < 10:
                    continue
                invoice_no = str(row[9]) if row[9] else ''
                if not invoice_no.startswith('ALMH'):
                    continue
                    
                invoice = {
                    'invoice_no': invoice_no.replace('改为', '-').strip(),
                    'buyer_code': row[4] if len(row) > 4 and row[4] else None,
                    'sc_no': row[5] if len(row) > 5 and row[5] else None,
                    'company': row[6] if len(row) > 6 and row[6] else None,
                    'week': row[7] if len(row) > 7 and row[7] else None,
                    'product': row[8] if len(row) > 8 and row[8] else None,
                    'country': row[10] if len(row) > 10 and row[10] else None,
                    'port': row[11] if len(row) > 11 and row[11] else None,
                    'customer': row[12] if len(row) > 12 and row[12] else None,
                    'consignee': row[13] if len(row) > 13 and row[13] else None,
                    'spec': row[26] if len(row) > 26 and row[26] else None,
                    'packing': row[27] if len(row) > 27 and row[27] else None,
                    'qty_mt': self._parse_num(row[45]) if len(row) > 45 else None,
                    'price': self._parse_num(row[43]) if len(row) > 43 else None,
                    'amount': self._parse_num(row[46]) if len(row) > 46 else None
                }
                
                if not invoice['amount'] and invoice['qty_mt'] and invoice['price']:
                    invoice['amount'] = invoice['qty_mt'] * invoice['price']
                    
                invoices.append(invoice)
                
        wb.close()
        return invoices
        
    def _parse_num(self, val):
        """解析数字"""
        if val is None:
            return None
        if isinstance(val, (int, float)):
            return float(val)
        try:
            s = str(val).replace(',', '')
            return float(s)
        except:
            return None
            
    def update_invoices_table(self):
        """更新发票表格"""
        # 清空
        for item in self.invoice_tree.get_children():
            self.invoice_tree.delete(item)
            
        # 过滤
        search = self.search_var.get().lower()
        country = self.country_var.get()
        
        for inv in self.invoices:
            if search and search not in inv.get('invoice_no', '').lower():
                if search not in inv.get('customer', '').lower():
                    if search not in inv.get('country', '').lower():
                        continue
            if country and inv.get('country') != country:
                continue
                
            self.invoice_tree.insert('', tk.END, values=(
                inv.get('invoice_no', '-'),
                inv.get('country', '-'),
                inv.get('customer', '-'),
                inv.get('product', '-'),
                f"{inv.get('qty_mt', 0):.3f}" if inv.get('qty_mt') else '-',
                f"${inv.get('price', 0):.0f}" if inv.get('price') else '-',
                f"${inv.get('amount', 0):,.0f}" if inv.get('amount') else '-'
            ))
            
    def update_country_filter(self):
        """更新国家过滤器"""
        countries = sorted(set(inv.get('country', '') for inv in self.invoices if inv.get('country')))
        self.country_combo['values'] = [''] + countries
        
    def filter_invoices(self):
        """过滤发票"""
        self.update_invoices_table()
        
    def view_invoice(self):
        """查看发票详情"""
        selection = self.invoice_tree.selection()
        if not selection:
            messagebox.showwarning("警告", "请先选择发票")
            return
            
        item = self.invoice_tree.item(selection[0])
        invoice_no = item['values'][0]
        
        inv = next((i for i in self.invoices if i['invoice_no'] == invoice_no), None)
        if not inv:
            return
            
        # 显示详情
        detail_win = tk.Toplevel(self.root)
        detail_win.title(f"发票详情 - {invoice_no}")
        detail_win.geometry("500x600")
        
        text = scrolledtext.ScrolledText(detail_win, wrap=tk.WORD)
        text.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        content = f"""发票号：{inv.get('invoice_no', '-')}
买方代码：{inv.get('buyer_code', '-')}
SC/LC NO: {inv.get('sc_no', '-')}
客户名称：{inv.get('customer', '-')}
收货人：{inv.get('consignee', '-')}
国家：{inv.get('country', '-')}
目的港：{inv.get('port', '-')}
品名：{inv.get('product', '-')}
规格：{inv.get('spec', '-')}
包装：{inv.get('packing', '-')}
数量：{inv.get('qty_mt', '-')} MT
单价：${inv.get('price', '-')}
金额：${inv.get('amount', '-'):,.2f}
"""
        text.insert(tk.END, content)
        text.config(state=tk.DISABLED)
        
    def delete_invoice(self):
        """删除发票"""
        selection = self.invoice_tree.selection()
        if not selection:
            messagebox.showwarning("警告", "请先选择发票")
            return
            
        if messagebox.askyesno("确认", "确定要删除选中的发票吗？"):
            item = self.invoice_tree.item(selection[0])
            invoice_no = item['values'][0]
            self.invoices = [i for i in self.invoices if i['invoice_no'] != invoice_no]
            self.save_data()
            self.update_invoices_table()
            messagebox.showinfo("成功", "已删除")
            
    def go_to_generate(self):
        """跳转到生成视图"""
        self.show_view("generate")
        
    def update_invoice_list(self):
        """更新发票列表"""
        self.invoice_listbox.delete(0, tk.END)
        
        search = self.gen_search_var.get().lower()
        
        for inv in self.invoices:
            if search:
                if search not in inv.get('invoice_no', '').lower():
                    if search not in inv.get('customer', '').lower():
                        continue
            text = f"{inv.get('invoice_no')} | {inv.get('country')} | {inv.get('customer')}"
            self.invoice_listbox.insert(tk.END, text)
            
    def on_invoice_select(self, event):
        """选择发票"""
        selection = self.invoice_listbox.curselection()
        if not selection:
            return
            
        idx = selection[0]
        search = self.gen_search_var.get().lower()
        
        filtered = [inv for inv in self.invoices 
                   if not search or search in inv.get('invoice_no', '').lower() 
                   or search in inv.get('customer', '').lower()]
        
        if idx < len(filtered):
            self.selected_invoice = filtered[idx]
            self.preview_document()
            
    def preview_document(self):
        """预览文档"""
        if not self.selected_invoice:
            return
            
        inv = self.selected_invoice
        company = "LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD." if self.company_var.get() == "manhing" else "LAIWU MANHING VEGETABLES FRUITS CORPORATION"
        
        content = f"""========================================
COMMERCIAL INVOICE
========================================

{company}
{self.address_var.get()}

----------------------------------------
TO: {inv.get('customer') or inv.get('consignee') or 'TO ORDER'}
INV NO: {inv.get('invoice_no')}
DATE: {datetime.now().strftime('%b %d, %Y')}

----------------------------------------
PORT OF LOADING: {self.settings['default_port']}
DESTINATION: {inv.get('port') or '-'}

----------------------------------------
DESCRIPTION:
{inv.get('product') or 'FRESH GINGER'}
SIZE: {inv.get('spec') or '200G AND UP'}

QTY: {inv.get('qty_mt') or '-'} MTS
UNIT PRICE: USD {inv.get('price') or '-'}/MT
AMOUNT: USD {inv.get('amount') or '-':,.2f}

----------------------------------------
TOTAL: USD {inv.get('amount') or '-':,.2f}

WE HEREBY CERTIFY THAT THE MERCHANDISE IS OF CHINA ORIGIN.

========================================
"""
        self.preview_text.delete(1.0, tk.END)
        self.preview_text.insert(tk.END, content)
        
    def generate_documents(self):
        """生成文档"""
        if not self.selected_invoice:
            messagebox.showwarning("警告", "请先选择发票")
            return
            
        if not self.gen_ci_var.get() and not self.gen_pl_var.get():
            messagebox.showwarning("警告", "请至少选择一种文档类型")
            return
            
        self.preview_document()
        messagebox.showinfo("成功", "文档已生成，请查看预览")
        
    def save_as_word(self):
        """保存为 Word"""
        if not self.selected_invoice:
            messagebox.showwarning("警告", "请先生成文档")
            return
            
        if not HAS_DOCX:
            messagebox.showerror("错误", "未安装 python-docx 库，请运行：pip install python-docx")
            return
            
        filename = filedialog.asksaveasfilename(
            title="保存为 Word",
            defaultextension=".docx",
            filetypes=[("Word files", "*.docx")]
        )
        
        if filename:
            try:
                doc = Document()
                
                # 标题
                heading = doc.add_heading('COMMERCIAL INVOICE', 0)
                heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
                
                # 公司信息
                company = "LAIWU MANHING VEGETABLES FRUITS AND PROVISIONS PROCESSING CO.,LTD." if self.company_var.get() == "manhing" else "LAIWU MANHING VEGETABLES FRUITS CORPORATION"
                doc.add_paragraph(company)
                doc.add_paragraph(self.address_var.get())
                
                doc.add_paragraph()
                
                # 发票信息
                inv = self.selected_invoice
                p = doc.add_paragraph()
                p.add_run(f"INV NO: {inv.get('invoice_no')}").bold = True
                p.add_run(f"  DATE: {datetime.now().strftime('%b %d, %Y')}")
                
                doc.add_paragraph(f"TO: {inv.get('customer') or inv.get('consignee') or 'TO ORDER'}")
                
                doc.add_paragraph()
                
                # 表格
                table = doc.add_table(rows=1, cols=4)
                table.style = 'Table Grid'
                
                hdr = table.rows[0].cells
                hdr[0].text = 'DESCRIPTION'
                hdr[1].text = 'QTY (MT)'
                hdr[2].text = 'UNIT PRICE'
                hdr[3].text = 'AMOUNT'
                
                row = table.add_row().cells
                row[0].text = f"{inv.get('product') or 'FRESH GINGER'}\nSIZE: {inv.get('spec') or '-'}"
                row[1].text = str(inv.get('qty_mt') or '-')
                row[2].text = f"USD {inv.get('price') or '-'}/MT"
                row[3].text = f"USD {inv.get('amount') or '-':,.2f}"
                
                doc.save(filename)
                messagebox.showinfo("成功", f"文档已保存：{filename}")
                
            except Exception as e:
                messagebox.showerror("错误", f"保存失败：{str(e)}")
                
    def save_as_text(self):
        """保存为文本"""
        if not self.selected_invoice:
            messagebox.showwarning("警告", "请先生成文档")
            return
            
        filename = filedialog.asksaveasfilename(
            title="保存为文本",
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt")]
        )
        
        if filename:
            try:
                content = self.preview_text.get(1.0, tk.END)
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(content)
                messagebox.showinfo("成功", f"文档已保存：{filename}")
            except Exception as e:
                messagebox.showerror("错误", f"保存失败：{str(e)}")
                
    def export_data(self):
        """导出数据"""
        if not self.invoices:
            messagebox.showwarning("警告", "没有可导出的数据")
            return
            
        if not HAS_OPENPYXL:
            messagebox.showerror("错误", "未安装 openpyxl 库")
            return
            
        filename = filedialog.asksaveasfilename(
            title="导出数据",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")]
        )
        
        if filename:
            try:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "发票数据"
                
                # 表头
                headers = ['发票号', '买方代码', 'SC/LC NO', '客户名称', '收货人', 
                          '国家', '目的港', '品名', '规格', '包装', 
                          '数量_CT N', '数量_MT', '单价', '金额']
                ws.append(headers)
                
                # 数据
                for inv in self.invoices:
                    ws.append([
                        inv.get('invoice_no', ''),
                        inv.get('buyer_code', ''),
                        inv.get('sc_no', ''),
                        inv.get('customer', ''),
                        inv.get('consignee', ''),
                        inv.get('country', ''),
                        inv.get('port', ''),
                        inv.get('product', ''),
                        inv.get('spec', ''),
                        inv.get('packing', ''),
                        inv.get('qty_ctn', ''),
                        inv.get('qty_mt', ''),
                        inv.get('price', ''),
                        inv.get('amount', '')
                    ])
                
                wb.save(filename)
                messagebox.showinfo("成功", f"数据已导出：{filename}")
                
            except Exception as e:
                messagebox.showerror("错误", f"导出失败：{str(e)}")
                
    def save_settings(self):
        """保存设置"""
        self.settings['default_exporter'] = self.exporter_var.get()
        self.settings['default_address'] = self.address_setting_var.get()
        self.settings['default_port'] = self.port_var.get()
        
        self.save_data()
        messagebox.showinfo("成功", "设置已保存")
        
    def backup_data(self):
        """备份数据"""
        filename = filedialog.asksaveasfilename(
            title="备份数据",
            defaultextension=".json",
            filetypes=[("JSON files", "*.json")]
        )
        
        if filename:
            try:
                backup = {
                    'invoices': self.invoices,
                    'settings': self.settings,
                    'uploaded_files': self.uploaded_files,
                    'date': datetime.now().isoformat()
                }
                with open(filename, 'w', encoding='utf-8') as f:
                    json.dump(backup, f, ensure_ascii=False, indent=2)
                messagebox.showinfo("成功", f"数据已备份：{filename}")
            except Exception as e:
                messagebox.showerror("错误", f"备份失败：{str(e)}")
                
    def import_data(self):
        """导入数据"""
        filename = filedialog.askopenfilename(
            title="导入数据",
            filetypes=[("JSON files", "*.json")]
        )
        
        if filename:
            try:
                with open(filename, 'r', encoding='utf-8') as f:
                    backup = json.load(f)
                    
                if 'invoices' in backup:
                    self.invoices = backup['invoices']
                if 'settings' in backup:
                    self.settings.update(backup['settings'])
                    self.exporter_var.set(self.settings['default_exporter'])
                    self.address_setting_var.set(self.settings['default_address'])
                    self.port_var.set(self.settings['default_port'])
                if 'uploaded_files' in backup:
                    self.uploaded_files = backup['uploaded_files']
                    
                self.save_data()
                messagebox.showinfo("成功", "数据已导入")
                
            except Exception as e:
                messagebox.showerror("错误", f"导入失败：{str(e)}")
                
    def clear_data(self):
        """清空数据"""
        if messagebox.askyesno("确认", "确定要清空所有数据吗？此操作不可恢复！"):
            self.invoices = []
            self.uploaded_files = []
            self.save_data()
            self.update_dashboard()
            messagebox.showinfo("成功", "数据已清空")
            
    def load_data(self):
        """加载数据"""
        try:
            if self.data_file.exists():
                with open(self.data_file, 'r', encoding='utf-8') as f:
                    self.invoices = json.load(f)
                    
            if self.settings_file.exists():
                with open(self.settings_file, 'r', encoding='utf-8') as f:
                    self.settings = json.load(f)
                    
            print(f"已加载 {len(self.invoices)} 条发票数据")
            
        except Exception as e:
            print(f"加载数据失败：{e}")
            
    def save_data(self):
        """保存数据"""
        try:
            with open(self.data_file, 'w', encoding='utf-8') as f:
                json.dump(self.invoices, f, ensure_ascii=False, indent=2)
                
            with open(self.settings_file, 'w', encoding='utf-8') as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=2)
                
        except Exception as e:
            print(f"保存数据失败：{e}")


def main():
    """主函数"""
    root = tk.Tk()
    app = InvoiceGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
