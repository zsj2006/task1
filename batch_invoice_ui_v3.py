import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import pdfplumber
import re
import os
import pandas as pd
from threading import Thread
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


class BatchInvoiceExtractorUI:
    def __init__(self, root):
        self.root = root
        self.root.title("批量发票信息提取工具 - 赵思杰")
        self.root.geometry("1400x800")

        # 设置样式
        style = ttk.Style()
        style.theme_use('clam')

        # 主框架
        main_frame = ttk.Frame(root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 配置网格权重
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(3, weight=1)

        # 标题
        title_label = ttk.Label(main_frame, text="批量发票信息提取工具",
                               font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, pady=10)

        # 作者标签
        author_label = ttk.Label(main_frame, text="作者：赵思杰",
                                font=('Arial', 12), foreground='blue')
        author_label.grid(row=0, column=1, pady=10, padx=20)

        # 文件夹选择框架
        folder_frame = ttk.Frame(main_frame)
        folder_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=10)
        folder_frame.columnconfigure(1, weight=1)

        # 文件夹路径显示
        self.folder_path = tk.StringVar(value="批量发票")
        folder_entry = ttk.Entry(folder_frame, textvariable=self.folder_path,
                                font=('Arial', 10))
        folder_entry.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), padx=(0, 10))

        # 选择文件夹按钮
        select_btn = ttk.Button(folder_frame, text="选择发票文件夹",
                               command=self.select_folder, width=15)
        select_btn.grid(row=0, column=2)

        # 批量提取按钮
        extract_btn = ttk.Button(folder_frame, text="批量提取",
                                command=self.start_batch_extract, width=15)
        extract_btn.grid(row=0, column=3, padx=(10, 0))

        # 合并显示按钮
        merge_btn = ttk.Button(folder_frame, text="合并显示对比",
                              command=self.merge_and_compare, width=15)
        merge_btn.grid(row=0, column=4, padx=(10, 0))

        # 导出Excel按钮
        export_btn = ttk.Button(folder_frame, text="导出Excel",
                               command=self.export_excel, width=15)
        export_btn.grid(row=0, column=5, padx=(10, 0))

        # 打开Excel按钮
        open_btn = ttk.Button(folder_frame, text="打开原Excel",
                             command=self.open_excel_file, width=15)
        open_btn.grid(row=0, column=6, padx=(10, 0))

        # 显示模式切换
        self.display_mode = tk.StringVar(value="extract")
        mode_frame = ttk.Frame(folder_frame)
        mode_frame.grid(row=0, column=7, padx=(20, 0))

        ttk.Label(mode_frame, text="显示模式:").grid(row=0, column=0, padx=5)
        ttk.Radiobutton(mode_frame, text="仅提取", variable=self.display_mode,
                       value="extract", command=self.switch_display_mode).grid(row=0, column=1)
        ttk.Radiobutton(mode_frame, text="合并对比", variable=self.display_mode,
                       value="merge", command=self.switch_display_mode).grid(row=0, column=2)

        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="提取结果 - 赵思杰", padding="10")
        result_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)

        # 创建Treeview表格 - 合并模式列更多
        columns_merge = ('文件名', '数据来源', '发票类型', '发票号码', '日期',
                        '购买方', '销售方', '金额', '价税合计', '状态')

        columns_extract = ('文件名', '发票类型', '发票号码', '日期',
                          '购买方', '销售方', '金额', '价税合计')

        self.tree = ttk.Treeview(result_frame, columns=columns_extract,
                                show='headings', height=15)

        # 设置列标题和宽度 - 提取模式
        self.tree.heading('文件名', text='文件名')
        self.tree.heading('发票类型', text='发票类型')
        self.tree.heading('发票号码', text='发票号码')
        self.tree.heading('日期', text='日期')
        self.tree.heading('购买方', text='购买方')
        self.tree.heading('销售方', text='销售方')
        self.tree.heading('金额', text='金额')
        self.tree.heading('价税合计', text='价税合计')

        self.tree.column('文件名', width=220, anchor='w')
        self.tree.column('发票类型', width=100, anchor='w')
        self.tree.column('发票号码', width=140, anchor='w')
        self.tree.column('日期', width=100, anchor='w')
        self.tree.column('购买方', width=200, anchor='w')
        self.tree.column('销售方', width=200, anchor='w')
        self.tree.column('金额', width=80, anchor='e')
        self.tree.column('价税合计', width=80, anchor='e')

        # 添加滚动条
        vsb = ttk.Scrollbar(result_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(result_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        vsb.grid(row=0, column=1, sticky=(tk.N, tk.S))
        hsb.grid(row=1, column=0, sticky=(tk.W, tk.E))

        # 操作按钮框架
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=10)

        # 清空按钮
        clear_btn = ttk.Button(button_frame, text="清空结果",
                              command=self.clear_result, width=12)
        clear_btn.grid(row=0, column=0, padx=5)

        # 统计信息
        self.stats_var = tk.StringVar(value="共 0 张发票")
        stats_label = ttk.Label(button_frame, textvariable=self.stats_var,
                               font=('Arial', 10))
        stats_label.grid(row=0, column=1, padx=20)

        # 对比统计
        self.compare_stats_var = tk.StringVar(value="")
        compare_label = ttk.Label(button_frame, textvariable=self.compare_stats_var,
                                 font=('Arial', 10), foreground='blue')
        compare_label.grid(row=0, column=2, padx=20)

        # 状态栏
        self.status_var = tk.StringVar(value="就绪 - 赵思杰制作")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var,
                              relief=tk.SUNKEN, anchor=tk.W)
        status_bar.grid(row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(10, 0))

        # 进度条
        self.progress = ttk.Progressbar(main_frame, mode='determinate', length=400)
        self.progress.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(5, 0))

        self.invoice_list = []
        self.excel_data = None
        self.merged_data = []

    def switch_display_mode(self):
        """切换显示模式"""
        mode = self.display_mode.get()
        if mode == "merge":
            # 切换到合并模式
            self.tree.column('文件名', width=200, anchor='w')
            self.merged_data = []
            if self.invoice_list and self.excel_data is not None:
                self.merge_and_compare()
        else:
            # 切换到提取模式
            self.tree.column('文件名', width=220, anchor='w')
            # 恢复显示提取数据
            self.refresh_extract_display()

    def refresh_extract_display(self):
        """刷新提取数据显示"""
        self.tree.delete(*self.tree.get_children())
        for info in self.invoice_list:
            values = (
                info.get('文件名', ''),
                info.get('发票类型', ''),
                info.get('发票号码', ''),
                info.get('开票日期', ''),
                info.get('购买方', ''),
                info.get('销售方', ''),
                f"{info.get('金额', 0):.2f}" if info.get('金额') else '',
                f"{info.get('价税合计', 0):.2f}" if info.get('价税合计') else ''
            )
            self.tree.insert('', 'end', values=values)

    def select_folder(self):
        """选择文件夹"""
        folder_path = filedialog.askdirectory(title="选择包含发票的文件夹")
        if folder_path:
            self.folder_path.set(folder_path)
            # 统计PDF文件数量
            pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]
            excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]
            self.status_var.set(f"已选择: {os.path.basename(folder_path)} - {len(pdf_files)}个PDF, {len(excel_files)}个Excel")

    def extract_invoice_info(self, pdf_path):
        """提取单张发票信息"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                page = pdf.pages[0]
                text = page.extract_text()

                if not text:
                    return None

                info = {}
                info['数据来源'] = 'PDF提取'

                # 发票类型
                invoice_type = re.search(r'(电子发票|增值税专用发票|增值税普通发票)', text)
                if invoice_type:
                    info['发票类型'] = invoice_type.group(1)
                else:
                    info['发票类型'] = '未知'

                # 发票代码
                invoice_code_match = re.search(r'发票代码[：:]\s*(\d+)', text)
                if invoice_code_match:
                    info['发票代码'] = invoice_code_match.group(1)

                # 发票号码
                invoice_no_match = re.search(r'发票号码[：:]\s*(\d+)', text)
                if invoice_no_match:
                    info['发票号码'] = invoice_no_match.group(1)

                # 开票日期
                date_match = re.search(r'开票日期[：:]\s*(\d{4}年\d{1,2}月\d{1,2}日)', text)
                if date_match:
                    info['开票日期'] = date_match.group(1)
                else:
                    date_match = re.search(r'(\d{4}-\d{2}-\d{2})', text)
                    if date_match:
                        info['开票日期'] = date_match.group(1)

                # 购买方信息
                buyer_seller_line = re.search(
                    r'购\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)\s+销\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)',
                    text
                )
                if buyer_seller_line:
                    info['购买方'] = buyer_seller_line.group(1).strip()
                    info['销售方'] = buyer_seller_line.group(2).strip()

                # 税号
                tax_line = re.search(
                    r'信\s*统一社会信用代码/纳税人识别号[：:]\s*([A-Z0-9]+)\s+信\s*统一社会信用代码/纳税人识别号[：:]\s*([A-Z0-9]+)',
                    text
                )
                if tax_line:
                    info['购买方税号'] = tax_line.group(1)
                    info['销售方税号'] = tax_line.group(2)

                # 项目名称
                item_line = re.search(r'\*(\w+)\*([^\d]+)(.+)', text)
                if item_line:
                    info['项目类别'] = item_line.group(1)
                    info['项目名称'] = item_line.group(2).strip()

                # 金额和税额
                amount_match = re.search(r'合\s*计\s*[￥¥]?([\d,]+\.?\d*)\s*[￥¥]?([\d,]+\.?\d*)', text)
                if amount_match:
                    info['金额'] = float(amount_match.group(1).replace(',', ''))
                    info['税额'] = float(amount_match.group(2).replace(',', ''))

                # 价税合计（小写）
                total_match = re.search(r'（小写）[（:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
                if total_match:
                    info['价税合计'] = float(total_match.group(1).replace(',', ''))
                else:
                    total_match = re.search(r'\(小写\)[）:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
                    if total_match:
                        info['价税合计'] = float(total_match.group(1).replace(',', ''))

                # 价税合计（大写）
                total_big_match = re.search(
                    r'价税合计.*?大写[）:]?\s*([壹贰叁肆伍陆柒捌玖拾佰仟万亿元零角分圆整]+)',
                    text, re.DOTALL
                )
                if total_big_match:
                    info['价税合计(大写)'] = total_big_match.group(1)

                return info

        except Exception as e:
            return None

    def start_batch_extract(self):
        """启动批量提取"""
        folder_path = self.folder_path.get()

        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        if not os.path.exists(folder_path):
            messagebox.showerror("错误", "文件夹不存在！")
            return

        thread = Thread(target=self.batch_extract, args=(folder_path,))
        thread.daemon = True
        thread.start()

    def batch_extract(self, folder_path):
        """批量提取发票信息"""
        pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]

        if not pdf_files:
            self.root.after(0, lambda: messagebox.showinfo("提示", "文件夹中没有PDF文件！"))
            return

        self.invoice_list = []
        total = len(pdf_files)

        self.root.after(0, lambda: self.tree.delete(*self.tree.get_children()))
        self.root.after(0, lambda: self.progress.config(maximum=total))
        self.root.after(0, lambda: self.progress.config(value=0))

        for i, pdf_file in enumerate(pdf_files):
            pdf_path = os.path.join(folder_path, pdf_file)
            self.root.after(0, lambda p=pdf_path: self.status_var.set(f"正在处理: {os.path.basename(p)}"))

            info = self.extract_invoice_info(pdf_path)

            if info:
                info['文件名'] = pdf_file
                self.invoice_list.append(info)

                values = (
                    pdf_file,
                    info.get('发票类型', ''),
                    info.get('发票号码', ''),
                    info.get('开票日期', ''),
                    info.get('购买方', ''),
                    info.get('销售方', ''),
                    f"{info.get('金额', 0):.2f}" if info.get('金额') else '',
                    f"{info.get('价税合计', 0):.2f}" if info.get('价税合计') else ''
                )
                self.root.after(0, lambda v=values: self.tree.insert('', 'end', values=v))

            progress_value = i + 1
            self.root.after(0, lambda v=progress_value: self.progress.config(value=v))

        self.root.after(0, lambda: self.status_var.set(f"提取完成！成功 {len(self.invoice_list)}/{total} 张"))
        self.root.after(0, lambda: self.stats_var.set(f"共 {len(self.invoice_list)} 张发票"))

    def merge_and_compare(self):
        """合并显示对比"""
        folder_path = self.folder_path.get()

        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        if not self.invoice_list:
            messagebox.showwarning("警告", "请先提取发票信息！")
            return

        # 查找Excel文件
        excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]

        if not excel_files:
            messagebox.showwarning("警告", "文件夹中没有找到Excel文件！")
            return

        excel_path = os.path.join(folder_path, excel_files[0])

        try:
            # 读取Excel数据
            self.excel_data = pd.read_excel(excel_path)
            self.status_var.set(f"已读取Excel: {excel_files[0]}")

            # 切换到合并显示模式
            self.display_mode.set("merge")

            # 清空表格
            self.tree.delete(*self.tree.get_children())

            self.merged_data = []
            match_count = 0
            mismatch_count = 0

            # 遍历提取的数据
            for pdf_info in self.invoice_list:
                invoice_no = pdf_info.get('发票号码', '')
                pdf_amount = pdf_info.get('金额', 0)

                # 在Excel中查找匹配项
                match_rows = self.excel_data[self.excel_data.iloc[:, 2].astype(str) == str(invoice_no)]

                # 添加PDF提取数据
                pdf_info_copy = pdf_info.copy()
                pdf_info_copy['数据来源'] = 'PDF提取'
                pdf_info_copy['状态'] = '待对比'

                values_pdf = (
                    pdf_info.get('文件名', ''),
                    'PDF提取',
                    pdf_info.get('发票类型', ''),
                    pdf_info.get('发票号码', ''),
                    pdf_info.get('开票日期', ''),
                    pdf_info.get('购买方', ''),
                    pdf_info.get('销售方', ''),
                    f"{pdf_info.get('金额', 0):.2f}" if pdf_info.get('金额') else '',
                    f"{pdf_info.get('价税合计', 0):.2f}" if pdf_info.get('价税合计') else '',
                    '待对比'
                )
                self.tree.insert('', 'end', values=values_pdf, tags=('pdf',))
                self.merged_data.append(pdf_info_copy)

                if len(match_rows) > 0:
                    # 找到匹配，添加Excel数据
                    row = match_rows.iloc[0]
                    excel_info = {
                        '文件名': str(row.iloc[0]),
                        '数据来源': '原Excel',
                        '发票类型': str(row.iloc[1]),
                        '发票号码': str(row.iloc[2]),
                        '开票日期': str(row.iloc[3]),
                        '购买方': str(row.iloc[4]),
                        '购买方税号': str(row.iloc[5]),
                        '销售方': str(row.iloc[6]),
                        '销售方税号': str(row.iloc[7]),
                        '项目类别': str(row.iloc[8]),
                        '项目名称': str(row.iloc[9]),
                        '金额': float(row.iloc[11]) if len(row) > 11 else 0,
                        '税额': float(row.iloc[12]) if len(row) > 12 else 0,
                        '价税合计': float(row.iloc[13]) if len(row) > 13 else 0
                    }

                    excel_amount = excel_info.get('金额', 0)

                    # 对比金额
                    if abs(excel_amount - pdf_amount) < 0.01:
                        status = '✓一致'
                        match_count += 1
                    else:
                        status = f'✗差异{abs(excel_amount - pdf_amount):.2f}'
                        mismatch_count += 1

                    excel_info['状态'] = status

                    values_excel = (
                        excel_info.get('文件名', ''),
                        '原Excel',
                        excel_info.get('发票类型', ''),
                        excel_info.get('发票号码', ''),
                        excel_info.get('开票日期', ''),
                        excel_info.get('购买方', ''),
                        excel_info.get('销售方', ''),
                        f"{excel_info.get('金额', 0):.2f}",
                        f"{excel_info.get('价税合计', 0):.2f}",
                        status
                    )
                    self.tree.insert('', 'end', values=values_excel, tags=('excel', 'match' if '一致' in status else 'mismatch'))
                    self.merged_data.append(excel_info)
                else:
                    status = '✗未找到'
                    mismatch_count += 1

            # 设置标签颜色
            self.tree.tag_configure('pdf', background='#E8F4F8')
            self.tree.tag_configure('excel', background='#FFF4E6')
            self.tree.tag_configure('match', foreground='green')
            self.tree.tag_configure('mismatch', foreground='red')

            self.compare_stats_var.set(f"对比: {match_count}一致, {mismatch_count}不一致")
            self.stats_var.set(f"共 {len(self.merged_data)} 条记录")

            messagebox.showinfo("对比完成", f"合并显示完成！\n一致: {match_count} 张\n不一致: {mismatch_count} 张")

        except Exception as e:
            messagebox.showerror("错误", f"读取Excel失败：{str(e)}")

    def export_excel(self):
        """导出到Excel"""
        if not self.invoice_list:
            messagebox.showinfo("提示", "没有可导出的数据！")
            return

        file_path = filedialog.asksaveasfilename(
            title="保存Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                # 确定导出哪些数据
                if self.display_mode.get() == "merge" and self.merged_data:
                    export_data = self.merged_data
                else:
                    export_data = self.invoice_list

                df = pd.DataFrame(export_data)

                columns_order = ['数据来源', '文件名', '发票类型', '发票代码', '发票号码', '开票日期',
                               '购买方', '购买方税号', '销售方', '销售方税号',
                               '项目类别', '项目名称', '金额', '税额', '价税合计', '价税合计(大写)',
                               '状态']

                columns_order = [col for col in columns_order if col in df.columns]
                df = df[columns_order]

                df.to_excel(file_path, index=False, engine='openpyxl')

                wb = load_workbook(file_path)
                ws = wb.active

                ws.insert_rows(1)
                ws['A1'] = '发票信息对比表 - 赵思杰'
                ws['A1'].font = Font(size=18, bold=True, color='1F4E78')
                ws.merge_cells('A1:Q1')
                ws['A1'].alignment = Alignment(horizontal='center', vertical='center')

                ws.insert_rows(2)
                ws['A2'] = f'制表日期: {pd.Timestamp.now().strftime("%Y年%m月%d日")}'
                ws['A2'].font = Font(size=11, color='666666')
                ws.merge_cells('A2:Q2')

                ws.insert_rows(3)
                ws['A3'] = '作者: 赵思杰'
                ws['A3'].font = Font(size=11, color='0070C0')
                ws.merge_cells('A3:Q3')

                # 表头样式
                header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                thin_border = Border(
                    left=Side(style='thin'),
                    right=Side(style='thin'),
                    top=Side(style='thin'),
                    bottom=Side(style='thin')
                )

                for cell in ws[4]:
                    cell.font = Font(bold=True, color='FFFFFF', size=11)
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = thin_border

                # 数据行样式
                for row in ws.iter_rows(min_row=5, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        cell.border = thin_border
                        cell.alignment = Alignment(vertical='center')

                # 设置列宽
                column_widths = {
                    'A': 12, 'B': 35, 'C': 12, 'D': 18, 'E': 18,
                    'F': 15, 'G': 25, 'H': 25, 'I': 25, 'J': 25,
                    'K': 12, 'L': 20, 'M': 12, 'N': 12, 'O': 12, 'P': 25, 'Q': 12
                }

                for col, width in column_widths.items():
                    ws.column_dimensions[col].width = width

                wb.save(file_path)

                messagebox.showinfo("成功", f"数据已导出：\n{file_path}\n\n作者：赵思杰")
                self.status_var.set(f"已导出: {os.path.basename(file_path)}")

            except Exception as e:
                messagebox.showerror("错误", f"导出失败：{str(e)}")

    def open_excel_file(self):
        """打开Excel文件"""
        folder_path = self.folder_path.get()

        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]

        if not excel_files:
            messagebox.showwarning("警告", "文件夹中没有找到Excel文件！")
            return

        excel_path = os.path.join(folder_path, excel_files[0])

        try:
            os.startfile(excel_path)
            self.status_var.set(f"已打开: {excel_files[0]}")
        except Exception as e:
            messagebox.showerror("错误", f"打开Excel失败：{str(e)}")

    def clear_result(self):
        """清空结果"""
        self.tree.delete(*self.tree.get_children())
        self.invoice_list = []
        self.merged_data = []
        self.excel_data = None
        self.progress.config(value=0)
        self.stats_var.set("共 0 张发票")
        self.compare_stats_var.set("")
        self.status_var.set("已清空")


def main():
    root = tk.Tk()
    app = BatchInvoiceExtractorUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
