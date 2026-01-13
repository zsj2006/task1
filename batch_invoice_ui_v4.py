import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pdfplumber
import re
import os
import pandas as pd
import subprocess
from threading import Thread
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment


class BatchInvoiceExtractorUI:
    def __init__(self, root):
        self.root = root
        self.root.title("批量发票信息提取工具 - 赵思杰")
        self.root.geometry("1400x800")

        style = ttk.Style()
        style.theme_use('clam')

        main_frame = ttk.Frame(root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(3, weight=1)

        # 标题
        title_label = ttk.Label(main_frame, text="批量发票信息提取工具 - 赵思杰",
                               font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, columnspan=2, pady=10)

        # 文件夹选择框架
        folder_frame = ttk.Frame(main_frame)
        folder_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=10)
        folder_frame.columnconfigure(1, weight=1)

        self.folder_path = tk.StringVar(value="批量发票")
        self.compare_excel_path = tk.StringVar(value="")  # 对比用的Excel文件路径
        folder_entry = ttk.Entry(folder_frame, textvariable=self.folder_path, font=('Arial', 10))
        folder_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5))

        ttk.Button(folder_frame, text="选择文件夹", command=self.select_folder, width=12).grid(row=0, column=1)
        ttk.Button(folder_frame, text="批量提取", command=self.start_batch_extract, width=12).grid(row=0, column=2, padx=(5, 0))

        # 第二行按钮
        ttk.Label(folder_frame, text="对比Excel:").grid(row=1, column=0, sticky='w', pady=(5, 0))
        compare_entry = ttk.Entry(folder_frame, textvariable=self.compare_excel_path, font=('Arial', 9))
        compare_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=(5, 0), padx=(0, 5))

        ttk.Button(folder_frame, text="选择对比Excel", command=self.select_compare_excel, width=14).grid(row=1, column=2, pady=(5, 0))
        ttk.Button(folder_frame, text="合并对比", command=self.merge_and_compare, width=12).grid(row=1, column=3, padx=(5, 0))
        ttk.Button(folder_frame, text="保存为新原Excel", command=self.save_as_new_excel, width=14).grid(row=1, column=4, padx=(5, 0))
        ttk.Button(folder_frame, text="并排打开PDF", command=self.open_pdf_side_by_side, width=12).grid(row=1, column=6, padx=(5, 0))
        ttk.Button(folder_frame, text="导出对比Excel", command=self.export_merged_excel, width=14).grid(row=1, column=5, padx=(5, 0))
        ttk.Button(folder_frame, text="导出合并Excel", command=self.export_combined_excel, width=14).grid(row=0, column=3, padx=(5, 0))
        ttk.Button(folder_frame, text="打开Excel", command=self.open_excel_file, width=12).grid(row=0, column=4, padx=(5, 0))

        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="合并对比结果 - 原Excel vs PDF提取", padding="10")
        result_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)

        # 创建Treeview表格 - 并排对比格式
        columns = ('序号', '原Excel文件名', '原发票号码', '原日期', '原购买方', '原销售方', '原金额',
                  '对比状态', 'PDF文件名', 'PDF发票号码', 'PDF日期', 'PDF购买方', 'PDF销售方', 'PDF金额',
                  '金额差异')

        self.tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=15)

        # 设置列标题
        self.tree.heading('序号', text='序号')
        self.tree.heading('原Excel文件名', text='原Excel文件名')
        self.tree.heading('原发票号码', text='原发票号码')
        self.tree.heading('原日期', text='原日期')
        self.tree.heading('原购买方', text='原购买方')
        self.tree.heading('原销售方', text='原销售方')
        self.tree.heading('原金额', text='原金额')
        self.tree.heading('对比状态', text='对比状态')
        self.tree.heading('PDF文件名', text='PDF文件名')
        self.tree.heading('PDF发票号码', text='PDF发票号码')
        self.tree.heading('PDF日期', text='PDF日期')
        self.tree.heading('PDF购买方', text='PDF购买方')
        self.tree.heading('PDF销售方', text='PDF销售方')
        self.tree.heading('PDF金额', text='PDF金额')
        self.tree.heading('金额差异', text='金额差异')

        # 设置列宽
        self.tree.column('序号', width=40, anchor='center')
        self.tree.column('原Excel文件名', width=200, anchor='w')
        self.tree.column('原发票号码', width=130, anchor='w')
        self.tree.column('原日期', width=100, anchor='w')
        self.tree.column('原购买方', width=180, anchor='w')
        self.tree.column('原销售方', width=180, anchor='w')
        self.tree.column('原金额', width=80, anchor='e')
        self.tree.column('对比状态', width=100, anchor='center')
        self.tree.column('PDF文件名', width=200, anchor='w')
        self.tree.column('PDF发票号码', width=130, anchor='w')
        self.tree.column('PDF日期', width=100, anchor='w')
        self.tree.column('PDF购买方', width=180, anchor='w')
        self.tree.column('PDF销售方', width=180, anchor='w')
        self.tree.column('PDF金额', width=80, anchor='e')
        self.tree.column('金额差异', width=80, anchor='e')

        # 滚动条
        vsb = ttk.Scrollbar(result_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(result_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        vsb.grid(row=0, column=1, sticky=(tk.N, tk.S))
        hsb.grid(row=1, column=0, sticky=(tk.W, tk.E))

        # 操作按钮框架
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, columnspan=2, pady=10)

        ttk.Button(button_frame, text="清空结果", command=self.clear_result, width=12).grid(row=0, column=0, padx=5)

        self.stats_var = tk.StringVar(value="共 0 条记录")
        ttk.Label(button_frame, textvariable=self.stats_var, font=('Arial', 10)).grid(row=0, column=1, padx=20)

        self.compare_stats_var = tk.StringVar(value="")
        ttk.Label(button_frame, textvariable=self.compare_stats_var, font=('Arial', 10, 'bold'),
                 foreground='blue').grid(row=0, column=2, padx=20)

        # 状态栏
        self.status_var = tk.StringVar(value="就绪 - 赵思杰制作")
        ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W).grid(
            row=4, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(10, 0))

        # 进度条
        self.progress = ttk.Progressbar(main_frame, mode='determinate', length=400)
        self.progress.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(5, 0))

        self.invoice_list = []
        self.excel_data = None
        self.merged_data = []

    def select_folder(self):
        # 获取当前工作目录（task1）
        initial_dir = os.getcwd()
        if not initial_dir:
            initial_dir = "."

        folder_path = filedialog.askdirectory(
            title="选择包含发票的文件夹",
            initialdir=initial_dir
        )
        if folder_path:
            self.folder_path.set(folder_path)
            pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]
            excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]
            self.status_var.set(f"已选择: {os.path.basename(folder_path)} - {len(pdf_files)}个PDF, {len(excel_files)}个Excel")

            # 如果文件夹中有Excel文件，自动设置为对比Excel
            if excel_files and not self.compare_excel_path.get():
                self.compare_excel_path.set(os.path.join(folder_path, excel_files[0]))
                self.status_var.set(f"已选择: {os.path.basename(folder_path)} - {len(pdf_files)}个PDF, 自动设置对比Excel: {excel_files[0]}")

    def select_compare_excel(self):
        """选择对比用的Excel文件"""
        # 获取当前工作目录（task1）
        initial_dir = os.getcwd()
        if not initial_dir:
            initial_dir = "."

        file_path = filedialog.askopenfilename(
            title="选择对比用的Excel文件",
            initialdir=initial_dir,
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if file_path:
            self.compare_excel_path.set(file_path)
            self.status_var.set(f"已选择对比Excel: {os.path.basename(file_path)}")

    def save_as_new_excel(self):
        """将PDF提取的数据保存为新Excel（可作为下次对比的原数据）"""
        if not self.invoice_list:
            messagebox.showwarning("警告", "请先提取发票信息！")
            return

        file_path = filedialog.asksaveasfilename(
            title="保存为新原Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                # 创建PDF提取数据的DataFrame
                pdf_data = []
                for info in self.invoice_list:
                    pdf_data.append({
                        '文件名': info.get('文件名', ''),
                        '发票类型': info.get('发票类型', ''),
                        '发票代码': info.get('发票代码', ''),
                        '发票号码': info.get('发票号码', ''),
                        '开票日期': info.get('开票日期', ''),
                        '购买方': info.get('购买方', ''),
                        '购买方税号': info.get('购买方税号', ''),
                        '销售方': info.get('销售方', ''),
                        '销售方税号': info.get('销售方税号', ''),
                        '项目类别': info.get('项目类别', ''),
                        '项目名称': info.get('项目名称', ''),
                        '金额': info.get('金额', 0),
                        '税额': info.get('税额', 0),
                        '价税合计': info.get('价税合计', 0),
                        '价税合计(大写)': info.get('价税合计(大写)', '')
                    })

                df = pd.DataFrame(pdf_data)
                df.to_excel(file_path, index=False, engine='openpyxl')

                # 美化Excel
                wb = load_workbook(file_path)
                ws = wb.active

                # 插入标题
                ws.insert_rows(1)
                ws['A1'] = 'PDF发票提取数据 - 可作为对比原数据 - 赵思杰'
                ws['A1'].font = Font(size=18, bold=True, color='1F4E78')
                ws['A1'].alignment = Alignment(horizontal='center', vertical='center')

                merge_end = get_column_letter(ws.max_column)
                ws.merge_cells(f'A1:{merge_end}1')

                # 插入日期和作者
                ws.insert_rows(2)
                ws['A2'] = f'制表日期: {pd.Timestamp.now().strftime("%Y年%m月%d日 %H:%M")}  |  作者: 赵思杰  |  数据来源: PDF提取'
                ws['A2'].font = Font(size=11, color='0070C0', bold=True)
                ws.merge_cells(f'A2:{merge_end}2')

                # 表头样式
                header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                thin_border = Border(
                    left=Side(style='thin', color='D0D0D0'),
                    right=Side(style='thin', color='D0D0D0'),
                    top=Side(style='thin', color='D0D0D0'),
                    bottom=Side(style='thin', color='D0D0D0')
                )

                for cell in ws[3]:
                    cell.font = Font(bold=True, color='FFFFFF', size=10)
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = thin_border

                # 数据行样式
                for row in ws.iter_rows(min_row=4, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                    for cell in row:
                        cell.border = thin_border
                        cell.alignment = Alignment(vertical='center')

                # 设置列宽
                for col in range(1, ws.max_column + 1):
                    col_letter = get_column_letter(col)
                    ws.column_dimensions[col_letter].width = 15

                ws.freeze_panes = 'A4'
                wb.save(file_path)

                messagebox.showinfo("保存成功",
                                  f"新原Excel已保存：\n{file_path}\n\n"
                                  f"作者：赵思杰\n\n"
                                  f"此文件可用于：\n"
                                  f"1. 作为对比的原数据\n"
                                  f"2. 下次提取PDF时与此文件对比")

                # 自动设置为对比Excel
                self.compare_excel_path.set(file_path)
                self.status_var.set(f"已保存并设置为对比Excel: {os.path.basename(file_path)} - 赵思杰")

            except Exception as e:
                messagebox.showerror("错误", f"保存失败：{str(e)}")

    def extract_invoice_info(self, pdf_path):
        try:
            with pdfplumber.open(pdf_path) as pdf:
                page = pdf.pages[0]
                text = page.extract_text()

                if not text:
                    return None

                info = {}

                invoice_type = re.search(r'(电子发票|增值税专用发票|增值税普通发票)', text)
                info['发票类型'] = invoice_type.group(1) if invoice_type else '未知'

                invoice_no_match = re.search(r'发票号码[：:]\s*(\d+)', text)
                info['发票号码'] = invoice_no_match.group(1) if invoice_no_match else ''

                date_match = re.search(r'开票日期[：:]\s*(\d{4}年\d{1,2}月\d{1,2}日)', text)
                info['开票日期'] = date_match.group(1) if date_match else ''

                buyer_seller_line = re.search(
                    r'购\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)\s+销\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)', text
                )
                if buyer_seller_line:
                    info['购买方'] = buyer_seller_line.group(1).strip()
                    info['销售方'] = buyer_seller_line.group(2).strip()

                amount_match = re.search(r'合\s*计\s*[￥¥]?([\d,]+\.?\d*)\s*[￥¥]?([\d,]+\.?\d*)', text)
                if amount_match:
                    info['金额'] = float(amount_match.group(1).replace(',', ''))
                    info['税额'] = float(amount_match.group(2).replace(',', ''))

                total_match = re.search(r'（小写）[（:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
                if total_match:
                    info['价税合计'] = float(total_match.group(1).replace(',', ''))
                else:
                    total_match = re.search(r'\(小写\)[）:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
                    if total_match:
                        info['价税合计'] = float(total_match.group(1).replace(',', ''))

                info['文件名'] = os.path.basename(pdf_path)
                return info

        except Exception as e:
            return None

    def start_batch_extract(self):
        folder_path = self.folder_path.get()
        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        thread = Thread(target=self.batch_extract, args=(folder_path,))
        thread.daemon = True
        thread.start()

    def batch_extract(self, folder_path):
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
            self.root.after(0, lambda p=pdf_path: self.status_var.set(f"正在提取: {os.path.basename(p)}"))

            info = self.extract_invoice_info(pdf_path)
            if info:
                self.invoice_list.append(info)

                # 立即在表格中显示（仅显示PDF提取的数据）
                values = (
                    len(self.invoice_list),  # 序号
                    '',  # 原Excel文件名
                    '',  # 原发票号码
                    '',  # 原日期
                    '',  # 原购买方
                    '',  # 原销售方
                    '',  # 原金额
                    '仅提取',  # 对比状态
                    info.get('文件名', ''),  # PDF文件名
                    info.get('发票号码', ''),  # PDF发票号码
                    info.get('开票日期', ''),  # PDF日期
                    info.get('购买方', ''),  # PDF购买方
                    info.get('销售方', ''),  # PDF销售方
                    f"{info.get('金额', 0):.2f}" if info.get('金额') else '',  # PDF金额
                    ''  # 金额差异
                )
                self.root.after(0, lambda v=values: self.tree.insert('', 'end', values=v, tags=('extract_only',)))

            progress_value = i + 1
            self.root.after(0, lambda v=progress_value: self.progress.config(value=v))

        self.root.after(0, lambda: self.tree.tag_configure('extract_only', background='#F3E5F5'))
        self.root.after(0, lambda: self.status_var.set(f"提取完成！成功 {len(self.invoice_list)}/{total} 张 - 点击'合并对比'查看完整对比"))
        self.root.after(0, lambda: self.stats_var.set(f"已提取 {len(self.invoice_list)} 张发票"))
        self.root.after(0, lambda: self.compare_stats_var.set("请点击'合并对比'按钮查看完整对比"))

    def _find_column_indices(self, df):
        """智能查找列索引"""
        mapping = {}
        columns = df.columns.tolist()

        for idx, col in enumerate(columns):
            col_str = str(col).lower()

            # 匹配列名
            if '文件名' in col_str or 'name' in col_str:
                mapping['文件名'] = idx
            elif '发票号码' in col_str or '号码' in col_str:
                mapping['发票号码'] = idx
            elif '日期' in col_str:
                mapping['日期'] = idx
            elif '购买方' in col_str or '买方' in col_str:
                mapping['购买方'] = idx
            elif '销售方' in col_str or '卖方' in col_str:
                mapping['销售方'] = idx
            elif '金额' in col_str and '税额' not in col_str and '价税合计' not in col_str and '合计' not in col_str:
                mapping['金额'] = idx
            elif '税额' in col_str:
                mapping['税额'] = idx
            elif '价税合计' in col_str:
                mapping['价税合计'] = idx

        return mapping

    def _get_cell_value(self, row, col_idx):
        """安全获取单元格值"""
        try:
            val = row.iloc[col_idx] if col_idx < len(row) else ''
            return str(val) if pd.notna(val) else ''
        except:
            return ''

    def _get_float_value(self, row, col_idx):
        """安全获取浮点数值"""
        try:
            val = row.iloc[col_idx] if col_idx < len(row) else 0
            return float(val) if pd.notna(val) else 0
        except:
            return 0

    def merge_and_compare(self):
        # 获取对比Excel路径
        excel_path = self.compare_excel_path.get()

        # 如果没有选择对比Excel，尝试从文件夹中查找
        if not excel_path:
            folder_path = self.folder_path.get()
            if not folder_path:
                messagebox.showwarning("警告", "请先选择对比Excel文件！")
                return

            excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]
            if not excel_files:
                messagebox.showwarning("警告", "文件夹中没有找到Excel文件！\n请点击'选择对比Excel'手动选择。")
                return

            excel_path = os.path.join(folder_path, excel_files[0])
            self.compare_excel_path.set(excel_path)

        if not self.invoice_list:
            messagebox.showwarning("警告", "请先提取发票信息！")
            return

        try:
            self.excel_data = pd.read_excel(excel_path)
            self.status_var.set(f"已读取Excel: {os.path.basename(excel_path)}")

            # 智能查找列索引
            col_mapping = self._find_column_indices(self.excel_data)

            self.root.after(0, lambda: self.tree.delete(*self.tree.get_children()))

            self.merged_data = []
            match_count = 0
            mismatch_count = 0
            not_found_count = 0

            # 遍历原Excel数据
            for idx, row in self.excel_data.iterrows():
                # 使用智能匹配的列索引
                excel_invoice_no = self._get_cell_value(row, col_mapping.get('发票号码', 2))

                # 从Excel行提取数据
                excel_info = {
                    '序号': idx + 1,
                    '原Excel文件名': self._get_cell_value(row, col_mapping.get('文件名', 0)),
                    '原发票号码': excel_invoice_no,
                    '原日期': self._get_cell_value(row, col_mapping.get('日期', 3)),
                    '原购买方': self._get_cell_value(row, col_mapping.get('购买方', 4)),
                    '原销售方': self._get_cell_value(row, col_mapping.get('销售方', 6)),
                    '原金额': self._get_float_value(row, col_mapping.get('金额', 11)),
                }

                # 在PDF提取数据中查找匹配
                matched_pdf = None
                for pdf_info in self.invoice_list:
                    if pdf_info.get('发票号码', '') == excel_invoice_no:
                        matched_pdf = pdf_info
                        break

                if matched_pdf:
                    pdf_amount = matched_pdf.get('金额', 0)
                    excel_amount = excel_info['原金额']
                    diff = abs(pdf_amount - excel_amount)

                    if diff < 0.01:
                        status = '✓一致'
                        match_count += 1
                    else:
                        status = f'✗差异{diff:.2f}'
                        mismatch_count += 1

                    excel_info.update({
                        '对比状态': status,
                        'PDF文件名': matched_pdf.get('文件名', ''),
                        'PDF发票号码': matched_pdf.get('发票号码', ''),
                        'PDF日期': matched_pdf.get('开票日期', ''),
                        'PDF购买方': matched_pdf.get('购买方', ''),
                        'PDF销售方': matched_pdf.get('销售方', ''),
                        'PDF金额': pdf_amount,
                        '金额差异': diff
                    })
                else:
                    excel_info.update({
                        '对比状态': '✗未找到PDF',
                        'PDF文件名': '',
                        'PDF发票号码': '',
                        'PDF日期': '',
                        'PDF购买方': '',
                        'PDF销售方': '',
                        'PDF金额': 0,
                        '金额差异': 0
                    })
                    not_found_count += 1

                self.merged_data.append(excel_info)

                # 插入到表格
                values = (
                    excel_info['序号'],
                    excel_info['原Excel文件名'],
                    excel_info['原发票号码'],
                    excel_info['原日期'],
                    excel_info['原购买方'],
                    excel_info['原销售方'],
                    f"{excel_info['原金额']:.2f}",
                    excel_info['对比状态'],
                    excel_info['PDF文件名'],
                    excel_info['PDF发票号码'],
                    excel_info['PDF日期'],
                    excel_info['PDF购买方'],
                    excel_info['PDF销售方'],
                    f"{excel_info['PDF金额']:.2f}" if excel_info['PDF金额'] else '',
                    f"{excel_info['金额差异']:.2f}" if excel_info['金额差异'] else ''
                )

                tags = ('match',) if '一致' in status else ('mismatch',) if '差异' in status else ('notfound',)
                self.root.after(0, lambda v=values, t=tags: self.tree.insert('', 'end', values=v, tags=t))

            # 设置标签颜色
            self.tree.tag_configure('match', background='#E8F5E9')  # 浅绿色 - 一致
            self.tree.tag_configure('mismatch', background='#FFEBEE')  # 浅红色 - 不一致
            self.tree.tag_configure('notfound', background='#FFF3E0')  # 浅橙色 - 未找到

            self.compare_stats_var.set(f"✓一致: {match_count} | ✗差异: {mismatch_count} | ✗未找到: {not_found_count}")
            self.stats_var.set(f"共 {len(self.merged_data)} 条记录")

            messagebox.showinfo("对比完成",
                              f"合并对比完成！\n\n"
                              f"✓ 一致: {match_count} 张\n"
                              f"✗ 差异: {mismatch_count} 张\n"
                              f"✗ 未找到: {not_found_count} 张")

        except Exception as e:
            messagebox.showerror("错误", f"处理失败：{str(e)}")

    def export_merged_excel(self):
        if not self.merged_data:
            messagebox.showinfo("提示", "没有可导出的数据！请先进行合并对比。")
            return

        file_path = filedialog.asksaveasfilename(
            title="保存Excel对比文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                # 获取PDF文件夹路径
                folder_path = self.folder_path.get()

                # 创建DataFrame
                df = pd.DataFrame(self.merged_data)

                # 导出到Excel
                df.to_excel(file_path, index=False, engine='openpyxl')

                # 使用openpyxl美化
                wb = load_workbook(file_path)
                ws = wb.active

                # 插入标题行
                ws.insert_rows(1)
                ws['A1'] = '发票数据对比表 - 赵思杰'
                ws['A1'].font = Font(size=20, bold=True, color='1F4E78')
                ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
                ws.merge_cells('A1:O1')

                # 插入日期
                ws.insert_rows(2)
                ws['A2'] = f'制表日期: {pd.Timestamp.now().strftime("%Y年%m月%d日 %H:%M")}'
                ws['A2'].font = Font(size=11, color='666666')
                ws['A2'].alignment = Alignment(horizontal='left', vertical='center')
                ws.merge_cells('A2:O2')

                # 插入作者
                ws.insert_rows(3)
                ws['A3'] = '作者: 赵思杰  |  数据来源: 原Excel + PDF提取  |  点击PDF金额打开发票'
                ws['A3'].font = Font(size=11, color='0070C0', bold=True)
                ws['A3'].alignment = Alignment(horizontal='left', vertical='center')
                ws.merge_cells('A3:O3')

                # 表头样式（第4行）
                header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                thin_border = Border(
                    left=Side(style='thin', color='D0D0D0'),
                    right=Side(style='thin', color='D0D0D0'),
                    top=Side(style='thin', color='D0D0D0'),
                    bottom=Side(style='thin', color='D0D0D0')
                )

                for cell in ws[4]:
                    cell.font = Font(bold=True, color='FFFFFF', size=10)
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    cell.border = thin_border

                # 数据行样式
                for row_idx, row in enumerate(ws.iter_rows(min_row=5, max_row=ws.max_row, min_col=1, max_col=ws.max_column), start=5):
                    # 获取对比状态
                    status_cell = ws[f'H{row_idx}']  # 对比状态列

                    # 根据状态设置行背景色
                    if status_cell.value and '一致' in str(status_cell.value):
                        row_fill = PatternFill(start_color='E8F5E9', end_color='E8F5E9', fill_type='solid')  # 绿色
                    elif status_cell.value and '差异' in str(status_cell.value):
                        row_fill = PatternFill(start_color='FFEBEE', end_color='FFEBEE', fill_type='solid')  # 红色
                    else:
                        row_fill = PatternFill(start_color='FFF3E0', end_color='FFF3E0', fill_type='solid')  # 橙色

                    # 获取PDF文件名（I列）
                    pdf_filename = ws[f'I{row_idx}'].value

                    for cell in row:
                        cell.border = thin_border
                        cell.alignment = Alignment(vertical='center')
                        if cell.row > 4:  # 数据行
                            cell.fill = row_fill

                    # 为PDF金额列（N列）添加超链接
                    pdf_amount_cell = ws[f'N{row_idx}']
                    if pdf_amount_cell.value and pdf_filename and folder_path:
                        # 构建PDF文件的完整路径（转换为绝对路径）
                        pdf_full_path = os.path.abspath(os.path.join(folder_path, pdf_filename))
                        if os.path.exists(pdf_full_path):
                            # 直接链接到PDF文件（最可靠的方式）
                            pdf_url = pdf_full_path.replace('\\', '/')
                            if not pdf_url.startswith('/'):
                                pdf_url = '/' + pdf_url
                            pdf_url = 'file:///' + pdf_url

                            try:
                                # 添加超链接
                                pdf_amount_cell.hyperlink = pdf_url
                                # 设置超链接样式（蓝色带下划线）
                                pdf_amount_cell.font = Font(color='0563C1', underline='single')
                                # 添加批注提示
                                pdf_amount_cell.comment = Comment('点击打开PDF发票\n在Python程序中可使用"并排打开"功能', '系统')
                            except Exception as link_err:
                                # 如果添加超链接失败，至少保持金额显示
                                pass

                # 设置列宽
                column_widths = {
                    'A': 6,   # 序号
                    'B': 35,  # 原Excel文件名
                    'C': 15,  # 原发票号码
                    'D': 12,  # 原日期
                    'E': 25,  # 原购买方
                    'F': 25,  # 原销售方
                    'G': 10,  # 原金额
                    'H': 12,  # 对比状态
                    'I': 35,  # PDF文件名
                    'J': 15,  # PDF发票号码
                    'K': 12,  # PDF日期
                    'L': 25,  # PDF购买方
                    'M': 25,  # PDF销售方
                    'N': 10,  # PDF金额
                    'O': 10   # 金额差异
                }

                for col, width in column_widths.items():
                    ws.column_dimensions[col].width = width

                # 冻结首行
                ws.freeze_panes = 'A5'

                wb.save(file_path)

                messagebox.showinfo("导出成功",
                                  f"对比Excel已导出：\n{file_path}\n\n"
                                  f"作者：赵思杰\n"
                                  f"包含原Excel数据和PDF提取数据的对比")

                self.status_var.set(f"已导出: {os.path.basename(file_path)} - 赵思杰")

            except Exception as e:
                messagebox.showerror("错误", f"导出失败：{str(e)}")

    def export_combined_excel(self):
        """导出合并Excel（原数据和PDF数据分别显示，不进行对比）"""
        folder_path = self.folder_path.get()
        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        # 查找Excel文件
        excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]
        if not excel_files:
            messagebox.showwarning("警告", "文件夹中没有找到Excel文件！")
            return

        if not self.invoice_list:
            messagebox.showwarning("警告", "请先提取发票信息！")
            return

        file_path = filedialog.asksaveasfilename(
            title="保存合并Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                # 读取原Excel数据
                excel_path = os.path.join(folder_path, excel_files[0])
                original_df = pd.read_excel(excel_path)

                # 创建PDF提取数据的DataFrame
                pdf_data = []
                for info in self.invoice_list:
                    pdf_data.append({
                        '文件名': info.get('文件名', ''),
                        '发票类型': info.get('发票类型', ''),
                        '发票代码': info.get('发票代码', ''),
                        '发票号码': info.get('发票号码', ''),
                        '开票日期': info.get('开票日期', ''),
                        '购买方': info.get('购买方', ''),
                        '购买方税号': info.get('购买方税号', ''),
                        '销售方': info.get('销售方', ''),
                        '销售方税号': info.get('销售方税号', ''),
                        '项目类别': info.get('项目类别', ''),
                        '项目名称': info.get('项目名称', ''),
                        '金额': info.get('金额', 0),
                        '税额': info.get('税额', 0),
                        '价税合计': info.get('价税合计', 0),
                        '价税合计(大写)': info.get('价税合计(大写)', ''),
                        '数据来源': 'PDF提取'
                    })

                pdf_df = pd.DataFrame(pdf_data)

                # 导出到Excel - 两个工作表
                with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                    # 原Excel数据
                    original_df.to_excel(writer, sheet_name='原Excel数据', index=False)
                    # PDF提取数据
                    pdf_df.to_excel(writer, sheet_name='PDF提取数据', index=False)

                # 使用openpyxl美化
                wb = load_workbook(file_path)

                # 美化第一个工作表（原Excel数据）
                ws1 = wb['原Excel数据']
                self._format_worksheet(ws1, '原Excel数据')

                # 美化第二个工作表（PDF提取数据）
                ws2 = wb['PDF提取数据']
                self._format_worksheet(ws2, 'PDF提取数据')

                wb.save(file_path)

                messagebox.showinfo("导出成功",
                                  f"合并Excel已导出：\n{file_path}\n\n"
                                  f"作者：赵思杰\n\n"
                                  f"包含两个工作表：\n"
                                  f"1. 原Excel数据（{len(original_df)}条）\n"
                                  f"2. PDF提取数据（{len(pdf_df)}条）")

                self.status_var.set(f"已导出: {os.path.basename(file_path)} - 赵思杰")

            except Exception as e:
                messagebox.showerror("错误", f"导出失败：{str(e)}")

    def _format_worksheet(self, ws, sheet_name):
        """格式化工作表"""
        # 插入标题
        ws.insert_rows(1)
        ws['A1'] = f'{sheet_name} - 赵思杰'
        ws['A1'].font = Font(size=18, bold=True, color='1F4E78')
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')

        # 合并标题行
        merge_end = get_column_letter(ws.max_column)
        ws.merge_cells(f'A1:{merge_end}1')

        # 插入日期和作者
        ws.insert_rows(2)
        ws['A2'] = f'制表日期: {pd.Timestamp.now().strftime("%Y年%m月%d日")}  |  作者: 赵思杰'
        ws['A2'].font = Font(size=11, color='0070C0')
        ws.merge_cells(f'A2:{merge_end}2')

        # 表头样式（第3行）
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        thin_border = Border(
            left=Side(style='thin', color='D0D0D0'),
            right=Side(style='thin', color='D0D0D0'),
            top=Side(style='thin', color='D0D0D0'),
            bottom=Side(style='thin', color='D0D0D0')
        )

        for cell in ws[3]:
            cell.font = Font(bold=True, color='FFFFFF', size=10)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border

        # 数据行样式
        for row in ws.iter_rows(min_row=4, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical='center')

        # 设置列宽
        for col in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col)
            ws.column_dimensions[col_letter].width = 15

        # 冻结首行
        ws.freeze_panes = 'A4'

    def open_excel_file(self):
        folder_path = self.folder_path.get()
        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]
        if not excel_files:
            messagebox.showwarning("警告", "文件夹中没有找到Excel文件！")
            return

        try:
            os.startfile(os.path.join(folder_path, excel_files[0]))
            self.status_var.set(f"已打开: {excel_files[0]}")
        except Exception as e:
            messagebox.showerror("错误", f"打开失败：{str(e)}")

    def open_pdf_side_by_side(self):
        """并排打开PDF - 选中的PDF文件会与当前窗口并排显示"""
        # 获取选中的行
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("警告", "请先在表格中选中一行！")
            return

        # 获取选中行的数据
        item = selection[0]
        values = self.tree.item(item)['values']

        # PDF文件名在第9列（索引8）
        pdf_filename = values[8] if len(values) > 8 else ''

        if not pdf_filename:
            messagebox.showwarning("警告", "该行没有PDF文件信息！")
            return

        folder_path = self.folder_path.get()
        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        # 构建PDF完整路径
        pdf_full_path = os.path.join(folder_path, pdf_filename)

        if not os.path.exists(pdf_full_path):
            messagebox.showerror("错误", f"PDF文件不存在：\n{pdf_filename}")
            return

        try:
            # 获取脚本目录
            script_dir = os.path.dirname(os.path.abspath(__file__))
            side_by_side_script = os.path.join(script_dir, 'open_pdf_side_by_side.py')

            if os.path.exists(side_by_side_script):
                # 使用窗口管理脚本打开PDF（实现并排显示）
                DETACHED_PROCESS = 0x00000008
                subprocess.Popen(['pythonw', side_by_side_script, pdf_full_path],
                               shell=False, creationflags=DETACHED_PROCESS)
                self.status_var.set(f"已并排打开: {pdf_filename}")
            else:
                # 如果脚本不存在，直接打开PDF
                os.startfile(pdf_full_path)
                self.status_var.set(f"已打开: {pdf_filename} (窗口管理脚本未找到)")

        except Exception as e:
            messagebox.showerror("错误", f"打开PDF失败：{str(e)}")

    def clear_result(self):
        self.tree.delete(*self.tree.get_children())
        self.invoice_list = []
        self.merged_data = []
        self.excel_data = None
        self.progress.config(value=0)
        self.stats_var.set("共 0 条记录")
        self.compare_stats_var.set("")
        self.status_var.set("已清空")


def main():
    root = tk.Tk()
    app = BatchInvoiceExtractorUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
