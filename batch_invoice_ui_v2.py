import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import pdfplumber
import re
import os
import pandas as pd
from threading import Thread
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import subprocess


class BatchInvoiceExtractorUI:
    def __init__(self, root):
        self.root = root
        self.root.title("批量发票信息提取工具 - 赵思杰")
        self.root.geometry("1000x750")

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

        # 对比信息按钮
        compare_btn = ttk.Button(folder_frame, text="对比Excel信息",
                                command=self.compare_with_excel, width=15)
        compare_btn.grid(row=0, column=4, padx=(10, 0))

        # 导出Excel按钮
        export_btn = ttk.Button(folder_frame, text="导出Excel",
                               command=self.export_excel, width=15)
        export_btn.grid(row=0, column=5, padx=(10, 0))

        # 打开Excel按钮
        open_btn = ttk.Button(folder_frame, text="打开Excel文件",
                             command=self.open_excel_file, width=15)
        open_btn.grid(row=0, column=6, padx=(10, 0))

        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="提取结果 - 赵思杰", padding="10")
        result_frame.grid(row=2, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)

        # 创建Treeview表格
        columns = ('文件名', '发票类型', '发票号码', '日期', '购买方', '销售方', '金额', '价税合计', '对比结果')
        self.tree = ttk.Treeview(result_frame, columns=columns, show='headings', height=15)

        # 设置列标题和宽度
        self.tree.heading('文件名', text='文件名')
        self.tree.heading('发票类型', text='发票类型')
        self.tree.heading('发票号码', text='发票号码')
        self.tree.heading('日期', text='日期')
        self.tree.heading('购买方', text='购买方')
        self.tree.heading('销售方', text='销售方')
        self.tree.heading('金额', text='金额')
        self.tree.heading('价税合计', text='价税合计')
        self.tree.heading('对比结果', text='对比结果')

        self.tree.column('文件名', width=220, anchor='w')
        self.tree.column('发票类型', width=100, anchor='w')
        self.tree.column('发票号码', width=140, anchor='w')
        self.tree.column('日期', width=100, anchor='w')
        self.tree.column('购买方', width=180, anchor='w')
        self.tree.column('销售方', width=180, anchor='w')
        self.tree.column('金额', width=80, anchor='e')
        self.tree.column('价税合计', width=80, anchor='e')
        self.tree.column('对比结果', width=100, anchor='w')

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

    def select_folder(self):
        """选择文件夹"""
        folder_path = filedialog.askdirectory(title="选择包含发票的文件夹")
        if folder_path:
            self.folder_path.set(folder_path)
            # 统计PDF文件数量
            pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]
            self.status_var.set(f"已选择: {os.path.basename(folder_path)} - 共 {len(pdf_files)} 个PDF文件")

    def extract_invoice_info(self, pdf_path):
        """提取单张发票信息"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                page = pdf.pages[0]
                text = page.extract_text()

                if not text:
                    return None

                info = {}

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
                    # 尝试其他日期格式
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
        """启动批量提取（使用线程避免界面卡顿）"""
        folder_path = self.folder_path.get()

        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        if not os.path.exists(folder_path):
            messagebox.showerror("错误", "文件夹不存在！")
            return

        # 在新线程中执行批量提取
        thread = Thread(target=self.batch_extract, args=(folder_path,))
        thread.daemon = True
        thread.start()

    def batch_extract(self, folder_path):
        """批量提取发票信息"""
        # 获取所有PDF文件
        pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]

        if not pdf_files:
            self.root.after(0, lambda: messagebox.showinfo("提示", "文件夹中没有PDF文件！"))
            return

        self.invoice_list = []
        total = len(pdf_files)

        # 清空表格
        self.root.after(0, lambda: self.tree.delete(*self.tree.get_children()))

        # 进度条设置
        self.root.after(0, lambda: self.progress.config(maximum=total))
        self.root.after(0, lambda: self.progress.config(value=0))

        # 逐个处理发票
        for i, pdf_file in enumerate(pdf_files):
            pdf_path = os.path.join(folder_path, pdf_file)

            self.root.after(0, lambda p=pdf_path: self.status_var.set(f"正在处理: {os.path.basename(p)}"))

            info = self.extract_invoice_info(pdf_path)

            if info:
                info['文件名'] = pdf_file
                info['对比结果'] = '未对比'
                self.invoice_list.append(info)

                # 插入到表格
                values = (
                    pdf_file,
                    info.get('发票类型', ''),
                    info.get('发票号码', ''),
                    info.get('开票日期', ''),
                    info.get('购买方', ''),
                    info.get('销售方', ''),
                    f"{info.get('金额', 0):.2f}" if info.get('金额') else '',
                    f"{info.get('价税合计', 0):.2f}" if info.get('价税合计') else '',
                    '未对比'
                )
                self.root.after(0, lambda v=values: self.tree.insert('', 'end', values=v))

            # 更新进度条
            progress_value = i + 1
            self.root.after(0, lambda v=progress_value: self.progress.config(value=v))

        # 完成
        self.root.after(0, lambda: self.status_var.set(f"提取完成！成功 {len(self.invoice_list)}/{total} 张"))
        self.root.after(0, lambda: self.stats_var.set(f"共 {len(self.invoice_list)} 张发票"))

    def compare_with_excel(self):
        """对比提取的信息与Excel中的信息"""
        folder_path = self.folder_path.get()

        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        # 查找Excel文件
        excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]

        if not excel_files:
            messagebox.showwarning("警告", "文件夹中没有找到Excel文件！")
            return

        # 读取Excel文件
        excel_path = os.path.join(folder_path, excel_files[0])

        try:
            self.excel_data = pd.read_excel(excel_path)
            self.status_var.set(f"已读取Excel文件: {excel_files[0]}")

            # 对比数据
            match_count = 0
            mismatch_count = 0

            for item in self.tree.get_children():
                values = self.tree.item(item)['values']
                invoice_no = values[2]  # 发票号码

                # 在Excel中查找对应发票
                match_rows = self.excel_data[self.excel_data.iloc[:, 2].astype(str) == invoice_no]

                if len(match_rows) > 0:
                    # 找到匹配项，对比金额
                    excel_amount = float(match_rows.iloc[0, 11]) if len(match_rows.columns) > 11 else 0
                    pdf_amount = float(values[6]) if values[6] else 0

                    if abs(excel_amount - pdf_amount) < 0.01:
                        self.tree.set(item, '对比结果', '✓一致')
                        match_count += 1
                    else:
                        self.tree.set(item, '对比结果', f'✗不一致 (Excel:{excel_amount:.2f})')
                        mismatch_count += 1
                else:
                    self.tree.set(item, '对比结果', '✗未找到')
                    mismatch_count += 1

            self.compare_stats_var.set(f"对比结果: {match_count}一致, {mismatch_count}不一致")
            messagebox.showinfo("对比完成", f"对比完成！\n一致: {match_count} 张\n不一致: {mismatch_count} 张")

        except Exception as e:
            messagebox.showerror("错误", f"读取Excel失败：{str(e)}")

    def export_excel(self):
        """导出到Excel（表头加上赵思杰）"""
        if not self.invoice_list:
            messagebox.showinfo("提示", "没有可导出的数据！")
            return

        # 选择保存路径
        file_path = filedialog.asksaveasfilename(
            title="保存Excel文件",
            defaultextension=".xlsx",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )

        if file_path:
            try:
                # 转换为DataFrame
                df = pd.DataFrame(self.invoice_list)

                # 重新排列列顺序
                columns_order = ['文件名', '发票类型', '发票代码', '发票号码', '开票日期',
                               '购买方', '购买方税号', '销售方', '销售方税号',
                               '项目类别', '项目名称', '金额', '税额', '价税合计', '价税合计(大写)',
                               '对比结果']

                # 只保留存在的列
                columns_order = [col for col in columns_order if col in df.columns]
                df = df[columns_order]

                # 导出到Excel
                df.to_excel(file_path, index=False, engine='openpyxl')

                # 使用openpyxl修改样式和添加作者信息
                wb = load_workbook(file_path)
                ws = wb.active

                # 在第一行插入作者信息
                ws.insert_rows(1)
                ws['A1'] = '发票信息提取表'
                ws['A1'].font = Font(size=16, bold=True)
                ws.merge_cells('A1:P1')

                # 在第二行插入作者
                ws.insert_rows(2)
                ws['A2'] = '作者：赵思杰'
                ws['A2'].font = Font(size=12, color='0000FF')
                ws.merge_cells('A2:P2')

                # 设置表头样式（第3行）
                for cell in ws[3]:
                    cell.font = Font(bold=True, color='FFFFFF')
                    cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
                    cell.alignment = Alignment(horizontal='center', vertical='center')

                # 调整列宽
                ws.column_dimensions['A'].width = 30
                ws.column_dimensions['B'].width = 15
                ws.column_dimensions['C'].width = 20
                ws.column_dimensions['D'].width = 20
                ws.column_dimensions['E'].width = 15
                ws.column_dimensions['F'].width = 25
                ws.column_dimensions['G'].width = 25
                ws.column_dimensions['H'].width = 20
                ws.column_dimensions['I'].width = 20
                ws.column_dimensions['J'].width = 15
                ws.column_dimensions['K'].width = 20
                ws.column_dimensions['L'].width = 12
                ws.column_dimensions['M'].width = 12
                ws.column_dimensions['N'].width = 12
                ws.column_dimensions['O'].width = 25

                wb.save(file_path)

                messagebox.showinfo("成功", f"数据已导出到：\n{file_path}\n\n作者：赵思杰")
                self.status_var.set(f"已导出到: {os.path.basename(file_path)} - 作者：赵思杰")

            except Exception as e:
                messagebox.showerror("错误", f"导出失败：{str(e)}")

    def open_excel_file(self):
        """打开Excel文件"""
        folder_path = self.folder_path.get()

        if not folder_path:
            messagebox.showwarning("警告", "请先选择发票文件夹！")
            return

        # 查找Excel文件
        excel_files = [f for f in os.listdir(folder_path) if f.endswith('.xlsx') or f.endswith('.xls')]

        if not excel_files:
            messagebox.showwarning("警告", "文件夹中没有找到Excel文件！")
            return

        # 打开第一个Excel文件
        excel_path = os.path.join(folder_path, excel_files[0])

        try:
            os.startfile(excel_path)
            self.status_var.set(f"已打开Excel文件: {excel_files[0]}")
        except Exception as e:
            messagebox.showerror("错误", f"打开Excel失败：{str(e)}")

    def clear_result(self):
        """清空结果"""
        self.tree.delete(*self.tree.get_children())
        self.invoice_list = []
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
