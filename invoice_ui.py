import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import pdfplumber
import re
import os


class InvoiceExtractorUI:
    def __init__(self, root):
        self.root = root
        self.root.title("发票信息提取工具")
        self.root.geometry("800x600")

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
        main_frame.rowconfigure(2, weight=1)

        # 标题
        title_label = ttk.Label(main_frame, text="发票信息提取工具",
                               font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, pady=10)

        # 文件选择框架
        file_frame = ttk.Frame(main_frame)
        file_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=10)
        file_frame.columnconfigure(0, weight=1)

        # 文件路径显示
        self.file_path = tk.StringVar()
        file_entry = ttk.Entry(file_frame, textvariable=self.file_path,
                               font=('Arial', 10))
        file_entry.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 10))

        # 选择文件按钮
        select_btn = ttk.Button(file_frame, text="选择 PDF 文件",
                               command=self.select_file, width=15)
        select_btn.grid(row=0, column=1)

        # 提取按钮
        extract_btn = ttk.Button(file_frame, text="提取信息",
                                command=self.extract_info, width=15)
        extract_btn.grid(row=0, column=2, padx=(10, 0))

        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="提取结果", padding="10")
        result_frame.grid(row=2, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=10)
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)

        # 文本显示框
        self.result_text = scrolledtext.ScrolledText(result_frame,
                                                     wrap=tk.WORD,
                                                     font=('Consolas', 11),
                                                     height=15)
        self.result_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # 操作按钮框架
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=3, column=0, pady=10)

        # 清空按钮
        clear_btn = ttk.Button(button_frame, text="清空",
                              command=self.clear_result, width=12)
        clear_btn.grid(row=0, column=0, padx=5)

        # 复制按钮
        copy_btn = ttk.Button(button_frame, text="复制结果",
                             command=self.copy_result, width=12)
        copy_btn.grid(row=0, column=1, padx=5)

        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var,
                              relief=tk.SUNKEN, anchor=tk.W)
        status_bar.grid(row=4, column=0, sticky=(tk.W, tk.E), pady=(10, 0))

        self.invoice_info = {}

    def select_file(self):
        """选择 PDF 文件"""
        file_path = filedialog.askopenfilename(
            title="选择发票 PDF 文件",
            filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")]
        )
        if file_path:
            self.file_path.set(file_path)
            self.status_var.set(f"已选择: {os.path.basename(file_path)}")

    def extract_invoice_info(self, pdf_path):
        """提取发票信息"""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                page = pdf.pages[0]
                text = page.extract_text()

                if not text:
                    return {"error": "无法从 PDF 中提取文本，可能是扫描件或图片格式"}

                info = {}

                # 发票类型
                invoice_type = re.search(r'(电子发票|增值税专用发票|增值税普通发票)', text)
                if invoice_type:
                    info['发票类型'] = invoice_type.group(1)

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

                # 购买方信息
                buyer_seller_line = re.search(
                    r'购\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)\s+销\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)',
                    text
                )
                if buyer_seller_line:
                    info['购买方名称'] = buyer_seller_line.group(1).strip()
                    info['销售方名称'] = buyer_seller_line.group(2).strip()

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
                    info['金额'] = amount_match.group(1).replace(',', '')
                    info['税额'] = amount_match.group(2).replace(',', '')

                # 价税合计（小写）
                total_match = re.search(r'（小写）[（:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
                if total_match:
                    info['价税合计'] = total_match.group(1).replace(',', '')
                else:
                    total_match = re.search(r'\(小写\)[）:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
                    if total_match:
                        info['价税合计'] = total_match.group(1).replace(',', '')

                # 价税合计（大写）
                total_big_match = re.search(
                    r'价税合计.*?大写[）:]?\s*([壹贰叁肆伍陆柒捌玖拾佰仟万亿元零角分圆整]+)',
                    text, re.DOTALL
                )
                if total_big_match:
                    info['价税合计(大写)'] = total_big_match.group(1)

                return info

        except Exception as e:
            return {"error": f"提取失败: {str(e)}"}

    def extract_info(self):
        """提取按钮事件处理"""
        file_path = self.file_path.get()

        if not file_path:
            messagebox.showwarning("警告", "请先选择一个 PDF 文件！")
            return

        if not os.path.exists(file_path):
            messagebox.showerror("错误", "文件不存在！")
            return

        self.status_var.set("正在提取...")
        self.root.update()

        # 提取信息
        self.invoice_info = self.extract_invoice_info(file_path)

        # 显示结果
        self.result_text.delete(1.0, tk.END)

        if "error" in self.invoice_info:
            self.result_text.insert(tk.END, f"❌ 错误：{self.invoice_info['error']}\n",
                                   "error")
            self.status_var.set("提取失败")
        else:
            # 显示成功图标
            self.result_text.insert(tk.END, "✓ 提取成功！\n\n", "success")

            # 格式化显示信息
            for key, value in self.invoice_info.items():
                self.result_text.insert(tk.END, f"{key}：{value}\n")

            self.status_var.set(f"提取完成 - 共 {len(self.invoice_info)} 项信息")

        # 配置标签样式
        self.result_text.tag_config("success", foreground="green", font=('Arial', 12, 'bold'))
        self.result_text.tag_config("error", foreground="red", font=('Arial', 12, 'bold'))

    def clear_result(self):
        """清空结果"""
        self.result_text.delete(1.0, tk.END)
        self.invoice_info = {}
        self.status_var.set("已清空")

    def copy_result(self):
        """复制结果到剪贴板"""
        if not self.invoice_info:
            messagebox.showinfo("提示", "没有可复制的内容！")
            return

        # 格式化文本
        text = "\n".join([f"{k}：{v}" for k, v in self.invoice_info.items()])

        # 复制到剪贴板
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set("已复制到剪贴板")


def main():
    root = tk.Tk()
    app = InvoiceExtractorUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
