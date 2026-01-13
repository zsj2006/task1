import pdfplumber
import re
import sys
import io

# 设置标准输出为 UTF-8 编码（解决 Windows 编码问题）
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

def extract_invoice_info(pdf_path):
    """提取发票信息"""
    with pdfplumber.open(pdf_path) as pdf:
        # 获取第一页（通常发票只有一页）
        page = pdf.pages[0]
        text = page.extract_text()

        # 打印完整文本用于调试
        print("=== 完整文本内容 ===")
        print(text)
        print("\n=== 提取的信息 ===\n")

        # 提取发票基本信息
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

        # 购买方信息 - 格式通常是 "购 名称：xxx 销 名称：xxx"
        buyer_seller_line = re.search(r'购\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)\s+销\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)', text)
        if buyer_seller_line:
            info['购买方名称'] = buyer_seller_line.group(1).strip()
            info['销售方名称'] = buyer_seller_line.group(2).strip()

        # 购买方税号 - 格式 "信 统一社会信用代码... 信 统一社会信用代码..."
        tax_line = re.search(r'信\s*统一社会信用代码/纳税人识别号[：:]\s*([A-Z0-9]+)\s+信\s*统一社会信用代码/纳税人识别号[：:]\s*([A-Z0-9]+)', text)
        if tax_line:
            info['购买方税号'] = tax_line.group(1)
            info['销售方税号'] = tax_line.group(2)

        # 项目名称和规格型号
        goods_match = re.search(r'项目名称\s*规格型号\s*单位\s*数量\s*单价\s*金额\s*税率[^\n]*\s*税额\s*\*\w+\*[^\n]*', text, re.DOTALL)
        if goods_match:
            # 提取具体项目行
            item_line = re.search(r'\*(\w+)\*([^\d]+)(.+)', text)
            if item_line:
                info['项目类别'] = item_line.group(1)
                info['项目名称'] = item_line.group(2).strip()

        # 金额 - 查找"合 计"行中的金额
        amount_match = re.search(r'合\s*计\s*[￥¥]?([\d,]+\.?\d*)\s*[￥¥]?([\d,]+\.?\d*)', text)
        if amount_match:
            info['金额'] = amount_match.group(1).replace(',', '')
            info['税额'] = amount_match.group(2).replace(',', '')

        # 价税合计（小写）
        total_match = re.search(r'（小写）[（:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
        if total_match:
            info['价税合计'] = total_match.group(1).replace(',', '')
        else:
            # 尝试另一种格式
            total_match = re.search(r'\(小写\)[）:]?\s*[￥¥]\s*([\d,]+\.?\d*)', text)
            if total_match:
                info['价税合计'] = total_match.group(1).replace(',', '')

        # 价税合计（大写）
        total_big_match = re.search(r'价税合计.*?大写[）:]?\s*([壹贰叁肆伍陆柒捌玖拾佰仟万亿元零角分圆整]+)', text, re.DOTALL)
        if total_big_match:
            info['价税合计(大写)'] = total_big_match.group(1)

        # 打印提取的信息
        for key, value in info.items():
            print(f"{key}: {value}")

        return info

if __name__ == "__main__":
    # 提取发票信息
    pdf_path = "发票1.pdf"
    invoice_info = extract_invoice_info(pdf_path)
