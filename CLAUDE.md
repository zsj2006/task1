# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a Chinese invoice information extraction tool built with Python and Tkinter. The tool extracts structured data from PDF invoices (VAT invoices, electronic invoices) and supports batch processing with Excel comparison capabilities.

**Author**: 赵思杰 (Zhao Si Jie)

## Dependencies

Required Python packages (install with `pip install <package>`):
- `pdfplumber` - PDF text extraction
- `pandas` - Data manipulation and Excel I/O
- `openpyxl` - Excel file formatting and styling
- `tkinter` - GUI framework (usually included with Python)

## Running the Applications

### Single Invoice Extraction
```bash
python invoice_extractor.py
```
Extracts and prints invoice information from `发票1.pdf` to console.

```bash
python invoice_ui.py
```
GUI application for single invoice extraction with file browser.

### Batch Processing (Latest Version)
```bash
python batch_invoice_ui_v4.py
```
**This is the most recent and feature-complete version.**

Features:
- Batch extract from multiple PDFs in a folder
- Compare PDF-extracted data with existing Excel files
- Side-by-side comparison view (Original Excel vs PDF extraction)
- Export merged comparison reports
- Smart column matching for Excel files

**Workflow:**
1. Click "选择文件夹" (Select Folder) - choose folder containing PDF invoices
2. Click "批量提取" (Batch Extract) - extracts data from all PDFs
3. Click "选择对比Excel" (Select Comparison Excel) - choose reference Excel file
4. Click "合并对比" (Merge & Compare) - displays side-by-side comparison
5. Export options:
   - "导出对比Excel" - Export comparison report with matched/mismatched data
   - "导出合并Excel" - Export two separate sheets (original + PDF data)
   - "保存为新原Excel" - Save PDF data as new baseline for future comparisons

### Legacy Versions
- `batch_invoice_ui.py` - Initial batch version
- `batch_invoice_ui_v2.py` - Added Excel comparison feature
- `batch_invoice_ui_v3.py` - Enhanced comparison with merge display mode

## Data Structure

### Extracted Invoice Fields
The tool extracts the following fields from Chinese VAT invoices:
- `发票类型` - Invoice type (电子发票/增值税专用发票/增值税普通发票)
- `发票代码` - Invoice code
- `发票号码` - Invoice number (primary key for matching)
- `开票日期` - Issue date (format: YYYY年MM月DD日)
- `购买方` - Buyer name
- `购买方税号` - Buyer tax ID
- `销售方` - Seller name
- `销售方税号` - Seller tax ID
- `项目类别` - Item category
- `项目名称` - Item name
- `金额` - Amount (excluding tax)
- `税额` - Tax amount
- `价税合计` - Total amount (including tax)
- `价税合计(大写)` - Total in Chinese characters

## Core Extraction Logic

The PDF parsing uses regex patterns to extract invoice data. Key patterns in `extract_invoice_info()`:

- **Invoice type**: `r'(电子发票|增值税专用发票|增值税普通发票)'`
- **Invoice number**: `r'发票号码[：:]\s*(\d+)'`
- **Date**: `r'开票日期[：:]\s*(\d{4}年\d{1,2}月\d{1,2}日)'`
- **Buyer/Seller**: `r'购\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)\s+销\s*名称[：:]\s*([^\s]+(?:\s+[^\s]+)*?)'`
- **Amounts**: `r'合\s*计\s*[￥¥]?([\d,]+\.?\d*)\s*[￥¥]?([\d,]+\.?\d*)'`
- **Total**: `r'（小写）[（:]?\s*[￥¥]\s*([\d,]+\.?\d*)'`

## Excel Comparison Logic

The comparison in `batch_invoice_ui_v4.py` uses intelligent column mapping (`_find_column_indices()`) to match Excel columns by name patterns, supporting various Excel formats.

**Matching Strategy:**
1. Primary key: `发票号码` (Invoice number)
2. Compare `金额` (Amount) between Excel and PDF
3. Status classifications:
   - `✓一致` - Amounts match (difference < 0.01)
   - `✗差异X.XX` - Amount mismatch (shows difference)
   - `✗未找到PDF` - No matching PDF found for Excel record

## Testing

```bash
python check_excel.py
```
Diagnostic script to examine Excel file structure and verify column mappings.

## File Organization

- `invoice_extractor.py` - Core extraction logic (CLI)
- `invoice_ui.py` - Single file GUI
- `batch_invoice_ui_v4.py` - **Main application (current version)**
- `check_excel.py` - Excel debugging utility
- `批量发票/` - Test data folder with invoice PDFs
- `发票1.pdf` - Single invoice test file

## Development Notes

- All UI text is in Chinese
- Windows file paths use backslashes
- Uses `io.TextIOWrapper` for UTF-8 console output on Windows
- GUI uses `ttk` with 'clam' theme
- Background threads used for batch operations to prevent UI freezing
- Excel files are styled with openpyxl (blue headers, borders, conditional coloring)
