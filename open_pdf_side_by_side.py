"""
并排显示Excel和PDF窗口
使用方法：在Excel超链接中调用此脚本
open_pdf_side_by_side.py "PDF文件路径"
"""

import sys
import os
import subprocess
import time
import ctypes
from ctypes import wintypes

# Windows API定义
user32 = ctypes.windll.user32

# 定义RECT结构
class RECT(ctypes.Structure):
    _fields_ = [("left", ctypes.c_long),
                ("top", ctypes.c_long),
                ("right", ctypes.c_long),
                ("bottom", ctypes.c_long)]

# 设置函数参数类型
user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(RECT)]
user32.GetWindowRect.restype = wintypes.BOOL

user32.GetWindowTextW.argtypes = [wintypes.HWND, ctypes.c_wchar_p, ctypes.c_int]
user32.GetWindowTextW.restype = ctypes.c_int

user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
user32.GetWindowTextLengthW.restype = ctypes.c_int

user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.IsWindowVisible.restype = wintypes.BOOL

user32.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                                ctypes.c_int, ctypes.c_int, ctypes.c_uint]
user32.SetWindowPos.restype = wintypes.BOOL

user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
user32.ShowWindow.restype = wintypes.BOOL

# SWP constants
SWP_NOSIZE = 0x0001
SWP_NOZORDER = 0x0004
SWP_SHOWWINDOW = 0x0040
SW_MAXIMIZE = 3
SW_RESTORE = 9

def get_screen_width():
    """获取屏幕宽度"""
    return user32.GetSystemMetrics(0)

def get_screen_height():
    """获取屏幕高度"""
    return user32.GetSystemMetrics(1)

def set_window_pos(hwnd, x, y, width, height):
    """设置窗口位置和大小"""
    # 先恢复窗口
    user32.ShowWindow(hwnd, SW_RESTORE)
    time.sleep(0.05)
    # 设置位置和大小
    user32.SetWindowPos(hwnd, None, x, y, width, height,
                       SWP_NOZORDER | SWP_SHOWWINDOW)

def get_all_windows():
    """获取所有可见窗口"""
    windows = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def enum_callback(hwnd, lParam):
        if user32.IsWindowVisible(hwnd):
            length = user32.GetWindowTextLengthW(hwnd)
            if length > 0:
                title_buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, title_buf, length + 1)
                title = title_buf.value
                if title:  # 只添加有标题的窗口
                    windows.append((hwnd, title))
        return True

    user32.EnumWindows(enum_callback, 0)
    return windows

def find_and_tile_windows():
    """查找Excel和PDF窗口并并排显示"""
    # 获取屏幕尺寸
    screen_width = get_screen_width()
    screen_height = get_screen_height()

    # 等待PDF窗口打开
    time.sleep(0.8)

    # 获取所有窗口（多次尝试以提高成功率）
    all_windows = []
    for _ in range(3):
        all_windows = get_all_windows()
        if all_windows:
            break
        time.sleep(0.2)

    # 查找Excel/WPS和PDF窗口
    excel_window = None
    pdf_window = None

    for hwnd, title in all_windows:
        title_lower = title.lower()
        # Excel或WPS窗口 - 更精确的匹配
        if any(x in title_lower for x in ['excel', ' - excel', '.xl', 'wps 表格', 'wps table', 'wps spreadsheet']):
            # 排除一些不相关窗口
            if all(x not in title_lower for x in ['addin', 'plugin', 'helper']):
                excel_window = hwnd

        # PDF窗口 - 常见PDF阅读器
        if any(x in title_lower for x in ['adobe acrobat', 'adobe reader', 'acrobat', '.pdf',
                                           'foxit reader', '福昕阅读器', 'pdf阅读']):
            pdf_window = hwnd

    # 如果找到了两个窗口，并排显示
    if excel_window and pdf_window:
        half_width = screen_width // 2
        window_height = screen_height - 40  # 留出任务栏空间

        try:
            # Excel窗口放在左边
            set_window_pos(excel_window, 0, 0, half_width, window_height)

            time.sleep(0.1)

            # PDF窗口放在右边
            set_window_pos(pdf_window, half_width, 0, screen_width - half_width, window_height)

            return True
        except Exception as e:
            print(f"窗口布局失败: {e}")
            return False

    # 如果没找到，尝试其他方法
    print(f"未找到窗口 - Excel: {excel_window is not None}, PDF: {pdf_window is not None}")
    return False

def open_pdf_and_tile(pdf_path):
    """打开PDF并并排显示"""
    if not os.path.exists(pdf_path):
        print(f"错误：文件不存在 - {pdf_path}")
        input("按任意键退出...")
        return

    try:
        # 打开PDF文件
        os.startfile(pdf_path)

        # 并排显示窗口
        success = find_and_tile_windows()

        if success:
            print(f"✓ 已并排打开：{os.path.basename(pdf_path)}")
        else:
            print(f"已打开PDF，但未能自动并排显示")
            print(f"请手动调整窗口位置：{os.path.basename(pdf_path)}")

        # 保持窗口打开一段时间以便用户查看
        time.sleep(2)

    except Exception as e:
        print(f"错误：{str(e)}")
        input("按任意键退出...")

if __name__ == "__main__":
    # 创建控制台窗口以便查看输出
    if len(sys.argv) > 1:
        pdf_path = sys.argv[1]
        open_pdf_and_tile(pdf_path)
    else:
        print("用法：python open_pdf_side_by_side.py \"PDF文件路径\"")
        input("按任意键退出...")
