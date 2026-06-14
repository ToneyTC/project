"""
生产操作助手 - 程序入口
双击运行此文件或在终端执行: python main.py
"""

import sys
import os
import tkinter as tk

# 切换到程序所在目录（解决双击运行时工作目录不对的问题）
os.chdir(os.path.dirname(os.path.abspath(__file__)))

# 添加当前目录到模块搜索路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gui import WorkerApp


def main():
    """启动 GUI 应用"""
    root = tk.Tk()
    app = WorkerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
