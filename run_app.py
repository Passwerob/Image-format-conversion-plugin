#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
格式转换工具 - 快速启动脚本
"""

import sys
import os

def main():
    """主函数"""
    print("启动格式转换工具...")
    
    # 检查是否存在app_converter.py
    if not os.path.exists('app_converter.py'):
        print("错误: 找不到app_converter.py文件")
        print("请确保在正确的目录中运行此脚本")
        input("按回车键退出...")
        return
    
    try:
        # 导入并运行应用程序
        from app_converter import main as app_main
        app_main()
    except ImportError as e:
        print(f"导入错误: {e}")
        print("请确保已安装所有必要的依赖包")
        print("运行: pip install -r requirements.txt")
        input("按回车键退出...")
    except Exception as e:
        print(f"运行错误: {e}")
        input("按回车键退出...")

if __name__ == "__main__":
    main() 