# -*- coding: utf-8 -*-
"""
PPT幻灯片合并工具
从PPT中选择幻灯片，直接拖动到此脚本上，自动合并生成新的PPT

使用方法：
1. 打开PPT，在左侧幻灯片面板中选择要提取的幻灯片（可按Ctrl多选）
2. 将选中的幻灯片直接拖动到本脚本（.bat文件）上
3. 自动在第一个源文件所在目录生成合并后的PPT
"""

import sys
import os
import win32com.client
from datetime import datetime


def merge_slides(ppt_files):
    """合并多个PPT文件中的所有幻灯片"""
    if not ppt_files:
        return None

    # 使用第一个文件的目录作为输出目录
    first_file = ppt_files[0]
    dir_path = os.path.dirname(first_file)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    new_name = f"合并幻灯片_{timestamp}.pptx"
    new_path = os.path.join(dir_path, new_name)

    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    ppt_app.Visible = True

    try:
        # 创建新的演示文稿
        new_ppt = ppt_app.Presentations.Add(WithWindow=False)

        # 应用第一个文件的设计模板
        new_ppt.ApplyTemplate(first_file)

        slide_index = 1
        total_slides = 0

        for ppt_file in ppt_files:
            print(f"正在处理: {os.path.basename(ppt_file)}")

            # 打开源文件
            source_ppt = ppt_app.Presentations.Open(ppt_file, WithWindow=False)
            slide_count = source_ppt.Slides.Count

            # 复制所有幻灯片
            for i in range(1, slide_count + 1):
                source_ppt.Slides(i).Copy()
                new_ppt.Slides.Paste(slide_index)
                slide_index += 1
                total_slides += 1

            source_ppt.Close()

        # 保存新文件 (24 = ppSaveAsOpenXMLPresentation)
        new_ppt.SaveAs(new_path, 24)
        new_ppt.Close()

        print(f"\n共合并 {total_slides} 页幻灯片")
        return new_path

    finally:
        ppt_app.Quit()


def main():
    print("=" * 50)
    print("       PPT幻灯片合并工具")
    print("=" * 50)

    # 检查是否有文件被拖入
    if len(sys.argv) < 2:
        print("\n使用方法:")
        print("  1. 打开PPT文件")
        print("  2. 在左侧缩略图面板选择幻灯片（Ctrl+点击可多选）")
        print("  3. 将选中的幻灯片拖动到本脚本上")
        print("\n也可以拖动多个PPT文件到脚本上进行合并")
        input("\n按回车键退出...")
        return

    # 收集所有PPT文件
    ppt_files = []
    for arg in sys.argv[1:]:
        file_path = os.path.abspath(arg)
        if os.path.exists(file_path):
            ext = os.path.splitext(file_path)[1].lower()
            if ext in [".ppt", ".pptx"]:
                ppt_files.append(file_path)
                print(f"已添加: {os.path.basename(file_path)}")
            else:
                print(f"跳过非PPT文件: {os.path.basename(file_path)}")
        else:
            print(f"文件不存在: {arg}")

    if not ppt_files:
        print("\n错误: 没有找到有效的PPT文件")
        input("\n按回车键退出...")
        return

    print(f"\n共 {len(ppt_files)} 个PPT文件")

    try:
        print("\n正在合并幻灯片...")
        new_path = merge_slides(ppt_files)

        if new_path:
            print(f"\n合并完成!")
            print(f"新文件: {new_path}")

    except Exception as e:
        print(f"\n发生错误: {e}")

    input("\n按回车键退出...")


if __name__ == "__main__":
    main()
