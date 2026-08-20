#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
批量提取课程材料文本（PPT + 知识图谱 xlsx）

使用方法：
1. 修改下方 PPT_DIR 和 XLSX_PATH 为用户的文件路径
2. 安装依赖：pip install python-pptx openpyxl
3. 运行：python extract_materials.py
4. 输出：course_materials.json（包含所有 PPT 文本和 xlsx 结构）

注意事项：
- PPT 文件 CRC 错误时会跳过该文件并记录 error
- xlsx 的 sheet 名和列结构可能因课程不同而异，需根据实际情况调整 parse 逻辑
- 输出 JSON 可用于后续的类型评估和提示词生成
"""
import os
import sys
import json
from pptx import Presentation
from openpyxl import load_workbook

# ============ 用户配置区 ============
PPT_DIR = r"C:\path\to\your\PPT\directory"  # PPT 文件所在目录
XLSX_PATH = r"C:\path\to\your\knowledge_points.xlsx"  # 知识图谱 xlsx 路径
OUTPUT_PATH = r"course_materials.json"  # 输出 JSON 路径
# ====================================

# 中文讲次顺序（可根据课程实际章节名修改）
CHAPTER_ORDER = [
    "第一讲", "第二讲", "第三讲", "第四讲", "第五讲",
    "第六讲", "第七讲", "第八讲", "第九讲", "第十讲",
    "第十一讲", "第十二讲", "第十三讲", "第十四讲", "第十五讲",
    "第十六讲", "第十七讲", "第十八讲", "第十九讲", "第二十讲",
]


def extract_ppt_text(pptx_path):
    """提取 PPT 每页的标题和正文文本"""
    prs = Presentation(pptx_path)
    slides_text = []
    for idx, slide in enumerate(prs.slides):
        slide_data = {"slide_num": idx + 1, "title": "", "texts": []}
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                txt = "".join(run.text for run in para.runs).strip()
                if not txt:
                    continue
                slide_data["texts"].append(txt)
        if not slide_data["title"] and slide_data["texts"]:
            slide_data["title"] = slide_data["texts"][0]
        slides_text.append(slide_data)
    return slides_text


def extract_all_ppts(ppt_dir):
    """提取所有 PPT 的内容"""
    if not os.path.isdir(ppt_dir):
        print(f"ERROR: PPT目录不存在: {ppt_dir}")
        return {}
    results = {}
    files = sorted(os.listdir(ppt_dir))

    def get_chapter_key(filename):
        for i, prefix in enumerate(CHAPTER_ORDER):
            if prefix in filename:
                return (i, filename)
        return (99, filename)

    files_sorted = sorted(files, key=get_chapter_key)
    for fname in files_sorted:
        if not fname.endswith(".pptx"):
            continue
        fpath = os.path.join(ppt_dir, fname)
        try:
            slides = extract_ppt_text(fpath)
            results[fname] = {
                "file_path": fpath,
                "slide_count": len(slides),
                "slides": slides,
            }
            print(f"  OK: {fname} ({len(slides)}页)")
        except Exception as e:
            print(f"  ERROR: {fname}: {e}")
            results[fname] = {"error": str(e)}
    return results


def extract_xlsx_structure(xlsx_path):
    """读取知识图谱 xlsx 的结构"""
    if not os.path.exists(xlsx_path):
        print(f"ERROR: xlsx不存在: {xlsx_path}")
        return None
    wb = load_workbook(xlsx_path, data_only=True)
    result = {"sheets": {}}
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = []
        for row in ws.iter_rows(values_only=True):
            if any(c is not None and str(c).strip() for c in row):
                rows.append([str(c) if c is not None else "" for c in row])
        result["sheets"][sheet_name] = {
            "max_row": ws.max_row,
            "max_col": ws.max_column,
            "rows": rows,
        }
        print(f"  Sheet: {sheet_name} ({ws.max_row}行 x {ws.max_column}列)")
    return result


def main():
    print("=" * 60)
    print("课程材料批量提取")
    print("=" * 60)

    print("\n[1/2] 提取PPT内容...")
    ppt_data = extract_all_ppts(PPT_DIR)

    print("\n[2/2] 提取知识点xlsx结构...")
    xlsx_data = extract_xlsx_structure(XLSX_PATH)

    output = {
        "ppt_dir": PPT_DIR,
        "xlsx_path": XLSX_PATH,
        "ppt_data": ppt_data,
        "xlsx_data": xlsx_data,
    }
    with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    print(f"\n[完成] 已保存到: {OUTPUT_PATH}")
    print(f"  PPT文件数: {len(ppt_data)}")
    if xlsx_data:
        print(f"  xlsx sheet数: {len(xlsx_data['sheets'])}")


if __name__ == "__main__":
    main()
