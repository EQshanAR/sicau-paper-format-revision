from __future__ import annotations

from pathlib import Path

from docx import Document


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "output" / "doc" / "samples"


def build_thesis_sample(name: str, title: str) -> None:
    document = Document()
    document.add_heading(title, level=0)
    document.add_paragraph("摘要")
    document.add_paragraph("本文用于演示论文格式规范化工具的基础样例。")
    document.add_paragraph("目录")
    document.add_paragraph("正文")
    document.add_heading("第一章 绪论", level=1)
    document.add_paragraph("这里是一段正文，用于测试首行缩进、行距和字号设置。")
    document.add_heading("1.1 研究背景", level=2)
    document.add_paragraph("这里是一段二级标题后的正文。")
    document.add_paragraph("图1 处理流程图")
    document.add_paragraph("x = y + z")
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "列1"
    table.cell(0, 1).text = "列2"
    table.cell(1, 0).text = "值1"
    table.cell(1, 1).text = "值2"
    document.add_paragraph("表1 样例表格")
    document.add_heading("参考文献", level=1)
    document.add_paragraph("[1] 张三. 样例文献标题[J]. 样例期刊, 2024.")
    document.save(str(OUTPUT_DIR / name))


def build_rule_texts() -> None:
    rules = {
        "graduate_rules.txt": "A4纸，上2.5厘米，下2.5厘米，左3厘米，右2.5厘米。正文宋体小四，1.5倍行距，首行缩进2字符。",
        "journal_rules.txt": "正文Times New Roman 12pt，图表题注10.5pt，参考文献悬挂缩进0.74厘米。",
        "full_thesis_rules.txt": "一级标题黑体三号居中，二级标题黑体四号左对齐，页码页脚居中，目录显示3级标题。",
    }
    for filename, content in rules.items():
        (OUTPUT_DIR / filename).write_text(content, encoding="utf-8")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    build_thesis_sample("sample-basic.docx", "论文格式样例一")
    build_thesis_sample("sample-figures.docx", "论文格式样例二")
    build_thesis_sample("sample-references.docx", "论文格式样例三")
    build_rule_texts()
    print(f"Sample docs written to: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
