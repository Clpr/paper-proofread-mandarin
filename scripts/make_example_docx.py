#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成随技能附带的完全虚构示例论文（docx），用于演示校对报告。

重要声明：
- 本文作者、单位、数据、结论、参考文献全部为虚构占位内容，如有雷同纯属巧合。
- 文中刻意植入若干典型文字错误（错别字、标点、语法、用词不一致、数字用法、
  摘要漏译、参考文献拼写/重复/不符等），用于演示校对报告如何呈现问题。
- 运行: python make_example_docx.py  → 输出 examples/示例论文-茶叶品质分级.docx
"""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

OUT = Path(__file__).resolve().parents[1] / "examples" / "示例论文-茶叶品质分级.docx"


def add_para(doc, text, align=None, size=10.5, bold=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    run.font.size = Pt(size)
    run.bold = bold
    if align is not None:
        p.alignment = align
    return p


def add_body(doc, text):
    p = add_para(doc, text)
    p.paragraph_format.first_line_indent = Cm(0.74)
    p.paragraph_format.line_spacing = 1.5
    return p


def add_heading_text(doc, text):
    p = add_para(doc, text, bold=True)
    p.paragraph_format.space_before = Pt(6)
    return p


def main():
    doc = Document()
    C = WD_ALIGN_PARAGRAPH.CENTER

    add_para(doc, "基于近红外光谱与集成学习的茶叶品质快速分级方法研究", align=C, size=15, bold=True)
    add_para(doc, "Rapid Grading of Tea Quality Based on Near-Infrared Spectroscopy and Ensemble Learning", align=C, size=12, bold=True)
    add_para(doc, "李明轩1,2，陈晓雨2，赵一帆1", align=C, size=11)
    add_para(doc, "（1. 江南农林大学 茶学与食品科学学院，江苏 南京 210095；2. 华中医药大学 信息科学与工程学院，湖北 武汉 430074）", align=C, size=9)

    add_para(doc, "摘要：为实现茶叶品质的快速、无损分级，本文提出一种基于近红外光谱与集成学习的分级方法。首先对原始光谱进行预处理，消除噪声干扰；然后提取特征波段并采用随机森林、支持向量机等算法构建预测模型；最后在茶样数据集上进行验证。结果表明，所提方法的平均准确率达到 93.6%，比单一模型提高约 5%～10%，为茶叶品质的无损检测提供了新的思路。", bold=True)
    add_para(doc, "关键词：茶叶；近红外光谱；集成学习；品质分级", bold=True)

    add_para(doc, "Abstract: To realize rapid and non-destructive grading of tea leaves, a grading method based on near-infrared spectroscopy and ensemble learning was proposed. A random forest model was built, and then the spectra were preprocessed to remove noise. The results show that the proposed method outperforms single models by 5%–10%, providing a new approach for non-destructive evaluation of tea.", align=C)
    add_para(doc, "Key words: tea leaves; near-infrared spectroscopy; ensemble learning; quality grading; machine learning", align=C)

    add_heading_text(doc, "1 引言")
    add_body(doc, "茶叶品质的快速、无损检测是茶叶加工和贸易中的关键环节。传统的感官审评方法依赖人工经验，主观性强、效率低；化学分析方法虽然准确，但耗时长、成本高。近红外光谱技术具有速度快、成本低、操作简便，在农产品品质检测领域得到了广泛应用。")
    add_body(doc, "研究表明，光谱信号的振辐信息与茶叶中茶多酚、氨基酸等成分含量密切相关[1]。")
    add_body(doc, "目前，已有研究者将分类模型应用于茶叶品质评价，并取得了良好效果[2,4]。")

    add_heading_text(doc, "2 材料与方法")
    add_heading_text(doc, "2.1 样品制备")
    add_body(doc, "试验所用茶样共 300 份，按照外形和内质分为“特级、一级、二级三个等级，每个等级 100 份。")
    add_heading_text(doc, "2.2 光谱采集与预处理")
    add_body(doc, "采用近红外光谱仪采集茶样的漫反射光谱，波长范围为 900-1700 nm，扫描 32 次取平均。原始光谱包含大量噪声和基线漂移，通过 Savitzky-Golay 平滑和标准正态变量变换预处理，使光谱信噪比得到提升。")
    add_body(doc, "为考察仪器稳定性，随机选取其中三、四个代表性茶样用于重复性检验。")
    table = doc.add_table(rows=4, cols=2)
    table.style = "Table Grid"
    data = [
        ["波段范围/nm", "主要信息"],
        ["900～1100", "水分与含氢基团信息"],
        ["1100～1400", "糖类与酚类特征吸收"],
        ["1400～1700", "蛋白质与氨基酸信息"],
    ]
    for ri, row in enumerate(data):
        for ci, text in enumerate(row):
            cell = table.cell(ri, ci)
            cell.text = ""
            run = cell.paragraphs[0].add_run(text)
            run.font.name = "Times New Roman"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            run.font.size = Pt(10)
            if ri == 0:
                run.bold = True
    add_para(doc, "表1 光谱波段划分", align=C, size=9)

    add_heading_text(doc, "2.3 模型构建")
    add_body(doc, "在特征提取的基础上，分别采用随机森林,支持向量机和极限梯度提升三种算法构建预测模型。结果表明，随机森林预测模型的效果最优，其预测精度明显优于另外两种模型。")

    add_heading_text(doc, "3 结果与分析")
    add_heading_text(doc, "3.1 不同预处理方法对模型性能的影响")
    add_body(doc, "实验结果表明，不同预处理方法对模型性能有显著影响。原始光谱直接建模的准确率为 85.2%，经过平滑和标准化预处理后，准确率提高到 93.6%，实验结果直接反应了预处理方法的有效性。")
    add_heading_text(doc, "3.2 集成模型与单一模型的对比")
    add_body(doc, "与单一模型相比，集成预报模型在准确率和稳定性方面均有明显提升。此外，该模型对噪声的鲁棒性更强，拟和效果更好。")
    add_body(doc, "针对茶叶病害识别问题，有研究者提出了基于深度学习的识别方法[5]，本文方法与其思路类似。")

    add_heading_text(doc, "4 结论")
    add_body(doc, "本文提出了一种基于近红外光谱与集成学习的茶叶品质快速分级方法。该方法预处理简单、识别速度快，平均准确率达到 93.6%，比单一模型提高约百分之5～百分之10，在茶叶生产与贸易中具有广阔的应用前景。")

    add_heading_text(doc, "参考文献")
    refs = [
        "[1] 张伟, 李娜. 近红外光谱分析技术及其应用[J]. 光谱学学报, 2020, 40(3): 215-222.",
        "[2] Wang H, Liu Y. A review of ensemble learning methods[J]. Journal of Machine Learning, 2019, 45(2): 101-110.",
        "[3] Chen X, Wu Q. Spectral preprocessing for tea quality analysis[J]. Food Analytical Methods, 2021, 36(4): 301-308.",
        "[4] 刘洋, 王芳. 随机森林算法研究进展[J]. 计算机应用研究, 2018, 35(7): 1933-1939.",
        "[5] 赵强, 孙丽. 土壤重金属污染评价方法研究[J]. 环境科学, 2019, 40(5): 2210-2218.",
        "[6] Wang H, Liu Y. A review of ensemble learning methods[J]. Journal of Machine Learning, 2019, 45(2): 101-110.",
        "[7] Wnag T, Zhou M. Feature selection for spectral data[J]. Chemometrics Letters, 2020, 28(1): 55-61.",
        "[8] 陈刚, 黄敏. 茶叶品质无损检测技术研究进展[J]. 茶学通报, 2022, 44(2): 145-153.",
    ]
    for r in refs:
        add_para(doc, r, size=9)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT))
    print(f"已生成示例论文: {OUT}")


if __name__ == "__main__":
    main()
