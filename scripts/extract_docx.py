#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""提取 .docx 全部段落文本（含表格），按顺序编号，供校对模型读取。

用法:
    python extract_docx.py 论文.docx [输出.txt]

说明:
- 只在本机读取文件，不访问网络。
- 输出文件默认与 docx 同名、同目录，扩展名为 .extracted.txt；
  若给定第二个参数，则写到指定路径。
- 段落编号为从 1 开始的序号；表格行以 [表N-Rxx] 标注。
- 控制台只打印统计信息与输出路径，不打印正文内容。
"""

import sys
from pathlib import Path

from docx import Document


def main() -> int:
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    src = Path(sys.argv[1])
    if not src.exists():
        print(f"文件不存在: {src}")
        return 1
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else src.with_suffix(".extracted.txt")

    doc = Document(str(src))
    lines = []

    # 段落：编号 + 文本
    for i, p in enumerate(doc.paragraphs, 1):
        lines.append(f"[{i:03d}] {p.text}")

    # 表格：每行一格，标注表格序号与行号
    for ti, table in enumerate(doc.tables, 1):
        lines.append(f"[表{ti}]")
        for ri, row in enumerate(table.rows, 1):
            cells = [c.text.replace("\n", " ").strip() for c in row.cells]
            lines.append(f"[表{ti}-R{ri:02d}] " + " | ".join(cells))

    out.write_text("\n".join(lines), encoding="utf-8")
    print(f"段落数: {len(doc.paragraphs)}")
    print(f"表格数: {len(doc.tables)}")
    print(f"已写入: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
