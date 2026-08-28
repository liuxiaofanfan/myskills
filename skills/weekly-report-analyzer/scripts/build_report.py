#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
周报质量分析报告 -> Word(.docx) 生成脚本（纯标准库，不依赖 python-docx）。

用法:
    python build_report.py <analysis.json> <output.docx>

输入 analysis.json 结构（由技能在分析阶段生成）:
{
  "title": "项目管理汇总周报 — 质量分析报告",
  "period": "2026.8.17~2026.8.22",
  "generated": "2026-08-28",
  "total_score": 78,
  "pass_threshold": 95,
  "verdict": "未达标（需修改后重新分析）",
  "summary": "一段整体评价",
  "dimensions": [
    {"name": "卡点描述质量", "full": 25, "score": 18, "comment": "整体偏冗长"}
  ],
  "items": [
    {
      "seq": 1,
      "project": "991'互联网+'",
      "issues": [
        {"column": "卡点", "problem": "写得太过繁杂", "suggestion": "建议改为：..."}
      ]
    }
  ],
  "overall_suggestions": ["整体建议 1", "整体建议 2"]
}

说明: 文本中的换行符 \n 会被渲染为段落换行，无需额外处理。
"""

import sys
import json
import zipfile
import html

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# 中文字体（微软雅黑）
FONT = "Microsoft YaHei"

# 颜色
GREEN = "00B050"   # 达标
RED = "C00000"     # 未达标
BLUE = "2E5B9F"    # 标题深蓝
GRAY = "595959"    # 次要文字
HEADER_FILL = "D9E2F3"  # 表头浅蓝


def esc(text):
    return html.escape(str(text), quote=False)


def run(text, bold=False, size=22, color="000000", italic=False):
    """一个 <w:r> 文本片段"""
    rpr = []
    rpr.append('<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>' % (FONT, FONT, FONT))
    if bold:
        rpr.append("<w:b/>")
    if italic:
        rpr.append("<w:i/>")
    rpr.append('<w:color w:val="%s"/>' % color)
    rpr.append('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size, size))
    return '<w:r><w:rPr>%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % (
        "".join(rpr), esc(text)
    )


def paragraph(text_or_runs, align=None, before=0, after=120, indent=None,
              bold=False, size=22, color="000000", italic=False):
    """一个段落。text_or_runs 为字符串或 run XML 片段列表。

    字符串时可用 bold/size/color/italic 定制默认样式；
    传入 run 列表时完全由调用方控制样式。
    """
    ppr = []
    if align:
        ppr.append('<w:jc w:val="%s"/>' % align)
    if indent:
        ppr.append('<w:ind w:left="%d"/>' % indent)
    ppr.append('<w:spacing w:before="%d" w:after="%d" w:line="300" w:lineRule="auto"/>' % (before, after))
    if isinstance(text_or_runs, str):
        text_or_runs = [run(text_or_runs, bold=bold, size=size, color=color, italic=italic)]
    runs = "".join(text_or_runs)
    return '<w:p><w:pPr>%s</w:pPr>%s</w:p>' % ("".join(ppr), runs)


def heading(text, level=1, color=BLUE):
    size = {1: 32, 2: 26, 3: 24}.get(level, 24)
    before = {1: 360, 2: 240, 3: 180}.get(level, 180)
    return paragraph(text, bold=True, size=size, color=color, before=before, after=120)


def table(headers, rows, widths, header_fill=HEADER_FILL):
    """简单表格。headers: [str], rows: [[str]], widths: [dxa]"""
    grid = "".join('<w:gridCol w:w="%d"/>' % w for w in widths)
    border = '<w:top w:val="single" w:sz="4" w:color="BFBFBF"/><w:left w:val="single" w:sz="4" w:color="BFBFBF"/><w:bottom w:val="single" w:sz="4" w:color="BFBFBF"/><w:right w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideH w:val="single" w:sz="4" w:color="BFBFBF"/><w:insideV w:val="single" w:sz="4" w:color="BFBFBF"/>'

    def cell_xml(text, width, fill=None, bold=False):
        shd = '<w:shd w:val="clear" w:fill="%s"/>' % fill if fill else ""
        tcpr = '<w:tcW w:w="%d" w:type="dxa"/><w:vAlign w:val="center"/>%s<w:tcMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tcMar>' % (width, shd)
        return '<w:tc><w:tcPr>%s</w:tcPr>%s</w:tc>' % (tcpr, paragraph(text, bold=bold, after=0))

    trs = []
    if headers:
        trs.append('<w:tr>%s</w:tr>' % "".join(
            cell_xml(h, widths[i], fill=header_fill, bold=True) for i, h in enumerate(headers)
        ))
    for row in rows:
        trs.append('<w:tr>%s</w:tr>' % "".join(
            cell_xml(row[i] if i < len(row) else "", widths[i]) for i in range(len(widths))
        ))

    tblpr = '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>%s</w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' % border
    return '<w:tbl>%s<w:tblGrid>%s</w:tblGrid>%s</w:tbl>' % (tblpr, grid, "".join(trs))


def empty_paragraph():
    return '<w:p/>'


def build_document(data):
    body = []

    # 标题
    body.append(paragraph([run(data.get("title", "周报质量分析报告"), bold=True, size=36, color=BLUE)],
                         align="center", before=120, after=120))

    # 周期 / 生成日期
    meta = []
    if data.get("period"):
        meta.append("报告周期：%s" % data["period"])
    if data.get("generated"):
        meta.append("分析日期：%s" % data["generated"])
    if meta:
        body.append(paragraph("    ".join(meta), align="center", size=20, color=GRAY, after=240))

    # 总分
    total = data.get("total_score", 0)
    threshold = data.get("pass_threshold", 95)
    passed = total >= threshold
    score_color = GREEN if passed else RED
    body.append(paragraph([run("总分 ", bold=True, size=28, color="000000"),
                           run(str(total), bold=True, size=56, color=score_color),
                           run(" / 100", bold=False, size=24, color=GRAY)],
                          align="center", before=120, after=80))
    verdict = data.get("verdict", "达标" if passed else "未达标")
    body.append(paragraph([run(verdict, bold=True, size=26, color=score_color)],
                          align="center", after=200))

    # 整体评价
    if data.get("summary"):
        body.append(heading("一、整体评价", level=2))
        for seg in str(data["summary"]).split("\n"):
            body.append(paragraph(seg, size=22, after=80))

    # 维度得分表
    dims = data.get("dimensions", [])
    if dims:
        body.append(heading("二、分维度得分", level=2))
        rows = []
        for d in dims:
            rows.append([d.get("name", ""), "%d" % d.get("score", 0), "%d" % d.get("full", 0),
                         d.get("comment", "")])
        body.append(table(["评分维度", "得分", "满分", "评语"], rows, [2600, 900, 900, 4800]))
        body.append(empty_paragraph())

    # 逐项目问题明细
    items = data.get("items", [])
    if items:
        body.append(heading("三、逐项目问题与修改建议", level=2))
        for item in items:
            title = "序号 %s · %s" % (item.get("seq", ""), item.get("project", ""))
            body.append(heading(title, level=3, color="000000"))
            issues = item.get("issues", [])
            if not issues:
                body.append(paragraph("该项内容基本合格，无需修改。", size=22, color=GREEN, after=80))
            for issue in issues:
                col = issue.get("column", "")
                body.append(paragraph([run("【%s】" % col, bold=True, size=22, color=RED)],
                                      after=40))
                if issue.get("problem"):
                    body.append(paragraph([run("问题：", bold=True, size=22, color="000000"),
                                           run(str(issue["problem"]), size=22, color="000000")],
                                          indent=200, after=40))
                if issue.get("suggestion"):
                    body.append(paragraph([run("建议：", bold=True, size=22, color="0070C0"),
                                           run(str(issue["suggestion"]), size=22, color="000000")],
                                          indent=200, after=120))

    # 整体建议
    suggestions = data.get("overall_suggestions", [])
    if suggestions:
        body.append(heading("四、整体改进建议", level=2))
        for i, s in enumerate(suggestions, 1):
            body.append(paragraph([run("%d. " % i, bold=True, size=22, color="000000"),
                                   run(str(s), size=22, color="000000")],
                                  after=80))

    # 页脚说明
    body.append(paragraph("— 本报告由 AI 周报质量分析技能自动生成，满分 100 分，%d 分以上方可汇报 —" % threshold,
                          align="center", size=18, color=GRAY, before=360))

    sectpr = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
              '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
              'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>')

    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="%s"><w:body>%s%s</w:body></w:document>') % (
        W_NS, "".join(body), sectpr
    )


STYLES_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:eastAsia="Microsoft YaHei"/>
        <w:sz w:val="22"/><w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>'''

CONTENT_TYPES_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>'''

RELS_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''


def main():
    if len(sys.argv) != 3:
        print("用法: python build_report.py <analysis.json> <output.docx>", file=sys.stderr)
        sys.exit(1)

    with open(sys.argv[1], "r", encoding="utf-8") as f:
        data = json.load(f)

    document_xml = build_document(data)

    with zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", STYLES_XML)

    print("OK -> %s" % sys.argv[2])


if __name__ == "__main__":
    main()
