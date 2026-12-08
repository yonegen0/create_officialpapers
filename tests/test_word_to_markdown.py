from io import BytesIO
from pathlib import Path

from docx import Document
from markdown_to_word.docx_renderer import render_docx
from markdown_to_word.parser import parse_markdown
from markdown_to_word.word_to_markdown import extract


def bytes_of(doc):
    f = BytesIO()
    doc.save(f)
    return f.getvalue()


def visible(doc):
    result = []
    for item in doc.iter_inner_content():
        if hasattr(item, "rows"):
            result.append(tuple(tuple(c.text.replace("\n", "") for c in r.cells) for r in item.rows))
        else:
            result.append(item.text)
    return result


def test_sample_roundtrip():
    source = (Path(__file__).parents[1] / "docs" / "サンプル_架空.md").read_text(encoding="utf-8")
    word = render_docx(parse_markdown(source))
    converted = extract(bytes_of(word))
    parsed = parse_markdown(converted.markdown)
    assert sum(b.table_type == "company" for b in parsed.blocks if b.kind == "table") == 2
    assert sum(b.table_type == "skill" for b in parsed.blocks if b.kind == "table") == 1
    assert visible(render_docx(parsed)) == visible(word)


def test_multiple_roles_periods_and_special_characters():
    md = """# 職務経歴書

氏名：山田 花子

## ■ 職務経歴

勤務先　A社
在籍期間　2021年4月～現在

### 職種：受付（2021年4月～2023年9月）

【主な業務】

- C++ と A_B
- 受発注

### 職種：営業事務

2023年10月～現在

【主な業務】

- 電話対応

勤務先　B社
在籍期間　2020年1月～2021年3月

### 職種：事務

【主な業務】

- 資料作成

## ■ 活かせる経験・スキル

| 経験・能力 | 内容 |
|---|---|
| Excel | A\\|B |

## ■ 自己PR

\\# 記号 \\* \\_ \\[abc\\] C++

以上
"""
    word = render_docx(parse_markdown(md))
    result = extract(bytes_of(word))
    assert result.markdown.count("### 職種：") == 3
    assert "2021年4月～2023年9月" in result.markdown
    parsed = parse_markdown(result.markdown)
    assert visible(render_docx(parsed)) == visible(word)


def test_complex_table_keeps_cell_once_and_warns():
    doc = Document()
    doc.add_paragraph("前の段落")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(1, 0)).text = "結合セル"
    table.cell(0, 1).text = "A"
    table.cell(1, 1).text = "B"
    doc.add_paragraph("後の段落")
    result = extract(bytes_of(doc))
    assert result.markdown.count("結合セル") == 1
    assert result.markdown.index("前の段落") < result.markdown.index("結合セル") < result.markdown.index("後の段落")
    assert not result.compatible
    assert result.warnings
