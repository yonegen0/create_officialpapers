"""Read Word paragraphs and tables in order; restore résumé Markdown."""
from __future__ import annotations
import io
import re
from dataclasses import dataclass
from urllib.parse import quote
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.hyperlink import Hyperlink
from .errors import ConversionError
from .parser import parse_markdown

KEYS = ("勤務先", "在籍期間", "雇用形態", "事業内容", "会社規模")
ROLE = ("職種・期間", "身につけた能力／経験・主な業務")
SKILL = ("経験・能力", "内容")
SECTIONS = {"職務要約", "職務経歴", "主な経験・強み", "活かせる経験・スキル", "資格", "自己PR"}
SUBHEADS = {"主な成果", "主な実績", "担当業務", "業務内容", "主な業務", "工夫した点",
            "身につけた能力", "身につけたスキル", "取り組み", "成果", "実績", "課題", "改善内容"}
PERIOD = r"\d{4}年\s*\d{1,2}月\s*[～〜－-]\s*(?:現在|\d{4}年\s*\d{1,2}月)"
SPECIAL = re.compile(r"([\\!\"#$%&'()*+,\-./:;<=>?@\[\]^_\x60{|}~])")


@dataclass(frozen=True)
class Extraction:
    markdown: str
    warnings: tuple[str, ...]
    compatible: bool
    characters: int
    headings: int
    tables: int
    list_items: int


def escape(text):
    return SPECIAL.sub(r"\\\1", text)


def fence(text):
    mark = chr(96) * max(3, 1 + max((len(m) for m in re.findall(r"\x60+", text)), default=0))
    return mark + "\n" + text + "\n" + mark


def numbering(p, doc):
    name = p.style.name if p.style else ""
    props = p._p.pPr
    numpr = props.numPr if props is not None else None
    style = p.style
    while numpr is None and style is not None:
        sp = style.element.find(qn("w:pPr"))
        numpr = sp.find(qn("w:numPr")) if sp is not None else None
        style = style.base_style
    level = int(name[-1]) - 1 if name.startswith(("List Bullet", "List Number")) and name[-1:] in ("2", "3") else 0
    if numpr is None:
        return (name.startswith("List Number"), level, 1, name, False) if name.startswith(("List Bullet", "List Number")) else None
    nid = numpr.find(qn("w:numId"))
    if nid is None or nid.get(qn("w:val")) == "0":
        return None
    key = nid.get(qn("w:val"))
    ilvl = numpr.find(qn("w:ilvl"))
    if ilvl is not None:
        level = max(level, int(ilvl.get(qn("w:val"))))
    try:
        root = doc.part.numbering_part.element
        num = next(n for n in root.findall(qn("w:num")) if n.get(qn("w:numId")) == key)
        aid = num.find(qn("w:abstractNumId")).get(qn("w:val"))
        abstract = next(n for n in root.findall(qn("w:abstractNum")) if n.get(qn("w:abstractNumId")) == aid)
        lv = next((n for n in abstract.findall(qn("w:lvl")) if n.get(qn("w:ilvl")) == str(level)), None)
        if lv is None:
            lv = abstract.find(qn("w:lvl"))
        start = int(lv.find(qn("w:start")).get(qn("w:val")))
        fmt = lv.find(qn("w:numFmt")).get(qn("w:val"))
        for ov in num.findall(qn("w:lvlOverride")):
            if ov.get(qn("w:ilvl")) in (str(level), "0"):
                v = ov.find(qn("w:startOverride"))
                if v is not None:
                    start = int(v.get(qn("w:val")))
        return fmt != "bullet", level, start, key, fmt not in ("bullet", "decimal")
    except (AttributeError, KeyError, StopIteration, ValueError):
        return name.startswith("List Number"), level, 1, key, True


class Converter:
    def __init__(self, doc):
        self.doc = doc
        self.warnings = []
        self.parts = []
        self.expected = []
        self.section = ""
        self.company = False
        self.tasks = False
        self.counters = {}
        self.list_specs = []
        self.tables = self.headings = self.list_items = 0
        self.resume = False

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    def emit(self, md, kind, value):
        self.parts.append((md, kind))
        self.expected.append((kind, value))

    def inline(self, p, decorate=True):
        chunks = []
        for item in p.iter_inner_content():
            if isinstance(item, Hyperlink):
                label, target = item.text, item.url
                if target.lower().startswith(("https://", "http://", "mailto:")) and "\n" not in label:
                    url = quote(target, safe=":/?#[]@!$&'*+,;=%-._~")
                    chunks.append("[" + escape(label) + "](" + url + ")")
                else:
                    chunks.append(escape(label))
                    self.warn("再現できないリンク先があります。表示文字列を保持しました。")
            else:
                value = item.text
                if not value:
                    continue
                escaped = escape(value)
                if decorate and (item.italic or item.bold) and value.strip() == value and "\n" not in value:
                    marker = "***" if item.italic and item.bold else "*" if item.italic else "**"
                    escaped = marker + escaped + marker
                chunks.append(escaped)
        return "".join(chunks)

    def paragraph(self, p, role=False):
        raw = p.text
        text = raw.strip()
        if not text:
            return
        style = p.style.name if p.style else ""
        num = numbering(p, self.doc)
        if num:
            ordered, level, start, key, uncertain = num
            if uncertain or level > 2:
                self.warn("番号付きリストの書式・階層を正規化しました。")
            level = min(max(0, level), 2)
            if not self.parts or self.parts[-1][1] != "list":
                if level:
                    self.warn("親項目のないリスト階層を正規化しました。")
                    level = 0
            counter = (key, level)
            n = self.counters.get(counter, start)
            if ordered:
                self.counters[counter] = n + 1
            marker = str(n) + ". " if ordered else "- "
            value = self.inline(p).replace("\n", "\n" + " " * (4 * level + len(marker)))
            self.emit("    " * level + marker + value, "list", text)
            self.list_specs.append((ordered, level + 1, n if ordered else None))
            self.list_items += 1
            return
        if text == "職務経歴書" and not self.parts:
            self.resume = True
            self.emit("# 職務経歴書", "meta_title", text)
            self.headings += 1
            return
        section = text.removeprefix("■").strip()
        if not role and "\n" not in text and (text.startswith("■") or (self.resume and section in SECTIONS)):
            self.section, self.company, self.tasks = section, False, False
            label = text if text.startswith("■") else "■ " + text
            self.emit("## " + escape(label), "heading", label)
            self.headings += 1
            return
        if text == "【主な業務】":
            self.tasks = True
            self.emit(escape(text), "heading", text)
            self.headings += 1
            return
        if self.tasks and text.startswith("・") and len(text) > 1:
            value = text[1:]
            inline = self.inline(p)
            self.emit("- " + (inline[1:] if inline.startswith("・") else escape(value)), "list", value)
            self.list_specs.append((False, 1, None))
            self.list_items += 1
            return
        self.tasks = False
        if "\n" not in text and (re.fullmatch(r"【[^】]+】", text)
                or (self.section == "主な経験・強み" and re.match(r"^[①-⑳]", text))
                or (role and (text in SUBHEADS or any(text.startswith(s + sep) for s in SUBHEADS for sep in ("：", ":"))))):
            self.emit("### " + escape(text), "heading", text)
            self.headings += 1
            return
        m = re.fullmatch(r"Heading ([1-9])", style)
        if m and not role and "\n" not in text:
            self.emit("#" * min(3, int(m.group(1))) + " " + self.inline(p, False), "heading", text)
            self.headings += 1
            return
        kind = "paragraph"
        if all(k.startswith("meta_") for k, _ in self.expected):
            if re.fullmatch(r"\d{4}年\d{1,2}月(?:\d{1,2}日)?現在", text):
                kind = "meta_date"
            elif re.match(r"^氏名[：:]\s*\S", text):
                kind = "meta_name"
        if "\n\n" in raw or "\t" in raw or raw != text:
            self.warn("段落内の特殊な空白・改行を原文形式で保持しました。")
            self.emit(fence(raw), "code", raw + "\n")
        else:
            self.emit(self.inline(p), kind, text)

    def fallback(self, table):
        seen = set()
        def read(t):
            result = []
            for row in t.rows:
                cells = []
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    cells.append("\n".join(i.text if isinstance(i, Paragraph) else read(i) for i in cell.iter_inner_content()))
                if cells:
                    result.append("\t".join(cells))
            return "\n".join(result)
        value = read(table)
        self.warn("複雑な表を原文テキストで保持しました。Word再生成時の表構造は保証されません。")
        self.emit(fence(value), "code", value + "\n")

    def table(self, t):
        self.tables += 1
        self.tasks = False
        rows = [tuple(row.cells) for row in t.rows]
        cells = [c for row in rows for c in row]
        if (not rows or not rows[0] or len({len(row) for row in rows}) != 1
                or len({c._tc for c in cells}) != len(cells) or any(c.tables for c in cells)):
            self.fallback(t)
            return
        values = [tuple(c.text for c in row) for row in rows]
        first = tuple(s.strip() for s in values[0])
        if first == ROLE and len(rows) > 1 and self.section == "職務経歴" and self.company:
            roles = []
            for left, right in rows[1:]:
                raw = left.text.strip()
                parenthesized = re.fullmatch(r"([^\n]+?)\s*\n?\s*（(" + PERIOD + r")）", re.sub(r"([～〜－-])\s*\n\s*", r"\1", raw))
                separate = re.fullmatch(r"(.+?)\n\s*(" + PERIOD + r")", re.sub(r"([～〜－-])\s*\n\s*", r"\1", raw))
                if parenthesized:
                    title, period = parenthesized.group(1) + "（" + parenthesized.group(2) + "）", None
                elif separate:
                    title, period = separate.groups()
                elif raw and "\n" not in raw:
                    title, period = raw, None
                else:
                    self.fallback(t)
                    return
                roles.append((title, period, right))
            for title, period, right in roles:
                heading = "職種：" + title
                self.emit("### " + escape(heading), "heading", heading)
                self.headings += 1
                if period:
                    self.emit(escape(period), "paragraph", period)
                self.tasks = False
                for p in right.paragraphs:
                    self.paragraph(p, True)
            self.tasks = False
            return
        company = len(first) == 2 and (first == ("項目", "内容") or first[0] in KEYS)
        skill = first == SKILL
        kind = "company" if company else "skill" if skill else "standard"
        header = first in (("項目", "内容"), SKILL)
        if any("\n" in v or "\t" in v or v != v.strip() for row in values for v in row):
            self.fallback(t)
            return
        data = values[1:] if header else values
        simple = (kind != "standard" and len(data) >= 2
                  and all(len(row) == 2 and all(v and "|" not in v and "　" not in v for v in row) for row in values)
                  and len({row[0] for row in data}) == len(data)
                  and (not company or all(row[0] in KEYS for row in data)))
        if simple:
            md = "\n".join("　".join(row) for row in values)
        else:
            if company and not header:
                values.insert(0, ("項目", "内容"))
                header = True
            if not header and kind == "standard":
                header = bool(rows[0][0]._tc.getparent().xpath("./w:trPr/w:tblHeader"))
            if not header:
                if kind == "standard" and len(values) >= 2 and all(all(v and v == v.strip() for v in row) for row in values):
                    candidate = "\n".join("\t".join(row) for row in values)
                    parsed = parse_markdown(candidate)
                    if len(parsed.blocks) == 1 and parsed.blocks[0].kind == "table" and parsed.blocks[0].table_type == "standard":
                        self.emit(candidate, "table", (kind, tuple(values)))
                        return
                self.fallback(t)
                return
            mdrows = ["| " + " | ".join(escape(v) for v in row) + " |" for row in values]
            mdrows.insert(1, "| " + " | ".join("---" for _ in values[0]) + " |")
            md = "\n".join(mdrows)
        self.emit(md, "table", (kind, tuple(values)))
        if company:
            self.company = self.section == "職務経歴"

    def finish(self):
        out, prev = "", ""
        for md, kind in self.parts:
            if out:
                out += "\n" if prev == kind == "list" else "\n\n\n" if prev == kind == "table" else "\n\n"
            out += md
            prev = kind
        if not out.strip():
            raise ConversionError("変換できる本文がありません。")
        markdown = out + "\n"
        try:
            parsed = parse_markdown(markdown)
            actual = []
            for b in parsed.blocks:
                if b.kind == "table":
                    actual.append(("table", (b.table_type, tuple(tuple("".join(s.text for s in c) for c in row) for row in b.rows))))
                else:
                    actual.append(("paragraph" if b.kind == "meta_end" else b.kind, "".join(s.text for s in b.spans)))
            list_numbers = {}
            specs = []
            for b in parsed.blocks:
                if b.kind == "list":
                    number = list_numbers.get(b.list_id, b.start)
                    specs.append((b.ordered, b.level, number if b.ordered else None))
                    list_numbers[b.list_id] = number + 1
            if specs != self.list_specs:
                self.warn("箇条書きの番号・階層を既存パーサーで完全に復元できません。")
            if actual != self.expected:
                self.warn("既存Markdownパーサーで再解析した構造または本文が一致しません。再生成前に確認してください。")
            for w in parsed.warnings:
                self.warn(w)
        except ConversionError as exc:
            self.warn("既存Markdownパーサーで再解析できません：" + str(exc))
        if not self.resume:
            self.warn("職務経歴書形式と判定できません。Word再生成時の互換性は保証されません。")
        return Extraction(markdown, tuple(self.warnings), not self.warnings, len(markdown),
                          self.headings, self.tables, self.list_items)


def extract(data: bytes) -> Extraction:
    try:
        doc = Document(io.BytesIO(data))
        converter = Converter(doc)
        for item in doc.iter_inner_content():
            if isinstance(item, Paragraph):
                converter.paragraph(item)
            else:
                converter.table(item)
        body = doc.element.body
        if body.xpath(".//w:drawing | .//w:pict | .//w:txbxContent | .//w:object"):
            converter.warn("画像・図形・テキストボックスは変換対象外です。")
        if body.xpath(".//w:ins | .//w:del | .//w:commentRangeStart | .//w:footnoteReference | .//w:endnoteReference | .//w:sdt"):
            converter.warn("変更履歴・コメント・脚注などは完全には抽出されません。")
        for section in doc.sections:
            for story in (section.header, section.footer, section.first_page_header, section.first_page_footer,
                          section.even_page_header, section.even_page_footer):
                if any(p.text.strip() and not any("PAGE" in (x.text or "") for x in p._p.xpath(".//w:instrText"))
                       for p in story.paragraphs) or story.tables:
                    converter.warn("ヘッダー・フッターの本文は抽出対象外です。")
        return converter.finish()
    except ConversionError:
        raise
    except Exception as exc:
        raise ConversionError("Wordを読み取れません。破損・保護・非対応形式を確認してください。") from exc
