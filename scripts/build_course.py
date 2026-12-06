"""Build VKR's individual course report from the teacher's original DOCX."""
import argparse
from pathlib import Path
import re
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor


REPO = Path(__file__).resolve().parents[1]
SECTIONS = REPO / "Разделы"
SOURCES = [
    SECTIONS / "00_Вводная_часть.md",
    SECTIONS / "01_Исследовательский_раздел.md",
    SECTIONS / "02_Аналитический_раздел.md",
    SECTIONS / "03_Заключение.md",
    REPO / "Источники.md",
]
FIGURE_WIDTH = {"asis_search": 230, "tobe_upload": 222, "tobe_search": 232, "architecture": 221}
LANDSCAPE_START = (
    "Для графического представления процесса выбрана",
    "Преимуществом Open WebUI для рассматриваемой задачи",
    "На рисунке 2.2 представлена",
    "На рисунке 2.3 представлена",
    "На структурной схеме предусматривается",
    "Поисковый индекс рассматривается как производная структура.",
)
LANDSCAPE_END = (
    "Представленная логика позволяет выделить операции",
    "Сведения приведены по источникам [6], [8–13].",
    "### 2.3.2 ",
    "В модели TO-BE обработка запроса",
    "На этапе учебного проектирования допустимо размещение",
    "Для сохранности данных предусматривается",
)
COLUMN_WIDTHS = {
    "terms": (33, 67), "abbreviations": (36, 64),
    "1.1": (25, 33, 42), "1.2": (33, 67), "1.3": (22, 23, 24, 31),
    "1.4": (32, 68), "1.5": (27, 35, 38), "1.6": (21, 26, 27, 26),
    "1.7": (28, 37, 35), "1.8": (30, 34, 36), "1.9": (13, 87),
    "1.10": (13, 87), "1.11": (35, 21, 44),
    "2.1": (40, 20, 23, 17), "2.2": (31, 48, 21), "2.3": (32, 68),
    "2.4": (32, 68), "2.5": (30, 31, 39), "2.6": (23, 36, 41),
    "2.7": (25, 31, 44), "2.8": (24, 22, 24, 30), "2.9": (30, 70),
}
CENTER, LEFT, JUSTIFY = WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY


def element(tag, **attrs):
    node = OxmlElement(tag)
    prefix = tag.split(":")[0]
    for key, value in attrs.items():
        name = key if ":" in key else f"{prefix}:{key}"
        node.set(qn(name), str(value))
    return node


def format_font(font, size=14, bold=False):
    font.name = "Times New Roman"
    font.size = Pt(size)
    font.color.rgb = RGBColor(0, 0, 0)
    font.bold = bold
    font.italic = False


def style(document, name, align=LEFT, indent=0, before=0, after=0,
          keep=False, bold=False, outline=None):
    if name in document.styles:
        result = document.styles[name]
        for tag in ("w:pPr", "w:rPr"):
            old = result.element.find(qn(tag))
            if old is not None:
                result.element.remove(old)
    else:
        result = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    result.base_style = document.styles["Normal"]
    format_font(result.font, bold=bold)
    result.element.get_or_add_rPr().append(element("w:lang", val="ru-RU"))
    paragraph = result.paragraph_format
    paragraph.alignment = align
    paragraph.first_line_indent = Mm(indent)
    paragraph.space_before = Pt(before)
    paragraph.space_after = Pt(after)
    paragraph.line_spacing = 1.0
    paragraph.widow_control = True
    paragraph.keep_with_next = keep
    paragraph.keep_together = keep
    if outline is not None:
        result.element.get_or_add_pPr().append(element("w:outlineLvl", val=outline))
    return result


def setup_styles(document):
    style(document, "Report Text", JUSTIFY, 12.5)
    style(document, "Report Front Heading", CENTER, after=8, keep=True, bold=True)
    style(document, "Heading 1", CENTER, after=6, keep=True, outline=0)
    style(document, "Heading 2", LEFT, 12.5, before=9, after=5, keep=True, bold=True, outline=1)
    style(document, "Heading 3", LEFT, 12.5, before=6, after=4, keep=True, bold=True, outline=2)
    style(document, "Report Table Text")
    style(document, "Report Table Caption", before=8, after=4, keep=True)
    style(document, "Report Image", CENTER, before=5, after=0, keep=True)
    style(document, "Report Figure Caption", CENTER, before=5, after=8)
    style(document, "Report Equation", CENTER, before=5, after=5)
    style(document, "Report Footer", CENTER)
    biblio = style(document, "Report Reference", LEFT, -8, after=5)
    biblio.paragraph_format.left_indent = Mm(8)
    biblio.paragraph_format.tab_stops.add_tab_stop(Mm(8))
    bullet = style(document, "Report Bullet", LEFT, -5)
    bullet.paragraph_format.left_indent = Mm(17.5)
    bullet.paragraph_format.tab_stops.add_tab_stop(Mm(17.5))
    for level in (1, 2):
        toc = style(document, f"TOC {level}", after=4)
        toc.paragraph_format.left_indent = Mm(0 if level == 1 else 7)
        toc.paragraph_format.tab_stops.add_tab_stop(Mm(165), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    for name in ("Hyperlink", "FollowedHyperlink"):
        if name not in document.styles:
            document.styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
        hyper = document.styles[name]
        format_font(hyper.font)
        hyper.font.underline = False


def add_field(paragraph, code, cached=""):
    paragraph.add_run()._r.append(element("w:fldChar", fldCharType="begin"))
    instruction = element("w:instrText", **{"xml:space": "preserve"})
    instruction.text = f" {code} "
    paragraph.add_run()._r.append(instruction)
    paragraph.add_run()._r.append(element("w:fldChar", fldCharType="separate"))
    paragraph.add_run(cached)
    paragraph.add_run()._r.append(element("w:fldChar", fldCharType="end"))


def fit_section(section, landscape):
    section.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    section.page_width = Mm(297 if landscape else 210)
    section.page_height = Mm(210 if landscape else 297)


def append_section(document, landscape):
    section = document.add_section(WD_SECTION_START.NEW_PAGE)
    fit_section(section, landscape)
    section.different_first_page_header_footer = False
    # The paragraph ending the preceding section has no printable content.
    marker = document.paragraphs[-1]
    marker.paragraph_format.space_before = Pt(0)
    marker.paragraph_format.space_after = Pt(0)
    marker.paragraph_format.line_spacing = Pt(1)


def prepare_template(template):
    document = Document(template)
    body = document.element.body
    cover = document.paragraphs[:28]
    if not (cover[0].text == "ШАБЛОН" and "АВТОМАТИЗИРОВАННАЯ СИСТЕМА" in cover[8].text
            and cover[14].text == "ПРЕДВАРИТЕЛЬНОЕ ПРОЕКТНОЕ РЕШЕНИЕ"
            and cover[16].text.startswith("Листов") and re.fullmatch(r"20\d\d", cover[27].text)):
        raise ValueError("Ожидается оригинальный DOCX требований преподавателя с титульным листом.")
    for child in list(body)[28:-1]:
        body.remove(child)
    for index in (0, 10, 11):
        cover[index].clear()
    cover[9].runs[0].text = "Вариант № 6.1"
    for run in cover[9].runs[1:]:
        run._r.getparent().remove(run._r)
    for run in cover[16].runs[1:]:
        run._r.getparent().remove(run._r)
    first_field_run = len(cover[16].runs)
    add_field(cover[16], r"NUMPAGES \* MERGEFORMAT", "35")
    for run in cover[16].runs[first_field_run:]:
        format_font(run.font)
    for color in cover[0]._p.iter(qn("w:color")):
        color.set(qn("w:val"), "000000")
    cover[27].runs[0].text = "2026"

    section = document.sections[0]
    fit_section(section, landscape=False)
    for child in list(section._sectPr):
        if child.tag in {qn("w:headerReference"), qn("w:footerReference"), qn("w:pgNumType")}:
            section._sectPr.remove(child)
    for rid, rel in list(document.part.rels.items()):
        if rel.reltype in {RT.HEADER, RT.FOOTER}:
            del document.part.rels[rid]
    section.different_first_page_header_footer = True
    section.footer_distance = Mm(9)
    document.settings.odd_and_even_pages_header_footer = False
    document.settings.element.insert_element_before(element("w:autoHyphenation", val="1"), "w:compat")

    props = document.core_properties
    for name in ("author", "last_modified_by", "comments", "keywords", "subject", "category",
                 "identifier", "content_status"):
        setattr(props, name, "")
    props.title = "Исследование и анализ предметной области ВКР"
    setup_styles(document)
    footer = section.footer.paragraphs[0]
    footer.style = "Report Footer"
    add_field(footer, "PAGE", "2")
    return document


def hyperlink(paragraph, url):
    link = element("w:hyperlink", **{"r:id": paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)})
    run = element("w:r")
    props = element("w:rPr")
    props.append(element("w:rStyle", val="Hyperlink"))
    props.append(element("w:color", val="000000"))
    run.append(props)
    text = element("w:t")
    text.text = url
    run.append(text)
    link.append(run)
    paragraph._p.append(link)


def add_reference(document, text):
    number, title = text.split(". ", 1)
    paragraph = document.add_paragraph(f"{number}.\t", "Report Reference")
    position = 0
    for url in re.finditer(r"https?://[^\s]+", title):
        paragraph.add_run(title[position:url.start()])
        hyperlink(paragraph, url.group())
        position = url.end()
    paragraph.add_run(title[position:])


def table_rows(block):
    rows = [[cell.strip() for cell in line.strip().strip("|").split("|")] for line in block.splitlines()]
    return [rows[0], *rows[2:]]


def add_table(document, rows, key, width):
    column_widths = [Mm(width * part / 100) for part in COLUMN_WIDTHS[key]]
    table = document.add_table(rows=len(rows), cols=len(column_widths))
    table.autofit = False
    for column, span in zip(table.columns, column_widths, strict=True):
        column.width = span
    properties = table._tbl.tblPr
    scale = properties.find(qn("w:tblW"))
    scale.set(qn("w:type"), "dxa")
    scale.set(qn("w:w"), str(Mm(width).twips))
    borders = element("w:tblBorders")
    for border in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(element("w:" + border, val="single", sz="4", color="000000"))
    properties.append(borders)
    margins = element("w:tblCellMar")
    for side, value in (("top", 27), ("bottom", 27), ("left", 78), ("right", 78)):
        margins.append(element("w:" + side, w=value, type="dxa"))
    properties.append(margins)
    for index, (row, values) in enumerate(zip(table.rows, rows, strict=True)):
        pr = row._tr.get_or_add_trPr()
        pr.append(element("w:cantSplit"))
        if index == 0:
            pr.append(element("w:tblHeader"))
        for cell, value, span in zip(row.cells, values, column_widths, strict=True):
            cell.width = span
            paragraph = cell.paragraphs[0]
            paragraph.style = "Report Table Text"
            run = paragraph.add_run(value)
            if index == 0:
                run.bold = True
                paragraph.paragraph_format.keep_with_next = True
    return table


def math_run(value, plain=False):
    run = element("m:r")
    if plain:
        props = element("m:rPr")
        props.append(element("m:sty", val="p"))
        run.append(props)
    text = element("m:t")
    text.text = value
    run.append(text)
    return run


def add_equation(document, source):
    if source != r"$$s(q,d)=\frac{q\cdot d}{\|q\|\,\|d\|},$$":
        raise ValueError("Формула в исходнике изменилась. Проверьте ее представление OMML.")
    paragraph = document.add_paragraph(style="Report Equation")
    display = element("m:oMathPara")
    math = element("m:oMath")
    display.append(math)
    math.extend([math_run("s"), math_run("(", True), math_run("q"), math_run(",", True),
                 math_run("d"), math_run(")=", True)])
    fraction, num, den = (element("m:" + name) for name in ("f", "num", "den"))
    num.extend([math_run("q"), math_run("⋅", True), math_run("d")])
    den.extend([math_run("‖", True), math_run("q"), math_run("‖ ‖", True), math_run("d"),
                math_run("‖", True)])
    fraction.extend([num, den])
    math.extend([fraction, math_run(",", True)])
    paragraph._p.append(display)


def add_figure(document, block, caption):
    match = re.fullmatch(r"!\[(.*?)\]\((Рисунки/[a-z_]+\.png)\)", block)
    alt, source = match.groups()
    path = SECTIONS / source
    paragraph = document.add_paragraph(style="Report Image")
    shape = paragraph.add_run().add_picture(str(path), width=Mm(FIGURE_WIDTH.get(path.stem, 165)))
    shape._inline.docPr.set("descr", alt)
    document.add_paragraph(caption, "Report Figure Caption")


def get_blocks(file):
    text = re.sub(r"<!--.*?-->", "", file.read_text(encoding="utf-8"), flags=re.S)
    return [block.strip() for block in re.split(r"\n\s*\n", text.strip()) if block.strip()]


def build(template, output):
    document = prepare_template(template)
    table_count, figure_count, reference_count = 0, 0, 0
    landscape = False
    intro_table = iter(("terms", "abbreviations"))
    for source in SOURCES:
        blocks = iter(get_blocks(source))
        for block in blocks:
            if block.startswith(LANDSCAPE_START):
                append_section(document, landscape=True)
                landscape = True
            elif block.startswith(LANDSCAPE_END):
                append_section(document, landscape=False)
                landscape = False
            heading = re.fullmatch(r"(#{1,3}) (.+)", block)
            table_caption = re.match(r"^Таблица ([12]\.\d+) – ", block)
            if heading:
                level, title = len(heading[1]), heading[2]
                front = title in ("АННОТАЦИЯ", "СОДЕРЖАНИЕ")
                paragraph = document.add_paragraph(
                    "Содержание" if title == "СОДЕРЖАНИЕ" else title,
                    "Report Front Heading" if front else f"Heading {level}",
                )
                if level == 1:
                    paragraph.paragraph_format.page_break_before = True
                if title == "ВВЕДЕНИЕ":
                    paragraph.paragraph_format.space_after = Pt(0)
                if title == "СОДЕРЖАНИЕ":
                    add_field(document.add_paragraph(style="Report Text"), r'TOC \o "1-2" \h \z \u')
            elif table_caption:
                key = table_caption[1]
                document.add_paragraph(block, "Report Table Caption")
                add_table(document, table_rows(next(blocks)), key, 252 if landscape else 165)
                table_count += 1
            elif block.startswith("|"):
                add_table(document, table_rows(block), next(intro_table), 165)
                table_count += 1
            elif block.startswith("!["):
                caption = next(blocks)
                if not caption.startswith("Рисунок "):
                    raise ValueError(f"Отсутствует подпись рисунка {block}")
                add_figure(document, block, caption)
                figure_count += 1
            elif block.startswith("$$"):
                add_equation(document, block)
            elif block.startswith("- "):
                for line in block.splitlines():
                    document.add_paragraph("–\t" + line.removeprefix("- "), "Report Bullet")
            elif source.name == "Источники.md":
                add_reference(document, " ".join(block.splitlines()))
                reference_count += 1
            elif block.startswith("Документ содержит два основных раздела,"):
                paragraph = document.add_paragraph("Объем документа в листах – ", "Report Text")
                add_field(paragraph, "NUMPAGES", "35")
                paragraph.add_run(". Документ содержит 6 рисунков, 22 таблицы, 0 приложений и 15 использованных источников.")
            else:
                document.add_paragraph(" ".join(block.splitlines()), "Report Text")

    if (table_count, figure_count, reference_count) != (22, 6, 15):
        raise ValueError(f"Проверьте состав отчета: {table_count} таблиц, {figure_count} рисунков, "
                         f"{reference_count} источников.")
    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)
    with ZipFile(output) as package:
        if package.testzip():
            raise ValueError("Поврежден контейнер DOCX.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", required=True, type=Path, help="Оригинальный DOCX требований")
    parser.add_argument("--output", required=True, type=Path, help="Путь для выходного DOCX")
    args = parser.parse_args()
    build(args.template, args.output)
