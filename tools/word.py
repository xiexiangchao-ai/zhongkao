"""由核对过的题文生成干净的 Word，合并时重建图片关系。"""
import re
from copy import deepcopy
from io import BytesIO
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from latex2mathml.converter import convert
from lxml import etree as ET
import mathml2omml

from papers import M, REL, W, asset, raster, source


def drawing_group(data, token, paragraph=None):
    """保留原卷中由线条、文本框和图片拼成的组合图。g1 表示首个组合图。"""
    if not re.fullmatch(r"g[1-9]\d*", token):
        raise ValueError("组合图编号无效 " + token)

    with ZipFile(source(data["试题"])) as package:
        root = ET.fromstring(package.read("word/document.xml"))

    groups = root.findall(".//{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}wgp")
    group = groups[int(token[1:]) - 1]
    graphic = group.getparent().getparent()
    container = graphic.getparent()
    extent = container.find(qn("wp:extent"))

    if graphic.tag != qn("a:graphic") or extent is None:
        raise ValueError("不支持的组合图结构 " + token)

    inline = OxmlElement("wp:inline")
    inline.append(deepcopy(extent))
    props = OxmlElement("wp:docPr")
    props.set("id", str(paragraph.part.next_id if paragraph is not None else 1))
    props.set("name", token)
    inline.append(props)
    inline.append(deepcopy(graphic))
    images = []

    for node in inline.iter():
        for attr, value in list(node.attrib.items()):
            if not attr.startswith(REL):
                continue

            if attr != REL + "embed" or not re.fullmatch(r"rId\d+", value):
                raise ValueError("组合图有未支持的引用 " + value)

            blob = asset(data, "q" + value[3:])
            images.append(blob)

            if paragraph is not None:
                rid, _ = paragraph.part.get_or_add_image(BytesIO(blob))
                node.set(attr, rid)

    if paragraph is None:
        return ET.tostring(inline) + b"".join(images)

    paragraph.add_run()._r.add_drawing(inline)
    paragraph.alignment = 1


def formula(tex):
    if not tex.strip() or tex.count("{") != tex.count("}"):
        raise ValueError("公式不完整 " + tex)

    xml = mathml2omml.convert(convert(tex))
    # mathml2omml 0.0.2 将向量箭头的属性结束标签误写为 groupChr。
    xml = re.sub(r"(<m:groupChrPr>[^<]*(?:<m:\w+ [^>]+/>)+)</m:groupChr>", r"\1</m:groupChrPr>", xml)
    node = ET.fromstring(xml.replace("<m:oMath>", f'<m:oMath xmlns:m="{M[1:-1]}">').encode())

    if "\\" in "".join(node.itertext()):
        raise ValueError("不支持的公式 " + tex)

    return node


def document():
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.1)
    section.top_margin = section.bottom_margin = Cm(2)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.paragraph_format.line_spacing = 1.4
    normal.paragraph_format.space_after = Pt(3)
    return doc


def picture(p, blob):
    im = raster(blob)
    stream = BytesIO()
    im.save(stream, "PNG")
    width = min(15.5, max(1.3, im.width / 60), 7.5 * im.width / im.height)
    p.add_run().add_picture(stream, width=Cm(width))


def paragraph(p, text, data=None, replacements=None):
    replacements = replacements or {}

    for part in re.split(r"(\[\[\w+\]\]|\$[^$]+\$)", text):
        if not part:
            continue

        if part.startswith("[[") and part.endswith("]]"):
            token = part[2:-2]

            if data and token in data["原生公式"]:
                p._p.append(ET.fromstring(data["原生公式"][token].encode()))
            elif data and replacements.get(token) == "组合图":
                drawing_group(data, token, p)
            elif data and replacements.get(token) == "图":
                picture(p, asset(data, token))
            elif token in replacements:
                p._p.append(formula(replacements[token]))
            else:
                raise ValueError("未确认图片或公式 " + token)
        elif part.startswith("$") and part.endswith("$") and len(part) > 2:
            p._p.append(formula(part[1:-1]))
        elif any(k in part for k in ("$", "[[", "【缺图】", "【答案】", "【解析】")):
            raise ValueError("题文未核对 " + part)
        else:
            p.add_run(part)


def question(lines, data, replacements):
    doc = document()

    for text in lines:
        if "│" in text:
            rows = [line.split("│") for line in text.splitlines()]
            table = doc.add_table(rows=len(rows), cols=max(map(len, rows)))
            table.style = "Table Grid"

            for r, row in enumerate(rows):
                for c, value in enumerate(row):
                    paragraph(table.cell(r, c).paragraphs[0], value, data, replacements)

            continue

        p = doc.add_paragraph()
        paragraph(p, text, data, replacements)

        if re.fullmatch(r"\[\[\w+\]\]", text) and replacements.get(text[2:-2]) == "图":
            p.alignment = 1

    if not doc.paragraphs:
        raise ValueError("缺少正文")

    doc.paragraphs[0].paragraph_format.keep_with_next = len(lines) > 1
    return doc


def figure_limits(subject, text):
    """返回普通图和横向长图各自的宽、高上限，单位为厘米。"""
    if re.search(r"统计图|条形图|折线图|直方图|读数|刻度|流程图|实验装置|电路图|方格纸|网格|作图", text):
        return (14.5, 6.2), (14.5, 6.2)

    if subject in ("物理", "化学"):
        return (9, 5.2), (13, 5.2)

    return (7, 4.5), (11.5, 4.2)


def content_width(doc):
    section = doc.sections[-1]
    return section.page_width - section.left_margin - section.right_margin


def fit_figures(element, limits, page_width):
    """只调整组卷副本的显示尺寸，保留原图像素和组合图内部坐标。"""
    for p in element.iter(qn("w:p")):
        figures = []
        available = page_width
        cell = next(p.iterancestors(qn("w:tc")), None)

        if cell is not None:
            width = cell.find(qn("w:tcPr") + "/" + qn("w:tcW"))

            if width is not None and width.get(qn("w:type")) == "dxa":
                inner = int(width.get(qn("w:w"))) * 635 - Cm(0.5)

                if inner > 0:
                    available = min(available, inner)

        for drawing in p.iter(qn("wp:inline")):
            extent = drawing.find(qn("wp:extent"))
            graphic = drawing.find(qn("a:graphic") + "/" + qn("a:graphicData"))

            if extent is None or graphic is None:
                continue

            # 只改最外层变换，避免把组合图里的指针、文字和刻度分别缩放。
            transform = graphic.find("*/" + qn("pic:spPr") + "/" + qn("a:xfrm"))

            if transform is None:
                transform = graphic.find("*/{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}grpSpPr/" + qn("a:xfrm"))

            if transform is None:
                continue

            outer = transform.find(qn("a:ext"))
            w, h = int(extent.get("cx")), int(extent.get("cy"))

            if outer is None or min(w, h) <= 0:
                continue

            max_width, max_height = limits[1] if w >= 1.9 * h else limits[0]
            scale = min(1, Cm(max_width) / w, Cm(max_height) / h)
            figures.append((extent, outer, w, h, scale))

        if not figures:
            continue

        # 同段有多张并排图时，按总宽度再统一收窄，留出间隔。
        total = sum(w * scale for _, _, w, _, scale in figures)
        usable = max(available * 0.7, available - Cm(0.4) * (len(figures) - 1))
        factor = min(1, usable / total)

        for extent, outer, w, h, scale in figures:
            if scale * factor >= 1:
                continue

            for node in (extent, outer):
                node.set("cx", str(round(w * scale * factor)))
                node.set("cy", str(round(h * scale * factor)))


def merge(doc, file, number, next_id, blanks, subject=""):
    src = Document(file)
    first = True
    page_width = content_width(doc)
    limits = figure_limits(subject, "".join(src.element.body.xpath(".//w:t/text()")))

    for child in src.element.body:
        if child.tag == W + "sectPr":
            continue

        el = deepcopy(child)
        fit_figures(el, limits, page_width)

        if first:
            if el.tag != W + "p":
                raise ValueError(f"{file} 首段必须为题干")

            run = OxmlElement("w:r")
            text = OxmlElement("w:t")
            text.text = f"{number}．"
            run.append(text)
            el.insert(int(el.find(W + "pPr") is not None), run)
            first = False

        for node in el.iter():
            if node.tag == qn("wp:docPr"):
                node.set("id", str(next_id))
                next_id += 1

            for attr in list(node.attrib):
                if attr.startswith(REL):
                    if attr != REL + "embed":
                        raise ValueError(f"题目有未支持的外部引用 {file}")

                    part = src.part.related_parts[node.get(attr)]
                    rid, _ = doc.part.get_or_add_image(BytesIO(part.blob))
                    node.set(attr, rid)

        if el.tag == W + "p":
            props = el.get_or_add_pPr()
            props.get_or_add_keepLines().val = True
            props.get_or_add_keepNext().val = child is not src.element.body[-2] or blanks > 0

        doc.element.body.insert_element_before(el, "w:sectPr")

    return next_id


def space(doc, count):
    for i in range(count):
        p = doc.add_paragraph()
        p.style = "答题空行"
        pf = p.paragraph_format
        pf.line_spacing = 1.5
        pf.space_before = pf.space_after = Pt(0)
        pf.widow_control = False
        pf.keep_with_next = i < min(count, 3) - 1


def heading(doc, title, new_page=False):
    p = doc.add_paragraph()
    p.alignment = 1
    p.paragraph_format.page_break_before = new_page
    p.paragraph_format.space_after = Pt(16)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(17)
    r.font.color.rgb = RGBColor.from_string("153954")


def exam(rows, bank, title):
    doc = document()
    blank = doc.styles.add_style("答题空行", doc.styles["Normal"].type)
    blank.base_style = doc.styles["Normal"]
    blank.font.size = Pt(10.5)
    grid = OxmlElement("w:snapToGrid")
    grid.set(qn("w:val"), "0")
    blank.element.get_or_add_pPr().append(grid)
    heading(doc, title)
    next_id = 1

    for i, row in enumerate(rows, 1):
        next_id = merge(doc, bank / row["题目文件"], i, next_id, row["建议答题空行数"], row.get("科目", ""))
        space(doc, row["建议答题空行数"])

    heading(doc, "参考答案", True)

    for i, row in enumerate(rows, 1):
        label = doc.add_paragraph()
        label.paragraph_format.keep_with_next = True
        label.paragraph_format.space_before = Pt(8)
        origin = f'{row["年份"]}年{row["区县"]}{row["模考类型"]}第{row["来源题号"]}题'
        run = label.add_run(f'{i}．【{origin}】  {"★" * row["难度数值"]}')
        run.bold = True
        run.font.size = Pt(11)

        answers = [str(row[k]) for k in ("完整答案", "必要证明") if row[k] != ""]
        answers.sort(key=lambda text: int(re.search(r"^[（(](\d+)", text)[1])
                     if re.search(r"^[（(](\d+)", text) else 0)

        for text in answers:
            paragraph(doc.add_paragraph(), text)

        for name in str(row["答案资源路径"] or "").splitlines():
            p = doc.add_paragraph()
            p.alignment = 1
            picture(p, (bank / name).read_bytes())
            context = row.get("题目摘要", "") + "".join(answers)
            fit_figures(p._p, figure_limits(row.get("科目", ""), context), content_width(doc))

    return doc
