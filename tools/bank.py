import json
import re
import shutil
import subprocess
from contextlib import contextmanager
from uuid import uuid4
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import word
from papers import BANK, WORK, REL, asset, blocks, digest, load, raster

BOOK = BANK / "题库索引.xlsx"
LOG = BANK / "评估记录" / "评分.jsonl"
COLUMNS = "题目ID 科目 难度数值 难度星级 题目大类型 题目小类型 题型 题目摘要 完整答案 必要证明 简单提示 建议答题空行数 建议用时 年份 模考类型 区县 来源题号 来源试卷 题目文件 原卷链接 其他核心考点 辅助知识点 难度原因 解题方法 易错点 答案资源路径 重复来源 相似题关联 校验状态 内容指纹".split()
WIDTHS = [21, 12, 15, 17, 22, 26, 16, 42, 46, 55, 40, 21, 15, 12, 14, 15, 15, 46, 32, 50, 25, 25, 40, 36, 36, 32, 45, 26, 16, 24]


def read(path=BOOK):
    if not path.exists():
        return []

    book = load_workbook(path, read_only=True, data_only=False)

    try:
        rows = iter(book["题库总表"].values)
        fields = list(next(rows))

        if set(fields) != set(COLUMNS) or len(fields) != len(COLUMNS):
            raise ValueError("请保留题库总表的全部原有列")

        result = []

        for values in rows:
            if not any(values):
                continue

            row = {k: v if v is not None else "" for k, v in zip(fields, values)}
            result.append(row)

        return result
    finally:
        book.close()


def decorate(path, rows):
    # 写入原生相对链接，避免用公式读取文件路径。
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    package = "http://schemas.openxmlformats.org/package/2006/relationships"
    rels = ET.Element("Relationships", nsmap={None: package})
    part = "xl/worksheets/sheet1.xml"
    relfile = "xl/worksheets/_rels/sheet1.xml.rels"

    with ZipFile(path) as z:
        xml = ET.fromstring(z.read(part))
        data = xml.find(ns + "sheetData")
        views = xml.find(ns + "sheetViews")

        if views is None:
            views = ET.Element(ns + "sheetViews")
            xml.insert(0, views)

        views.clear()
        view = ET.SubElement(views, ns + "sheetView", workbookViewId="0", showGridLines="0")
        ET.SubElement(view, ns + "pane", xSplit="2", ySplit="1", topLeftCell="C2", activePane="bottomRight", state="frozen")
        data.addnext(ET.Element(ns + "autoFilter", ref=f"A1:{get_column_letter(len(COLUMNS))}{len(rows)+1}"))
        links = ET.Element(ns + "hyperlinks")
        data.getnext().addnext(links)

        for n, row in enumerate(rows, 2):
            for key in ("题目文件", "原卷链接"):
                ref = get_column_letter(COLUMNS.index(key)+1) + str(n)
                ET.SubElement(links, ns + "hyperlink", ref=ref, attrib={REL + "id": "r" + ref})
                ET.SubElement(rels, "Relationship", Id="r" + ref, Type=REL[1:-1] + "/hyperlink",
                              Target=row[key], TargetMode="External")

        with ZipFile(path.with_suffix(".zip"), "w", ZIP_DEFLATED) as out:
            for item in z.namelist():
                if item not in (part, relfile):
                    out.writestr(item, z.read(item))

            out.writestr(part, ET.tostring(xml, encoding="utf8"))
            out.writestr(relfile, ET.tostring(rels, encoding="utf8"))

    path.with_suffix(".zip").replace(path)


def save(rows, path):
    runtime = Path.home() / ".cache/codex-runtimes/codex-primary-runtime/dependencies/node"
    node = runtime / "bin/node.exe"
    values = [COLUMNS] + [[r[k] for k in COLUMNS] for r in rows]

    if any(len(str(v)) > 32767 for row in values for v in row):
        raise ValueError("答案过长，请将附图等内容放入答案资源")

    if node.exists() and (runtime / "node_modules/@oai/artifact-tool").exists():
        subprocess.run([node, Path(__file__).with_name("index.mjs"), runtime, path], check=True,
                       input=json.dumps(dict(values=values, widths=WIDTHS), ensure_ascii=False).encode())
    else:
        # 独立安装版没有 Codex 桌面运行时。
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        book = Workbook()
        sheet = book.active
        sheet.title = "题库总表"

        for i, width in enumerate(WIDTHS, 1):
            sheet.column_dimensions[get_column_letter(i)].width = width

        for i, record in enumerate(values, 1):
            sheet.append(record)
            sheet.row_dimensions[i].height = 60 if i > 1 else 32

            for cell in sheet[i]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"

                cell.alignment = Alignment(vertical="center", wrap_text=True)

                if i == 1:
                    cell.font = Font(color="FFFFFF", bold=True)
                    cell.fill = PatternFill("solid", fgColor="153954")

        book.save(path)

    decorate(path, rows)

    if read(path) != rows:
        raise ValueError("Excel 回读校验失败，原文件未修改")


def history():
    if not LOG.exists():
        return {}

    records = [json.loads(s) for s in LOG.read_text(encoding="utf8").splitlines() if s.strip()]
    return {(r["试卷"], str(r["题号"])): r for r in records}


def valid(row, base=BANK):
    for key, minimum, maximum in [("难度数值", 3, 5), ("建议答题空行数", 0, 200)]:
        v = row[key]

        if not isinstance(v, int) or not minimum <= v <= maximum:
            raise ValueError(f'{row["题目ID"]} {key} 无效 {v}')

    if not str(row["完整答案"]).strip():
        raise ValueError("缺少答案 " + row["题目ID"])

    for name in [row["题目文件"], *str(row["答案资源路径"]).splitlines()]:
        path = (base / name).resolve()

        if not path.is_relative_to(base.resolve()) or not path.is_file():
            raise ValueError("无效资源 " + name)


def normalize(text):
    return re.sub(r"\s+", "", text.translate(str.maketrans("，。；：？！（）", ",.;:?!()")))


def prepare(record, data, folder, rows, similar=None):
    n = str(record["题号"])
    key = data["编号"]
    origin = key + "-" + n
    score = record["难度"]

    if type(score) is not int or not 1 <= score <= 5 or not record.get("难度原因"):
        raise ValueError("缺少有效星级或理由 " + origin)

    if n not in data["题号"] and not record.get("题文"):
        raise ValueError("未定位题号 " + origin)

    if score < 3 or record.get("待复核"):
        return ""

    lines = record.get("题文") or blocks(data, n)
    replacements = record.get("替换", {})

    if not isinstance(lines, list) or not lines or any(not isinstance(s, str) for s in lines):
        raise ValueError("题文须为段落数组")

    def resolve(match):
        token = match[1]

        if token in data["原生公式"]:
            return data["原生公式"][token]

        if replacements.get(token) == "组合图":
            return digest(word.drawing_group(data, token))

        if replacements.get(token) == "图":
            return digest(asset(data, token))

        return "$" + replacements[token] + "$"

    text = re.sub(r"\[\[(\w+)\]\]", resolve, "\n".join(lines))
    fingerprint = digest((key[0] + normalize(text)).encode())
    pattern = re.sub(r"\d+(?:\.\d+)?", "#", normalize(text))
    group = digest((key[0] + pattern).encode()) if len(pattern) >= 18 else ""
    record["相似指纹"] = group
    equivalent = record.get("同题ID")
    duplicate = next((r for r in rows if r["内容指纹"] == fingerprint or r["题目ID"] == equivalent), None)

    if equivalent and not duplicate:
        raise ValueError("同题ID不存在")

    if duplicate:
        if duplicate["科目"] != data["试题"].split("/")[0]:
            raise ValueError("不能合并不同科目")

        if not equivalent and normalize(str(duplicate["完整答案"])) != normalize(str(record["完整答案"])):
            raise ValueError(f"相同题干答案冲突 {origin}，请核对")

        old = duplicate["重复来源"].splitlines()
        duplicate["重复来源"] = "\n".join(dict.fromkeys(old + [origin]))
        return duplicate["题目ID"]

    subject = data["试题"].split("/")[0]
    uid = key[0] + fingerprint[:12].upper()
    path = Path(subject) / (uid + ".docx")
    (folder / subject).mkdir(exist_ok=True)
    word.question(lines, data, replacements).save(folder / path)
    pictures = []

    for i, token in enumerate(record.get("答案图", [])):
        picture = Path("答案资源") / f"{uid}-{i}.png"
        (folder / picture.parent).mkdir(exist_ok=True)
        raster(asset(data, token)).save(folder / picture)
        pictures.append(picture.as_posix())

    row = dict.fromkeys(COLUMNS, "")

    for field in "题目大类型 题目小类型 题型 题目摘要 完整答案 简单提示 建议答题空行数 建议用时 难度原因 解题方法 易错点".split():
        row[field] = record[field]

    for field in "必要证明 其他核心考点 辅助知识点 相似题关联".split():
        row[field] = record.get(field, "")

    row.update(题目ID=uid, 科目=subject, 难度数值=score, 难度星级="★"*score, 年份=int(key[1:5]),
               模考类型=key[5:7], 区县=key[7:], 来源题号=int(n), 题目文件=path.as_posix(), 来源试卷=Path(data["试题"]).stem,
               原卷链接="../"+data["试题"], 答案资源路径="\n".join(pictures), 校验状态="已核对", 内容指纹=fingerprint)
    valid(row, folder)
    word.exam([row], folder, "校验")

    if group and similar is not None:
        related = similar.setdefault(group, set())

        for other in rows:
            if other["题目ID"] in related:
                for item, link in ((other, uid), (row, other["题目ID"])):
                    tags = item["相似题关联"].splitlines()
                    item["相似题关联"] = "\n".join(dict.fromkeys(tags + [link]))

        related.add(uid)

    rows.append(row)
    return uid


@contextmanager
def staging():
    folder = WORK / ("导入-" + uuid4().hex)
    folder.mkdir(parents=True)

    try:
        yield folder
    finally:
        if folder.resolve().parent == WORK.resolve():
            shutil.rmtree(folder)


def publish(folder, rows, log):
    # 所有文件先在同盘暂存。若索引被 Excel 占用，撤销本批新文件。
    staged = [(p, BANK / p.relative_to(folder)) for p in folder.glob("*/*")]
    moved = []
    backup = WORK / "上次索引.xlsx"
    existed = BOOK.exists()
    replaced = False

    try:
        for src, target in staged:
            if target.exists():
                raise FileExistsError(target)

            target.parent.mkdir(exist_ok=True)
            src.replace(target)
            moved.append((src, target))

        if rows:
            if existed:
                shutil.copy2(BOOK, backup)

            (folder / BOOK.name).replace(BOOK)
            replaced = True

        log.replace(LOG)
    except Exception:
        if replaced:
            if existed:
                backup.replace(BOOK)
            else:
                BOOK.replace(folder / BOOK.name)

        for src, target in moved:
            target.replace(src)

        raise


def ingest(records):
    rows = read()
    old = history()
    changes = 0
    cache = {}
    similar = {}

    for saved in old.values():
        if saved.get("相似指纹") and saved.get("题目ID"):
            similar.setdefault(saved["相似指纹"], set()).add(saved["题目ID"])
    WORK.mkdir(parents=True, exist_ok=True)

    with staging() as folder:

        for record in records:
            key = record["试卷"]

            if not re.fullmatch(r"[MPC]\d{4}[一二]模[\u4e00-\u9fff]+区", key):
                raise ValueError("无效试卷编号 " + key)

            task = (key, str(record["题号"]))

            if key not in cache:
                cache[key] = load(WORK / "审题" / (key + ".json"))

            data = cache[key]

            if record.get("版本") != data["版本"]:
                raise ValueError("请核对原卷版本 " + key)

            if task in old and not (old[task].get("待复核") and not record.get("待复核")):
                if old[task]["版本"] != data["版本"]:
                    raise ValueError("试卷已变更，请复核旧记录 " + str(task))

                if any(old[task].get(k) != v for k, v in record.items()):
                    raise ValueError("重复提交了不同评分 " + str(task))

                continue

            uid = prepare(record, data, folder, rows, similar)
            old[task] = dict(record, 题目ID=uid)
            changes += 1

        if not changes:
            print("没有新增评估")
            return

        if rows:
            for row in rows:
                row["难度星级"] = "★" * row["难度数值"]

            save(rows, folder / BOOK.name)

        log = folder / LOG.name
        log.write_text("".join(json.dumps(v, ensure_ascii=False) + "\n" for v in old.values()), encoding="utf8", newline="\n")
        LOG.parent.mkdir(parents=True, exist_ok=True)

        publish(folder, rows, log)
        print("新增评估", changes, "累计评估", len(old), "正式题库", len(rows))


def select(rows, args):
    found = []

    for r in rows:
        if r["科目"] != args.subject or r["校验状态"] != "已核对":
            continue

        tags = re.split(r"[,，、;；\n]", "、".join(r[k] for k in ("题目大类型", "题目小类型", "其他核心考点")))
        aliases = {"圆形和扇形": "圆与扇形", "圆和扇形": "圆与扇形", "圆形与扇形": "圆与扇形"}

        if args.topic and aliases.get(args.topic, args.topic) not in [s.strip() for s in tags]:
            continue

        if not args.min_star <= r["难度数值"] <= args.max_star:
            continue

        filters = {"难度数值": args.star, "年份": args.year, "模考类型": args.mode, "区县": args.region, "题型": args.kind}

        if all(v is None or r[k] == v for k, v in filters.items()):
            valid(r)
            found.append(r)

    found.sort(key=lambda r: (r["难度数值"], r["年份"], r["题目ID"]))
    return found[:args.limit]
