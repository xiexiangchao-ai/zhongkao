"""试卷配对和带行号的审题材料。行号指向原始 Word 正文段落或表格。"""
import hashlib
import json
import re
from collections import defaultdict
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET
from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
BANK = ROOT / "题库"
WORK = BANK / "临时文件"
SUBJECTS = {"数学": "M", "物理": "P", "化学": "C"}
NUMBER = re.compile(r"^\s*(?P<pre>(?:(?:\[\[q\w+\]\]|【缺图】|（多选）)\s*)*)(?P<num>\d{1,2})\s*(?:[．、]|[.](?!\d)|\[\[q\d+\]\](?=\s)|(?=（\d+分）))")
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def dump(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf8", newline="\n")
    tmp.replace(path)


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def digest(data):
    return hashlib.sha256(data).hexdigest()


def source(name):
    p = ROOT / name

    if p.suffix.lower() == ".doc":
        copy = WORK / "转换" / Path(name).with_suffix(".docx")

        if not copy.exists() or copy.stat().st_mtime < p.stat().st_mtime:
            raise ValueError("请运行 office.py 转换 " + name)

        return copy

    return p


def scan():
    groups = defaultdict(lambda: defaultdict(list))
    problems = []

    for subject, prefix in SUBJECTS.items():
        for p in sorted((ROOT / subject).glob("20*/*")):
            if p.suffix.lower() not in (".doc", ".docx") or p.name.startswith("~$"):
                continue

            year = p.parent.name[:4]
            region = re.search(r"上海市?(.{2,5}?区)", p.name)
            mode = re.search("[一二]模", p.parent.name)
            role = re.search("原卷版|空白卷|含解析|解析版|解析卷|答案", p.name.split("：")[-1])

            if not (region and mode and role):
                problems.append(str(p))
                continue

            key = prefix + year + mode[0] + region[1]
            kind = "试题" if role[0] in ("原卷版", "空白卷") else "解析"
            groups[key][kind].append(p.relative_to(ROOT).as_posix())

    result = {}

    for key, pair in groups.items():
        if not pair["试题"] or not pair["解析"]:
            problems.append(dict(pair))
            continue

        for kind in pair:
            pair[kind].sort(key=lambda f: ("_2." in f, "精品解析" not in f, f))

        result[key] = {k: v[0] for k, v in pair.items()}
        result[key]["其他版本"] = pair["试题"][1:] + pair["解析"][1:]

    dump(WORK / "清单.json", result)
    dump(WORK / "未配对.json", problems)
    print("试卷", len(result), "未配对", len(problems), "额外版本", sum(len(i["其他版本"]) for i in result.values()))
    return result


def read_blocks(name, side):
    with ZipFile(source(name)) as z:
        root = ET.fromstring(z.read("word/document.xml"))
        rels = {n.get("Id"): n.get("Target") for n in ET.fromstring(z.read("word/_rels/document.xml.rels"))}
        assets = {}
        native = {}

        def content(n):
            tag = ET.QName(n).localname

            if n.tag == M + "oMath":
                token = side + "m" + str(len(native) + 1)
                native[token] = ET.tostring(n, encoding="unicode")
                return "[[" + token + "]]"

            if tag in ("drawing", "pict", "object"):
                ids = [e.get(REL + "embed") or e.get(REL + "id") for e in n.iter()
                       if ET.QName(e).localname in ("blip", "imagedata")]
                values = []

                for rid in dict.fromkeys(ids):
                    if not rid or rid not in rels:
                        continue

                    token = side + rid.removeprefix("rId")
                    target = rels[rid]
                    assets[token] = target.lstrip("/") if target.startswith("/") else "word/" + target
                    values.append("[[" + token + "]]")

                return "".join(values) or "【缺图】"

            if tag == "t":
                return n.text or ""

            if tag in ("tab", "br", "cr"):
                return "\t" if tag == "tab" else "\n"

            if tag == "AlternateContent":
                return content(n[0])

            if tag == "tbl":
                return "\n".join("│".join(content(c) for c in row.findall(W + "tc")) for row in n.findall(W + "tr"))

            if tag == "r":
                text = "".join(map(content, n))
                align = n.find(W + "rPr/" + W + "vertAlign")
                underline = n.find(W + "rPr/" + W + "u")

                if align is not None and text.strip():
                    mode = align.get(W + "val")

                    if mode in ("subscript", "superscript"):
                        return "$" + ("_" if mode == "subscript" else "^") + "{" + text + "}$"

                if underline is not None and not text.strip() and text:
                    return "_" * len(text)

                return text

            if tag in ("pPr", "rPr", "sectPr", "del"):
                return ""

            return "".join(map(content, n))

        lines = [content(n).strip() for n in root.find(W + "body")]
        return lines, assets, native


def boundaries(lines):
    hits = []

    for i, line in enumerate(lines):
        match = NUMBER.match(line)

        if match and not re.search("本?试卷|答题纸|考生注意|满分.{0,6}分。?考试", line[:18]):
            hits.append((int(match["num"]), i))

    if not hits:
        return {}

    paths = {}

    for n, i in hits:
        best = max((s for j, s in paths.items() if j < n <= j + 4), key=len, default={})
        paths[n] = best | {str(n): i}

    return max(paths.values(), key=len)


def independent_answers(lines, starts):
    result = {}

    for i, line in enumerate(lines):
        for n in re.findall(r"(?:^|[\s│。分】])(\d{1,2})[．.](?!\d)", line):
            if n in starts:
                result.setdefault(n, i)

    # 整栏给分的旧卷只能定位到所在答案栏，实际答案需对照选取。
    if set(starts) == set(map(str, range(1, 21))):
        for name, nums in (("选择题", range(1, 7)), ("填空题", range(7, 14)), ("作图题", range(14, 16))):
            for i, line in enumerate(lines):
                if name in line and "│" in line:
                    for n in nums:
                        result.setdefault(str(n), i)

    return result


def packet(key, pair):
    path = WORK / "审题" / (key + ".json")
    fingerprint = digest(b"v2" + b"".join(source(pair[k]).read_bytes() for k in ("试题", "解析")))

    if path.exists():
        cached = load(path)

        if cached.get("版本") == fingerprint and cached.get("提取器") == 6:
            return cached

    q, pictures, native = read_blocks(pair["试题"], "q")
    a, pics, formulas = read_blocks(pair["解析"], "a")
    starts = boundaries(q)
    # 个别原卷的题号位于浮动图层，正文只有单独的分值说明。
    for left, right in zip(list(starts), list(starts)[1:]):
        if int(right) != int(left) + 2:
            continue

        candidates = [i for i in range(starts[left] + 1, starts[right]) if q[i].startswith("（本题满分")]

        if len(candidates) == 1:
            starts[str(int(left)+1)] = candidates[0]

    starts = dict(sorted(starts.items(), key=lambda item: item[1]))
    answer = {}
    current = 0
    marker = "【答案】" if any("【答案】" in line for line in a) else "【解答】"

    for i, line in enumerate(a):
        if marker not in line:
            continue

        explicit = NUMBER.match(line)
        group = []

        for offset, value in enumerate(a[i:i+15]):
            if offset and ("【" in value or not group):
                break

            group.extend(re.findall(r"(?:^|\s|】)(\d{1,2})(?:[.．]|\[\[a\d+\]\])(?=\s|$)", value))

        if explicit:
            current = int(explicit["num"])
            group = []
        elif group and int(group[0]) == current + 1:
            current = int(group[-1])
        else:
            current += 1

        for n in (group if group and int(group[-1]) == current else [str(current)]):
            answer[n] = i

    if not answer:
        a = [part for line in a for part in line.split("\n")]
        answer = independent_answers(a, starts)

    data = dict(pair, 编号=key, 版本=fingerprint, 提取器=6, q=q, a=a, 题号=starts, 答案位置=answer,
                图片=pictures | pics, 原生公式=native | formulas)
    dump(path, data)
    return data


def blocks(data, n):
    lines = data["q"]
    start = data["题号"][str(n)]
    end = min((v for v in data["题号"].values() if v > start), default=len(lines))
    out = []

    for line in lines[start:end]:
        if re.match(r"^[一二三四五六七八九十]+[、.．\s]", line):
            break

        if line:
            out.append(line)

    out[0] = NUMBER.sub(r"\g<pre>", out[0]).strip()
    return out


def asset(data, token):
    name = data["试题" if token.startswith("q") else "解析"]

    with ZipFile(source(name)) as z:
        return z.read(data["图片"][token])


def raster(blob):
    im = Image.open(BytesIO(blob))

    if im.format == "WMF":
        im.load(dpi=240)
    else:
        im.load()

    return im


def sheet(data, tokens):
    page = Image.new("RGB", (1440, 1700), "white")
    draw = ImageDraw.Draw(page)
    x = y = height = 0
    pages = []

    def save():
        dest = WORK / "审题" / (data["编号"] + f"-{len(pages)+1}.png")
        page.crop((0, 0, 1440, max(1, y + height))).save(dest)
        pages.append(dest)

    for token in dict.fromkeys(tokens):
        if token in data["原生公式"]:
            root = ET.fromstring(data["原生公式"][token].encode())
            print(token, "".join(root.itertext()))
            continue

        try:
            im = raster(asset(data, token))
        except Exception as exc:
            print(token, exc)
            continue

        im.thumbnail((550, 400))

        if x + im.width + 65 > page.width:
            y += height
            x = height = 0

        if y + im.height + 25 > page.height:
            save()
            page.paste("white", (0, 0, *page.size))
            x = y = height = 0

        draw.text((x, y), token, fill="#006080", font_size=16)
        page.paste(im, (x + 55, y), im.getchannel("A") if "A" in im.getbands() else None)
        x += im.width + 65
        height = max(height, im.height + 25)

    if height:
        save()

    print(*pages, sep="\n")
