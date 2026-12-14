"""本地题库命令行。"""
import argparse
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile

sys.dont_write_bytecode = True
sys.path.append(str(Path(__file__).resolve().parents[1] / "题库" / "依赖"))

import bank
import papers
import word
from papers import BANK, WORK, SUBJECTS, load, dump


def status():
    old = bank.history()
    pending = {f"{k}-{n}": r["待复核"] for (k, n), r in old.items() if r.get("待复核")}
    report = {}
    count = graded = 0

    for key, pair in load(WORK / "清单.json").items():
        path = WORK / "审题" / (key + ".json")

        if not path.exists():
            report[key] = {"异常": "未提取"}
            continue

        d = load(path)
        nums = list(map(int, d["题号"]))
        missing = sorted(set(range(min(nums, default=1), max(nums, default=0)+1)) - set(nums))
        todo = [i for i in nums if old.get((key, str(i)), {}).get("版本") != d["版本"]]
        count += len(nums)
        graded += len(nums) - len(todo)
        report[key] = {"题数": len(nums), "待评": todo, "缺号": missing,
                       "答案位置待核对": sorted(set(d["题号"]) - set(d["答案位置"]), key=int),
                       "有未解析图形": any("【缺图】" in p for p in d["q"] + d["a"]), "其他版本": pair["其他版本"]}

    dump(BANK / "处理报告" / "进度.json", report)
    dump(BANK / "处理报告" / "待复核.json", pending)
    print(f"试卷 {len(report)}，候选题 {count}，已评 {graded}，待评 {count-graded}，待复核 {len(pending)}，入库 {len(bank.read())}")


def review(args):
    tokens = []
    records = []
    old = bank.history()

    if args.paper is None:
        for key in load(WORK / "清单.json"):
            path = WORK / "审题" / (key + ".json")

            if not path.exists():
                continue

            candidate = load(path)
            todo = [n for n in candidate["题号"] if (key, n) not in old]

            if todo:
                args.paper = key
                args.numbers = todo[:args.batch]
                break
        else:
            print("暂无未评题号，请检查待复核清单和扫描异常")
            return

    data = load(WORK / "审题" / (args.paper + ".json"))
    print(args.paper, data["试题"])

    for n in args.numbers or list(data["题号"]):
        n = str(n)
        a = data["答案位置"].get(n)
        print("题号", n, "原文行", data["题号"][n], "答案行", a)
        lines = papers.blocks(data, n)

        if args.context:
            start = data["题号"][n]
            lines = ["【上文】", *data["q"][max(0, start-args.context):start], "【题文】", *lines]

        if a is not None:
            end = min((x for x in data["答案位置"].values() if x > a), default=len(data["a"]))
            lines += data["a"][a:min(end, a + args.lines)]
        else:
            print("未定位答案，请核对解析原文")

        for line in lines:
            print(line)
            tokens.extend(re.findall(r"\[\[(\w+)\]\]", line))

        if (args.paper, n) not in old or old[args.paper, n].get("待复核"):
            records.append(dict(试卷=args.paper, 版本=data["版本"], 题号=n, 难度=None, 难度原因=""))

    if args.images:
        papers.sheet(data, tokens)

    if args.template:
        with args.template.open("x", encoding="utf8", newline="\n") as f:
            for r in records:
                print(json.dumps(r, ensure_ascii=False), file=f)


def export(args):
    found = bank.select(bank.read(), args)

    if not found:
        raise ValueError("没有符合条件的已核对题目")

    if args.limit and len(found) < args.limit:
        print(f"要求 {args.limit} 题，符合条件 {len(found)} 题")

    title = args.title or (args.topic or args.subject) + "专题练习"
    name = re.sub(r'[\\/:*?"<>|]', "_", title)
    folder = BANK / "汇编试卷"
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / (name + ".docx")
    i = 1

    while target.exists():
        i += 1
        target = folder / f"{name}-{i}.docx"

    word.exam(found, BANK, title).save(target)
    print(len(found), "题", target)


def validate():
    ids = set()
    fingerprints = set()

    for row in bank.read():
        uid = row["题目ID"]
        bank.valid(row)

        if uid in ids or row["内容指纹"] in fingerprints:
            raise ValueError("重复题 " + uid)

        ids.add(uid)
        fingerprints.add(row["内容指纹"])

        with ZipFile(BANK / row["题目文件"]) as z:
            xml = z.read("word/document.xml").decode()

            if z.testzip() or any(x in xml for x in ("<w:object", "【答案】", "【缺图】", "[[")):
                raise ValueError("损坏文件或未清理的题文 " + uid)

        word.exam([row], BANK, "检查")

    actual = {p.stem for s in SUBJECTS for p in (BANK / s).glob("*.docx")}

    if actual != ids:
        raise ValueError(f"文件与索引不一致 {actual ^ ids}")

    print(len(ids), "道题结构及答案引用检查通过")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="cmd", required=True)
    commands.add_parser("scan", help="配对并生成审题材料")
    commands.add_parser("status")
    commands.add_parser("validate")
    view = commands.add_parser("review")
    view.add_argument("paper", nargs="?", help="省略时自动选取第一份未评完的试卷")
    view.add_argument("--batch", type=int, default=5, help="自动续评时每批读取的题数")
    view.add_argument("--context", type=int, default=0, help="额外显示题干之前的段落数")
    view.add_argument("numbers", type=int, nargs="*")
    view.add_argument("--images", action="store_true")
    view.add_argument("--template", type=Path)
    view.add_argument("--lines", type=int, default=3)
    command = commands.add_parser("import")
    command.add_argument("files", type=Path, nargs="+")
    command = commands.add_parser("export")
    command.add_argument("--subject", choices=SUBJECTS, required=True)
    command.add_argument("--topic")
    command.add_argument("--star", type=int, choices=range(3, 6))
    command.add_argument("--min-star", type=int, default=3, choices=range(3, 6))
    command.add_argument("--max-star", type=int, default=5, choices=range(3, 6))
    command.add_argument("--year", type=int)
    command.add_argument("--mode", choices=["一模", "二模"])
    command.add_argument("--region")
    command.add_argument("--kind")
    command.add_argument("--limit", type=int)
    command.add_argument("--title")
    args = parser.parse_args()

    if args.cmd == "scan":
        issues = {}

        for key, pair in papers.scan().items():
            try:
                papers.packet(key, pair)
            except Exception as e:
                issues[key] = str(e)

        dump(BANK / "处理报告" / "异常.json", issues)
        status()

        if issues:
            raise ValueError(issues)

    elif args.cmd == "review":
        review(args)
    elif args.cmd == "status":
        status()
    elif args.cmd == "import":
        bank.ingest(json.loads(line) for f in args.files for line in f.read_text(encoding="utf-8-sig").splitlines() if line.strip())
        status()
    elif args.cmd == "export":
        if args.limit is not None and args.limit < 1:
            parser.error("题数必须为正")

        export(args)
    elif args.cmd == "validate":
        validate()


if __name__ == "__main__":
    main()
