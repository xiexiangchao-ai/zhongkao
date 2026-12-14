"""WPS adapter. Runs in a dedicated Windows process, never edits sources."""
import argparse
from pathlib import Path

import win32com.client

ROOT = Path(__file__).resolve().parents[1]
CACHE = ROOT / "题库" / "临时文件"


def converted(path):
    return CACHE / "转换" / path.relative_to(ROOT).with_suffix(".docx")


def run(files):
    app = win32com.client.DispatchEx("kwps.Application")

    try:
        app.Visible = False
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3

        for path in files:
            pdf = path.suffix.lower() == ".docx"
            target = CACHE / "预览" / (path.stem + ".pdf") if pdf else converted(path)

            if target.exists() and target.stat().st_mtime >= path.stat().st_mtime:
                continue

            target.parent.mkdir(parents=True, exist_ok=True)
            doc = app.Documents.Open(str(path), False, True, False)

            try:
                if pdf:
                    doc.ExportAsFixedFormat(str(target), 17)
                else:
                    doc.SaveAs2(str(target), 12)

                print(target.name, flush=True)
            finally:
                doc.Close(False)
    finally:
        app.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("files", nargs="*", type=Path, help="不传路径时转换三科旧卷，传入 docx 时生成打印预览")
    args = parser.parse_args()
    run([p.resolve() for p in args.files] or sorted(ROOT.glob("*学/20*/*.doc")) + sorted(ROOT.glob("物理/20*/*.doc")))
