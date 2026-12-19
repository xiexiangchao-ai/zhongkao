# Repository Guidelines

## Project Structure

This repository builds a local question bank from Shanghai mock exams. Keep source code and tests in `tools/`.

- `main.py` exposes the CLI. `papers.py` pairs papers with solutions and extracts review material.
- `bank.py` manages ratings, deduplication, and the Excel index. It uses `index.mjs` when the Codex Node runtime and artifact library are available, with an `openpyxl` fallback.
- `word.py` assembles editable Word documents. `office.py` uses WPS for legacy Word conversion and print previews.

Keep original papers in `数学/`, `物理/`, and `化学/`. Generated files belong in `题库/`, including `题库索引.xlsx` and `汇编试卷/`. Keep these directories and local archives out of commits.

## Development Commands

Run commands from the repository root with Python 3.11 or newer. No build step is required.

- `python -m pip install -r tools/requirements.txt` installs dependencies.
- `python tools/main.py scan` pairs local papers and prepares review material.
- `python tools/main.py status` reports pending questions after a scan.
- `python tools/main.py validate` checks indexed documents, formulas, and answer references.
- `python tools/main.py export --subject 数学 --topic 圆与扇形 --min-star 3 --limit 10` creates a practice paper from an existing bank.

## Coding Style

Use UTF-8 without a BOM and LF line endings. Indent Python by four spaces and JavaScript by two. Use `snake_case` for Python functions, `UPPER_CASE` for constants, and blank lines between logical blocks. Avoid import aliases unless names conflict. Preserve Chinese CLI labels and Excel column names.

## Testing

Run `python -B tools/test_bank.py` for the `unittest` suite. Add `test_*` methods to `BankTests` and use `bank.staging()` for temporary files. No numeric coverage threshold is configured. For layout changes, preview a sample with `python -B tools/office.py 题库/汇编试卷/数学综合练习.docx` on Windows with WPS. Check figure sizes, answer space, and page breaks.

## Review and Contributions

Rate whole questions in the current Codex session. Record lower ratings, admit verified questions rated at least three stars, and flag ambiguous items for review. Close Excel before importing ratings.

Follow the existing short Chinese commit style, such as “修复向量公式转换”. In pull requests, describe the change, link relevant issues, and list tests run. Include before-and-after screenshots for visible layout changes.
