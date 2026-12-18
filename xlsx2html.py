"""将可信工作簿转换为自包含的静态查看器。"""
import argparse
import json
from pathlib import Path
from workbook import read_book


def render(book, title):
    template = Path(__file__).with_name("viewer.html").read_text(encoding="utf8")
    payload = json.dumps([title, book], ensure_ascii=False, allow_nan=False)
    return template.replace("__BOOK__", payload.replace("<", "\\u003c"))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("src", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--title")
    parser.add_argument("--skip-col", type=int, action="append", default=[])
    parser.add_argument("--include-hidden", action="store_true")
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args()
    if args.out.suffix.lower() != ".html" or args.src.resolve() == args.out.resolve():
        parser.error("请另选 .html 输出文件")
    if any(i < 1 for i in args.skip_col):
        parser.error("列号从 1 开始")
    data = read_book(args.src, include_hidden=args.include_hidden, skip_cols=args.skip_col)
    if not data:
        parser.error("没有可导出的工作表")
    html = render(data, args.title or args.src.stem)
    with args.out.open("w" if args.force else "x", encoding="utf8") as dest:
        dest.write(html)
    print(len(data), "张表，", sum(len(t["rows"]) for t in data), "条记录")


if __name__ == "__main__":
    main()
