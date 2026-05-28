#!/usr/bin/env python3
"""Excel 自动化处理工具 — 合并、筛选、统计、导出"""

import argparse
import sys
import io
from pathlib import Path

# Windows 终端编码兼容
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    except Exception:
        pass


def check_deps():
    """检查依赖，给出安装提示"""
    missing = []
    try:
        import pandas
    except ImportError:
        missing.append("pandas")
    try:
        import openpyxl
    except ImportError:
        missing.append("openpyxl")
    if missing:
        print(f"[X] 缺少依赖：{', '.join(missing)}")
        print(f"    请运行：pip install {' '.join(missing)}")
        sys.exit(1)


def merge_files(files: list, output: str, sheet: int = 0):
    """合并多个 Excel/CSV 文件"""
    import pandas as pd

    dfs = []
    for f in files:
        path = Path(f)
        if not path.exists():
            print(f"  [!] 文件不存在，跳过：{f}")
            continue

        if path.suffix.lower() == ".csv":
            df = pd.read_csv(path)
        else:
            df = pd.read_excel(path, sheet_name=sheet)
        print(f"  [+] 读取：{path.name} ({len(df)} 行)")

    if not dfs:
        print("[X] 没有有效文件可合并")
        return

    result = pd.concat(dfs, ignore_index=True)
    result.drop_duplicates(inplace=True)

    if output.endswith(".csv"):
        result.to_csv(output, index=False, encoding="utf-8-sig")
    else:
        result.to_excel(output, index=False)

    print(f"\n[OK] 合并完成：{output} ({len(result)} 行)")


def filter_data(input_file: str, column: str, value: str, output: str, sheet: int = 0):
    """按条件筛选数据"""
    import pandas as pd

    path = Path(input_file)
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path, sheet_name=sheet)

    if column not in df.columns:
        print(f"[X] 列名不存在：{column}")
        print(f"    可用列：{', '.join(df.columns)}")
        return

    # 尝试数值比较
    try:
        num_val = float(value)
        filtered = df[df[column] == num_val]
    except ValueError:
        # 字符串包含匹配
        filtered = df[df[column].astype(str).str.contains(value, na=False)]

    if output.endswith(".csv"):
        filtered.to_csv(output, index=False, encoding="utf-8-sig")
    else:
        filtered.to_excel(output, index=False)

    print(f"[OK] 筛选完成：{output} ({len(filtered)} 行 / 原始 {len(df)} 行)")


def stats(input_file: str, sheet: int = 0):
    """数据统计"""
    import pandas as pd

    path = Path(input_file)
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path, sheet_name=sheet)

    print(f"\n文件：{path.name}")
    print(f"行数：{len(df)}")
    print(f"列数：{len(df.columns)}")
    print(f"\n列名和数据预览：")
    print(df.head(10).to_string())

    print(f"\n数值列统计：")
    num_cols = df.select_dtypes(include=["number"]).columns
    if len(num_cols) > 0:
        print(df[num_cols].describe().to_string())
    else:
        print("  (无数值列)")

    missing = df.isnull().sum()
    if missing.sum() > 0:
        print(f"\n缺失值统计：")
        print(missing[missing > 0].to_string())


def deduplicate(input_file: str, output: str, column: str = None, sheet: int = 0):
    """去重"""
    import pandas as pd

    path = Path(input_file)
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path, sheet_name=sheet)

    before = len(df)
    if column and column in df.columns:
        df.drop_duplicates(subset=[column], inplace=True)
    else:
        df.drop_duplicates(inplace=True)

    if output.endswith(".csv"):
        df.to_csv(output, index=False, encoding="utf-8-sig")
    else:
        df.to_excel(output, index=False)

    print(f"[OK] 去重完成：{output} ({len(df)} 行，移除 {before - len(df)} 条重复)")


def main():
    parser = argparse.ArgumentParser(
        description="Excel 自动化处理工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python excel_tool.py merge data/*.xlsx -o merged.xlsx
  python excel_tool.py filter data.xlsx -c "状态" -v "已完成" -o result.xlsx
  python excel_tool.py stats data.xlsx
  python excel_tool.py dedupe data.xlsx -o cleaned.xlsx
        """,
    )
    sub = parser.add_subparsers(dest="command", help="操作命令")

    # merge
    p_merge = sub.add_parser("merge", help="合并多个文件")
    p_merge.add_argument("files", nargs="+", help="要合并的文件（支持通配符）")
    p_merge.add_argument("-o", "--output", default="merged.xlsx", help="输出文件名")
    p_merge.add_argument("-s", "--sheet", type=int, default=0, help="读取的 sheet 序号（默认0）")

    # filter
    p_filter = sub.add_parser("filter", help="按条件筛选")
    p_filter.add_argument("input", help="输入文件")
    p_filter.add_argument("-c", "--column", required=True, help="筛选列名")
    p_filter.add_argument("-v", "--value", required=True, help="筛选值")
    p_filter.add_argument("-o", "--output", default="filtered.xlsx", help="输出文件名")
    p_filter.add_argument("-s", "--sheet", type=int, default=0)

    # stats
    p_stats = sub.add_parser("stats", help="数据统计")
    p_stats.add_argument("input", help="输入文件")
    p_stats.add_argument("-s", "--sheet", type=int, default=0)

    # dedupe
    p_dedupe = sub.add_parser("dedupe", help="去重")
    p_dedupe.add_argument("input", help="输入文件")
    p_dedupe.add_argument("-o", "--output", default="deduped.xlsx", help="输出文件名")
    p_dedupe.add_argument("-c", "--column", help="按指定列去重")
    p_dedupe.add_argument("-s", "--sheet", type=int, default=0)

    args = parser.parse_args()
    check_deps()

    if args.command == "merge":
        merge_files(args.files, args.output, args.sheet)
    elif args.command == "filter":
        filter_data(args.input, args.column, args.value, args.output, args.sheet)
    elif args.command == "stats":
        stats(args.input, args.sheet)
    elif args.command == "dedupe":
        deduplicate(args.input, args.output, args.column, args.sheet)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
