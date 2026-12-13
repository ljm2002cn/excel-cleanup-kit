#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""excel-cleanup-kit —— 三个真实需求的表格清洗脚本（合并 / 去重 / 对账）。

只依赖标准库 + openpyxl。三条命令，没有配置文件，没有云服务。

用法：
    python3 clean.py merge  --in samples/merge/in  --out /tmp/merged.xlsx
    python3 clean.py dedupe --in samples/dedupe/in/orders.csv --out /tmp/deduped.xlsx
    python3 clean.py recon  --left samples/recon/in/platform.xlsx \
                            --right samples/recon/in/backend.xlsx \
                            --key 订单号 --amount 金额 --out /tmp/recon.xlsx
"""

import argparse
import csv
import os
import re
import sys

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("需要 openpyxl：pip install openpyxl")

HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(bold=True, color="FFFFFF")
SUM_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------------------------------------------------------------- 读表
def read_table(path):
    """读 csv / xlsx，返回 (表头 list, 数据 list[list])。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    rows = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError(f"无法解码：{path}")
        rows = [r for r in rows if any(c.strip() for c in r)]
        if not rows:
            return [], []
        return [h.strip() for h in rows[0]], [r for r in rows[1:]]
    if ext in (".xlsx", ".xlsm"):
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        rows = [r for r in rows if any(c not in (None, "") for c in r)]
        if not rows:
            return [], []
        header = [("" if c is None else str(c)).strip() for c in rows[0]]
        return header, [list(r) for r in rows[1:]]
    raise ValueError(f"不支持的文件类型：{ext}（只认 csv / xlsx）")


def norm_key(v):
    """键值标准化：去空格、全角转半角、统一大写。"""
    if v is None:
        return ""
    s = str(v)
    s = s.replace("\u3000", " ")
    out = []
    for ch in s:
        code = ord(ch)
        if code == 0x3000:
            out.append(" ")
        elif 0xFF01 <= code <= 0xFF5E:
            out.append(chr(code - 0xFEE0))
        else:
            out.append(ch)
    return "".join(out).strip().upper()


def to_num(v):
    """把 '¥1,299.00' / '860元' / '1 599' 这类清成 float；转不动返回 None。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v)
    s = s.replace("\u3000", "").replace(" ", "").replace(",", "")
    s = re.sub(r"[¥￥$元人民币RMBrmb]", "", s)
    s = s.strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def write_sheet(ws, header, rows, bold_last=False):
    ws.append(header)
    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        ws.append(r)
    last = ws.max_row
    for row in ws.iter_rows(min_row=1, max_row=last, max_col=len(header)):
        for c in row:
            c.border = BORDER
    if bold_last and last > 1:
        for c in ws[last]:
            c.font = Font(bold=True)
            c.fill = SUM_FILL
    for i, h in enumerate(header, start=1):
        width = max(10, min(40, len(str(h)) + 6))
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"


# ---------------------------------------------------------------- merge
def cmd_merge(args):
    files = []
    for name in sorted(os.listdir(args.indir)):
        ext = os.path.splitext(name)[1].lower()
        if ext in (".csv", ".xlsx", ".xlsm"):
            files.append(os.path.join(args.indir, name))
    if not files:
        sys.exit(f"目录里没有 csv/xlsx：{args.indir}")

    columns = []          # 表头并集，按首次出现顺序
    per_file = []
    for path in files:
        header, rows = read_table(path)
        union = list(columns)
        for h in header:
            if h not in union:
                union.append(h)
        columns = union
        per_file.append((os.path.basename(path), header, rows))

    out_rows = []
    for fname, header, rows in per_file:
        idx = {h: i for i, h in enumerate(header)}
        for r in rows:
            line = []
            for c in columns:
                i = idx.get(c)
                line.append(r[i] if i is not None and i < len(r) else "")
            line.append(fname)
            out_rows.append(line)

    out_header = columns + ["来源文件"]

    dup_total = 0
    if args.dedupe_on:
        deduped, seen = [], {}
        keys = [k.strip() for k in args.dedupe_on.split(",") if k.strip()]
        kidx = [out_header.index(k) for k in keys if k in out_header]
        for r in out_rows:
            sig = tuple(norm_key(r[i]) for i in kidx)
            if sig in seen:
                dup_total += 1
                continue
            seen[sig] = True
            deduped.append(r)
        out_rows_out = deduped
    else:
        out_rows_out = out_rows

    wb = Workbook()
    ws = wb.active
    ws.title = "合并总表"
    write_sheet(ws, out_header, out_rows_out)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(out_header))}{max(1, ws.max_row)}"

    ws2 = wb.create_sheet("合并说明")
    info = [["项目", "值"]]
    info.append(["输入文件数", len(files)])
    info.append(["输入数据行数", sum(len(r) for _, _, r in per_file)])
    info.append(["输出行数", len(out_rows_out)])
    info.append(["列数", len(out_header)])
    info.append(["按指定列去重删掉", dup_total])
    info.append(["表头并集", " / ".join(columns)])
    for fname, header, rows in per_file:
        info.append([f"文件：{fname}", f"{len(rows)} 行 / {len(header)} 列"])
    write_sheet(ws2, info[0], info[1:])
    ws2.column_dimensions["A"].width = 26
    ws2.column_dimensions["B"].width = 70

    wb.save(args.out)
    print(f"[merge] 文件 {len(files)} 个 → 输入 {sum(len(r) for _, _, r in per_file)} 行 → 输出 {len(out_rows_out)} 行 / {len(out_header)} 列")
    if args.dedupe_on:
        print(f"[merge] 按列去重删掉 {dup_total} 行（键：{args.dedupe_on}）")
    for fname, header, rows in per_file:
        print(f"  - {fname}: {len(rows)} 行")
    print(f"[merge] 写出 {args.out}")


# ---------------------------------------------------------------- dedupe
def cmd_dedupe(args):
    header, rows = read_table(args.infile)
    if args.keys:
        keys = [k.strip() for k in args.keys.split(",") if k.strip()]
        kidx = []
        for k in keys:
            if k not in header:
                sys.exit(f"没有这一列：{k}（现有列：{', '.join(header)}）")
            kidx.append(header.index(k))
    else:
        kidx = list(range(len(header)))

    seen, kept, dup = {}, [], []
    for i, r in enumerate(rows, start=2):          # 行号按 Excel 计（表头=1）
        sig = tuple(norm_key(r[j]) if j < len(r) else "" for j in kidx)
        if sig in seen:
            dup.append(list(r) + [i, seen[sig]])
            continue
        seen[sig] = i
        kept.append(list(r))

    wb = Workbook()
    ws = wb.active
    ws.title = "去重后"
    write_sheet(ws, header, kept)

    ws2 = wb.create_sheet("重复明细")
    if dup:
        dh = header + ["重复行号", "首次出现行号"]
        write_sheet(ws2, dh, dup)
    else:
        ws2.append(["结果", "没有重复行"])
        ws2["A1"].font = Font(bold=True)

    ws3 = wb.create_sheet("去重说明")
    keyname = args.keys if args.keys else "全部列"
    info = [
        ["项目", "值"],
        ["判重键", keyname],
        ["输入行数", len(rows)],
        ["去重后行数", len(kept)],
        ["删掉重复行", len(dup)],
        ["保留口径", "同一个键保留首次出现的那一行，后面的行进「重复明细」页"],
        ["键值标准化", "去前后空格、全角转半角、英文统一大写"],
    ]
    write_sheet(ws3, info[0], info[1:])
    ws3.column_dimensions["A"].width = 18
    ws3.column_dimensions["B"].width = 62

    wb.save(args.out)
    print(f"[dedupe] 输入 {len(rows)} 行 → 输出 {len(kept)} 行，删掉重复 {len(dup)} 行（判重键：{keyname}）")
    print(f"[dedupe] 写出 {args.out}")


# ---------------------------------------------------------------- recon
def cmd_recon(args):
    lh, lrows = read_table(args.left)
    rh, rrows = read_table(args.right)

    def check(header, name):
        for need in (args.key, args.amount):
            if need not in header:
                sys.exit(f"{name} 里没有「{need}」列（现有列：{', '.join(header)}）")

    check(lh, args.left)
    check(rh, args.right)

    def build(header, rows):
        ki, ai = header.index(args.key), header.index(args.amount)
        d = {}
        for r in rows:
            k = norm_key(r[ki] if ki < len(r) else "")
            if not k:
                continue
            if k in d:
                d[k] = (d[k][0] + (to_num(r[ai]) or 0.0), d[k][1] + 1)
            else:
                d[k] = (to_num(r[ai]) or 0.0, 1)
        return d

    left = build(lh, lrows)
    right = build(rh, rrows)

    diff_rows = []
    counts = {"一致": 0, "金额不符": 0, "仅左侧有": 0, "仅右侧有": 0}
    for k in sorted(set(left) | set(right)):
        if k in left and k in right:
            lp, rp = left[k][0], right[k][0]
            d = round(lp - rp, 2)
            t = "一致" if abs(d) <= args.tol else "金额不符"
            counts[t] += 1
            diff_rows.append([k, t, round(lp, 2), round(rp, 2), d if t == "金额不符" else 0.0])
        elif k in left:
            counts["仅左侧有"] += 1
            diff_rows.append([k, "仅左侧有", round(left[k][0], 2), "—", "—"])
        else:
            counts["仅右侧有"] += 1
            diff_rows.append([k, "仅右侧有", "—", round(right[k][0], 2), "—"])

    wb = Workbook()
    ws = wb.active
    ws.title = "差异表"
    header = [args.key, "差异类型", f"左侧{args.amount}", f"右侧{args.amount}", "差额(左-右)"]
    write_sheet(ws, header, diff_rows)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=3, max_col=5):
        for c in row:
            if isinstance(c.value, (int, float)):
                c.number_format = "0.00"

    ws2 = wb.create_sheet("汇总")
    info = [["差异类型", "条数"]]
    for k, v in counts.items():
        info.append([k, v])
    info.append(["合计", sum(counts.values())])
    info.append(["比对口径", f"键={args.key}，金额列={args.amount}，容差 ±{args.tol}"])
    info.append(["差额方向", "一律「左侧 − 右侧」；负数=左侧少，正数=左侧多"])
    info.append(["空值", "一边没有的金额填「—」不填 0，避免与「金额不符」混淆"])
    write_sheet(ws2, info[0], info[1:], bold_last=False)
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 58

    wb.save(args.out)
    print(f"[recon] 左侧 {len(left)} 个键 / 右侧 {len(right)} 个键 → 差异表 {len(diff_rows)} 行")
    print(f"[recon] 一致 {counts['一致']} · 金额不符 {counts['金额不符']} · 仅左侧 {counts['仅左侧有']} · 仅右侧 {counts['仅右侧有']}")
    print(f"[recon] 写出 {args.out}")


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="表格清洗三件套：merge / dedupe / recon")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("merge", help="目录下多个 xlsx/csv 按表头对齐合并")
    p.add_argument("--in", dest="indir", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--dedupe-on", default="", help="合并后按这些列去重，逗号分隔（可选）")
    p.set_defaults(func=cmd_merge)

    p = sub.add_parser("dedupe", help="按指定列去重，输出重复明细")
    p.add_argument("--in", dest="infile", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--keys", default="", help="判重列，逗号分隔；不给=全部列")
    p.set_defaults(func=cmd_dedupe)

    p = sub.add_parser("recon", help="两张表按 key 对账，出三类差异")
    p.add_argument("--left", required=True)
    p.add_argument("--right", required=True)
    p.add_argument("--key", default="订单号")
    p.add_argument("--amount", default="金额")
    p.add_argument("--tol", type=float, default=0.01)
    p.add_argument("--out", required=True)
    p.set_defaults(func=cmd_recon)

    args = ap.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
