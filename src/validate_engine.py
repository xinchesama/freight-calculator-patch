"""使用历史已结算 Excel 账单反向交叉校验引擎公式求值一致性的命令行脚本（脱敏版）。

用法示例：
    python src/validate_engine.py --core /path/to/freight_core.pyc --files bill1.xlsx bill2.xlsx
"""
import argparse
import os
import time
import openpyxl

from core_patch import apply, load_core


def last_data_row(ws, col):
    last = 1
    for (r, c), cell in ws._cells.items():
        if c == col and cell.value not in (None, ''):
            if r > last:
                last = r
    return last


def check_workbook(core, path, max_rows=None):
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    sn = wb_f.sheetnames[0]
    ws, wsv = wb_f[sn], wb_v[sn]
    hdr = core.find_header(ws)
    if core.COL_FREIGHT not in hdr or core.COL_WEIGHT not in hdr:
        return None
    yc, wc, pc = hdr[core.COL_FREIGHT], hdr[core.COL_WEIGHT], hdr.get(core.COL_PROVINCE)
    cc = hdr.get(core.COL_CITY)
    tables = {}
    for s in core.get_rate_sheets(wb_f):
        tables.update(core.build_tables(wb_f, s))
    ns = core.build_ns(tables)
    tpl = core.pick_formula(ws, yc)
    if not tpl:
        return None
    last = last_data_row(ws, wc)
    if max_rows:
        last = min(last, max_rows)
    ok = bad = 0
    for r in range(2, last + 1):
        f = ws.cell(r, yc).value
        if not (isinstance(f, str) and f.startswith('=')):
            continue
        p = ws.cell(r, pc).value if pc else None
        city = ws.cell(r, cc).value if cc else None
        w = ws.cell(r, wc).value
        try:
            got = core.eval_freight(tpl, r, p, city, w, ns)
        except Exception:
            bad += 1
            continue
        exp = wsv.cell(r, yc).value
        if isinstance(got, (int, float)) and isinstance(exp, (int, float)):
            if abs(round(float(got), 2) - round(float(exp), 2)) < 0.011:
                ok += 1
            else:
                bad += 1
        elif exp not in (None, ''):
            bad += 1
    return ok, bad


def main():
    parser = argparse.ArgumentParser(description='交叉验证运费计算引擎与历史 Excel 账单的一致性')
    parser.add_argument('--core', required=True, help='外部 freight_core.pyc 路径')
    parser.add_argument('--files', nargs='+', required=True, help='待核验的 xlsx 文件列表')
    parser.add_argument('--max-rows', type=int, default=None, help='可选：最多抽检行数')
    args = parser.parse_args()

    core = apply(load_core(args.core))
    for path in args.files:
        t0 = time.time()
        res = check_workbook(core, path, max_rows=args.max_rows)
        if res is None:
            print(f'SKIP {os.path.basename(path)}')
            continue
        ok, bad = res
        total = ok + bad
        rate = (ok / total * 100.0) if total else 0.0
        print(f'{os.path.basename(path)} | 一致={ok} 不一致={bad} 一致率={rate:.2f}% 耗时={time.time() - t0:.2f}s')


if __name__ == '__main__':
    main()
