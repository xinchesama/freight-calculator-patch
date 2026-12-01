"""运费计算器运行时修复补丁（脱敏公开版）。

在不改动原计费语义的前提下，修复四处根因：
1. 表头别名     —— 兼容「目的省份名称」「目的城市名称」「计费重量」等常见表头写法；
2. 幽灵行清理   —— 加载工作簿后剥离数据区下方被格式化撑满的尾部空行；
3. 复杂度优化   —— 将 build_tables / parse_prepay / clear_below 中重复计算的 ws.max_column 提到循环外；
4. 客户名配对   —— 当上下期客户名称存在简称/全称差异（如「客户A」与「客户A商贸」）时按唯一前缀自动配对并记录日志。
"""
import marshal
import sys
import types

import openpyxl
from openpyxl.utils import get_column_letter

ALIASES = {
    '目的省份名称': '目的地省', '目的省份': '目的地省', '目的省': '目的地省', '省份': '目的地省',
    '目的城市名称': '目的地市', '目的城市': '目的地市',
    '目的市': '目的地市', '城市': '目的地市',
    '计费重量': '结算重量', '重量': '结算重量',
    '运费金额': '运费',
    '运单号': '单号', '快递单号': '单号',
}

_log_sink = []
_logged = set()


def log(msg):
    if _log_sink:
        try:
            _log_sink[-1](msg)
            return
        except Exception:
            pass
    print(msg)


def load_core(path):
    """按路径加载外部 freight_core 字节码模块（本公开仓不包含软件本体 .pyc 文件）。"""
    core = types.ModuleType('freight_core')
    core.__dict__['__name__'] = 'freight_core'
    with open(path, 'rb') as f:
        exec(marshal.loads(f.read()), core.__dict__)
    sys.modules['freight_core'] = core
    return core


def _last_value_row(ws):
    last = 1
    for (r, _c), cell in ws._cells.items():
        if cell.value not in (None, ''):
            if r > last:
                last = r
    return last


def trim_workbook(wb):
    """剥掉每个工作表尾部的空白幽灵行，让 max_row 回到真实数据区。"""
    removed = 0
    for ws in wb.worksheets:
        try:
            last = _last_value_row(ws)
            maxr = ws.max_row
            if maxr > last:
                for key in [k for k in ws._cells if k[0] > last]:
                    del ws._cells[key]
                for key in [k for k in ws.row_dimensions if k > last]:
                    del ws.row_dimensions[key]
                removed += maxr - last
        except Exception:
            continue
    return removed


def normalize_headers(raw_header_map):
    """纯函数：将表头字典按 ALIASES 归一。"""
    return {ALIASES.get(k, k): v for k, v in raw_header_map.items()}


def match_unique_prefix(name, prev_names):
    """纯函数：在历史客户名集合中查找唯一前缀匹配项。"""
    if name in prev_names:
        return name, False
    cands = [p for p in prev_names if name.startswith(p) or p.startswith(name)]
    if len(cands) == 1:
        return cands[0], True
    return name, False


def apply(core):
    raw_find_header = core.find_header

    def find_header(ws):
        return normalize_headers(raw_find_header(ws))

    raw_load = core.openpyxl.load_workbook

    def load_workbook(filename, *a, **kw):
        wb = raw_load(filename, *a, **kw)
        if not kw.get('read_only'):
            n = trim_workbook(wb)
            if n and filename not in _logged:
                _logged.add(filename)
                log('        · 已忽略 %s 行尾部空白行（幽灵行）' % format(n, ','))
        return wb

    core.openpyxl.load_workbook = load_workbook

    def build_tables(wb_values, sheetname):
        ws = wb_values[sheetname]
        maxr, real_c = ws.max_row, ws.max_column
        maxc = max(real_c, 30)
        grid = [[ws.cell(r, c).value if c <= real_c else None
                 for c in range(1, maxc + 1)] for r in range(1, maxr + 1)]
        tables = {}
        for c0 in range(1, maxc + 1):
            for c1 in range(c0, maxc + 1):
                d = {}
                for r in range(maxr):
                    k = grid[r][c0 - 1]
                    if isinstance(k, str):
                        k = k.strip()
                    if k is None or k == '':
                        continue
                    d.setdefault(k, grid[r][c0 - 1:c1])
                tables['%s!%s:%s' % (sheetname, get_column_letter(c0), get_column_letter(c1))] = d
        return tables

    def parse_prepay(ws):
        maxr, maxc = ws.max_row, ws.max_column
        for r in range(1, maxr + 1):
            for c in range(1, maxc + 1):
                v = ws.cell(r, c).value
                if not isinstance(v, str):
                    continue
                m = core.PREPAY_RE.search(v)
                if not m:
                    continue
                try:
                    return float(m.group(2))
                except (TypeError, ValueError):
                    continue
        return None

    def clear_below(ws, row):
        for key in [k for k in ws._cells if k[0] > row]:
            ws._cells[key].value = None

    raw_normalize = core.normalize_name
    state = {'phase': 'prev', 'prev': [], 'listed': 0}
    raw_list = core.list_xlsx

    def list_xlsx(folder):
        files = raw_list(folder)
        state['listed'] += 1
        if state['listed'] == 2:
            state['phase'] = 'cur'
        return files

    def normalize_name(filename, extra_prefixes):
        n = raw_normalize(filename, extra_prefixes)
        if state['phase'] == 'prev':
            if n not in state['prev']:
                state['prev'].append(n)
            return n
        matched, auto = match_unique_prefix(n, state['prev'])
        if auto:
            log('        · 客户名自动配对：「%s」→ 上期「%s」' % (n, matched))
        return matched

    core.find_header = find_header
    core.build_tables = build_tables
    core.parse_prepay = parse_prepay
    core.clear_below = clear_below
    core.list_xlsx = list_xlsx
    core.normalize_name = normalize_name

    raw_run = core.run_batch

    def run_batch(cfg, log=None, progress=None):
        if callable(log):
            _log_sink.append(log)
        state['phase'] = 'prev'
        state['prev'] = []
        state['listed'] = 0
        _logged.clear()
        try:
            return raw_run(cfg, log=log, progress=progress)
        finally:
            if callable(log):
                _log_sink.pop()

    core.run_batch = run_batch
    return core
