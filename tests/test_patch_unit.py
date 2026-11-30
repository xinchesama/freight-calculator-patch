"""补丁核心纯逻辑离线单元测试（不依赖第三方专有字节码与真实账单）。"""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))

import openpyxl
from core_patch import match_unique_prefix, normalize_headers, trim_workbook


class TestCorePatch(unittest.TestCase):
    def test_normalize_headers(self):
        raw = {'运单号': 1, '目的省份名称': 5, '目的城市名称': 6, '计费重量': 7, '运费金额': 8}
        got = normalize_headers(raw)
        self.assertEqual(got['单号'], 1)
        self.assertEqual(got['目的地省'], 5)
        self.assertEqual(got['目的地市'], 6)
        self.assertEqual(got['结算重量'], 7)
        self.assertEqual(got['运费'], 8)

    def test_match_unique_prefix(self):
        prev = ['客户A', '客户B', '华东物流']
        self.assertEqual(match_unique_prefix('客户A商贸', prev), ('客户A', True))
        self.assertEqual(match_unique_prefix('客户B', prev), ('客户B', False))
        # 前缀不唯一时不得盲目匹配
        ambiguous = ['星辰', '星辰科技']
        self.assertEqual(match_unique_prefix('星辰科技园', ambiguous), ('星辰科技园', False))

    def test_trim_workbook_ghost_rows(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.cell(1, 1, '单号')
        ws.cell(2, 1, 'YT001')
        # 构造幽灵空行
        ws.cell(5000, 1, None)
        self.assertEqual(ws.max_row, 5000)
        removed = trim_workbook(wb)
        self.assertEqual(removed, 4998)
        self.assertEqual(ws.max_row, 2)


if __name__ == '__main__':
    unittest.main()
