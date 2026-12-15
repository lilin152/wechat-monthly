import sys
import unittest
from tempfile import TemporaryDirectory
from pathlib import Path

import xlrd
import xlwt
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills/wechat-monthly/scripts"))
import main


class MonthTest(unittest.TestCase):
    def test_leap_month(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp) / "2028.2"
            raw = folder / "原始文件"
            raw.mkdir(parents=True)
            book = xlwt.Workbook()
            sheet = book.add_sheet("data")
            rows = []
            for i in range(1, 30):
                day = f"2028-02-{i:02}"
                for col, value in [(1, day), (2, "全部"), (3, 7), (5, day), (9, 2 if i == 29 else 0)]:
                    sheet.write(i+2, col, value)
                rows.append(f"<tr><td>{day}</td><td>1</td><td>0</td><td>1</td><td>{100+i}</td></tr>")
            for col, value in enumerate(["全部", "20271201", "旧文", 10, 0.05], 11):
                sheet.write(3, col, value)
            book.save(str(raw / "tendency_test.xls"))
            growth = raw / "user_analysis.xls"
            growth.write_text("".join(rows), encoding="utf8")
            articles = Workbook()
            a = articles.active
            a.append(["推送时间", "栏目", "标题", "是否原创", "制作"])
            for year in [2027, 2028]:
                a.append([day, "测试", f"{year}.No.1 | 示例", "原创", "论文选编：√"])
            path = Path(tmp) / "2028文章列表 (2).xlsx"
            articles.save(path)
            result, output, note = main.run_once(raw)
            self.assertEqual((result.follower_net, result.follower_total), (29, 129))
            self.assertEqual((result.annual_papers, result.nonannual_papers), (1, 1))
            self.assertIn("年度论文 1 篇，其中标记原创 1 篇", note.read_text("utf8"))
            self.assertEqual(xlrd.open_workbook(output).sheet_by_index(0).row_values(30)[2:4], [203, 10])
            with self.assertRaises(FileExistsError):
                main.run_once(raw)
            growth.write_text("".join(rows[:-1]), encoding="utf8")
            with self.assertRaises(ValueError):
                main.build_result(folder, path)
