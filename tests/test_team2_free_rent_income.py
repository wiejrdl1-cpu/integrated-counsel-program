from io import BytesIO
import unittest

import pandas as pd

from team2_app import App


def example_workbook():
    workbook = BytesIO()
    columns = ['성명', '주민등록번호', '소득재산상세분류코드명', '최신금액', '반영금액', '반영여부']
    income_items = [
        ('무료임차료(기초연금)', 320000),
        ('국민연금급여', 180000),
        ('기초연금급여', 200000),
        ('일용근로소득', 100000),
        ('실업급여', 50000),
    ]
    rows = [('가상 신청인', '', name, amount, amount, '반영') for name, amount in income_items]
    pd.DataFrame(rows, columns=columns).to_excel(workbook, index=False, engine='openpyxl')
    workbook.seek(0)
    return workbook


class Team2FreeRentIncomeTest(unittest.TestCase):
    def test_basic_pension_preview_includes_free_rent_in_income_total(self):
        app = App.__new__(App)
        app.get_selected_services = lambda: ['기초연금']
        app.current_df = app.parse_single_excel(example_workbook(), '')

        self.assertEqual(
            app.collect_category_text('소득사항'),
            '소득총액 500,000원\n- 무료임차료(기초연금) 320,000원\n- 국민연금급여 180,000원',
        )
