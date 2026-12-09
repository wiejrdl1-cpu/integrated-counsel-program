import tkinter as tk
from tkinter import ttk
from unittest import TestCase
from unittest.mock import patch

from pastel_theme import FormButton, PALETTE
from team1_app import App


class Team1LayoutTests(TestCase):
    def test_all_default_case_inputs_fit_when_all_benefits_are_selected(self):
        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f'Tk display unavailable: {error}')

        def close():
            for job in root.tk.splitlist(root.tk.call('after', 'info')):
                root.after_cancel(job)
            root.destroy()

        self.addCleanup(close)
        with patch.object(App, 'load_json', return_value={}):
            app = App(root)
            root.geometry('1366x708')
            for var in app.service_vars.values():
                var.set(True)
            app.refresh_income_inputs()
            settled = tk.BooleanVar(root)
            root.after(650, settled.set, True)
            root.wait_variable(settled)

            viewport = app.input_root.master
            self.assertLessEqual(app.input_root.winfo_height(), viewport.winfo_height())
            for field in (
                app.e_date, app.e_deposit, app.e_rent, app.e_asset_date,
                app.person_rows[0].e_relation, app.person_rows[0].e_work_deduction,
                app.supporter_rows[0].e_birth, *app.income_entries.values(),
            ):
                self.assertTrue(field.winfo_viewable())
                self.assertLessEqual(field.winfo_rooty() + field.winfo_height(),
                                     viewport.winfo_rooty() + viewport.winfo_height())
                self.assertGreater(field.winfo_width(), 40)

            sections = viewport.winfo_children()[0].winfo_children()[1:]
            self.assertEqual(
                [section.cget('text') for section in sections],
                ['신청 정보', '부양의무자', '주거 정보', '가구원별 엑셀 파일',
                 '소득인정액', '소득공제', '금융재산 조회기준일', '입력 관리'],
            )
            self.assertEqual(len({section.winfo_rootx() for section in sections}), 1)

            self.assertEqual(ttk.Style(root).lookup('TFrame', 'background'), PALETTE['surface'])

            def buttons(widget):
                for child in widget.winfo_children():
                    if isinstance(child, FormButton):
                        yield child
                    yield from buttons(child)

            visible = {button.cget('text'): button for button in buttons(root)}
            self.assertEqual(visible['상담내역 복사'].cget('background'), PALETTE['strong'])
            self.assertEqual(visible['상담내역 생성'].cget('background'), PALETTE['rose'])
            for label in ('엑셀 파일 첨부', '가구원 추가', '엑셀 파일 반영하기'):
                self.assertEqual(visible[label].cget('background'), PALETTE['strong'])
            person = app.person_rows[0]
            self.assertEqual(person.cb_work['values'], ('있음', '없음'))
            self.assertTrue(person.cb_work.instate(['readonly']))
            person.cb_work.current(1)
            self.assertEqual(app.collect_state()['persons'][0]['work'], '없음')

            add_supporter = visible['부양의무자 추가']
            self.assertEqual(add_supporter.cget('background'), PALETTE['strong'])
            self.assertIs(app.supporter_outer.pack_slaves()[-1], add_supporter)
            self.assertEqual(add_supporter.pack_info()['anchor'], 'w')
            first = app.supporter_rows[0]
            delete = first.frame.grid_slaves(row=0, column=6)[0]
            self.assertEqual(first.no_supporter_check.grid_info()['column'], 7)
            self.assertGreaterEqual(first.no_supporter_check.winfo_rootx(),
                                    delete.winfo_rootx() + delete.winfo_width())
            add_supporter.invoke()
            second = app.supporter_rows[1]
            self.assertFalse(second.no_supporter_check.winfo_manager())
            app.remove_supporter_row(first)
            self.assertEqual(second.no_supporter_check.grid_info()['column'], 7)
