from pathlib import Path
from tempfile import TemporaryDirectory
import tkinter as tk
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook

from team2_app import App


class Team2RepeatPreviewTests(TestCase):
    def test_replacing_an_excel_after_copy_refreshes_the_preview(self):
        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f'Tk display unavailable: {error}')

        def close():
            for job in root.tk.splitlist(root.tk.call('after', 'info')):
                root.after_cancel(job)
            root.destroy()

        self.addCleanup(close)
        copied = []
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            with (
                patch.object(App, 'get_config_path', return_value=folder / 'settings.json'),
                patch('team2_app.messagebox.showinfo'),
                patch('team2_app.messagebox.showwarning') as warning,
                patch('team2_app.messagebox.showerror') as error,
                patch.object(root, 'clipboard_clear'),
                patch.object(root, 'clipboard_append', side_effect=copied.append),
            ):
                app = App(root)
                app.cb_service.set('기초연금')
                app.on_service_change()
                app.e_date.insert(0, '2026.12.01.')
                app.e_income.insert(0, '250000')

                def settle():
                    ready = tk.BooleanVar(root)
                    root.after(500, ready.set, True)
                    root.wait_variable(ready)

                def attach(name, amount):
                    file = folder / f'{name}.xlsx'
                    book = Workbook()
                    book.active.append(['성명', '주민등록번호', '소득재산상세분류코드명', '최신금액', '반영금액', '반영여부'])
                    book.active.append([name, None, '국민연금급여', amount, amount, '반영'])
                    book.save(file)
                    with patch('team2_app.filedialog.askopenfilename', return_value=str(file)):
                        app.file_rows[0].pick()

                def preview():
                    return app.txt.get('1.0', 'end-1c')

                attach('가상사례A', 111000)
                app.generate_preview()
                app.copy_clipboard()
                self.assertIn('가상사례A', copied[-1])

                app.e_date.delete(0, 'end')
                app.e_date.insert(0, '2026.12.02.')
                settle()
                self.assertIn('2026.12.02.', preview())

                attach('가상사례B', 222000)
                self.assertEqual(preview(), '')
                app.load_all_excels()
                settle()
                self.assertIn('가상사례B', preview())
                self.assertIn('222,000원', preview())
                self.assertNotIn('가상사례A', preview())

                attach('가상사례C', 333000)
                app.generate_preview()
                app.copy_clipboard()
                self.assertIn('가상사례C', copied[-1])
                self.assertIn('333,000원', copied[-1])
                self.assertNotIn('가상사례B', copied[-1])
                warning.assert_not_called()
                error.assert_not_called()
