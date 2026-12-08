from pathlib import Path
from tempfile import TemporaryDirectory
import tkinter as tk
from unittest import TestCase
from unittest.mock import Mock, patch

from team2_app import App


class Team2ColumnTests(TestCase):
    def setUp(self):
        self.app = App.__new__(App)
        self.app.get_selected_services = Mock(return_value=[])
        self.app.columns = Mock()
        self.app.excel_column = Mock()

    def test_basic_pension_opens_the_third_column(self):
        self.app.get_selected_services.return_value = ['기초연금']
        self.app.excel_column.winfo_manager.return_value = ''

        self.app.update_excel_visibility()

        self.app.excel_column.grid.assert_called_once_with(
            row=0, column=2, sticky='nsew', padx=(6, 0),
        )
        self.app.columns.columnconfigure.assert_any_call(1, weight=4, uniform='counsel')
        self.app.columns.columnconfigure.assert_any_call(2, weight=3, uniform='counsel')

    def test_other_benefits_return_the_excel_width_to_preview(self):
        self.app.get_selected_services.return_value = ['차상위계층확인']
        self.app.excel_column.winfo_manager.return_value = 'grid'

        self.app.update_excel_visibility()

        self.app.excel_column.grid_remove.assert_called_once_with()
        self.app.columns.columnconfigure.assert_any_call(2, weight=0, uniform='')
        self.app.columns.columnconfigure.assert_any_call(1, weight=7, uniform='counsel')


class Team2WindowTests(TestCase):
    def test_three_columns_fit_at_startup_and_at_minimum_width(self):
        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f'Tk display unavailable: {error}')
        def close_window():
            for job in root.tk.splitlist(root.tk.call('after', 'info')):
                root.after_cancel(job)
            root.destroy()

        self.addCleanup(close_window)

        with TemporaryDirectory() as directory:
            with patch.object(App, 'get_config_path', return_value=Path(directory) / 'settings.json'):
                app = App(root)
                app.cb_service.set('기초연금')
                app.on_service_change()
                app.update_excel_visibility()
                settled = tk.BooleanVar(root)
                root.after(450, settled.set, True)
                root.wait_variable(settled)

                input_column = app.columns.grid_slaves(row=0, column=0)[0]
                preview_column = app.columns.grid_slaves(row=0, column=1)[0]
                for width in (root.winfo_width(), root.minsize()[0]):
                    with self.subTest(width=width):
                        root.geometry(f'{width}x{root.winfo_height()}')
                        root.after(200, settled.set, True)
                        root.wait_variable(settled)
                        for column in (input_column, preview_column, app.excel_column):
                            self.assertTrue(column.winfo_ismapped())
                            self.assertGreater(column.winfo_width(), 100)
                        self.assertLess(input_column.winfo_rootx(), preview_column.winfo_rootx())
                        self.assertLess(preview_column.winfo_rootx(), app.excel_column.winfo_rootx())
                        self.assertLessEqual(
                            app.excel_column.winfo_rootx() + app.excel_column.winfo_width(),
                            root.winfo_rootx() + root.winfo_width(),
                        )
                        for field in (app.cb_house, app.e_house_direct, app.e_asset_date):
                            self.assertLessEqual(
                                field.winfo_rootx() + field.winfo_width(),
                                input_column.winfo_rootx() + input_column.winfo_width(),
                            )
                preview_width = preview_column.winfo_width()
                app.cb_service.set('차상위계층확인')
                app.on_service_change()
                app.update_excel_visibility()
                root.update_idletasks()
                self.assertFalse(app.excel_column.winfo_ismapped())
                self.assertGreater(preview_column.winfo_width(), preview_width)
