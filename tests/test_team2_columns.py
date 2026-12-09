from pathlib import Path
from tempfile import TemporaryDirectory
import tkinter as tk
from tkinter import ttk
from unittest import TestCase
from unittest.mock import Mock, patch

from pastel_theme import FormButton, PALETTE
from team2_app import App, BenefitPopup


class Team2ColumnTests(TestCase):
    def setUp(self):
        self.app = App.__new__(App)
        self.app.get_selected_services = Mock(return_value=[])
        self.app.columns = Mock()
        self.app.excel_column = Mock()
        self.app._resize_input_columns = Mock()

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
    def test_multi_service_scrollbar_and_benefit_popup_background(self):
        try:
            root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f'Tk display unavailable: {error}')
        def close_window():
            for job in root.tk.splitlist(root.tk.call('after', 'info')):
                root.after_cancel(job)
            root.destroy()
        self.addCleanup(close_window)

        with TemporaryDirectory() as directory, patch.object(
            App, 'get_config_path', return_value=Path(directory) / 'settings.json'
        ):
            app = App(root)
            app.multi_var.set(True)
            app.toggle_multi()
            ready = tk.BooleanVar(root)
            root.after(250, ready.set, True)
            root.wait_variable(ready)
            bar = next(child for child in app.service_list_frame.winfo_children()
                       if isinstance(child, ttk.Scrollbar))
            self.assertTrue(bar.winfo_ismapped())
            self.assertGreater(bar.winfo_rootx(), app.lb_service.winfo_rootx())
            root.tk.call(bar.cget('command'), 'moveto', 1)
            self.assertGreater(app.lb_service.yview()[0], 0)
            app.multi_var.set(False)
            app.toggle_multi()
            self.assertFalse(app.service_list_frame.winfo_manager())

            backgrounds = []

            def inspect_popup():
                popup = next(child for child in root.winfo_children() if isinstance(child, BenefitPopup))
                style = ttk.Style(root)
                backgrounds.append(popup.cget('background'))
                for child in popup.winfo_children():
                    backgrounds.append(style.lookup(child.cget('style'), 'background', ('active',)))
                    if isinstance(child, ttk.Frame):
                        for button in child.winfo_children():
                            backgrounds.extend((button.cget('background'), button.cget('activebackground')))
                popup.ok()

            root.after(150, inspect_popup)
            popup = BenefitPopup(root, ['의료'])
            self.assertEqual(popup.result, ['의료'])
            self.assertGreater(len(backgrounds), 5)
            self.assertEqual(set(backgrounds), {PALETTE['surface']})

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
                service_options = app.cb_service.master.grid_slaves(row=1, column=2)[0]
                self.assertEqual(
                    [child.cget('text') for child in service_options.winfo_children()],
                    ['여러보장 선택', '수급자 책정 여부'],
                )
                file_buttons = app.file_area.master.pack_slaves()[-1].winfo_children()
                self.assertEqual([button.cget('text') for button in file_buttons],
                                 ['가구원 추가', '첨부 파일 반영하기'])
                for button in file_buttons:
                    self.assertIsInstance(button, FormButton)
                    self.assertEqual(button.cget('background'), PALETTE['strong'])
                file_row = app.file_rows[0]
                self.assertIs(file_row.lbl_no.master, file_row.lbl_path.master)
                self.assertEqual(file_row.lbl_no.grid_info()['row'], file_row.lbl_path.grid_info()['row'])
                self.assertLess(file_row.lbl_no.grid_info()['column'], file_row.lbl_path.grid_info()['column'])
                self.assertEqual(file_row.lbl_no.master.cget('highlightthickness'), 1)
                self.assertEqual(file_row.frame.grid_slaves(row=0, column=1)[0].cget('background'),
                                 PALETTE['strong'])
                divider = next(child for child in app.columns.winfo_children() if child.winfo_manager() == 'place')
                initial_width = input_column.winfo_width()
                divider.event_generate('<B1-Motion>', rootx=divider.winfo_rootx() + 64)
                root.after(200, settled.set, True)
                root.wait_variable(settled)
                self.assertGreater(input_column.winfo_width(), initial_width)
                for width in (root.winfo_width(), root.minsize()[0]):
                    with self.subTest(width=width):
                        root.geometry(f'{width}x{root.winfo_height()}')
                        root.after(600, settled.set, True)
                        root.wait_variable(settled)
                        for column in (input_column, preview_column, app.excel_column):
                            self.assertTrue(column.winfo_ismapped())
                            self.assertGreater(column.winfo_width(), 100)
                        self.assertLess(input_column.winfo_rootx(), preview_column.winfo_rootx())
                        self.assertLess(preview_column.winfo_rootx(), app.excel_column.winfo_rootx())
                        self.assertGreaterEqual(service_options.winfo_rooty(),
                                                app.cb_service.winfo_rooty() + app.cb_service.winfo_height())
                        self.assertLessEqual(service_options.winfo_rootx() + service_options.winfo_width(),
                                             input_column.winfo_rootx() + input_column.winfo_width())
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
