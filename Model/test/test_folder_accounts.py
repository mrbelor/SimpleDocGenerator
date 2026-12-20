"""Account folder names and independently repeated templates."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from docx import Document
from pypdf import PdfWriter, PdfReader
from pypdf.generic import DictionaryObject, NameObject, DecodedStreamObject

from Controller.config_manager import ConfigManager
from Controller.main_controller import MainController
from Model.load import Source, open_source
from Model.compo.errors import UserError
from Model.compo.folders import folder_name
from Model.pipeline import (TemplateSpec, prepare_data_and_addresses, preflight_check,
                            run_folder_pipeline, existing_folder_targets, output_stems)


def synthetic_convert(paths, output, progress):
    """Deterministic PDF export for routing tests; native Word is checked separately."""
    result = {}
    for i, path in enumerate(paths):
        writer = PdfWriter()
        for number in (1, 2):
            page = writer.add_blank_page(width=595, height=842)
            font = DictionaryObject({NameObject('/Type'): NameObject('/Font'),
                                     NameObject('/Subtype'): NameObject('/Type1'),
                                     NameObject('/BaseFont'): NameObject('/Helvetica')})
            page[NameObject('/Resources')] = DictionaryObject({
                NameObject('/Font'): DictionaryObject({NameObject('/F1'): writer._add_object(font)})})
            content = DecodedStreamObject()
            content.set_data(f'BT /F1 12 Tf 50 700 Td ([[SDG:{number}]] REC{number}) Tj ET'.encode())
            page[NameObject('/Contents')] = writer._add_object(content)
        target = output / f'{path.stem}.pdf'
        writer.write(target)
        result[path] = target
    return result


class FolderAccountTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.source = Source(self.root/'input.xlsx', {'Sheet': pd.DataFrame([
            {'Address': 'Same street, building 1', 'лс': '0001', 'record': 'REC1'},
            {'Address': 'Same street, building 1', 'лс': '0002', 'record': 'REC2'},
        ])})
        self.config = str(Path(__file__).resolve().parents[2]/"exe_belly"/"address_config.json")
        self.template = self.root/'act.docx'
        doc = Document()
        doc.add_paragraph('{{record}}')
        doc.save(self.template)
        self.specs = [TemplateSpec('act.docx', self.template, packet) for packet in ('3', 'УК')]

    def prepare(self):
        return prepare_data_and_addresses(self.source, 'Sheet', True, 'Address', False, account_column='лс')

    def test_same_address_different_accounts(self):
        data, rows = self.prepare()
        self.assertEqual([r.account for r in rows], ['0001', '0002'])
        self.assertEqual(folder_name(rows[0].address, account=rows[0].account),
                         'Same street, building 1 - 0001')
        self.assertEqual(data[0]['Address'], 'Same street, building 1')

    def test_suffix_after_both_cleanups(self):
        address = '630000, обл Новосибирская, г Новосибирск, ул Ленина, д 1, кв 2'
        self.assertEqual(folder_name(address, True, True, '0001'), '630000, ул Ленина, д 1 - 0001')

    def test_missing_and_duplicate_accounts(self):
        for values in (['', '0002'], ['0001', '0001']):
            with self.subTest(values=values):
                self.source.sheets['Sheet']['лс'] = values
                with self.assertRaises(UserError):
                    self.prepare()
        with self.assertRaisesRegex(UserError, "совпадают имена папок"):
            prepare_data_and_addresses(self.source, 'Sheet', True, 'Address', False)

    def test_routes_unique_addresses_without_account_column(self):
        frame = self.source.sheets['Sheet']
        frame.drop(columns='лс', inplace=True)
        frame['Address'] = ['First street', 'Second street']
        data, rows = prepare_data_and_addresses(self.source, 'Sheet', True, 'Address', False)
        output = self.root / 'output'
        with patch('Model.pipeline.convert_all', side_effect=synthetic_convert):
            result = run_folder_pipeline(data, rows, self.specs[:1], output, False, self.config)
        self.assertEqual(result.sliced_pdfs_count, 2)
        for row in rows:
            self.assertTrue((output / 'Отчет' / row.address / '3' / 'act.pdf').is_file())

    def test_bad_account_cannot_escape_folder(self):
        for value in ('a/b', 'a\\b', 'a:b', 'a\n'):
            with self.subTest(value=value), self.assertRaises(UserError):
                folder_name('Street', account=value)

    def test_csv_leading_zero_accounts(self):
        csv = self.root/'input.csv'
        csv.write_text('Address;лс\nStreet;0000123\n', encoding='utf-8')
        self.assertEqual(open_source(csv).records()[0]['лс'], '0000123')

    def test_repeated_rows_are_independent_and_persist(self):
        with patch.object(ConfigManager, '_get_app_dir', return_value=self.root/'config'):
            controller = MainController()
            controller.active_templates = []
            for _ in range(3):
                self.assertTrue(controller.import_and_add_template(str(self.template))[0])
            first, second, third = [item['id'] for item in controller.active_templates]
            self.assertEqual(len({first, second, third}), 3)
            controller.set_template_packet(first, '3')
            controller.set_template_packet(second, 'УК')
            self.assertEqual([s.packet for s in controller.get_template_specs()], ['3', 'УК', None])
            controller.remove_active_template(third)
            reloaded = MainController()
            self.assertEqual([s.packet for s in reloaded.get_template_specs()], ['3', 'УК'])
            self.assertTrue(reloaded.add_active_from_saved('act.docx')[0])
            self.assertTrue(reloaded.import_and_add_template(str(reloaded.config.templates_dir/'act.docx'))[0])
            controller.source = self.source
            controller._sync_account_column(controller.get_columns())
            self.assertEqual(controller.account_column, 'лс')

    def test_output_names_never_collide(self):
        specs = self.specs + [TemplateSpec('act (2).docx', self.root/'act (2).docx', '3')]
        self.assertEqual(output_stems(specs), ['act', 'act (3)', 'act (2)'])

    def test_uk_warning_is_skippable_and_routes_single_page_letters(self):
        check = preflight_check(self.source, 'Sheet', self.specs, True, 'Address', False,
                                self.config, account_column='лс')
        self.assertFalse(check.errors, check.errors)
        self.assertTrue(any('УК' in message for message in check.warnings))
        output = self.root/'output'
        with patch('Model.pipeline.convert_all', side_effect=synthetic_convert):
            result = run_folder_pipeline(check.data, check.table_rows, self.specs, output, False, self.config,
                                         confirm_warnings=lambda warnings: True)
        self.assertEqual(result.sliced_pdfs_count, 4)
        for index, row in enumerate(check.table_rows, 1):
            base = output/'Отчет'/folder_name(row.address, account=row.account)
            for packet, name in (('3', 'act.pdf'), ('УК', 'act (2).pdf')):
                pdf = PdfReader(base/packet/name)
                self.assertEqual(len(pdf.pages), 1)
                self.assertIn(f'REC{index}', pdf.pages[0].extract_text())
                self.assertNotIn(f'REC{3-index}', pdf.pages[0].extract_text())
        targets = existing_folder_targets(output, check.table_rows, self.specs, False)
        self.assertEqual(len(targets), 6)  # 4 common files and 2 account folders

    def test_same_packet_repeat_does_not_overwrite(self):
        self.specs[1] = TemplateSpec('act.docx', self.template, '3')
        data, rows = self.prepare()
        with patch('Model.pipeline.convert_all', side_effect=synthetic_convert):
            run_folder_pipeline(data, rows, self.specs, self.root/'output', False, self.config)
        base = self.root/'output'/'Отчет'/folder_name(rows[0].address, account=rows[0].account)/'3'
        self.assertEqual(sorted(p.name for p in base.glob('*.pdf')), ['act (2).pdf', 'act.pdf'])

    def test_plain_repeated_templates_have_distinct_outputs(self):
        data, rows = self.prepare()
        with patch.object(ConfigManager, '_get_app_dir', return_value=self.root/'config'):
            controller = MainController()
            controller.active_templates = []
            for _ in range(2):
                controller.import_and_add_template(str(self.template))
            from Model.pipeline import CheckResult
            paths = controller.execute_plain_files(CheckResult(data=data), custom_dir_path=str(self.root/'plain'))
            self.assertEqual(len(set(paths)), 2)
            self.assertTrue(all(path.is_file() for path in paths))


if __name__ == '__main__':
    unittest.main()
