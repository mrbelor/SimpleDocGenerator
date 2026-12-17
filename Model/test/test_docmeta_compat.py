"""Regression checks for letter stamps when Word cannot render WPS shapes."""
import copy
import tempfile
import unittest
from pathlib import Path

from docx import Document
from lxml import etree

from Model.compo.errors import UserError
from Model.compo.letters import read_docx_pages
from Model.docmeta import find_page_stamps, read_docvars
from Model.pipeline import _group_pdf_pages_by_stamp
from Model.shablon import generate_word_with_map


def legacy_view(root):
    """Apply OOXML fallback selection for a consumer without the WPS namespace."""
    root = copy.deepcopy(root)
    for ac in root.xpath('//*[local-name()="AlternateContent"]'):
        fallback = ac.find('{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback')
        parent = ac.getparent()
        pos = parent.index(ac)
        if fallback is not None:
            for child in list(fallback):
                parent.insert(pos, child)
                pos += 1
        parent.remove(ac)
    for drawing in root.xpath('//*[local-name()="drawing"]'):
        if drawing.xpath('.//*[namespace-uri()="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"]'):
            drawing.getparent().remove(drawing)
    return root


class StampCompatibilityTests(unittest.TestCase):
    def test_composed_letters_keep_stamps_in_legacy_view(self):
        repo = Path(__file__).resolve().parents[2]
        for starts_in_table in (False, True):
            with self.subTest(starts_in_table=starts_in_table), tempfile.TemporaryDirectory() as tmp:
                template = Path(tmp) / 'template.docx'
                out = Path(tmp) / 'generated.docx'
                doc = Document()
                if starts_in_table:
                    doc.add_table(rows=1, cols=1).cell(0, 0).text = '{{Адрес}}'
                else:
                    doc.add_paragraph('{{Адрес}}')
                doc.save(template)
                generate_word_with_map(
                    [{'Адрес': f'ул. Тестовая, д. {n}'} for n in range(1, 4)],
                    str(template), out, config_path=str(repo / 'exe_belly/address_config.json'),
                )
                self.assertEqual(find_page_stamps(read_docx_pages(out)), [[1], [2], [3]])
                meta, records, warning = read_docvars(out)
                self.assertEqual(meta['count'], 3)
                self.assertEqual(len(records), 3)
                self.assertIsNone(warning)

                legacy = legacy_view(Document(out).element)
                text = ''.join(legacy.xpath('//*[local-name()="t"]/text()'))
                self.assertEqual(find_page_stamps([text]), [[1, 2, 3]])
                shapes = legacy.xpath('//*[local-name()="shape"]')
                self.assertEqual(len({s.get('id') for s in shapes}), 3)
                cell_flags = [s.get('{urn:schemas-microsoft-com:office:office}allowincell') for s in shapes]
                self.assertEqual(cell_flags, ['t' if starts_in_table else 'f'] * 3)

    def test_missing_stamps_are_reported_as_missing_stamps(self):
        with self.assertRaisesRegex(UserError, 'служебные метки'):
            _group_pdf_pages_by_stamp(['Первое письмо без метки'], 'test.docx')

    def test_real_extra_page_remains_an_error(self):
        with self.assertRaisesRegex(UserError, 'лишняя страница'):
            _group_pdf_pages_by_stamp(['Лишняя страница', '[[SDG:1]] Письмо'], 'test.docx')


if __name__ == '__main__':
    unittest.main()
