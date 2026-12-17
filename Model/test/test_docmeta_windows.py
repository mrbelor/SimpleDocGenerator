"""Regression fixtures exported by real Windows Word with synthetic text."""
import unittest
from pathlib import Path

from Model.compo.letters import read_pages
from Model.docmeta import find_page_stamps, strip_stamps
from Model.pipeline import _group_pdf_pages_by_stamp


class WindowsStampTests(unittest.TestCase):
    def test_real_windows_word_exports(self):
        fixtures = Path(__file__).with_name('fixtures')
        for name in ('windows-word-paragraph.pdf', 'windows-word-table.pdf'):
            with self.subTest(name=name):
                pages = read_pages(fixtures / name)
                self.assertEqual(find_page_stamps(pages), [[1]])
                self.assertEqual(_group_pdf_pages_by_stamp(pages, name), [(1, [0])])
                self.assertNotIn('SD G', strip_stamps(pages[0]))

    def test_whitespace_between_stamp_characters(self):
        for stamp in ('[[SDG:216]]', '[[SD G:2 16]]', '[ [ S D G : 2 1 6 ] ]',
                      '[[S\nD\tG:2\u00a01\u20096]]'):
            with self.subTest(stamp=stamp):
                self.assertEqual(find_page_stamps([stamp + stamp]), [[216]])
                self.assertEqual(strip_stamps('before' + stamp + 'after'), 'beforeafter')

    def test_multi_page_letters_keep_boundaries(self):
        pages = ['[[SD G:1]] First', 'Continuation', '[[S DG:2]] Second']
        self.assertEqual(_group_pdf_pages_by_stamp(pages, 'synthetic'), [(1, [0, 1]), (2, [2])])

    def test_incomplete_or_unrelated_text_is_not_a_stamp(self):
        self.assertEqual(find_page_stamps(['SD G:1', '[[SDX:1]]', '[[SDG:one]]']), [[], [], []])


if __name__ == '__main__':
    unittest.main()
