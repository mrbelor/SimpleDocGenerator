import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

from Model.post_table import distribute_post, read_post


class PostTableTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.post = self.root / "Отправления.xlsx"
        self.header = ["Адрес получателя", "ШПИ", "Дата сдачи отправления", "Комментарий"]
        self.records = [
            {"address": "ул. Ленина, д. 2, кв. 5", "account": account,
             "uk": "ул. Садовая, д. 1, оф. 8"}
            for account in ("001", "002")
        ]
        self.folders = []
        for record in self.records:
            folder = self.root / "Отчет" / (record["address"] + " - " + record["account"])
            self.folders.append(folder)
            for packet in ("1", "2", "3", "УК"):
                (folder / packet).mkdir(parents=True)

    def write_post(self, *rows):
        wb = Workbook()
        wb.active.append(self.header)
        for row in rows:
            wb.active.append(row)
        wb.save(self.post)

    def distribute(self, confirm=None):
        return distribute_post(self.records, {key: key for key in self.records[0]},
                               read_post(self.post)["Sheet"], self.root, None,
                               lambda *_: None, confirm or self.fail,
                               dates={"1": date(2026, 3, 1), "2": date(2026, 3, 2)})

    def test_partial_report_and_duplicate_use_first_full_row(self):
        row = [self.records[0]["address"], "00123456789012", "01.03.2026", "Первая"]
        self.write_post(row, [row[0], "99", row[2], "Вторая"],
                        ["ул. Ленина, д. 2, кв. 6", "77", "02.03.2026", "Другая квартира"])
        self.assertEqual(self.distribute(), 2)
        for folder in self.folders:
            wb = load_workbook(folder / "1" / "Почта.xlsx")
            self.assertEqual(list(wb.active.values), [tuple(self.header), tuple(row)])
            wb.close()
            self.assertFalse((folder / "2" / "Почта.xlsx").exists())

    def test_uk_uses_second_date_and_writes_to_each_account(self):
        for record in self.records:
            record["uk"] = "ул.Садовая, д.1, оф.8, г.Новосибирск"
        addr = "ул. Садовая, д. 1, оф. 8, г. Новосибирск"
        self.write_post([addr, "1", date(2026, 3, 1), "Рано"],
                        ["ул. Садовая, д. 1, оф. 8, г. Бердск", "0", date(2026, 3, 2), "Другой город"],
                        ["пер. Садовая, д. 1, оф. 8, г. Новосибирск", "3", date(2026, 3, 2), "Другой тип улицы"],
                        [addr, "2", date(2026, 3, 2), "Подходит"])
        self.assertEqual(self.distribute(), 2)
        for folder in self.folders:
            wb = load_workbook(folder / "УК" / "Почта.xlsx")
            self.assertEqual(wb.active["B2"].value, "2")
            wb.close()

    def test_missing_uk_addresses_warn_without_blocking_packet_two(self):
        self.write_post([self.records[0]["address"], "1", date(2026, 3, 2), "Пакет 2"])
        for has_column in (False, True):
            with self.subTest(has_column=has_column):
                for record in self.records:
                    if has_column:
                        record["uk"] = ""
                    else:
                        record.pop("uk")
                warnings = []
                self.assertEqual(self.distribute(lambda messages: warnings.extend(messages) or True), 2)
                self.assertEqual(sum("Адрес УК" in message for message in warnings), 1)
                for folder in self.folders:
                    self.assertTrue((folder / "2" / "Почта.xlsx").is_file())
                    self.assertFalse((folder / "УК" / "Почта.xlsx").exists())

    def test_selected_postal_columns_allow_custom_headers(self):
        self.header = ["ШПИ", "Получатель", "День", "Комментарий"]
        row = ["00123456789012", self.records[0]["address"], "01.03.2026", "Ручной выбор"]
        self.write_post(row)
        count = distribute_post(self.records, {key: key for key in self.records[0]},
                                read_post(self.post)["Sheet"], self.root, None,
                                lambda *_: None, self.fail,
                                dates={"1": date(2026, 3, 1)}, postal_columns=(2, 1))
        self.assertEqual(count, 2)
        wb = load_workbook(self.folders[0] / "1" / "Почта.xlsx")
        self.addCleanup(wb.close)
        self.assertEqual(list(wb.active.values), [tuple(self.header), tuple(row)])

    def test_finds_address_folder_without_account_column(self):
        addr = self.records[0]["address"]
        self.records = [{"address": addr}]
        folder = self.root / "Отчет" / addr / "1"
        folder.mkdir(parents=True)
        self.write_post([addr, "0001", "01.03.2026", ""])
        self.assertEqual(self.distribute(), 1)
        self.assertTrue((folder / "Почта.xlsx").is_file())
        self.assertFalse((self.folders[0] / "1" / "Почта.xlsx").exists())

    def test_no_match_does_not_touch_previous_files(self):
        old = self.folders[0] / "1" / "Почта.xlsx"
        old.write_bytes(b"old")
        self.write_post([self.records[0]["address"], "01", "09.03.2026", "Другая дата"])
        self.assertEqual(self.distribute(), 0)
        self.assertEqual(old.read_bytes(), b"old")

    def test_bare_city_matches_postal_city_prefix(self):
        address = "Новосибирск, ул. Садовая, д. 2, кв. 5"
        self.records = [{"address": address, "account": "001"}]
        folder = self.root / "Отчет" / f"{address} - 001" / "1"
        folder.mkdir(parents=True)
        self.write_post(
            ["ул. Садовая, д. 2, кв. 5, г. Бердск", "01", "01.03.2026", ""],
            ["ул. Садовая, д. 2, кв. 6, г. Новосибирск", "02", "01.03.2026", ""],
            ["ул. Садовая, д. 2, кв. 5, г. Новосибирск", "03", "01.03.2026", ""],
        )
        self.assertEqual(self.distribute(), 1)
        wb = load_workbook(folder / "Почта.xlsx")
        self.addCleanup(wb.close)
        self.assertEqual(wb.active["B2"].value, "03")

    def test_missing_folder_and_overwrite_can_be_cancelled(self):
        old = self.folders[0] / "1" / "Почта.xlsx"
        old.write_bytes(b"old")
        missing = self.folders[1] / "1"
        missing.rmdir()
        self.write_post([self.records[0]["address"], "01", "01.03.2026", ""])
        self.assertIsNone(self.distribute(lambda _: False))
        self.assertEqual(old.read_bytes(), b"old")
        self.assertEqual(self.distribute(lambda _: True), 1)
        self.assertFalse(missing.exists())
