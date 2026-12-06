"""Regression checks for exact matching, workbook writes and catalog validation."""

from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, main
from unittest.mock import Mock, patch

import chromadb
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

import database
from ingestion import HEADERS, promote_catalog, read_price_list, validated_records
from schedule import populate_schedule
from schema import BirimFiyat


class CatalogTests(TestCase):
    def test_exact_match_excludes_old_and_conflicting_prices(self):
        collection = chromadb.EphemeralClient().create_collection("price_test", embedding_function=None)
        record = BirimFiyat(poz_no="001.02", is_tanimi="Sentetik kalem", birim="M2", fiyat=1250.5)
        for code, price, institution, year in (
            ("001.02", 1250.5, "PTT", 2026),
            ("001.02", 1250.5, "PTT", 2026),
            ("001.02", 10, "PTT", 2025),
            ("CONFLICT", 10, "ÇŞB", 2026),
            ("CONFLICT", 11, "KTB", 2026),
            ("OTHER", 10, "DEMO", 2026),
        ):
            entry = record.model_copy(update={"poz_no": code, "fiyat": price})
            database.insert_pozlar([entry], institution, year, collection=collection)
        self.assertEqual(collection.count(), 5)
        self.assertIn(database.price_record_id(record, "PTT", 2026), collection.get()["ids"])
        with patch("database.get_collection", return_value=collection), patch.object(collection, "query") as query:
            self.assertEqual(database.find_prices(["001.02", "1.02", "CONFLICT", "OTHER"]), {"001.02": 1250.5})
            query.assert_not_called()

    def test_index_vectors_are_stable_for_record_ids(self):
        collection = Mock()
        record = BirimFiyat(poz_no="001.02", is_tanimi="Sentetik kalem", birim="M2", fiyat=1250.5)
        changed_price = record.model_copy(update={"fiyat": 1000.0})
        another_code = record.model_copy(update={"poz_no": "001.03"})
        database.insert_pozlar([record, another_code], "PTT", 2026, collection=collection)
        database.insert_pozlar([changed_price], "PTT", 2026, collection=collection)
        first, second = [call.kwargs for call in collection.upsert.call_args_list]
        self.assertEqual(second["ids"], first["ids"][:1])
        self.assertEqual(second["embeddings"], first["embeddings"][:1])
        self.assertNotEqual(*first["embeddings"])

    def test_reference_schema_price_unit_and_duplicates(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "fiyatlar.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(HEADERS)
            sheet.append(["001.02", "Sentetik kalem", "M2", "1.250,50 TL"])
            sheet.append(["001.02", "Sentetik kalem", "M2", 1250.5])
            workbook.save(path)
            self.assertEqual(len(validated_records(path, "PTT", 2026)), 1)
            self.assertEqual(list(read_price_list(path))[0].fiyat, 1250.5)
            self.assertEqual(list(read_price_list(path))[0].poz_no, "001.02")

            sheet["C3"] = None
            workbook.save(path)
            with self.assertRaisesRegex(ValueError, "satır 3"):
                list(read_price_list(path))

            sheet["D1"] = "BIRIM FIYAT (TL)"
            workbook.save(path)
            with self.assertRaisesRegex(ValueError, "dört fiyat başlığı"):
                list(read_price_list(path))
            workbook.close()

    def test_failed_promotion_restores_live_catalog(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            active, backup = root / "active", root / "backup"
            active.mkdir()
            (active / "old").touch()
            with self.assertRaises(OSError):
                promote_catalog(root / "missing", active, backup)
            self.assertTrue((active / "old").is_file())
            self.assertFalse(backup.exists())


class ScheduleTests(TestCase):
    def test_missing_price_blanks_only_targets_and_preserves_workbook_structure(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["İş Kalemi No", "Miktar", "Birim Fiyat (TL)", "Tutar (TL)", "Kontrol"])
        sheet.append(["001.02", 4, None, "=B2*C2", "=B2+1"])
        sheet.append(["001.020", 2, 99, "=B3*C3"])
        sheet.append(["MATCH", "=1+2"])
        sheet.append(["MERGED", 6, "Bölüm"])
        sheet.merge_cells("C5:D5")
        sheet.append(["HALF-MERGED", 3, 70, "Bölüm"])
        sheet.merge_cells("D6:E6")
        sheet["C2"].font = Font(bold=True, color="00FF0000")
        sheet["D3"].fill = PatternFill(fill_type="solid", fgColor="00FFFF00")
        sheet.column_dimensions["C"].width = 26
        workbook.create_sheet("Başka sekme")["A1"] = "=2+3"

        def lookup(codes):
            self.assertEqual(list(codes), ["001.02", "001.020", "MATCH", "MERGED", "HALF-MERGED"])
            return {"001.02": 1250.5, "MATCH": 12}

        result = populate_schedule(workbook, lookup)
        output = BytesIO()
        workbook.save(output)
        saved = load_workbook(output)
        sheet = saved.active
        self.assertEqual(result.matched, 2)
        self.assertEqual([item.code for item in result.unmatched], ["001.020", "MERGED", "HALF-MERGED"])
        self.assertEqual(result.skipped_rows, [5, 6])
        self.assertEqual(sheet["C2"].value, 1250.5)
        self.assertEqual(sheet["D2"].value, "=B2*C2")
        self.assertEqual(sheet["E2"].value, "=B2+1")
        self.assertIsNone(sheet["C3"].value)
        self.assertIsNone(sheet["D3"].value)
        self.assertEqual(sheet["D4"].value, "=B4*C4")
        self.assertEqual(sheet["C5"].value, "Bölüm")
        self.assertIsNone(sheet["C6"].value)
        self.assertEqual({str(area) for area in sheet.merged_cells.ranges}, {"C5:D5", "D6:E6"})
        self.assertTrue(sheet["C2"].font.bold)
        self.assertEqual(sheet["C2"].font.color.rgb, "00FF0000")
        self.assertEqual(sheet["D3"].fill.fgColor.rgb, "00FFFF00")
        self.assertEqual(sheet.column_dimensions["C"].width, 26)
        self.assertEqual(saved["Başka sekme"]["A1"].value, "=2+3")
        saved.close()
        workbook.close()


if __name__ == "__main__":
    main()
