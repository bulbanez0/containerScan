"""
Tests using real supplier data patterns (no network calls)
"""
import sys
sys.path.insert(0, '/home/claude/container-etl')

import pytest
import pandas as pd
from io import BytesIO
from openpyxl import Workbook

from app.processor import (
    process_file, fallback_mapping, extract_container_number,
    normalize_type, extract_price, extract_url, detect_header_row, CONTAINER_RE
)


def make_xlsx(rows: list, headers: list = None, header_row_offset: int = 0) -> bytes:
    """Create an in-memory XLSX file."""
    wb = Workbook()
    ws = wb.active
    # Add garbage rows before header if offset
    for _ in range(header_row_offset):
        ws.append(["info text", "some address", "", ""])
    if headers:
        ws.append(headers)
    for row in rows:
        ws.append(row)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─── VITON format ─────────────────────────────────────────────────────────────
class TestVitonFormat:
    """Supplier 1: VITON — headers on row 7, columns: Price/RUB, Cntr#, Type, Location, Photos linked, Depot name"""

    def make_viton_file(self):
        headers = ["Price/RUB", "Cntr#", "Type", "Location", "Photos linked", "Depot name"]
        rows = [
            ["48000", "RFCU2087767", "20GP", "MOSCOW", "https://disk.yandex.ru/d/abc", "TCL"],
            ["68000", "CBHU8916476", "40 HC", "MOSCOW", "https://disk.yandex.ru/d/xyz", "TCL"],
            ["45000", "KMTU7425073", "20GP", "MOSCOW", "https://disk.yandex.ru/d/def", "VPP 1"],
            ["100000", "JTEU1166512", "20GP NEW", "MOSCOW", "https://disk.yandex.ru/d/ghi", "VPP 2"],
        ]
        return make_xlsx(rows, headers, header_row_offset=6)  # row 7

    def test_viton_fallback_mapping(self):
        columns = ["Price/RUB", "Cntr#", "Type", "Location", "Photos linked", "Depot name"]
        m = fallback_mapping(columns)
        assert m["container_number"] == "Cntr#"
        assert m["price"] == "Price/RUB"
        assert m["photo_link"] == "Photos linked"
        assert m["terminal"] == "Depot name"
        assert m["type"] == "Type"

    def test_viton_full_process(self):
        xlsx_bytes = self.make_viton_file()
        df = process_file(xlsx_bytes, supplier_name="VITON", use_llm=False)
        assert len(df) == 4
        assert df.iloc[0]["container_number"] == "RFCU2087767"
        assert df.iloc[0]["price"] == "48000"
        assert df.iloc[1]["type"] == "40HC"   # normalized from "40 HC"
        assert df.iloc[3]["type"] == "20GP NEW"
        assert "yandex.ru" in df.iloc[0]["photo_link"]

    def test_viton_supplier_from_depot_name(self):
        xlsx_bytes = self.make_viton_file()
        df = process_file(xlsx_bytes, supplier_name="VITON", use_llm=False)
        # supplier comes from depot name column or fallback
        assert df.iloc[0]["supplier"] in ("TCL", "VITON", "Depot name")


# ─── TBAIXING format ──────────────────────────────────────────────────────────
class TestTbaixingFormat:
    """Supplier 2: TBAIXING — Russian headers, 2 price columns (USD + RUB), 3 header rows junk"""

    def make_tbaixing_file(self):
        # Row 1-3: junk/info text
        # Row 4: headers in Russian
        headers = ["Номер контейнера", "Состояние коробки", "размер", "местоположений",
                   "терминал", "состояние", "доллар цена", "Рублевая цена", "Ссылка на фотографию"]
        rows = [
            ["TNZU4005577", "IICL", "40HC", "Новосибирск", "Азимут", "Доступный", "1200", "120 000", "https://disk.yandex.ru/d/PHhi"],
            ["OOLU8682537", "CW", "40HC", "Москва", "ContBase2", "Доступный", "780", "65 000", "https://disk.yandex.ru/d/zwaz"],
            ["JXYU2024553", "CW", "20DC", "Владивосток", "MARN", "Доступный", "1050", "88 000", "https://disk.yandex.ru/d/FXuv"],
        ]
        return make_xlsx(rows, headers, header_row_offset=3)

    def test_tbaixing_fallback_mapping(self):
        columns = ["Номер контейнера", "Состояние коробки", "размер", "местоположений",
                   "терминал", "состояние", "доллар цена", "Рублевая цена", "Ссылка на фотографию"]
        m = fallback_mapping(columns)
        assert m["container_number"] == "Номер контейнера"
        assert m["price"] == "Рублевая цена"
        assert m["photo_link"] == "Ссылка на фотографию"
        assert m["terminal"] == "терминал"
        assert m["type"] == "размер"

    def test_tbaixing_full_process(self):
        xlsx_bytes = self.make_tbaixing_file()
        df = process_file(xlsx_bytes, supplier_name="TBAIXING", use_llm=False)
        assert len(df) == 3
        assert df.iloc[0]["container_number"] == "TNZU4005577"
        assert df.iloc[0]["price"] == "120000"  # spaces removed
        assert df.iloc[1]["terminal"] == "ContBase2"
        assert df.iloc[2]["type"] == "20GP"  # 20DC → 20GP normalized


# ─── STOCK LIST format ────────────────────────────────────────────────────────
class TestStockListFormat:
    """Supplier 3: STOCK LIST — standard headers row 1, no price column"""

    def make_stock_file(self):
        headers = ["Дата приема", "Забронировать 预定", "Container №", "Type", "Condition",
                   "Terminal address", "Photo link"]
        rows = [
            ["10-03-2026", "bookingD", "MSCU6368315", "20DC", "CW", "RUBICON-1", "https://disk.yandex.com/d/xjk"],
            ["12-03-2026", "bookingD", "WEDU6809910", "20DC", "CW", "RUBICON-1", "https://disk.yandex.com/d/BT"],
            ["16-02-2026", "D BOOKING", "GLDU5220755", "20DC", "CW", "Химки", ""],
        ]
        return make_xlsx(rows, headers)

    def test_stock_fallback_mapping(self):
        columns = ["Дата приема", "Забронировать 预定", "Container №", "Type", "Condition",
                   "Terminal address", "Photo link"]
        m = fallback_mapping(columns)
        assert m["container_number"] == "Container №"
        assert m["photo_link"] == "Photo link"
        assert m["terminal"] == "Terminal address"
        assert m["type"] == "Type"
        assert m["price"] == ""  # no price column

    def test_stock_full_process(self):
        xlsx_bytes = self.make_stock_file()
        df = process_file(xlsx_bytes, supplier_name="RUBICON", use_llm=False)
        assert len(df) == 3
        assert df.iloc[0]["container_number"] == "MSCU6368315"
        assert df.iloc[0]["terminal"] == "RUBICON-1"
        assert df.iloc[2]["photo_link"] == ""  # empty photo


# ─── Validation unit tests ────────────────────────────────────────────────────
class TestValidation:
    def test_container_number_regex(self):
        assert CONTAINER_RE.search("RFCU2087767")
        assert CONTAINER_RE.search("TNZU4005577(red)")  # with suffix
        assert not CONTAINER_RE.search("123456789")
        assert not CONTAINER_RE.search("RFCU208776")   # too short

    def test_extract_container_with_suffix(self):
        assert extract_container_number("TNZU4019436(red)") == "TNZU4019436"
        assert extract_container_number("HHXU3425146(RAL7016)") == "HHXU3425146"
        assert extract_container_number("RFCU2087767") == "RFCU2087767"

    def test_normalize_type(self):
        assert normalize_type("20dc") == "20GP"
        assert normalize_type("40 HC") == "40HC"
        assert normalize_type("40hq") == "40HC"
        assert normalize_type("20GP NEW") == "20GP NEW"
        assert normalize_type(None) == ""

    def test_extract_price(self):
        assert extract_price("48,000.00") == "48000"
        assert extract_price("120 000") == "120000"
        assert extract_price("65 000") == "65000"
        assert extract_price("") == ""

    def test_extract_url(self):
        assert extract_url("https://disk.yandex.ru/d/abc123") == "https://disk.yandex.ru/d/abc123"
        assert extract_url("no url here") == ""
        assert extract_url("") == ""

    def test_detect_header_row_offset(self):
        wb = Workbook()
        ws = wb.active
        ws.append(["Поставщик: VITON", "", ""])
        ws.append(["Адрес: Москва 123", "", ""])
        ws.append(["", "", ""])
        ws.append(["Cntr#", "Type", "Price/RUB"])
        ws.append(["RFCU2087767", "20GP", "48000"])
        buf = BytesIO()
        wb.save(buf)
        df_raw = pd.read_excel(BytesIO(buf.getvalue()), header=None, dtype=str).fillna("")
        hr = detect_header_row(df_raw)
        assert hr == 3  # 0-indexed row 3


# ─── Edge cases ───────────────────────────────────────────────────────────────
class TestEdgeCases:
    def test_empty_file(self):
        wb = Workbook()
        buf = BytesIO()
        wb.save(buf)
        df = process_file(buf.getvalue(), supplier_name="TEST", use_llm=False)
        assert df.empty

    def test_skip_rows_without_container(self):
        headers = ["Cntr#", "Type", "Price/RUB"]
        rows = [
            ["RFCU2087767", "20GP", "48000"],
            ["", "20GP", "48000"],          # no container → skip
            ["not_a_container", "40HC", ""], # invalid → skip
            ["CBHU8916476", "40HC", "68000"],
        ]
        xlsx = make_xlsx(rows, headers)
        df = process_file(xlsx, supplier_name="TEST", use_llm=False)
        assert len(df) == 2  # only valid containers
        assert df.iloc[0]["container_number"] == "RFCU2087767"
        assert df.iloc[1]["container_number"] == "CBHU8916476"


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
