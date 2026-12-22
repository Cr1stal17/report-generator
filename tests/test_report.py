from argparse import Namespace

import pandas as pd
import pytest

import report_gen

SRC = "Source"


@pytest.fixture
def data(tmp_path):
    d = tmp_path / "data"
    d.mkdir()
    jan = pd.DataFrame({"Order ID": range(100, 110), "Date": pd.date_range("2026-01-05", periods=10, freq="D"),
                        "Region": ["North", "South"] * 5, "Amount": [100.0 * i for i in range(1, 11)]})
    feb = pd.DataFrame({"Order ID": range(200, 206), "Date": pd.date_range("2026-02-01", periods=6, freq="D"),
                        "Region": ["North", "East", "South"] * 2, "Amount": [50.0] * 6})
    feb = pd.concat([feb, feb.head(2)])  # 2 exact duplicates
    jan.to_excel(d / "jan.xlsx", index=False)
    feb.to_excel(d / "feb.xlsx", index=False)
    # Russian-style CSV: ';', comma decimals, spaces in thousands, dd.mm.yyyy, Windows-1251
    (d / "mar.csv").write_bytes("Order ID;Date;Region;Amount\n300;01.03.2026;Север;1 234,50\n301;02.03.2026;Юг;10,00\n"
                                .encode("cp1251"))
    return d


def test_merge_files_and_sheets(data):
    df, sources = report_gen.load_all([data], SRC)
    assert len(df) == 10 + 8 + 2
    assert set(sources) == {"jan.xlsx", "feb.xlsx", "mar.csv"}
    assert set(df[SRC]) == {"jan.xlsx", "feb.xlsx", "mar.csv"}


def test_types_are_recognised(data):
    df, _ = report_gen.load_all([data / "mar.csv"], SRC)
    df = report_gen.coerce_types(df, SRC)
    assert df["Amount"].tolist() == [1234.5, 10.0]
    assert str(df["Date"].dt.month.tolist()) == "[3, 3]"


def test_columns_detected_and_ids_skipped(data):
    df, _ = report_gen.load_all([data], SRC)
    df = report_gen.coerce_types(df, SRC)
    num, value, date, group = report_gen.detect_columns(df, Namespace(value=None, date=None, group=None), SRC)
    assert value == "Amount" and date == "Date" and group == "Region"
    assert "Order ID" not in num


def test_unknown_column_stops(data):
    df, _ = report_gen.load_all([data], SRC)
    with pytest.raises(SystemExit):
        report_gen.detect_columns(df, Namespace(value="Nope", date=None, group=None), SRC)


def test_metrics(data):
    df = report_gen.coerce_types(report_gen.load_all([data / "jan.xlsx"], SRC)[0], SRC)
    stats = report_gen.compute(df, ["Amount"], "Amount", "Date", "Region")
    overall = stats["Overall figures"]
    assert overall.loc["Amount", "Total"] == 5500 and overall.loc["Amount", "Count"] == 10
    by = stats['By "Region"']
    assert by["Total"].sum() == 5500 and by["Share, %"].sum() == pytest.approx(100, abs=0.2)
    assert list(stats["By month"].index) == ["2026-01"]


def test_full_report(data, tmp_path):
    out = tmp_path / "out" / "Report"
    a = Namespace(inputs=[str(data)], output=str(out), title="Q1 test", group=None, value=None, date=None, dedup_by=None)
    xlsx, pdf = report_gen.run(a)
    assert pdf.read_bytes()[:4] == b"%PDF" and pdf.stat().st_size > 20000
    sheets = pd.read_excel(xlsx, sheet_name=None)
    assert list(sheets) == ["Data", "Metrics", "Charts"]
    assert len(sheets["Data"]) == 18  # 20 rows minus 2 duplicates
    assert (tmp_path / "out" / "Report_charts" / "chart_trend.png").exists()


def test_dedup_by_column(data, tmp_path):
    a = Namespace(inputs=[str(data)], output=str(tmp_path / "R"), title=None, group=None, value=None, date=None,
                  dedup_by=["Region"])
    xlsx, _pdf = report_gen.run(a)
    assert len(pd.read_excel(xlsx, sheet_name="Data")) == 5  # North, South, East, Север, Юг


def test_report_in_russian(data, tmp_path):
    import i18n
    i18n.set_lang("ru")
    a = Namespace(inputs=[str(data)], output=str(tmp_path / "Отчёт"), title=None, group=None, value=None, date=None,
                  dedup_by=None)
    xlsx, pdf = report_gen.run(a)
    assert list(pd.read_excel(xlsx, sheet_name=None)) == ["Данные", "Показатели", "Графики"]
    assert pdf.exists()


def test_no_files(tmp_path):
    with pytest.raises(SystemExit):
        report_gen.load_all([tmp_path], SRC)


def test_dates_in_excel_have_no_midnight_time(data, tmp_path):
    import openpyxl
    a = Namespace(inputs=[str(data)], output=str(tmp_path / "R"), title=None, group=None, value=None, date=None,
                  dedup_by=None)
    xlsx, _pdf = report_gen.run(a)
    ws = openpyxl.load_workbook(xlsx)["Data"]
    header = [c.value for c in ws[1]]
    cell = ws.cell(row=2, column=header.index("Date") + 1)
    assert cell.number_format == "yyyy-mm-dd"


@pytest.mark.parametrize("lang,expected", [("ru", "31\u00a0636,99"), ("en", "31,636.99"), ("de", "31.636,99"),
                                           ("fr", "31\u00a0636,99")])
def test_numbers_follow_language(lang, expected):
    import i18n
    i18n.set_lang(lang)
    assert report_gen.num(31636.99) == expected
    assert report_gen.num(float("nan")) == "—"
    assert report_gen.num(100.0) == "100"


def test_excel_numbers_have_thousand_separators(data, tmp_path):
    import openpyxl
    a = Namespace(inputs=[str(data)], output=str(tmp_path / "R"), title=None, group=None, value=None, date=None,
                  dedup_by=None)
    xlsx, _pdf = report_gen.run(a)
    ws = openpyxl.load_workbook(xlsx)["Data"]
    header = [c.value for c in ws[1]]
    assert ws.cell(row=2, column=header.index("Amount") + 1).number_format in ("#,##0", "#,##0.00")
    assert ws.cell(row=2, column=header.index("Order ID") + 1).number_format == "General"  # ids stay as they are
