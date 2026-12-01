import datetime as dt
import os
import shutil
from pathlib import Path

import openpyxl
import pytest

import snack_report.main as main_mod
from snack_report.cash_report import get_cash_sheet, get_snack_sheet
from snack_report.layout import report_path, monthly_path
from snack_report.main import run

FIXTURE = Path(__file__).parent / "fixtures" / "test.xls"
# В каждой выгрузке: Козинак МИНИ 1 (→ Козинаки), Вода 0.5 3, Вода 1,5 л 1, соки грацио стекло 1

DATES = {  # 31.10 пропущен, 02.11 пропущен
    "a.xls": dt.date(2026, 10, 29),
    "b.xls": dt.date(2026, 10, 30),
    "c.xls": dt.date(2026, 11, 1),
    "d.xls": dt.date(2026, 11, 3),
}


@pytest.fixture
def folder(tmp_path, monkeypatch):
    f = tmp_path / "report"
    f.mkdir()
    orig = main_mod.read_ucs

    def fake(p, *_, **__):
        rep = orig(p)
        rep.date = DATES[Path(p).name]
        return rep

    monkeypatch.setattr(main_mod, "read_ucs", fake)
    return f


def _add(folder, *names):
    for n in names:
        shutil.copy(FIXTURE, folder / n)


def _month(path):
    ws = openpyxl.load_workbook(path).worksheets[1]  # первый лист — месячный кассовый отчёт
    hdr = next(r for r in range(1, 10) if ws.cell(r, 1).value == "Товар")
    rows = {ws.cell(r, 1).value: [ws.cell(r, c).value for c in range(2, 8)] for r in range(hdr + 1, ws.max_row + 1)}
    return ws, rows


def _set_morning(path, name, value):
    wb = openpyxl.load_workbook(path)
    ws = get_snack_sheet(wb)
    for r in range(3, ws.max_row + 1):
        if ws.cell(r, 1).value == name:
            ws.cell(r, 3).value = value
    wb.save(path)


def test_monthly_totals_and_month_split(folder):
    _add(folder, "a.xls")
    assert run(["--console", "--out", str(folder)]) == 0
    # в первом отчёте администратор вписывает остатки на утро
    _set_morning(report_path(folder, dt.date(2026, 10, 29)), "Вода 0,5", 100)
    _set_morning(report_path(folder, dt.date(2026, 10, 29)), "Козинаки", 10)

    _add(folder, "b.xls", "c.xls", "d.xls")
    assert run(["--console", "--out", str(folder)]) == 0

    ws, oct_ = _month(monthly_path(folder, 2026, 10))
    # ОстНачало, Приход, Продано, Долг, Списание, ОстКонец
    assert oct_["Вода 0,5"] == [100, 0, 6, 0, 0, 94]
    assert oct_["Козинаки"] == [10, 0, 2, 0, 0, 8]
    assert oct_["Банан"] == [0, 0, 0, 0, 0, 0]
    assert oct_["ИТОГО"][2].startswith("=SUM(")
    assert "Нет отчётов" not in str(ws["A3"].value)  # выходные и праздники — не пропуск

    ws, nov = _month(monthly_path(folder, 2026, 11))
    assert nov["Вода 0,5"] == [94, 0, 6, 0, 0, 88]  # начало ноября = конец октября


def test_monthly_rebuilt_only_when_daily_changes(folder):
    _add(folder, "a.xls", "b.xls")
    assert run(["--console", "--out", str(folder)]) == 0
    month = monthly_path(folder, 2026, 10)
    old = month.stat().st_mtime_ns

    assert run(["--console", "--out", str(folder)]) == 0
    assert month.stat().st_mtime_ns == old  # ничего не менялось — не пересобираем

    # администратор вносит приход в дневной отчёт
    day = report_path(folder, dt.date(2026, 10, 30))
    wb = openpyxl.load_workbook(day)
    ws = get_snack_sheet(wb)
    for r in range(3, ws.max_row + 1):
        if ws.cell(r, 1).value == "Вода 0,5":
            ws.cell(r, 2).value = 24
            ws.cell(r, 5).value = 1
            ws.cell(r, 7).value = 2
    wb.save(day)
    t = month.stat().st_mtime + 5
    os.utime(day, (t, t))

    assert run(["--console", "--out", str(folder)]) == 0
    _, rows = _month(month)
    assert rows["Вода 0,5"] == [0, 24, 6, 1, 2, 19]  # 29.10 ушёл в -3, 30.10 начался с 0; Долг не вычитается


def _set_cash(path, expenses=(), cash=None, noncash=None):
    """Кассовый лист дневного отчёта: прочие расходы (C8…), «Наличные» (C17), «Безнал» (C18)."""
    wb = openpyxl.load_workbook(path)
    ws = get_cash_sheet(wb)
    for r, v in enumerate(expenses, start=8):
        ws.cell(r, 3).value = v
    ws["C17"].value, ws["C18"].value = cash, noncash
    wb.save(path)


def _cash_month(path):
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames[0] == "Месячный кассовый отчет"
    ws = wb.worksheets[0]
    return {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(4, 8)}


def test_monthly_cash_totals(folder, capsys):
    _add(folder, "a.xls", "b.xls", "c.xls")
    assert run(["--console", "--out", str(folder)]) == 0
    d1, d2 = report_path(folder, dt.date(2026, 10, 29)), report_path(folder, dt.date(2026, 10, 30))
    _set_cash(d1, expenses=[500, "=200+300"], cash=12000, noncash=8000)   # + «Дорожные» 1000
    _set_cash(d2, cash=9000, noncash=None)                                # безнал не заполнен
    month = monthly_path(folder, 2026, 10)
    t = month.stat().st_mtime + 5
    os.utime(d1, (t, t))
    os.utime(d2, (t, t))
    capsys.readouterr()

    assert run(["--console", "--out", str(folder)]) == 0
    assert _cash_month(month) == {
        # 1000 + 500 + (формула без значения от Excel — 0) + 1000
        "Общая сумма расходов": 2500,
        "Наличные": 21000,
        "Безнал": 8000,
        "Общая выручка": 29000,
    }
    out = capsys.readouterr().out
    assert "Касса не заполнена, посчитано как 0" in out
    assert "30.10.2026: пусто «Безнал»" in out
    assert "29.10.2026" not in out.split("Касса не заполнена")[1]

    # ноябрь собран отдельно, и его отчёт — свой
    assert _cash_month(monthly_path(folder, 2026, 11))["Общая сумма расходов"] == 1000


def test_old_monthly_without_cash_sheet_is_rebuilt(folder):
    _add(folder, "a.xls")
    assert run(["--console", "--out", str(folder)]) == 0
    month = monthly_path(folder, 2026, 10)
    wb = openpyxl.load_workbook(month)  # как месячный отчёт прежней версии: только снеки
    del wb["Месячный кассовый отчет"]
    wb.save(month)
    t = month.stat().st_mtime + 5
    os.utime(month, (t, t))  # новее дневных отчётов

    assert run(["--console", "--out", str(folder)]) == 0
    assert "Наличные" in _cash_month(month)
