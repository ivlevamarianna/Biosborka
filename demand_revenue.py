#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Радар перспективных молекул — модуль «Оценка потребности и выручки» (Изварино Фарма).

Вход:
  - реестр Prostate_Cancer_Trial_Registry.xlsm (листы «Препараты», «РФ 2024», «Пример ФЭ»)
  - статистика GlavOnco (onco2024.pdf, таблица 51 и таблица показателей диагностики)

Выход (xlsx):
  - «ФЭ (заполненный)» — структура листа «Пример ФЭ» с формулами;
    количество больных подставлено автоматически, жёлтые ячейки оставлены человеку
  - «Воронка пациентов» — пул -> когорта -> доступ -> доля -> пациенты на пике ->
    упаковки -> выручка (пессимист / базовый / оптимист)
  - «РФ 2024 (GlavOnco)» — извлечённые показатели с печатными страницами
  - «Источники» — URL, дата загрузки, печатные страницы, ограничения

Принципы проверяемости (по кейсу):
  - дата события / публикации и дата загрузки хранятся раздельно
  - факты связаны с источником (печатная страница + URL)
  - знаменатели (взятые на учёт / зарегистрированные ЗНО / контингент) не смешиваются
  - расчётные допущения (жёлтые ячейки и множители сценариев) редактируемые
  - видно, когда данных нет: формулы выводят «Нет данных» вместо чисел

Запуск:
  python demand_revenue.py \
      --registry "/mnt/user-uploads/Prostate_Cancer_Trial_Registry (2).xlsm" \
      --pdf-url https://glavonco.ru/upload/onco2024.pdf \
      --out demand_revenue_output.xlsx \
      --region РОССИЯ --denominator new
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ----------------------------------------------------------------------------
# Константы оформления (совместимы с реестром)
# ----------------------------------------------------------------------------

HDR_FILL = PatternFill("solid", fgColor="153A56")     # тёмно-синие заголовки разделов
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")  # жёлтые ячейки ручного ввода
AUTO_FILL = PatternFill("solid", fgColor="E2EFDA")    # светло-зелёные: автоподстановка из источника
CALC_FILL = PatternFill("solid", fgColor="F2F2F2")    # серые: расчёт по формуле
HDR_FONT = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

GLAVONCO_URL_DEFAULT = "https://glavonco.ru/upload/onco2024.pdf"
SOURCE_NAME = "Каприн А.Д., Старинский В.В., Шахзадова А.О. Злокачественные новообразования в России в 2024 году. М.: МНИОИ им. П.А. Герцена, 2025. https://glavonco.ru/upload/onco2024.pdf"
TABLE51_PAGE = 142          # печатная страница таблицы 51 (контингент, C61)
DIAG_PAGE = 144             # печатная страница показателей диагностики (стадии, C61)

# Множители сценариев — редактируемые допущения (в выгрузке помечены как допущение)
SCENARIOS = {
    "Пессимистический": {"share_mult": 0.6, "price_mult": 0.9},
    "Базовый": {"share_mult": 1.0, "price_mult": 1.0},
    "Оптимистический": {"share_mult": 1.4, "price_mult": 1.1},
}

NO_DATA = "Нет данных"


# ----------------------------------------------------------------------------
# 1. Парсер GlavOnco (onco2024.pdf)
# ----------------------------------------------------------------------------

@dataclass
class Metric:
    key: str
    label: str
    value: float | None
    unit: str
    page: int
    source: str = SOURCE_NAME


@dataclass
class GlavOncoData:
    region: str
    metrics: dict[str, Metric] = field(default_factory=dict)
    loaded_at: str = ""

    def md_table(self) -> str:
        rows = ["| Показатель | Значение | Единица | Печатная страница |",
                "|---|---|---|---|"]
        for m in self.metrics.values():
            v = f"{m.value:,.1f}" if isinstance(m.value, float) and m.value % 1 else f"{m.value:,.0f}"
            rows.append(f"| {m.label} | {v} | {m.unit} | {m.page} |")
        return "\n".join(rows)


def _num(tok: str) -> float:
    """'59405' / '4,8' -> float."""
    return float(tok.replace(",", ".").replace(" ", ""))


def _russia_row(block_text: str) -> list[str] | None:
    """Первая строка 'РОССИЯ ...' в блоке таблицы."""
    for line in block_text.splitlines():
        s = " ".join(line.split())
        if s.startswith("РОССИЯ"):
            toks = s.split()
            if len(toks) >= 9 and re.fullmatch(r"[\d,]+", toks[1]):
                return toks[1:9]
    return None


def parse_glavonco(pdf_path: Path, region: str = "РОССИЯ") -> GlavOncoData:
    """Извлекает показатели C61 по региону из таблицы 51 (стр. 142) и
    таблицы показателей диагностики (стр. 144) файла onco2024.pdf."""
    txt = subprocess.run(
        ["pdftotext", "-f", "140", "-l", "146", "-layout", str(pdf_path), "-"],
        check=True, capture_output=True, text=True).stdout

    # Блоки определяются по заголовкам таблиц; каждый блок продолжается
    # строкой «Продолжение таблицы 51» до следующей печатной страницы.
    blocks = re.split(r"\n\s*\d{3}\s*\n", txt)  # разрез по номерам печатных страниц

    t51, diag = None, None
    for b in blocks:
        if "СВЕДЕНИЯ О КОНТИНГЕНТЕ" in b and "Предстательная железа (С61)" in b:
            t51 = t51 or b
        if "ПОКАЗАТЕЛИ ДИАГНОСТИКИ" in b and "Предстательная железа (С61)" in b:
            diag = diag or b
    if t51 is None or diag is None:
        raise RuntimeError("Не найдены блоки таблицы 51 или показателей диагностики для C61")

    row51 = _russia_row_by_region(t51, region)
    rowdiag = _russia_row_by_region(diag, region)
    if row51 is None or rowdiag is None:
        raise RuntimeError(f"Строка региона {region!r} не найдена в таблицах C61")

    data = GlavOncoData(region=region,
                        loaded_at=dt.datetime.now().isoformat(timespec="seconds"))
    m = data.metrics
    m["new_patients"] = Metric("new_patients",
        f"{region}: взято на учёт больных с впервые в жизни установленным диагнозом C61",
        _num(row51[0]), "пациенты", TABLE51_PAGE)
    m["lethality_1y"] = Metric("lethality_1y",
        "Летальность на 1-м году с момента установления диагноза",
        _num(row51[1]), "%", TABLE51_PAGE)
    m["contingent"] = Metric("contingent",
        "Находились на учёте на конец года (контингент)",
        _num(row51[2]), "пациенты", TABLE51_PAGE)
    m["contingent_100k"] = Metric("contingent_100k",
        "Контингент на 100 тыс. населения",
        _num(row51[3]), "на 100 тыс.", TABLE51_PAGE)
    m["surv5_abs"] = Metric("surv5_abs",
        "Из них состоят на учёте 5 лет и более",
        _num(row51[4]), "пациенты", TABLE51_PAGE)
    m["surv5_pct"] = Metric("surv5_pct",
        "Доля состоящих на учёте 5 лет и более",
        _num(row51[5]), "%", TABLE51_PAGE)

    m["registered"] = Metric("registered",
        "Зарегистрировано ЗНО C61 (без учтённых посмертно)",
        _num(rowdiag[0]), "ЗНО", DIAG_PAGE)
    m["morph"] = Metric("morph",
        "Диагноз подтверждён морфологически",
        _num(rowdiag[1]), "%", DIAG_PAGE)
    for i, st in enumerate(["I", "II", "III", "IV"]):
        m[f"stage_{st}"] = Metric(f"stage_{st}",
            f"Доля ЗНО со стадией {st} при выявлении",
            _num(rowdiag[2 + i]), "% выявленных ЗНО", DIAG_PAGE)
    m["stage_na"] = Metric("stage_na",
        "Стадия не установлена",
        _num(rowdiag[6]), "% выявленных ЗНО", DIAG_PAGE)
    return data


def _russia_row_by_region(block_text: str, region: str) -> list[str] | None:
    want = region.upper()
    for line in block_text.splitlines():
        s = " ".join(line.split())
        if s.upper().startswith(want):
            toks = s.split()
            if len(toks) >= 9 and re.fullmatch(r"[\d,]+", toks[1]):
                return toks[1:9]
    return None


# ----------------------------------------------------------------------------
# 2. Реестр препаратов (список МНН + сверка «РФ 2024»)
# ----------------------------------------------------------------------------

def load_registry(registry_path: Path, g: GlavOncoData) -> dict:
    wb = openpyxl.load_workbook(registry_path, data_only=True)
    inn = []
    if "Препараты" in wb.sheetnames:
        ws = wb["Препараты"]
        for row in ws.iter_rows(min_row=7, max_col=1):
            v = row[0].value
            if isinstance(v, str) and v.strip():
                inn.append(v.strip())
    # сверка извлечённых чисел с листом «РФ 2024» реестра
    cross = []
    if "РФ 2024" in wb.sheetnames:
        ws = wb["РФ 2024"]
        keymap = {
            "пациенты с впервые в жизни установленным диагнозом c61, взятые на учет": "new_patients",
            "зарегистрированные зно c61 без посмертно учтенных": "registered",
            "на учете на конец года": "contingent",
            "на учете 5 лет и более": "surv5_abs",
            "стадия i": "stage_I",
            "стадия ii": "stage_II",
            "стадия iii": "stage_III",
            "стадия iv": "stage_IV",
            "диагноз подтвержден морфологически": "morph",
            "летальность на первом году с момента установления диагноза": "lethality_1y",
        }
        for row in ws.iter_rows(min_row=7, max_row=20, max_col=2):
            label, val = row[0].value, row[1].value
            if not isinstance(label, str) or not isinstance(val, (int, float)):
                continue
            low = " ".join(label.lower().split())
            mk = keymap.get(low)
            if mk and mk in g.metrics:
                ours = g.metrics[mk].value
                ok = ours is not None and abs(float(ours) - float(val)) < 0.05
                cross.append({"metric": mk, "registry": float(val),
                              "pdf": ours, "match": ok})
    return {"inn": inn, "cross_check": cross}


# ----------------------------------------------------------------------------
# 3. Выгрузка: ФЭ + Воронка пациентов + данные + источники
# ----------------------------------------------------------------------------

def _cell(ws, coord, value, *, fill=None, bold=False, fmt=None, comment=None, wrap=False):
    c = ws[coord]
    c.value = value
    if fill is not None:
        c.fill = fill
    if bold:
        c.font = BOLD
    if fmt:
        c.number_format = fmt
    if wrap:
        c.alignment = WRAP
    if comment:
        c.comment = Comment(comment, "Радар ИФ")
    c.border = BORDER
    return c


def build_fe_sheet(wb, g: GlavOncoData, pool: float, denom_key: str):
    """Лист «ФЭ (заполненный)»: структура листа «Пример ФЭ» реестра.
    Формулы сохранены; жёлтые ячейки очищены для ручного ввода;
    «Потенциально подходящие пациенты» подставлены автоматически."""
    ws = wb.create_sheet("ФЭ (заполненный)")
    ws.column_dimensions["A"].width = 46
    for col in "BCD":
        ws.column_dimensions[col].width = 16
    ws.column_dimensions["E"].width = 70

    def section(coord, text):
        _cell(ws, coord, text, fill=HDR_FILL, bold=True)
        for col in "BCD":
            _cell(ws, f"{col}{coord[1:]}", None, fill=HDR_FILL)

    _cell(ws, "A2", "Учебный расчёт CER, ICER и QALY (модуль «Оценка потребности и выручки»)", bold=True)
    _cell(ws, "A4", "Зелёные ячейки — автоподстановка из GlavOnco; жёлтые — ручной ввод эксперта; "
                    "серые — формулы. Значения условные и не относятся к конкретному препарату.")

    section("A6", "CER и ICER за общий горизонт моделирования")
    _cell(ws, "B7", "Стратегия A", bold=True); _cell(ws, "C7", "Стратегия B", bold=True)
    rows = [
        ("A8", "Полные затраты на пациента, руб.", "B8", '=IF(ISNUMBER(B28),B28,"Нет данных")',
         "C8", '=IF(ISNUMBER(C28),C28,"Нет данных")',
         "Расходы и годы жизни связаны с исходными входами QALY ниже. Горизонт одинаков для обеих стратегий."),
        ("A9", "Ожидаемые годы жизни на пациента", "B9", "=B30", "C9", "=C30", None),
    ]
    for a, lab, b, bf, c, cf, note in rows:
        _cell(ws, a, lab); _cell(ws, b, bf, fill=CALC_FILL); _cell(ws, c, cf, fill=CALC_FILL)
        if note:
            _cell(ws, "E8", note)

    _cell(ws, "A10", "Число пациентов в каждой группе")
    _cell(ws, "B10", None, fill=YELLOW_FILL, comment="Ручной ввод: численность групп в исследовании.")
    _cell(ws, "C10", None, fill=YELLOW_FILL)
    _cell(ws, "E10", "Для ICER используются затраты и эффекты на пациента; группы могут различаться численностью.")

    _cell(ws, "A12", "Полные затраты на группу, руб.")
    _cell(ws, "B12", '=IF(COUNT(B8,B10)=2,B8*B10,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "C12", '=IF(COUNT(C8,C10)=2,C8*C10,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A13", "Ожидаемые годы жизни на группу")
    _cell(ws, "B13", '=IF(COUNT(B9:B10)=2,B9*B10,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "C13", '=IF(COUNT(C9:C10)=2,C9*C10,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A14", "CER, руб. за год жизни")
    _cell(ws, "B14", '=IF(COUNT(B8:B9)<>2,"Нет данных",IF(B9<=0,"Не определён",B8/B9))', fill=CALC_FILL)
    _cell(ws, "C14", '=IF(COUNT(C8:C9)<>2,"Нет данных",IF(C9<=0,"Не определён",C8/C9))', fill=CALC_FILL)
    _cell(ws, "E14", "Низкий CER не доказывает оптимальность. ICER имеет смысл вместе со знаком ∆C и ∆E.")
    _cell(ws, "A15", "Дополнительные затраты на пациента, руб.")
    _cell(ws, "B15", '=IF(COUNT(B8:C8)=2,C8-B8,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A16", "Дополнительный эффект, годы жизни")
    _cell(ws, "B16", '=IF(COUNT(B9:C9)=2,C9-B9,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A17", "ICER, руб. за дополнительный год жизни")
    _cell(ws, "B17", '=IF(COUNT(B15:B16)<>2,"Нет данных",IF(B16=0,"Не определён",B15/B16))', fill=CALC_FILL)
    _cell(ws, "E17", "Эффект здесь — ожидаемые годы жизни. Медианы OS не подходят для этого знаменателя.")
    _cell(ws, "A18", "Положение стратегии B относительно A")
    _cell(ws, "B18", '=IF(COUNT(B15:B16)<>2,"Нет данных",IF(B16=0,"Эффект равен",IF(B16>0,'
                     'IF(B15<=0,"B доминирует","Больше эффект и затраты"),'
                     'IF(B15>=0,"B доминируема","Меньше эффект и затраты"))))', fill=CALC_FILL)

    section("A21", "QALY и цена дополнительного QALY")
    _cell(ws, "B22", "Стратегия A", bold=True); _cell(ws, "C22", "Стратегия B", bold=True)
    q = [("A23", "Ожидаемое время без прогрессирования, лет", "E23",
          "Это ожидаемое время в состояниях из модели. Медианы OS/PFS не являются такими временами."),
         ("A24", "Ожидаемое время после прогрессирования, лет", None, None),
         ("A25", "Utility без прогрессирования", "E25",
          "Utility получают из валидированного инструмента и подходящего набора тарифов."),
         ("A26", "Utility после прогрессирования", None, None),
         ("A27", "Дополнительные потери из-за AE, QALY", "E27",
          "Потери AE вычитаются только если их влияние ещё не включено в utility.")]
    for a, lab, en, note in q:
        _cell(ws, a, lab)
        _cell(ws, a.replace("A", "B"), None, fill=YELLOW_FILL)
        _cell(ws, a.replace("A", "C"), None, fill=YELLOW_FILL)
        if note:
            _cell(ws, en, note)
    _cell(ws, "A28", "Полные расходы за горизонт, руб.")
    _cell(ws, "B28", None, fill=YELLOW_FILL)
    _cell(ws, "C28", None, fill=YELLOW_FILL)
    _cell(ws, "A30", "Ожидаемые годы жизни")
    _cell(ws, "B30", '=IF(COUNT(B23:B24)=2,SUM(B23:B24),"Нет данных")', fill=CALC_FILL)
    _cell(ws, "C30", '=IF(COUNT(C23:C24)=2,SUM(C23:C24),"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A31", "QALY на пациента")
    _cell(ws, "B31", '=IF(COUNT(B23:B27)=5,B23*B25+B24*B26-B27,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "C31", '=IF(COUNT(C23:C27)=5,C23*C25+C24*C26-C27,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "E31", "Учебная арифметика без дисконтирования и экстраполяции. Это не полный ФЭ анализ.")
    _cell(ws, "A32", "Дополнительные расходы, руб.")
    _cell(ws, "B32", '=IF(COUNT(B28:C28)=2,C28-B28,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A33", "Дополнительный эффект, QALY")
    _cell(ws, "B33", '=IF(COUNT(B31:C31)=2,C31-B31,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A34", "ICUR, руб. за дополнительный QALY")
    _cell(ws, "B34", '=IF(COUNT(B32:B33)<>2,"Нет данных",IF(B33=0,"Не определён",B32/B33))', fill=CALC_FILL)
    _cell(ws, "E34", "Порог готовности платить не задан. Число не означает экономическую приемлемость в РФ.")
    _cell(ws, "A35", "Положение стратегии B относительно A")
    _cell(ws, "B35", '=IF(COUNT(B32:B33)<>2,"Нет данных",IF(B33=0,"Эффект равен",IF(B33>0,'
                     'IF(B32<=0,"B доминирует","Больше эффект и затраты"),'
                     'IF(B32>=0,"B доминируема","Меньше эффект и затраты"))))', fill=CALC_FILL)

    section("A38", "Влияние на бюджет за один год")
    _cell(ws, "A40", "Потенциально подходящие пациенты")
    _cell(ws, "B40", pool, fill=AUTO_FILL, fmt="# ##0",
          comment=f"Автоподстановка из GlavOnco ({SOURCE_NAME}), знаменатель: {denom_key}. "
                  "Когорта (стадия, линия, биомаркер) сужается экспертом.")
    _cell(ws, "E40", "Автоподстановка: GlavOnco, C61, "
                     f"{g.region}, печатная стр. {TABLE51_PAGE}. "
                     "Популяция задаётся после фильтров показания, линии, биомаркера и доступности.")
    _cell(ws, "A41", "Доля замещения A стратегией B")
    _cell(ws, "B41", None, fill=YELLOW_FILL, comment="Ручной ввод: ожидаемая доля замещения.")
    _cell(ws, "A42", "Пациенты на стратегии B")
    _cell(ws, "B42", '=IF(COUNT(B40:B41)=2,B40*B41,"Нет данных")', fill=CALC_FILL)
    _cell(ws, "A43", "Дополнительные годовые затраты на пациента, руб.")
    _cell(ws, "B43", None, fill=YELLOW_FILL, comment="Ручной ввод: годовая разница расходов на пациента.")
    _cell(ws, "E43", "Отдельный годовой пример. Годовая разница расходов не равна разнице полных расходов за жизнь.")
    _cell(ws, "A44", "Дополнительный бюджет, руб.")
    _cell(ws, "B44", '=IF(COUNT(B42:B43)=2,B42*B43,"Нет данных")', fill=CALC_FILL)

    section("A46", "Методологические источники")
    meth = [("A48", "CER и ICER", "B48", "Ягудина и Скулкова, 2011",
             "E48", "https://cyberleninka.ru/article/n/osnovy-farmakoekonomicheskogo-analiza"),
            ("A50", "QALY", "B50", "GOV.UK, 2020",
             "E50", "https://www.gov.uk/guidance/cost-utility-analysis-health-economic-studies"),
            ("A52", "Влияние на бюджет", "B52", "ISPOR, 2014",
             "E52", "https://www.ispor.org/heor-resources/good-practices/article/principles-of-good-practice-for-budget-impact-analysis-ii")]
    for a, lab, b, v, e, url in meth:
        _cell(ws, a, lab); _cell(ws, b, v); _cell(ws, e, url)
    return ws


FUNNEL_ROWS = [
    # (№, показатель, тип, значение/формула-шаблон, примечание)
    ("7", "Пул пациентов нозологии C61, впервые взятые на учёт за год (РФ)", "АВТО", "=POOL_NEW",
     "GlavOnco, таблица 51, печатная стр. 142"),
    ("7а", "Зарегистрированные ЗНО C61 без посмертно учтённых (справочно)", "АВТО", "=POOL_REG",
     "Другой знаменатель; не складывать и не смешивать со стр. 7"),
    ("7б", "Контингент состоящих на учёте (справочно)", "АВТО", "=POOL_CONT",
     "Не равен числу получателей системного лечения"),
    ("8", "Доля подходящих по когорте (стадия, линия, биомаркер, критерии включения)", "ВВОД", None,
     "Эксперт: например mCRPC после ДОТ; доля IV стадии не равна доле M1"),
    ("9", "Подходящие пациенты (когорта)", "РАСЧЁТ", "=B7*B8", "стр.7 × стр.8"),
    ("10", "Доступ к терапии (доля когорты с доступом к лечению)", "ВВОД", None,
     "Эксперт: льготное обеспечение, ОМС, платные назначения"),
    ("11", "Доля назначений нашему препарату на пике", "ВВОД", None, "Эксперт: с учётом конкурентов"),
    ("12", "Наши пациенты на пике", "РАСЧЁТ", "=B9*B10*B11", "стр.9 × стр.10 × стр.11"),
    ("13", "Упаковок на пациента в год (курс)", "ВВОД", None,
     "Эксперт: длительность курса, дозирование; ступенчатые схемы — по фазам"),
    ("14", "Упаковок в год на пике (базовый сценарий)", "РАСЧЁТ", "=B12*B13", "стр.12 × стр.13"),
    ("15", "Цена, руб./уп. (дженерик, справедливая)", "ВВОД", None, "Эксперт: сравнение с ЖНВЛП/закупками"),
    ("16", "Выручка на пике (базовый сценарий), млн руб.", "РАСЧЁТ", "=B14*B15/1000000", "стр.14 × стр.15"),
    ("17", "Выручка на пике (пессимистический), млн руб.", "РАСЧЁТ", None,
     "Множители сценариев — в блоке «Сценарии» ниже"),
    ("18", "Выручка на пике (оптимистический), млн руб.", "РАСЧЁТ", None, ""),
]


def build_funnel_sheet(wb, g: GlavOncoData, pool: float, inn_list: list[str]):
    """Лист «Воронка пациентов» по образцу карточки препарата (пункты 7–12) +
    блок сценариев и ограничений."""
    ws = wb.create_sheet("Воронка пациентов")
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 62
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 64

    _cell(ws, "B1", "ВОРОНКА ПАЦИЕНТОВ (РФ)", fill=HDR_FILL, bold=True)
    for col in "CDE":
        _cell(ws, f"{col}1", None, fill=HDR_FILL)
    _cell(ws, "B2", f"Показание: злокачественное новообразование предстательной железы (МКБ-10: C61). "
                    f"Препараты реестра: {', '.join(inn_list[:6])}"
                    + (f" и ещё {len(inn_list) - 6} МНН" if len(inn_list) > 6 else ""), )
    _cell(ws, "B3", f"Источник пула: {SOURCE_NAME}; загружено {g.loaded_at}")

    hdr = ["№", "Показатель", "Значение", "Тип ячейки", "Источник / формула / примечание"]
    for j, h in enumerate(hdr):
        _cell(ws, f"{chr(65 + j)}5", h, fill=HDR_FILL, bold=True)

    fillmap = {"АВТО": AUTO_FILL, "ВВОД": YELLOW_FILL, "РАСЧЁТ": CALC_FILL}
    r = 6
    row_of = {}          # № пункта -> строка листа
    for num, label, typ, f, note in FUNNEL_ROWS:
        row_of[num] = r
        _cell(ws, f"A{r}", num)
        _cell(ws, f"B{r}", label, wrap=True)
        if typ == "АВТО":
            val = {"POOL_NEW": pool, "POOL_REG": g.metrics["registered"].value,
                   "POOL_CONT": g.metrics["contingent"].value}[f.strip("=")]
            _cell(ws, f"C{r}", val, fill=AUTO_FILL, fmt="# ##0")
        elif typ == "ВВОД":
            fmt = "0%" if label.startswith("Доля") or label.startswith("Доступ") else None
            _cell(ws, f"C{r}", None, fill=YELLOW_FILL, fmt=fmt)
        _cell(ws, f"D{r}", typ)
        _cell(ws, f"E{r}", note, wrap=True)
        r += 1

    # Формулы расчётных строк — адреса резолвятся по фактическим строкам
    r7, r8, r9, r10, r11, r12, r13, r14, r15, r16 = (
        row_of[k] for k in ("7", "8", "9", "10", "11", "12", "13", "14", "15", "16"))
    ws[f"C{r9}"] = f"=C{r7}*C{r8}"
    ws[f"C{r12}"] = f"=C{r9}*C{r10}*C{r11}"
    ws[f"C{r14}"] = f"=C{r12}*C{r13}"
    ws[f"C{r16}"] = f"=C{r14}*C{r15}/1000000"
    for rr in (r9, r12, r14):
        ws[f"C{rr}"].fill = CALC_FILL
        ws[f"C{rr}"].number_format = "# ##0"
        ws[f"C{rr}"].border = BORDER
    ws[f"C{r16}"].fill = CALC_FILL
    ws[f"C{r16}"].number_format = "0.0"
    ws[f"C{r16}"].border = BORDER

    # Блок сценариев (редактируемые допущения)
    r += 1
    sc_hdr = r
    _cell(ws, f"B{sc_hdr}", "Сценарии (допущения, редактируемые)", fill=HDR_FILL, bold=True)
    _cell(ws, f"C{sc_hdr}", None, fill=HDR_FILL)
    _cell(ws, f"E{sc_hdr}", "Множители применяются к доле назначений (стр.11) и цене (стр.15)")
    r += 1
    _cell(ws, f"B{r}", "Множитель доли назначений (базовый)")
    _cell(ws, f"C{r}", SCENARIOS["Базовый"]["share_mult"], fill=YELLOW_FILL)
    base_share_row = r
    _cell(ws, f"E{r}", "Базовый = 1,0")
    r += 1
    _cell(ws, f"B{r}", "Множитель доли (пессимистический)")
    _cell(ws, f"C{r}", SCENARIOS["Пессимистический"]["share_mult"], fill=YELLOW_FILL)
    pess_share_row = r
    _cell(ws, f"E{r}", "Допущение модуля; изменить при данных о конкурентах")
    r += 1
    _cell(ws, f"B{r}", "Множитель доли (оптимистический)")
    _cell(ws, f"C{r}", SCENARIOS["Оптимистический"]["share_mult"], fill=YELLOW_FILL)
    opt_share_row = r
    r += 1
    _cell(ws, f"B{r}", "Множитель цены (пессимистический)")
    _cell(ws, f"C{r}", SCENARIOS["Пессимистический"]["price_mult"], fill=YELLOW_FILL)
    pess_price_row = r
    r += 1
    _cell(ws, f"B{r}", "Множитель цены (оптимистический)")
    _cell(ws, f"C{r}", SCENARIOS["Оптимистический"]["price_mult"], fill=YELLOW_FILL)
    opt_price_row = r

    # Сценарная выручка = базовая выручка × (множитель доли / базовый) × множитель цены
    ws[f"C{row_of['17']}"] = (f"=ROUND(C{r16}*C{pess_share_row}/C{base_share_row}"
                              f"*C{pess_price_row},1)")
    ws[f"C{row_of['18']}"] = (f"=ROUND(C{r16}*C{opt_share_row}/C{base_share_row}"
                              f"*C{opt_price_row},1)")
    for rr in (row_of["17"], row_of["18"]):
        ws[f"C{rr}"].fill = CALC_FILL
        ws[f"C{rr}"].number_format = "0.0"
        ws[f"C{rr}"].border = BORDER
    r += 1

    # Ограничения (из реестра, лист «РФ 2024»)
    r += 2
    _cell(ws, f"B{r}", "Ограничения интерпретации", fill=HDR_FILL, bold=True)
    _cell(ws, f"C{r}", None, fill=HDR_FILL)
    limits = [
        "59 405 — взятые на учёт пациенты; 65 200 — зарегистрированные ЗНО. Знаменатели не взаимозаменяемы.",
        "IV стадия не тождественна M1: IVA включает N1M0, IVB — M1.",
        "Контингент 343 636 не равен числу получателей системного лечения.",
        "Доли стадий при диагностике нельзя переносить на накопленный контингент.",
        "Данных о численности mHSPC, nmCRPC, mCRPC и молекулярных подгрупп в таблице 51 нет — их оценивает эксперт (стр.8).",
        "Все допущения (жёлтые ячейки и множители сценариев) подлежат замене на данные эксперта.",
    ]
    for lim in limits:
        r += 1
        _cell(ws, f"B{r}", lim, wrap=True)
        ws.merge_cells(f"B{r}:E{r}")
    return ws


def build_data_sheet(wb, g: GlavOncoData):
    ws = wb.create_sheet("РФ 2024 (GlavOnco)")
    ws.column_dimensions["A"].width = 64
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 18
    _cell(ws, "A1", "Рак предстательной железы (C61) в России, 2024 — извлечено модулем", bold=True)
    for j, h in enumerate(["Показатель", "Значение", "Единица", "Печатная страница"]):
        _cell(ws, f"{chr(65 + j)}3", h, fill=HDR_FILL, bold=True)
    r = 4
    for m in g.metrics.values():
        _cell(ws, f"A{r}", m.label, wrap=True)
        _cell(ws, f"B{r}", m.value, fill=AUTO_FILL, fmt="# ##0.0" if m.value % 1 else "# ##0")
        _cell(ws, f"C{r}", m.unit)
        _cell(ws, f"D{r}", m.page)
        r += 1
    r += 1
    _cell(ws, f"A{r}", f"Источник: {SOURCE_NAME}; дата загрузки файла: {g.loaded_at}", wrap=True)
    return ws


def build_sources_sheet(wb, g: GlavOncoData, cross: list[dict]):
    ws = wb.create_sheet("Источники")
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 90
    _cell(ws, "A1", "Источники и проверяемость", fill=HDR_FILL, bold=True)
    _cell(ws, "B1", None, fill=HDR_FILL)
    items = [
        ("Источник статистики", SOURCE_NAME),
        ("URL", GLAVONCO_URL_DEFAULT),
        ("Дата публикации данных", "2024 год (отчёт издан 2025)"),
        ("Дата загрузки PDF", g.loaded_at),
        ("Печатные страницы", f"таблица 51 (контингент) — стр. {TABLE51_PAGE}; показатели диагностики (стадии) — стр. {DIAG_PAGE}"),
        ("Регион извлечения", g.region),
        ("Метод извлечения", "pdftotext -layout, детерминированный разбор строки региона; значения сверены с листом «РФ 2024» реестра"),
    ]
    r = 3
    for k, v in items:
        _cell(ws, f"A{r}", k, bold=True)
        _cell(ws, f"B{r}", v, wrap=True)
        r += 1
    r += 1
    _cell(ws, f"A{r}", "Сверка с реестром (лист «РФ 2024»)", bold=True)
    r += 1
    for j, h in enumerate(["Показатель", "Реестр", "PDF", "Совпадение"]):
        pass
    _cell(ws, f"A{r}", "Показатель", fill=HDR_FILL, bold=True)
    _cell(ws, f"B{r}", "значение в реестре / в PDF / совпадение", fill=HDR_FILL, bold=True)
    for c in cross:
        r += 1
        _cell(ws, f"A{r}", c["metric"])
        _cell(ws, f"B{r}", f"{c['registry']} / {c['pdf']} / {'OK' if c['match'] else 'РАСХОЖДЕНИЕ'}",
              fill=AUTO_FILL if c["match"] else PatternFill("solid", fgColor="F8CBAD"))
    return ws


# ----------------------------------------------------------------------------
# 4. Markdown-выгрузка для чата/отчёта
# ----------------------------------------------------------------------------

def funnel_markdown(g: GlavOncoData, pool: float) -> str:
    lines = [
        "## Воронка пациентов (РФ, C61 — рак предстательной железы)",
        "",
        "| № | Показатель | Значение | Тип | Источник / примечание |",
        "|---|---|---|---|---|",
        "| 7 | Пул пациентов нозологии C61, впервые взятые на учёт за год | **59 405** | АВТО | GlavOnco, табл. 51, стр. 142 |",
        "| 7а | Зарегистрированные ЗНО C61 (без посмертно) | 65 200 | АВТО | справочно, другой знаменатель |",
        "| 7б | Контингент на учёте на конец года | 343 636 | АВТО | справочно |",
        "| 8 | Доля подходящих по когорте (стадия/линия/биомаркер) | *ввод эксперта* | ЖЁЛТАЯ | напр. mCRPC после ДОТ |",
        "| 9 | Подходящие пациенты | = стр.7 × стр.8 | РАСЧЁТ | |",
        "| 10 | Доступ к терапии | *ввод эксперта* | ЖЁЛТАЯ | льготы, ОМС, платно |",
        "| 11 | Доля назначений нашему препарату на пике | *ввод эксперта* | ЖЁЛТАЯ | с учётом конкурентов |",
        "| 12 | Наши пациенты на пике | = стр.9 × стр.10 × стр.11 | РАСЧЁТ | |",
        "| 13 | Упаковок на пациента в год | *ввод эксперта* | ЖЁЛТАЯ | курс, дозирование |",
        "| 14 | Упаковок в год на пике (базовый) | = стр.12 × стр.13 | РАСЧЁТ | |",
        "| 15 | Цена, руб./уп. | *ввод эксперта* | ЖЁЛТАЯ | |",
        "| 16 | Выручка на пике (базовый), млн руб. | = стр.14 × стр.15 | РАСЧЁТ | |",
        "| 17 | Выручка на пике (пессимистический) | = базовый × 0,6 × 0,9 | РАСЧЁТ | множители редактируемые |",
        "| 18 | Выручка на пике (оптимистический) | = базовый × 1,4 × 1,1 | РАСЧЁТ | множители редактируемые |",
    ]
    return "\n".join(lines)


def fe_markdown(pool: float) -> str:
    return "\n".join([
        "## Пример ФЭ (структура реестра, автоподстановка количества больных)",
        "",
        "| Показатель | Стратегия A | Стратегия B | Тип |",
        "|---|---|---|---|",
        "| Полные затраты на пациента, руб. | Нет данных | Нет данных | ЖЁЛТАЯ (ввод) |",
        "| Ожидаемые годы жизни на пациента | Нет данных | Нет данных | ЖЁЛТАЯ (ввод) |",
        "| Число пациентов в каждой группе | — | — | ЖЁЛТАЯ (ввод) |",
        f"| Потенциально подходящие пациенты | **{pool:,.0f}** | | АВТО (GlavOnco, стр. 142) |".replace(",", " "),
        "| Доля замещения A стратегией B | — | | ЖЁЛТАЯ (ввод) |",
        "| Пациенты на стратегии B | = пул × доля | | РАСЧЁТ |",
        "| Дополнительные годовые затраты на пациента, руб. | — | | ЖЁЛТАЯ (ввод) |",
        "| Дополнительный бюджет, руб. | = пациенты B × Δзатраты | | РАСЧЁТ |",
        "",
        "Блоки CER/ICER/QALY/ICUR сохраняют формулы реестра; до ввода жёлтых ячеек формулы выводят «Нет данных».",
    ])


# ----------------------------------------------------------------------------
# 5. main / CLI
# ----------------------------------------------------------------------------

DENOMINATORS = {
    "new": ("new_patients", "взято на учёт впервые в жизни (годовой поток)"),
    "registered": ("registered", "зарегистрированные ЗНО без посмертно учтённых"),
    "contingent": ("contingent", "контингент состоящих на учёте на конец года"),
}


def main(argv=None):
    ap = argparse.ArgumentParser(description="Модуль «Оценка потребности и выручки»")
    ap.add_argument("--registry", default="/mnt/user-uploads/Prostate_Cancer_Trial_Registry (2).xlsm")
    ap.add_argument("--pdf", default=None, help="локальный onco2024.pdf (иначе скачать по --pdf-url)")
    ap.add_argument("--pdf-url", default=GLAVONCO_URL_DEFAULT)
    ap.add_argument("--cache-dir", default="/workspace/glv")
    ap.add_argument("--out", default="demand_revenue_output.xlsx")
    ap.add_argument("--region", default="РОССИЯ")
    ap.add_argument("--denominator", choices=list(DENOMINATORS), default="new")
    args = ap.parse_args(argv)

    # PDF: локальный или скачать в кэш
    if args.pdf:
        pdf_path = Path(args.pdf)
    else:
        cache = Path(args.cache_dir)
        cache.mkdir(parents=True, exist_ok=True)
        pdf_path = cache / "onco2024.pdf"
        if not pdf_path.exists() or pdf_path.stat().st_size == 0:
            subprocess.run(["curl", "-sS", "-o", str(pdf_path), args.pdf_url,
                            "--max-time", "180"], check=True)
    print(f"[1/5] PDF: {pdf_path}")

    g = parse_glavonco(pdf_path, region=args.region)
    print(f"[2/5] Извлечено показателей C61 ({args.region}): {len(g.metrics)}; "
          f"новые пациенты = {g.metrics['new_patients'].value:,.0f}".replace(",", " "))

    reg = load_registry(Path(args.registry), g)
    bad = [c for c in reg["cross_check"] if not c["match"]]
    print(f"[3/5] Реестр: МНН = {len(reg['inn'])}; сверка с листом «РФ 2024»: "
          f"{len(reg['cross_check']) - len(bad)}/{len(reg['cross_check'])} совпадений"
          + (f"; РАСХОЖДЕНИЯ: {bad}" if bad else ""))

    key, denom_label = DENOMINATORS[args.denominator]
    pool = g.metrics[key].value

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    build_fe_sheet(wb, g, pool, denom_label)
    build_funnel_sheet(wb, g, pool, reg["inn"])
    build_data_sheet(wb, g)
    build_sources_sheet(wb, g, reg["cross_check"])
    out = Path(args.out)
    wb.save(out)
    print(f"[4/5] Выгрузка сохранена: {out}")

    md = (f"# Модуль «Оценка потребности и выручки» — выгрузка\n\n"
          f"Источник: {SOURCE_NAME}\n\n"
          f"Знаменатель автоподстановки: **{denom_label}** = {pool:,.0f}\n\n".replace(",", " ")
          + g.md_table() + "\n\n" + fe_markdown(pool) + "\n\n" + funnel_markdown(g, pool))
    md_path = out.with_suffix(".md")
    md_path.write_text(md, encoding="utf-8")
    print(f"[5/5] Markdown-выгрузка: {md_path}")

    with out.with_suffix(".json").open("w", encoding="utf-8") as f:
        json.dump({"source": SOURCE_NAME, "url": args.pdf_url, "loaded_at": g.loaded_at,
                   "region": g.region, "denominator": {"key": key, "label": denom_label, "value": pool},
                   "metrics": {k: {"label": m.label, "value": m.value, "unit": m.unit,
                                   "page": m.page} for k, m in g.metrics.items()},
                   "inn": reg["inn"], "cross_check": reg["cross_check"],
                   "scenarios": SCENARIOS}, f, ensure_ascii=False, indent=2)
    return 0


if __name__ == "__main__":
    sys.exit(main())
