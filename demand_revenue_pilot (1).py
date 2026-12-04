#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Радар ИФ — модуль «Оценка потребности и выручки», режим пилота (N препаратов).

Применяет алгоритм algorithm_demand_revenue.md к выгрузке модуля поиска
(pilot_30_2026-12-03_v3.xlsx): для каждого МНН определяет локализации показаний,
извлекает пулы больных РФ из GlavOnco (onco2024.pdf, таблица 51 + диагностика)
и строит воронку пациентов по каждому препарату.

Запуск:
  python demand_revenue_pilot.py --pilot pilot_30_2026-12-03_v3.xlsx \
      --pdf onco2024.pdf --out pilot_30_demand_output.xlsx
"""
from __future__ import annotations

import argparse
import collections
import datetime as dt
import json
import re
import subprocess
import sys
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment

# Оформление и низкоуровневые помощники — из базового модуля
sys.path.insert(0, str(Path(__file__).parent))
from demand_revenue import (  # noqa: E402
    AUTO_FILL, BOLD, CALC_FILL, HDR_FILL, YELLOW_FILL, SOURCE_NAME,
    _cell, DENOMINATORS,
)

CYR_C = "С"
LOC_RE = re.compile(rf"^(.*?)\s*\(([{CYR_C}C][\d.,;\- ]+)\)$")
NUM_RE = re.compile(r"^[\d,]+$")

# ---------------------------------------------------------------------------
# Словарь нормализации показаний (ДОПУЩЕНИЕ — проверяется экспертом)
# ключевые слова (нижний регистр) -> (код группы ГлаВОнко, метка)
# ---------------------------------------------------------------------------

ICD_MAP = [
    # (шаблон в показании, код группы, человекочитаемая метка, примечание)
    (r"non-?small|nsclc|sclc|small cell|lung", "С33,34", "Трахея, бронхи, лёгкое",
     "NSCLC и SCLC не разделены в таблице 51"),
    (r"breast", "С50", "Молочная железа", None),
    (r"colorectal|colon|rectal|\bcrc\b", "С20-21", "Прямая кишка, анус и анальный канал",
     "ободочная (С18) и прямая кишка (С20-21) не разделены"),
    (r"gastric|gastroesophageal|gej|stomach", "С16", "Желудок", None),
    (r"hepatocellular|hcc|biliary|cholangiocarcinoma|intrahepatic|liver", "С22",
     "Печень и внутрипечёночные желчные протоки",
     "ХЦК и ЖКТ (BTC) не разделены в таблице 51"),
    (r"pancreatic|pdac", "С25", "Поджелудочная железа", None),
    (r"prostate|mcrpc|mhspc|biochemical recurrence", "С61", "Предстательная железа", None),
    (r"renal\b|rcc|kidney", "С64", "Почка", None),
    (r"urothelial|bladder", "С67", "Мочевой пузырь", None),
    (r"melanoma", "С43", "Меланома кожи", None),
    (r"thyroid", "С73", "Щитовидная железа", None),
    (r"glioblastoma|brain|cns|neuroblastoma", "С70-72", "Головной мозг и другие отделы ЦНС",
     "обонятельная нейробластома по МКБ относится к полости носа; отнесено к ЦНС условно"),
    (r"nasopharyngeal|\bnpc\b", "С11-13", "Носоглотка, грушевидный синус и нижняя часть глотки", None),
    (r"head and neck|hnscc|oral|oropharynx|larynx|pharynx|salivary|adenoid cystic|oral cavity",
     "C01-09", "Полость рта", "гортань (С32) и ротоглотка (С10) в ГлаВОнко отдельные группы"),
    (r"esophageal|escc|esophag", "С15", "Пищевод", None),
    (r"cervical", "С53", "Шейка матки", None),
    (r"ovarian|ovary|fallopian|peritoneal", "С56", "Яичник",
     "труба и брюшина по МКБ С57/С48; отнесено к яичнику условно"),
    (r"penile", "C51-52;60;62;63.2", "Прочие визуальные локализации", None),
    (r"basal cell|skin cancer(?! melanoma)", "С44", "Кожа (кроме меланомы)", None),
    (r"lymphoma|dlbcl|mzl|malt|mantle cell|\bmcl\b|waldenstrom|richter|myeloma|\bmm\b|"
     r"amyloid|plasma cell", "С81-86;88,90,96", "Злокачественные лимфомы",
     "групповая оценка: миелома (С90), MZL/MALT/DLBCL/MCL не разделены"),
    (r"myelodysplastic|mds", "D46", "Миелодиспластические синдромы", None),
    (r"aml|acute myeloid|leukemia|leukaemia|leukem|lymphocytic leukemia|\bcll\b|sll",
     "С91-95", "Лейкемии", "групповая оценка: CLL, AML и др. не разделены"),
    (r"soft tissue|sarcoma", "С49", "Соединительная и другие мягкие ткани", None),
    (r"conjunctival", "С69", "Глаз и его придаточный аппарат", None),
    (r"gastrointestinal stromal|\bgist\b", None, "нет группы в таблице 51",
     "ГУИСТ по МКБ С26 — в таблице 51 группы нет"),
]

# Строки-помехи: не являются показанием-локализацией
NON_INDICATION = re.compile(
    r"healthy participants|^chemotherapy$|neoadjuvant(?!.*(cancer|carcinoma|tumor))|"
    r"immune checkpoint inhibitor|pcsk9|^pmmr$|^her2|^egfr activating|^recurrence$|"
    r"head and neck surgery|^diagnosis|^.?(malignant neoplasm$)|^tumor$|^cancer$|"
    r"^metastatic disease$|solid tumor|advanced solid tumors|fap-expressing|neoplasms, lung|"
    r"immunotherapy$|radiation|pediatric cancer")

AMBIGUOUS = re.compile(r"^squamous cell carcinoma \((scc|scchn)\)$|^squamous cell carcinoma$|"
                       r"^squamous cell carcinoma of head and neck$|lymphoma$|^melanoma \(skin\)$")


# ---------------------------------------------------------------------------
# 1. Обобщённый парсер GlavOnco по локализациям
# ---------------------------------------------------------------------------

def pdf_to_lines(pdf_path: Path) -> list[str]:
    return subprocess.run(["pdftotext", "-layout", str(pdf_path), "-"],
                          check=True, capture_output=True, text=True).stdout.split("\n")


def _region_row(lines: list[str], start: int, region: str = "РОССИЯ") -> list[str] | None:
    """Первая строка региона с >=8 полями (числа или прочерки) в пределах блока.
    Прочерки сохраняются: пропуск сдвигал бы колонки."""
    tok_re = re.compile(r"^[\d,]+$|^-+$")
    for j in range(start, min(start + 90, len(lines))):
        s = " ".join(lines[j].split())
        if s.upper().startswith(region):
            toks = s.split()
            body = toks[1:]
            if len(body) >= 8 and all(tok_re.match(t) for t in body[:8]):
                return body[:8]
        if "Продолжение таблицы" in s or re.match(r"^Таблица\b", s):
            break  # вышли за пределы блока таблицы
    return None


def parse_all_localizations(pdf_path: Path, region: str = "РОССИЯ") -> dict:
    """Возвращает {код_группы (латиница): {'name':…, 'contingent': [...], 'diag': [...]}}."""
    lines = pdf_to_lines(pdf_path)
    found: dict[tuple[str, str], dict] = {}
    for i, ln in enumerate(lines):
        if "СОСТОЯЩЕМ НА УЧЕТЕ В ОНКОЛОГИЧЕСКИХ" in ln:
            ttype = "contingent"
        elif "ПОКАЗАТЕЛИ ДИАГНОСТИКИ" in ln:
            ttype = "diag"
        else:
            continue
        for j in range(i + 1, min(i + 6, len(lines))):
            m = LOC_RE.match(lines[j].strip())
            if m and len(m.group(1).strip()) > 2:
                key = (m.group(1).strip(), canon_code(m.group(2)))
                entry = found.setdefault(key, {})
                if ttype not in entry:
                    row = _region_row(lines, j + 1, region)
                    if row:
                        entry[ttype] = row
                break
    out = {}
    for (name, code), data in found.items():
        out[code] = {"name": name, **data}
    return out


def canon_code(code: str) -> str:
    """Канонический код группы: кириллическая С -> латинская C, без пробелов."""
    return code.replace(CYR_C, "C").replace(" ", "")


def contingent_metrics(row: list[str]) -> dict:
    """[новые, летальность1г, контингент, /100тыс, 5лет+абс, 5лет+%, индекс, летальность]"""
    def f(t):
        try:
            return float(t.replace(",", ".")) if t.strip() != "-" else None
        except ValueError:
            return None
    return {"new": f(row[0]), "lethality_1y": f(row[1]), "contingent": f(row[2]),
            "contingent_100k": f(row[3]), "surv5_abs": f(row[4]), "surv5_pct": f(row[5])}


def diag_metrics(row: list[str]) -> dict:
    """[зарегистрировано, морфология, I, II, III, IV, не уст., активно]"""
    def f(t):
        try:
            return float(t.replace(",", ".")) if t.strip() != "-" else None
        except ValueError:
            return None
    return {"registered": f(row[0]), "morph": f(row[1]), "stage_I": f(row[2]),
            "stage_II": f(row[3]), "stage_III": f(row[4]), "stage_IV": f(row[5])}


# ---------------------------------------------------------------------------
# 2. Пилот: МНН -> показания; 3. нормализация -> коды МКБ
# ---------------------------------------------------------------------------

def read_pilot(path: Path) -> dict:
    """МНН берётся из колонки «МНН/код» листа «Исследования (пилот)»;
    препараты из листа «Препараты» без исследований — тоже включаются."""
    wb = openpyxl.load_workbook(path, data_only=True)
    drugs: dict[str, dict] = {}

    ws2 = wb["Препараты"]
    for r in ws2.iter_rows(min_row=2, values_only=True):
        code_key, inn = r[0], r[1]
        if not code_key or not isinstance(code_key, str):
            continue
        if "исключён" in str(inn or "") or "исключён" in code_key:
            continue
        d = drugs.setdefault(code_key.strip(), {"code_name": inn or "", "studies": set(),
                                                "indications": collections.Counter()})

    ws = wb["Исследования (пилот)"]
    for r in ws.iter_rows(min_row=2, values_only=True):
        raw_key = r[0] or r[1]      # «МНН/код»: у МНН — колонка A, у кодов — колонка B
        inn, code_name, nct, ind = raw_key, r[2], r[5], r[8]
        if not inn or not isinstance(inn, str):
            continue
        key = " ".join(str(inn).split())
        d = drugs.setdefault(key, {"code_name": code_name or "", "studies": set(),
                                   "indications": collections.Counter()})
        if nct:
            d["studies"].add(str(nct))
        if ind:
            for p in re.split(r"[;\n]", str(ind)):
                p = " ".join(p.split())
                if p:
                    d["indications"][p] += 1
    for inn, d in drugs.items():
        d["studies"] = len(d["studies"])
        d["code_name"] = d["code_name"] or "—"
    return drugs


def normalize_indications(indications: collections.Counter) -> tuple[list[dict], list[dict]]:
    """-> (mapped: [{ind, code, label, note, n_studies}], unmapped: [{ind, reason}])"""
    mapped, unmapped = [], []
    for ind, n in sorted(indications.items(), key=lambda x: -x[1]):
        low = ind.lower()
        if NON_INDICATION.search(low):
            unmapped.append({"ind": ind, "reason": "служебная строка, не локализация"})
            continue
        if AMBIGUOUS.search(low):
            unmapped.append({"ind": ind, "reason": "неоднозначная локализация — нужен эксперт"})
            continue
        hit = None
        for pat, code, label, note in ICD_MAP:
            if re.search(pat, low):
                hit = (code, label, note)
                break
        if hit is None:
            unmapped.append({"ind": ind, "reason": "нет соответствия в словаре"})
        elif hit[0] is None:
            unmapped.append({"ind": ind, "reason": f"нет группы в таблице 51 ГлаВОнко ({hit[2] or 'см. словарь'})"})
        else:
            mapped.append({"ind": ind, "code": canon_code(hit[0]), "label": hit[1],
                           "note": hit[2], "n_studies": n})
    # агрегируем по коду
    by_code: dict[str, dict] = {}
    for m in mapped:
        c = by_code.setdefault(m["code"], {"code": m["code"], "label": m["label"],
                                           "n_studies": 0, "notes": set(), "examples": []})
        c["n_studies"] += m["n_studies"]
        if m["note"]:
            c["notes"].add(m["note"])
        c["examples"].append(m["ind"])
    return list(by_code.values()), unmapped


# ---------------------------------------------------------------------------
# 4-5. Выбор основной локализации и выгрузка
# ---------------------------------------------------------------------------

def choose_primary(codes: list[dict], pdf_data: dict) -> dict | None:
    """Основная локализация: максимум исследований, при равенстве — больший пул."""
    best = None
    for c in codes:
        loc = pdf_data.get(c["code"])
        pool = contingent_metrics(loc["contingent"])["new"] if loc and loc.get("contingent") else -1
        key = (c["n_studies"], pool)
        if best is None or key > best[0]:
            best = (key, c)
    return best[1] if best else None


def build_summary_sheet(wb, rows: list[dict], pdf_data: dict, region: str):
    ws = wb.create_sheet("Сводка пулов")
    widths = {"A": 26, "B": 20, "C": 10, "D": 30, "E": 16, "F": 14, "G": 14, "H": 14, "I": 56, "J": 40}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    _cell(ws, "A1", "Пилот 30: пулы больных по препаратам (МНН × локализация)", fill=HDR_FILL, bold=True)
    for col in "BCDEFGHIJ":
        _cell(ws, f"{col}1", None, fill=HDR_FILL)
    hdr = ["МНН", "Кодовое название", "Исслед.", "Основная локализация", "Код МКБ",
           "Пул новых (год)", "Зарег. ЗНО", "Контингент", "Все показания (коды)", "Пометки"]
    for j, h in enumerate(hdr):
        _cell(ws, f"{chr(65 + j)}3", h, fill=HDR_FILL, bold=True, wrap=True)
    r = 4
    for row in rows:
        _cell(ws, f"A{r}", row["inn"], wrap=True)
        _cell(ws, f"B{r}", row["code_name"], wrap=True)
        _cell(ws, f"C{r}", row["n_studies"])
        if row["primary"]:
            c = row["primary"]["code"]
            loc = pdf_data.get(c, {})
            met = contingent_metrics(loc["contingent"]) if loc.get("contingent") else {}
            dg = diag_metrics(loc["diag"]) if loc.get("diag") else {}
            _cell(ws, f"D{r}", loc.get("name", ""), wrap=True)
            _cell(ws, f"E{r}", c)
            _cell(ws, f"F{r}", met.get("new"), fill=AUTO_FILL, fmt="# ##0",
                  comment=f"GlavOnco, таблица 51, {region}. Знаменатель: взято на учёт впервые в жизни.")
            _cell(ws, f"G{r}", dg.get("registered"), fill=AUTO_FILL, fmt="# ##0")
            _cell(ws, f"H{r}", met.get("contingent"), fill=AUTO_FILL, fmt="# ##0")
        else:
            _cell(ws, f"D{r}", "— нет локализуемых показаний")
            _cell(ws, f"E{r}", "—")
        allc = "; ".join(f"{c['code']} ({c['label']})" for c in row["codes"]) or "—"
        _cell(ws, f"I{r}", allc, wrap=True)
        notes = set()
        for c in row["codes"]:
            notes |= c["notes"]
        if row.get("note_extra"):
            notes.add(row["note_extra"])
        _cell(ws, f"J{r}", "; ".join(sorted(notes)), wrap=True)
        r += 1
    ws.freeze_panes = "A4"
    return ws


def build_drug_funnel(wb, inn: str, primary: dict, pdf_data: dict, denom_key: str,
                      region: str = "РОССИЯ"):
    """Лист воронки одного препарата — тот же шаблон, что в базовом модуле."""
    code = primary["code"]
    loc = pdf_data.get(code, {})
    met = contingent_metrics(loc["contingent"]) if loc.get("contingent") else {}
    dg = diag_metrics(loc["diag"]) if loc.get("diag") else {}
    pool = met.get("new")
    denom_label = DENOMINATORS[denom_key][1]

    safe = re.sub(r"[\\/*?:\[\]]", "_", inn)[:23]
    ws = wb.create_sheet(f"Воронка {safe}")
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 15
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 62

    _cell(ws, "B1", f"ВОРОНКА ПАЦИЕНТОВ — {inn}", fill=HDR_FILL, bold=True)
    for col in "CDE":
        _cell(ws, f"{col}1", None, fill=HDR_FILL)
    _cell(ws, "B2", f"Локализация: {loc.get('name','')} (МКБ {code}); "
                    f"источник: {SOURCE_NAME}; загружено {dt.date.today().isoformat()}", wrap=True)

    for j, h in enumerate(["№", "Показатель", "Значение", "Тип", "Источник / примечание"]):
        _cell(ws, f"{chr(65 + j)}4", h, fill=HDR_FILL, bold=True)

    r = 5
    rows_def = [
        ("7", "Пул пациентов нозологии, впервые взятые на учёт за год (РФ)", pool, "АВТО",
         f"GlavOnco, таблица 51, {region}"),
        ("7а", "Зарегистрированные ЗНО (без посмертно учтённых)", dg.get("registered"), "АВТО",
         "справочно, другой знаменатель"),
        ("7б", "Контингент на учёте на конец года", met.get("contingent"), "АВТО", "справочно"),
        ("8", "Доля подходящих по когорте (стадия, линия, биомаркер)", None, "ВВОД",
         "эксперт; доли стадий — в листе «Сводка источников»"),
        ("9", "Подходящие пациенты (когорта)", "=C5*C8", "РАСЧЁТ", "стр.7 × стр.8"),
        ("10", "Доступ к терапии", None, "ВВОД", "льготы, ОМС, платно"),
        ("11", "Доля назначений нашему препарату на пике", None, "ВВОД", "с учётом конкурентов"),
        ("12", "Наши пациенты на пике", "=C9*C10*C11", "РАСЧЁТ", "стр.9 × стр.10 × стр.11"),
        ("13", "Упаковок на пациента в год (курс)", None, "ВВОД", "курс, дозирование"),
        ("14", "Упаковок в год на пике (базовый)", "=C12*C13", "РАСЧЁТ", "стр.12 × стр.13"),
        ("15", "Цена, руб./уп.", None, "ВВОД", "ЖНВЛП, закупки"),
        ("16", "Выручка на пике (базовый), млн руб.", "=C14*C15/1000000", "РАСЧЁТ", "стр.14 × стр.15"),
        ("17", "Выручка (пессимистический), млн руб.", None, "РАСЧЁТ", "база × 0,6 доли × 0,9 цены"),
        ("18", "Выручка (оптимистический), млн руб.", None, "РАСЧЁТ", "база × 1,4 доли × 1,1 цены"),
    ]
    for num, label, val, typ, note in rows_def:
        _cell(ws, f"A{r}", num)
        _cell(ws, f"B{r}", label, wrap=True)
        if typ == "АВТО":
            _cell(ws, f"C{r}", val, fill=AUTO_FILL, fmt="# ##0")
        elif typ == "ВВОД":
            fmt = "0%" if label.startswith("Доля") or label.startswith("Доступ") else None
            _cell(ws, f"C{r}", None, fill=YELLOW_FILL, fmt=fmt)
        elif typ == "РАСЧЁТ" and val:
            _cell(ws, f"C{r}", val, fill=CALC_FILL,
                  fmt="0.0" if "млн" in label else "# ##0")
        _cell(ws, f"D{r}", typ)
        _cell(ws, f"E{r}", note, wrap=True)
        r += 1
    # сценарии
    pess_s, opt_s, pess_p, opt_p = 0.6, 1.4, 0.9, 1.1
    r += 1
    _cell(ws, f"B{r}", "Сценарии (допущения, редактируемые)", fill=HDR_FILL, bold=True)
    _cell(ws, f"C{r}", None, fill=HDR_FILL)
    sc0 = r + 1
    for lab, v in [("Множитель доли (базовый)", 1.0), ("Множитель доли (пессимист)", pess_s),
                   ("Множитель доли (оптимист)", opt_s), ("Множитель цены (пессимист)", pess_p),
                   ("Множитель цены (оптимист)", opt_p)]:
        r += 1
        _cell(ws, f"B{r}", lab)
        _cell(ws, f"C{r}", v, fill=YELLOW_FILL)
    # формулы сценариев: строки воронки «17» и «18» (строки 17 и 18 листа)
    r16, r17, r18 = 16, 17, 18
    ws[f"C{r17}"] = f"=ROUND(C{r16}*C{sc0 + 1}/C{sc0}*C{sc0 + 3},1)"
    ws[f"C{r18}"] = f"=ROUND(C{r16}*C{sc0 + 2}/C{sc0}*C{sc0 + 4},1)"
    for rr in (r17, r18):
        ws[f"C{rr}"].fill = CALC_FILL
        ws[f"C{rr}"].number_format = "0.0"
        ws[f"C{rr}"].border = BORDER_

    r += 2
    _cell(ws, f"B{r}", "Ограничения", fill=HDR_FILL, bold=True)
    _cell(ws, f"C{r}", None, fill=HDR_FILL)
    for lim in ["Пул — все новые случаи локализации; когорта конкретной линии/стадии — эксперт (стр.8).",
                "Знаменатели 7 / 7а / 7б не взаимозаменяемы и не складываются.",
                "Стадии при диагностике нельзя переносить на накопленный контингент.",
                "Жёлтые ячейки и множители сценариев подлежат замене на данные эксперта."]:
        r += 1
        _cell(ws, f"B{r}", lim, wrap=True)
        ws.merge_cells(f"B{r}:E{r}")
    return ws


from openpyxl.styles import Border, Side  # noqa: E402
THIN = Side(style="thin", color="BFBFBF")
BORDER_ = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def build_unmapped_sheet(wb, unmapped_all: list[dict]):
    ws = wb.create_sheet("Не локализовано")
    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 45
    _cell(ws, "A1", "Показания, не сопоставленные с локализацией (для проверки экспертом)",
          fill=HDR_FILL, bold=True)
    _cell(ws, "B1", None, fill=HDR_FILL)
    r = 3
    for j, h in enumerate(["Показание (как в реестре)", "Причина"]):
        _cell(ws, f"{chr(65 + j)}{r}", h, fill=HDR_FILL, bold=True)
    for u in unmapped_all:
        r += 1
        _cell(ws, f"A{r}", u["ind"], wrap=True)
        _cell(ws, f"B{r}", u["reason"], wrap=True)
    return ws


def build_sources_sheet(wb, pdf_data: dict, loaded_at: str, pdf_url: str):
    ws = wb.create_sheet("Источники")
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 95
    _cell(ws, "A1", "Источники и проверяемость", fill=HDR_FILL, bold=True)
    _cell(ws, "B1", None, fill=HDR_FILL)
    items = [
        ("Источник статистики", SOURCE_NAME),
        ("URL", pdf_url),
        ("Дата публикации данных", "2024 год (отчёт издан 2025)"),
        ("Дата загрузки PDF", loaded_at),
        ("Метод", "pdftotext -layout; для каждой локализации — первый блок таблицы 51 и "
                  "таблицы диагностики; строка региона РОССИЯ"),
        ("Локализаций извлечено", f"{sum(1 for v in pdf_data.values() if 'contingent' in v)} "
                                  f"(группировки С00-С96 по заголовкам таблиц 41-59)"),
        ("Словарь показание→МКБ", "явное допущение модуля; полный список — в algorithm_demand_revenue.md"),
    ]
    r = 3
    for k, v in items:
        _cell(ws, f"A{r}", k, bold=True)
        _cell(ws, f"B{r}", v, wrap=True)
        r += 1
    r += 1
    _cell(ws, f"A{r}", "Код", fill=HDR_FILL, bold=True)
    _cell(ws, f"B{r}", "Локализация / новые пациенты / контингент", fill=HDR_FILL, bold=True)
    for code, loc in sorted(pdf_data.items()):
        if "contingent" not in loc:
            continue
        r += 1
        met = contingent_metrics(loc["contingent"])
        _cell(ws, f"A{r}", code)
        _cell(ws, f"B{r}", f"{loc['name']}: {met['new']:,.0f} новых / {met['contingent']:,.0f} контингент".replace(",", " "))
    return ws


# ---------------------------------------------------------------------------

def main(argv=None):
    ap = argparse.ArgumentParser(description="Пилотный режим модуля потребности/выручки")
    ap.add_argument("--pilot", default="/mnt/user-uploads/pilot_30_2026-12-03_v3.xlsx")
    ap.add_argument("--pdf", default="/workspace/glv/onco2024.pdf")
    ap.add_argument("--pdf-url", default="https://glavonco.ru/upload/onco2024.pdf")
    ap.add_argument("--out", default="pilot_30_demand_output.xlsx")
    ap.add_argument("--region", default="РОССИЯ")
    ap.add_argument("--denominator", choices=list(DENOMINATORS), default="new")
    args = ap.parse_args(argv)

    print("[1/6] Парсинг локализаций GlavOnco…")
    pdf_data = parse_all_localizations(Path(args.pdf), args.region)
    n_ok = sum(1 for v in pdf_data.values() if "contingent" in v)
    print(f"      локализаций с контингентом: {n_ok}, с диагностикой: "
          f"{sum(1 for v in pdf_data.values() if 'diag' in v)}")

    print("[2/6] Чтение пилота…")
    drugs = read_pilot(Path(args.pilot))
    print(f"      МНН в пилоте: {len(drugs)}")

    print("[3/6] Нормализация показаний → МКБ-10…")
    unmapped_all, rows = [], []
    for inn, d in drugs.items():
        codes, unmapped = normalize_indications(d["indications"])
        unmapped_all.extend({"ind": f"{inn}: {u['ind']}", "reason": u["reason"]} for u in unmapped)
        primary = choose_primary(codes, pdf_data)
        rows.append({"inn": inn, "code_name": d["code_name"], "n_studies": d["studies"],
                     "codes": codes, "primary": primary})
    n_loc = sum(1 for r0 in rows if r0["primary"])
    print(f"      препаратов с основной локализацией: {n_loc}/{len(rows)}")

    print("[4/6] Сборка выгрузки…")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    build_summary_sheet(wb, rows, pdf_data, args.region)
    for row in rows:
        if row["primary"]:
            build_drug_funnel(wb, row["inn"], row["primary"], pdf_data, args.denominator,
                              args.region)
    build_unmapped_sheet(wb, unmapped_all)
    build_sources_sheet(wb, pdf_data, dt.datetime.now().isoformat(timespec="seconds"), args.pdf_url)
    out = Path(args.out)
    wb.save(out)
    print(f"[5/6] Выгрузка: {out} (листов: {len(wb.sheetnames)})")

    # markdown-выгрузка сводки
    md = ["# Пилот 30: пулы больных и воронки — выгрузка модуля", "",
          f"Источник: {SOURCE_NAME}", ""]
    md += ["| МНН | Локализация (осн.) | Код | Пул новых | Зарег. ЗНО | Контингент | Пометки |",
           "|---|---|---|---|---|---|---|"]

    def fmt(x):
        return f"{x:,.0f}".replace(",", " ") if isinstance(x, (int, float)) else "—"

    for row in rows:
        if row["primary"]:
            c = row["primary"]["code"]
            loc = pdf_data.get(c, {})
            met = contingent_metrics(loc["contingent"]) if loc.get("contingent") else {}
            dg = diag_metrics(loc["diag"]) if loc.get("diag") else {}
            notes = set()
            for cc in row["codes"]:
                notes |= cc["notes"]
            md.append(f"| {row['inn']} | {loc.get('name','')} | {c} | {fmt(met.get('new'))} | "
                      f"{fmt(dg.get('registered'))} | {fmt(met.get('contingent'))} | "
                      f"{'; '.join(sorted(notes))} |")
        else:
            md.append(f"| {row['inn']} | — нет локализуемых показаний | — | — | — | — | |")
    md_path = out.with_suffix(".md")
    md_path.write_text("\n".join(md), encoding="utf-8")
    print(f"[6/6] Markdown: {md_path}")

    json_path = out.with_suffix(".json")
    json_path.write_text(json.dumps(
        {"source": SOURCE_NAME, "loaded_at": dt.datetime.now().isoformat(timespec="seconds"),
         "region": args.region,
         "drugs": [{"inn": r0["inn"], "code_name": r0["code_name"],
                    "studies": r0["n_studies"],
                    "codes": [{k: (sorted(v) if isinstance(v, set) else v)
                               for k, v in c.items()} for c in r0["codes"]],
                    "primary": r0["primary"]["code"] if r0["primary"] else None}
                   for r0 in rows],
         "unmapped": unmapped_all,
         "localizations": {k: v for k, v in pdf_data.items()}},
        ensure_ascii=False, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
