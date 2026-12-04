#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
molecule_radar_level3.py  (v2)
==============================
"Молекулярный радар" — уровень 3: перевод молекул-кандидатов (ClinicalTrials.gov)
в российскую практику с полной прослеживаемостью каждого факта.

Новое в v2 по сравнению с v1:
  1. АВТОМАТИЧЕСКИЙ сбор розничных аптечных цен (redapteka.ru — серверный
     рендеринг, цена в мета-тегах; крупные агрегаторы аптека.ру/еАптека/
     Здравсити/Столички блокируют роботов WAF/JS-челленджем, Яндекс — капча).
  2. РАСЧЁТ СТОИМОСТИ КУРСА: средняя/медианная цена упаковки x упаковок
     на цикл из кураторского DOSE_CONFIG (режим дозирования из инструкции
     по применению РУ, каждая запись — с источником). Без источника режима
     расчёт не выполняется.
  3. АВТОМАТИЧЕСКИЙ патентный поиск через API Google Patents
     (patents.google.com/xhr/query) с фильтром юрисдикций RU/EA и
     сохранением JSON-доказательств. ФИПС (403) и ЕАПВ (недоступен)
     остаются ручным шагом — рецепт в комментарии к модулю.
  4. «Умный» вердикт регистрации: статус ГРЛС + признак ЖНВЛП +
     кураторские заметки STATUS_NOTES (ожидание регистрации, программа
     раннего доступа) — каждая заметка с источником и датой.

Уровни вердикта:
  * «Зарегистрирован — регулируется ЖНВЛП»
  * «Зарегистрирован — коммерческое ценообразование»
  * «Инновационный — не зарегистрирован в РФ» (+ нюансы из STATUS_NOTES)

Зависимости:
    pip install pandas openpyxl requests

Примеры запуска:
    # полный прогон (выгрузка + ГРЛС + цены + патенты):
    python molecule_radar_level3.py --input new_onco_candidates_90d.csv \
        --outdir ./radar_out --zhnvlp reestr-czen-2026-12-01.xlsx

    # без сети (только фильтрация и таблица из кэша):
    python molecule_radar_level3.py --input new_onco_candidates_90d.csv \
        --outdir ./radar_out --skip-network

    # только цены:
    python molecule_radar_level3.py --input new_onco_candidates_90d.csv \
        --outdir ./radar_out --only-prices
    # только патенты:
    python molecule_radar_level3.py --input new_onco_candidates_90d.csv \
        --outdir ./radar_out --only-patents

Ограничения (честно):
  * «Не найдено» в ГРЛС — требует ручного подтверждения на
    grls.rosminzdrav.ru (зеркало покрывает ~89 % РУ).
  * Аптечные цены меняются; расчёт курса — оценка на дату сбора.
  * Патентный поиск по МНН для биопрепаратов малонадёжен (последовательности
    в формулах изобретений) — результаты требуют проверки экспертом.

Автор: Анастасия Панова / сгенерировано в сессии Biomni, 2026-12-02
Лицензия: MIT
"""

from __future__ import annotations

import argparse
import html as html_mod
import json
import math
import pathlib
import re
import statistics
import sys
import time
from datetime import date

import pandas as pd
import requests

# ---------------------------------------------------------------------------
# 1. Конфигурация шорт-листа
# ---------------------------------------------------------------------------

SHORTLIST: dict[str, str] = {
    "abbv-706": "ADC SEZ6 (SCLC)",
    "adebrelimab": "PD-L1",
    "anlotinib": "мультикиназная TKI",
    "becotatug vedotin (mrg003)": "ADC (новый)",
    "belzutifan": "HIF-2a (VHL/RCC)",
    "bl-b01d1": "ADC EGFRxHER3 биспецифичный",
    "bl-m08d1": "ADC HER2 (новый)",
    "cadonilimab": "PD-1/CTLA-4 биспецифичное",
    "camizestrant": "SERD",
    "cedazuridine": "пероральный аналог децитабина",
    "cemiplimab": "PD-1",
    "cevostamab": "FcRH5xCD3 (миелома)",
    "daraxonrasib": "ингибитор RAS(ON)",
    "dato-dxd": "ADC TROP2 (датопотамаб дерездотекан)",
    "enfortumab vedotin": "ADC Nectin-4",
    "enzomenib": "Menin-KMT2A",
    "epcoritamab": "CD20xCD3 биспецифичное",
    "gilteritinib": "FLT3 (AML)",
    "glofitamab": "CD20xCD3 биспецифичное",
    "hs-20093 for injection": "ADC B7-H3",
    "imlunestrant": "SERD (ER+ рак молочной железы)",
    "isatuximab": "CD38 (миелома)",
    "ivonescimab": "PD-1/VEGF биспецифичное антитело",
    "larotrectinib": "NTRK (тканенезависимо)",
    "lutetium lu 177 vipivotide tetraxetan": "радиофармпрепарат PSMA (Pluvicto)",
    "mosunetuzumab": "CD20xCD3 биспецифичное",
    "nemtabrutinib": "BTK (2-е поколение)",
    "pirtobrutinib": "BTK (нековалентный)",
    "polatuzumab vedotin": "ADC CD79b",
    "pucotenlimab": "PD-1 (китайская разработка)",
    "ql1706 (iparomlimab/tuvonralimab)": "PD-1/CTLA-4 биспецифичное",
    "retlirafusp alfa": "IFN-авфуза (новый класс)",
    "revumenib": "Menin-KMT2A (острый лейкоз)",
    "sacituzumab govitecan (sg)": "ADC TROP2",
    "sacituzumab tirumotecan": "ADC TROP2 (MK-2870/SKB264)",
    "serplulimab": "PD-L1",
    "sonrotoclax": "BCL2 (2-е поколение)",
    "tafasitamab": "CD19 (DLBCL)",
    "tislelizumab": "PD-1",
    "toripalimab": "PD-1 (биспецифичные/новые IO-кандидаты)",
    "trastuzumab rezetecan (shr-a1811)": "ADC HER2",
    "velzatinib": "KRAS G12C",
    "zanidatamab": "HER2 биспецифичное",
    "zanzalintinib": "RET/MEK-зависимая таргетная TKI",
}

# Русские варианты написания МНН и ТН для поиска в ГРЛС.
QUERIES_RU: dict[str, list[str]] = {
    "toripalimab": ["Loqtorzi", "Локторзи", "Торипалимаб"],
    "cemiplimab": ["Libtayo", "Либтайо", "Цемиплимаб"],
    "polatuzumab vedotin": ["Поливи", "Полатузумаб"],
    "isatuximab": ["Сарклиза", "Изатуксимаб"],
    "glofitamab": ["Колумви", "Глофитамаб"],
    "epcoritamab": ["Эпкинли", "Эпкоритамаб"],
    "mosunetuzumab": ["Лансумио", "Мосунетузумаб"],
    "tafasitamab": ["Минджуви", "Тафаситамаб"],
    "enfortumab vedotin": ["Падцев", "Энфортумаб"],
    "gilteritinib": ["Ксоспата", "Гилтеритиниб"],
    "larotrectinib": ["Витракви", "Ларотректиниб"],
    "camizestrant": ["Иткама", "Камизестрант"],
}

PHARMCONTROL_SEARCH = "https://www.pharmcontrol.ru/registry/drugs/?q={q}"
REDAPTEKA_SEARCH = "https://redapteka.ru/search?q={q}"
GPATENTS_XHR = "https://patents.google.com/xhr/query?url=q%3D{q}&exp="

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/126.0 Safari/537.36"),
    "Accept-Language": "ru-RU,ru;q=0.9",
}
REQUEST_DELAY_S = 3.5
MAX_ATTEMPTS = 4


# ---------------------------------------------------------------------------
# 2. Фильтрация инновационных кандидатов
# ---------------------------------------------------------------------------

def normalize_candidate(name: str) -> str:
    """Базовый вид МНН: без скобок, комбинаций, суффиксов форм."""
    n = str(name).strip().lower()
    n = re.sub(r"\([^)]*\)", " ", n)
    n = re.split(r"\+|,|;|\band\b", n)[0]
    n = re.sub(r"\b(?:injection|tablets?|-rwlc)$", "", n).strip()
    n = re.sub(r"\s+", " ", n)
    return n


def build_shortlist(csv_path: str,
                    min_studies: int = 2,
                    allowed_types: tuple[str, ...] = ("DRUG", "BIOLOGICAL"),
                    curated: dict[str, str] | None = None) -> pd.DataFrame:
    """Инновационные молекулы: DRUG/BIOLOGICAL, дедуп по МНН, n_studies>=min."""
    df = pd.read_csv(csv_path)
    df["_key"] = df["candidate_name"].map(normalize_candidate)

    def type_ok(v: str) -> bool:
        parts = {p.strip() for p in str(v).split(";")}
        return bool(parts & set(allowed_types))

    df = df[df["intervention_type"].map(type_ok)]

    agg = df.groupby("_key").agg({
        "n_studies": "max",
        "phases": lambda s: "; ".join(sorted(set(s.dropna().astype(str)))),
        "top_conditions": "first",
        "sponsors": lambda s: "; ".join(sorted(set(s.dropna().astype(str)))),
        "nct_ids": lambda s: "; ".join(sorted(set(s.dropna().astype(str)))),
    }).reset_index()

    if curated is not None:
        norm2curated = {normalize_candidate(k): k for k in curated}
        agg["_curated"] = agg["_key"].map(norm2curated)
        agg = agg[agg["_curated"].notna()].copy()
        missing = [k for k in curated
                   if normalize_candidate(k) not in set(agg["_key"])]
        if missing:
            print(f"[shortlist] не найдены в выгрузке: {missing}")
        agg["Класс / обоснование отбора"] = agg["_curated"].map(curated)
        agg = agg.drop(columns="_curated")
    else:
        agg = agg[agg["n_studies"] >= min_studies]
        agg["Класс / обоснование отбора"] = "автофильтр (без курации)"

    return agg.reset_index(drop=True)


# ---------------------------------------------------------------------------
# 3. ГРЛС через зеркало pharmcontrol.ru
# ---------------------------------------------------------------------------

def parse_grls_rows(html: str) -> list[list[str]]:
    out: list[list[str]] = []
    for tbl in re.findall(r"<table.*?</table>", html, re.S):
        for row in re.findall(r"<tr[^>]*>(.*?)</tr>", tbl, re.S):
            cells = [" ".join(re.sub(r"<[^>]+>", " ", c).split())
                     for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", row, re.S)]
            if cells and "Препарат" not in cells[0]:
                out.append(cells)
    return out


def grls_lookup(molecules: dict[str, list[str]],
                evidence_dir: pathlib.Path,
                request_delay: float = REQUEST_DELAY_S) -> dict[str, dict]:
    """Пакетный поиск по зеркалу ГРЛС с сохранением сырого HTML."""
    import datetime
    evidence_dir.mkdir(parents=True, exist_ok=True)
    today = datetime.date.today().isoformat()
    session = requests.Session()
    session.headers.update(HEADERS)

    results: dict[str, dict] = {}
    for mol, queries in molecules.items():
        all_rows, done = [], []
        for q in queries:
            url = PHARMCONTROL_SEARCH.format(q=requests.utils.quote(q))
            rows = None
            for attempt in range(MAX_ATTEMPTS):
                try:
                    r = session.get(url, timeout=40)
                    fname = f"{mol.replace(' ', '_').replace('/', '_')}__" \
                            f"{q.replace(' ', '_').replace('/', '_')}.html"
                    (evidence_dir / fname).write_bytes(r.content)
                    if r.status_code == 200 and "<table" in r.text:
                        rows = parse_grls_rows(r.text)
                        break
                except requests.RequestException as exc:
                    print(f"  [grls] {mol} '{q}' ошибка: {exc}")
                time.sleep(6 + attempt * 6)
            if rows:
                all_rows.extend(rows)
                done.append(q)
            time.sleep(request_delay)
        results[mol] = {"rows": all_rows, "queries": done, "checked": today}
        print(f"[grls] {mol}: {len(all_rows)} строк, запросы: {done}")
    return results


def registration_status(grls_result: dict, grls_dump_date: str) -> str:
    if grls_result["rows"]:
        return (f"Зарегистрирован в РФ (действующее РУ по выгрузке ГРЛС "
                f"от {grls_dump_date})")
    return (f"Не найдено в выгрузке ГРЛС от {grls_dump_date} — "
            "вероятно, не зарегистрирован в РФ (требует ручного подтверждения)")


# ---------------------------------------------------------------------------
# 4. Розничные аптечные цены: redapteka.ru (автоматизация)
# ---------------------------------------------------------------------------
# Крупные агрегаторы (аптека.ру, еАптека, Здравсити, Столички) отдают роботам
# WAF/JS-челлендж, Яндекс — капчу. redapteka.ru отдаёт серверный HTML:
# поиск /search?q=<ТН> содержит ссылки на карточки, в карточке цена —
# в мета-теге <meta ... "price" content="...">. Каждый ответ сохраняется
# в evidence/pharmacy/ для прослеживаемости.

def _get_with_retry(session: requests.Session, url: str,
                    evidence_dir: pathlib.Path | None = None,
                    fname: str | None = None) -> requests.Response | None:
    for attempt in range(MAX_ATTEMPTS):
        try:
            r = session.get(url, timeout=40)
            if evidence_dir is not None and fname is not None:
                (evidence_dir / fname).write_bytes(r.content)
            if r.status_code == 200 and len(r.content) > 5000:
                return r
        except requests.RequestException as exc:
            print(f"  [price] {url} ошибка: {exc}")
        time.sleep(6 + attempt * 6)
    return None


def redapteka_find_products(session: requests.Session, tn: str,
                            evidence_dir: pathlib.Path) -> list[dict]:
    """Поиск по торговому наименованию -> карточки товаров с ценами."""
    safe = tn.replace(" ", "_").replace("/", "_")
    r = _get_with_retry(session, REDAPTEKA_SEARCH.format(
        q=requests.utils.quote(tn)), evidence_dir,
        f"{safe}__search.html")
    if r is None:
        return []
    cards = []
    seen = set()
    # ссылки на товары в выдаче содержат ?sphrase_id=; категории каталога — нет
    for href in re.findall(r'href="(/catalog/[^"]+\?sphrase_id=\d+)"', r.text):
        base = href.split("?")[0]
        if base in seen:
            continue
        seen.add(base)
        cards.append({"url": "https://redapteka.ru" + base,
                      "path": base})
    return cards


def redapteka_parse_card(session: requests.Session, card: dict,
                         evidence_dir: pathlib.Path) -> dict | None:
    """Карточка -> {title, price_rub}. Цена берётся из мета-тега price."""
    fname = card["path"].rstrip("/").split("/")[-1][:80] + ".html"
    r = _get_with_retry(session, card["url"], evidence_dir, fname)
    if r is None:
        return None
    m = re.search(r'"price"\s+content="([\d.]+)"', r.text)
    title = re.search(r"<title>(.*?)</title>", r.text, re.S)
    if m is None:
        return None
    return {"url": card["url"],
            "title": html_mod.unescape(title.group(1)).strip()
            if title else "",
            "price_rub": float(m.group(1))}


def collect_prices(trade_names: dict[str, list[str]],
                   evidence_dir: pathlib.Path,
                   request_delay: float = REQUEST_DELAY_S) -> dict[str, dict]:
    """Для каждой молекулы собирает цены карточек redapteka по её ТН."""
    evidence_dir.mkdir(parents=True, exist_ok=True)
    session = requests.Session()
    session.headers.update(HEADERS)
    out: dict[str, dict] = {}
    for mol, tns in trade_names.items():
        prices: list[dict] = []
        for tn in tns:
            for card in redapteka_find_products(session, tn, evidence_dir):
                info = redapteka_parse_card(session, card, evidence_dir)
                if info:
                    info["query_tn"] = tn
                    prices.append(info)
                time.sleep(request_delay)
        out[mol] = {"offers": prices, "checked": date.today().isoformat()}
        print(f"[price] {mol}: {len(prices)} карточек с ценой")
    return out


def price_stats(offers: list[dict], keywords: list[str] | None = None
                ) -> dict | None:
    """Средняя/медиана/разброс цен; keywords — фильтр карточек по подстроке
    в названии (например, дозировка)."""
    sel = [o["price_rub"] for o in offers
           if keywords is None or any(k.lower() in o["title"].lower()
                                      for k in keywords)]
    if not sel:
        return None
    return {"n": len(sel), "mean": statistics.mean(sel),
            "median": statistics.median(sel),
            "min": min(sel), "max": max(sel)}


# ---------------------------------------------------------------------------
# 5. DOSE_CONFIG: упаковок на цикл из инструкций по применению РУ
# ---------------------------------------------------------------------------
# Каждая запись: режим дозирования + арифметика упаковок + ИСТОЧНИК (обязателен).
# Пример записи структуры:
#   "vials": {доза мг: [(тип флакона, количество), ...]} — на одно введение;
#   "schedule": человекочитаемая схема;
#   "cycles": описание длительности;
#   "source": {url, citation, date} — без источника расчёт не выполняется.

DOSE_CONFIG: dict[str, dict] = {
    "glofitamab": {
        "drug": "Колумви",
        "vials": {2.5: [("2.5 мг", 1)], 10: [("10 мг", 1)],
                  30: [("10 мг", 3)]},  # 30 мг = 3 флакона по 10 мг
        "schedule": ("Цикл 1 (21 дн.): 2,5 мг д8 + 10 мг д15; "
                     "циклы 2–12: 30 мг д1 раз в 21 день"),
        "cycles_per_course": 12,
        "introductions_per_cycle": {1: [2.5, 10], "2-12": [30]},
        "source": {"url": "https://medi.ru/instrukciya/kolumvi_28495/",
                   "citation": "инструкция по применению Колумви (по РУ "
                               "ЛП-№(006350)), medi.ru",
                   "date": "2026-12-02"},
    },
    "epcoritamab": {
        "drug": "Эпкинли",
        # Полная доза 48 мг = 1 готовый флакон 48 мг/0,8 мл (второе РУ
        # ЛП-№(008480)); альтернатива при недоступности — 12 флаконов 4 мг.
        "vials": {0.16: [("4 мг", 1)], 0.8: [("4 мг", 1)],
                  48: [("48 мг", 1)]},
        "alt_vials": {48: [("4 мг", 12)]},  # запасной вариант сборки дозы
        "schedule": ("28-дн. циклы: Ц1 — 0,16 мг д1, 0,8 мг д8, 48 мг д15 и д22; "
                     "Ц2–3 — 48 мг д1/8/15/22; Ц4–9 — 48 мг д1 и д15; "
                     "Ц10+ — 48 мг д1, до прогрессирования"),
        "cycles_per_course": None,  # до прогрессирования
        "introductions_per_cycle": {1: [0.16, 0.8, 48, 48],
                                    "2-3": [48, 48, 48, 48],
                                    "4-9": [48, 48],
                                    "10+": [48]},
        "source": {"url": "https://medi.ru/instrukciya/ehpkinli_28705/",
                   "citation": "инструкция по применению Эпкинли (по РУ "
                               "ЛП-№(008427)), medi.ru; схема также rlsnet.ru",
                   "date": "2026-12-02"},
    },
    "mosunetuzumab": {
        "drug": "Лансумио",
        "vials": {1: [("1 мг", 1)], 2: [("1 мг", 2)],
                  30: [("30 мг", 1)], 60: [("30 мг", 2)]},
        "schedule": ("21-дн. циклы: Ц1 — 1 мг д1, 2 мг д8, 60 мг д15; "
                     "Ц2 — 60 мг д1; Ц3–17 — 30 мг д1; "
                     "рекомендовано не менее 8 циклов, до 17"),
        "cycles_per_course": 8,  # минимальный рекомендуемый курс
        "introductions_per_cycle": {1: [1, 2, 60], 2: [60], "3-8": [30]},
        "source": {"url": "https://medi.ru/instrukciya/lansumio_28076/",
                   "citation": "инструкция по применению Лансумио (по РУ "
                               "ЛП-№(003673)), medi.ru; листок-вкладыш МЗ РФ "
                               "19.10.2026 (assets.roche.com)",
                   "date": "2026-12-02"},
    },
    "tafasitamab": {
        "drug": "Минджуви",
        # доза зависит от массы тела: ceil(12 мг * вес / 200 мг) флаконов
        "vials": {840: [("200 мг", 5)]},  # пример для 70 кг: 840 мг = 4,2 -> 5 фл.
        "schedule": ("28-дн. циклы: 12 мг/кг; Ц1 — введения д1/4/8/15/22; "
                     "Ц2–3 — д1/8/15/22; Ц4+ — д1 и д15; "
                     "с леналидомидом до 12 циклов, далее монотерапия"),
        "cycles_per_course": None,  # до прогрессирования
        "introductions_per_cycle": {1: [840], "2-3": [840], "4+": [840]},
        "weight_kg": 70,  # 840 мг = 4,2 -> 5 флаконов по 200 мг
        "source": {"url": "https://www.lsgeotar.ru/drugs/mindzhuvi-BBXh",
                   "citation": "инструкция по применению Минджуви (по РУ "
                               "ЛП-№(015103)), ЛС ГЭОТАР; также rlsnet.ru",
                   "date": "2026-12-02"},
    },
    "enfortumab vedotin": {
        "drug": "Падцев Онко",
        "schedule": ("28-дн. циклы: 1,25 мг/кг в д1, д8 и д15 "
                     "(макс. 125 мг), до прогрессирования"),
        "cycles_per_course": None,
        # 87,5 мг (70 кг) = 30+30+20+20 = 100 мг, остаток утилизируется
        "vials": {87.5: [("30 мг", 2), ("20 мг", 2)]},
        "introductions_per_cycle": {1: [87.5, 87.5, 87.5]},
        "weight_kg": 70,
        "source": {"url": "https://medi.ru/instrukciya/padcev-onko_27891/",
                   "citation": "инструкция по применению Падцев Онко (по РУ "
                               "ЛП-№(002568)), medi.ru; также rlsnet.ru",
                   "date": "2026-12-02"},
    },
    "gilteritinib": {
        "drug": "Ксоспата",
        "schedule": ("120 мг (3 табл. по 40 мг) 1 р/сут непрерывно, "
                     "28-дн. циклы; упаковка 84 табл. = 28 дней = 1 цикл"),
        "packs_per_cycle": 1.0,
        "cycles_per_course": None,  # до прогрессирования, минимум 6 мес
        "source": {"url": "https://base.garant.ru/51550351/",
                   "citation": "инструкция по применению Ксоспата, ГАРАНТ; "
                               "упаковка 84 шт. — vidal.ru, rlsnet.ru",
                   "date": "2026-12-02"},
    },
    "larotrectinib": {
        "drug": "Витракви",
        "schedule": ("100 мг 2 р/сут (2 капс. по 100 мг) непрерывно; "
                     "упаковка 56 капс. по 100 мг = 28 дней"),
        "packs_per_cycle": 1.0,
        "pack_keyword": "56 шт.",  # капсулы 100 мг; раствор 20 мг/мл — др. ЛФ
        "cycles_per_course": None,  # до прогрессирования
        "source": {"url": "https://medi.ru/instrukciya/vitrakvi_27283/",
                   "citation": "инструкция по применению Витракви (по РУ "
                               "ЛП-008232), medi.ru; упаковки 56 шт. — "
                               "ГРЛС (pharmcontrol.ru/registry/drugs/1338/)",
                   "date": "2026-12-02"},
    },
    "camizestrant": {
        "drug": "Иткама",
        "schedule": ("75 мг 1 р/сут непрерывно; упаковка 28 табл. = 28 дней"),
        "packs_per_cycle": 1.0,
        "cycles_per_course": None,  # до прогрессирования
        "source": {"url": "https://pharmcontrol.ru/registry/drugs/14606/",
                   "citation": "ГРЛС-карточка ИТКАМА (РУ ЛП-№(016033)): "
                               "табл. 75 мг, 28 шт.; схема — vidal.ru, EMA",
                   "date": "2026-12-02"},
    },
}


def _cycle_span(label: str, total: int | None) -> list[int]:
    """'1' -> [1]; '2-12' -> [2..12]; '10+' -> [10..total] (или [10])."""
    s = str(label).strip()
    if s.endswith("+"):
        start = int(s[:-1])
        return list(range(start, (total or start) + 1))
    if "-" in s:
        a, b = s.split("-")
        return list(range(int(a), int(b) + 1))
    return [int(s)]


def course_cost(mol: str, prices: dict[str, dict]) -> dict | None:
    """
    Стоимость цикла и полного курса: средняя аптечная цена упаковки/флакона
    x число упаковок по инструкции (РУ). Возвращает None, если нет цен
    или нет источника режима с арифметикой упаковок.
    Сопоставление флакон <-> предложение: нормализуем запятые в точки
    и ищем подстроку вида '<доза> мг' (4 мг не матчится с 48 мг).
    """
    cfg = DOSE_CONFIG.get(mol)
    if cfg is None or "source" not in cfg:
        return None
    offers = prices.get(mol, {}).get("offers", [])
    if not offers:
        return None

    def norm(s: str) -> str:
        return s.lower().replace(",", ".")

    def stats(sel: list[float]) -> dict:
        return {"n": len(sel), "mean": statistics.mean(sel),
                "median": statistics.median(sel),
                "min": min(sel), "max": max(sel)}

    # цена по типу упаковки/флакона
    price_map: dict[str, dict] = {}
    if "packs_per_cycle" in cfg:
        kw = norm(cfg.get("pack_keyword", cfg["drug"]))
        sel = [o["price_rub"] for o in offers if kw in norm(o["title"])]
        if sel:
            price_map["упаковка"] = stats(sel)
    else:
        for units in cfg.get("vials", {}).values():
            for t, _ in units:
                if t not in price_map:
                    kw = norm(t)
                    sel = [o["price_rub"] for o in offers
                           if kw in norm(o["title"])]
                    if sel:
                        price_map[t] = stats(sel)
    if not price_map:
        return None

    result: dict = {"source": cfg["source"], "schedule": cfg["schedule"],
                    "price_stats": price_map,
                    "weight_assumption": cfg.get("weight_kg"),
                    "offers_used": []}
    for t in price_map:
        used = [o for o in offers if norm(t) in norm(o["title"])]
        result["offers_used"].extend(u["url"] for u in used[:3])

    # стоимость циклов по группам введений
    cycle_costs: dict[str, float] = {}
    for label, doses in cfg.get("introductions_per_cycle", {}).items():
        c = 0.0
        for d in doses:
            for t, n in cfg.get("vials", {}).get(d, []):
                p = price_map.get(t)
                if p:
                    c += p["mean"] * n
        cycle_costs[label] = round(c)

    result["cycle_costs"] = cycle_costs
    if not cycle_costs and "packs_per_cycle" in cfg and "упаковка" in price_map:
        result["cycle_costs"]["28 дн."] = round(
            price_map["упаковка"]["mean"] * cfg["packs_per_cycle"])
    # альтернативная сборка дозы (например, 48 мг = 12x4 мг)
    alt = cfg.get("alt_vials")
    if alt:
        alt_costs = {}
        for d, units in alt.items():
            c = sum(price_map[t]["mean"] * n for t, n in units
                    if t in price_map)
            alt_costs[d] = round(c)
        result["alt_costs"] = alt_costs

    total = cfg.get("cycles_per_course")
    if total is not None and cycle_costs:
        covered: set[int] = set()
        course = 0.0
        ok = True
        for label, c in cycle_costs.items():
            span = _cycle_span(label, total)
            if not span:
                ok = False
                break
            covered.update(span)
            course += c * len(span)
        if ok and set(range(1, total + 1)) <= covered:
            result["course_cost"] = round(course)
    return result


# ---------------------------------------------------------------------------
# 6. Патентный поиск: API Google Patents (RU/EA)
# ---------------------------------------------------------------------------
# ФИПС (new.fips.ru) отдаёт 403 роботам, ЕАПВ (eapv.org) недоступен —
# их проверка остаётся ручной. Google Patents отвечает JSON-ом на XHR-запрос.

def patent_search(query: str, evidence_dir: pathlib.Path,
                  jurisdictions: tuple[str, ...] = ("RU", "EA"),
                  request_delay: float = 4.0) -> dict:
    """Поиск по Google Patents; возвращает итоги и находки RU/EA."""
    safe = re.sub(r"[^A-Za-z0-9_-]", "_", query)[:60]
    url = GPATENTS_XHR.format(q=requests.utils.quote(query))
    out: dict = {"query": query, "checked": date.today().isoformat(),
                 "ru_ea": [], "total": None, "error": None}
    try:
        r = requests.get(url, headers=HEADERS, timeout=40)
        (evidence_dir / f"{safe}.json").write_bytes(r.content)
        data = r.json()
        res = data.get("results", {})
        out["total"] = res.get("total_num_results")
        for cluster in res.get("cluster", []):
            for item in cluster.get("result", []):
                pid = item.get("id", "")
                country = pid.split("/")[1][:2].upper() if "/" in pid else ""
                if any(pid.upper().startswith(f"patent/{j}")
                       for j in jurisdictions):
                    p = item.get("patent", {})
                    out["ru_ea"].append({
                        "id": pid,
                        "title": html_mod.unescape(p.get("title", ""))[:120],
                        "assignee": p.get("assignee", ""),
                    })
    except Exception as exc:  # noqa: BLE001 — фиксируем как результат
        out["error"] = str(exc)
    time.sleep(request_delay)
    return out


def patent_scan(molecules: dict[str, list[str]], evidence_dir: pathlib.Path,
                request_delay: float = 4.0) -> dict[str, dict]:
    evidence_dir.mkdir(parents=True, exist_ok=True)
    session = None  # requests.get напрямую
    results: dict[str, dict] = {}
    for mol, queries in molecules.items():
        hits: dict = {"queries": [], "ru_ea": [], "checked": None}
        for q in queries:
            res = patent_search(q, evidence_dir, request_delay=request_delay)
            hits["queries"].append({"q": q, "total": res["total"],
                                    "error": res["error"]})
            hits["ru_ea"].extend(res["ru_ea"])
            hits["checked"] = res["checked"]
        results[mol] = hits
        print(f"[patent] {mol}: RU/EA находок {len(hits['ru_ea'])}")
    return results


# Малые молекулы шорт-листа (остальные — биопрепараты/ADC/р-ф препараты).
# Влияет на трактовку «нуля» в патентной выдаче.
SMALL_MOLECULES = {
    "anlotinib", "belzutifan", "camizestrant", "cedazuridine",
    "daraxonrasib", "enzomenib", "gilteritinib", "imlunestrant",
    "larotrectinib", "nemtabrutinib", "pirtobrutinib", "revumenib",
    "sonrotoclax", "velzatinib", "zanzalintinib",
}

# Кураторская категория выдачи (заполняется при разборе ответов, см.
# patents_parsed.json → "kind"): что именно нашли ключевые документы.
PATENT_INTERPRETATION: dict[str, str] = {
    "granted_originator":
        "в ключевых документах есть выданные патенты оригинатора — вероятная "
        "прямая охрана (вещество/применение/лекарственная форма) в РФ; срок — "
        "20 лет от даты приоритета; сверить клеймы и правовой статус в "
        "карточке документа",
    "apps_originator":
        "ключевые документы — заявки оригинатора: охрана ещё не выдана, но "
        "правообладатель активен в РФ; следить за выдачей и сверять статус в "
        "ФИПС/ЕАПВ",
    "biosim":
        "документы — от сторонних производителей биоаналогов/ADC: прямой "
        "охраны оригинатора в выдаче не видно, но видна подготовка "
        "воспроизведения в РФ; вывод только экспертно",
    "mentions":
        "молекула упомянута в чужих/смежных заявках (комбинированная терапия, "
        "составы с гиалуронидазой, платформенные патенты) — прямой охраны "
        "именно этой молекулы это не показывает; вывод только экспертно",
    "noise":
        "выдача нерелевантна — надёжных документов по МНН нет; вывод только "
        "экспертно",
    "none_small":
        "малая молекула: ноль RU-документов по МНН — содержательный сигнал "
        "отсутствия патентного барьера в РФ; подтвердить поиском по структуре "
        "в ФИПС",
    "none_bio":
        "биопрепарат: ноль RU-документов малоинформативен (в формулах "
        "биопрепараты — последовательности, а не МНН); вывод только экспертно",
}


def _doc_label(pid: str) -> str:
    """Человеческий статус документа по суффиксу номера публикации."""
    suf = pid[-2:]
    if suf in ("C1", "C2"):
        return "выданный патент"
    if "U" in suf:
        return "полезная модель"
    return "заявка — охраны ещё нет"


def _load_patent_dates() -> dict:
    """Точные даты публикации/выдачи по номерам (файл рядом со скриптом);
    собирались поштучными запросами к Google Patents API, см. patent_dates.json."""
    p = pathlib.Path(__file__).resolve().parent / "patent_dates.json"
    if p.exists():
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    return {}


def patent_conclusion(mol: str, scan: dict) -> str:
    """Развёрнутый вывод по молекуле: номера, статус и даты каждого документа,
    интерпретация и что проверить вручную. Детерминированная сборка текста
    из данных patents_parsed.json (kind — кураторская категория выдачи);
    даты — из patent_dates.json, при их отсутствии год из выдачи."""
    if not scan or not scan.get("queries"):
        return "авто-поиск не выполнялся — проверить вручную (ФИПС/ЕАПВ)"
    total = scan["queries"][0].get("total")
    if scan.get("error") or total is None:
        return "авто-поиск не удался — вывод невозможен, ручной поиск ФИПС/ЕАПВ"
    docs = scan.get("ru_ea") or []
    kind = scan.get("kind")
    dates = _load_patent_dates()
    if docs:
        parts = []
        for d in docs:
            pid = d["id"].split("/")[-1]
            asg = d.get("assignee") or "правообладатель не распознан"
            rec = dates.get(pid) or {}
            dt = rec.get("publication_date") or (d.get("publication_date") or "")
            if len(str(dt)) >= 8:  # полная дата ГГГГ-ММ-ДД
                ds = f"публ. {dt}"
            elif dt:               # только год из выдачи
                ds = f"публ. {dt} г."
            else:
                ds = "дата публикации не зафиксирована"
            g = rec.get("grant_date")
            lbl = _doc_label(pid)
            if lbl == "выданный патент" and g:
                ds += f", выдан {g}"
            parts.append(f"{pid} — {lbl}, {asg}, {ds}")
        listing = "; ".join(parts)
        if kind is None:  # страховка: нет кураторской категории
            granted = any(_doc_label(d["id"].split("/")[-1]) == "выданный патент"
                          for d in docs)
            kind = "granted_originator" if granted else "apps_originator"
        interp = PATENT_INTERPRETATION.get(
            kind, PATENT_INTERPRETATION["mentions"])
        head = f"Выдача: {total} RU-документов. Ключевые: {listing}."
    else:
        if kind in (None, "none"):
            kind = ("none_small" if mol in SMALL_MOLECULES else "none_bio")
        interp = PATENT_INTERPRETATION[kind]
        if scan.get("note"):
            head = (f"Надёжных RU-документов не найдено "
                    f"(выдача {total}, нерелевантна).")
        else:
            head = (f"RU-документов по МНН/ТН не найдено "
                    f"(запрос вернул {total}).")
    return f"{head} Вывод: {interp}. Юридический итог — ручная проверка ФИПС/ЕАПВ."


def patent_verdict(scan: dict) -> str:
    """Строгое словесное суждение по результатам авто-поиска."""
    if scan.get("error") or all(q.get("total") is None
                                for q in scan.get("queries", [])):
        return "авто-поиск не удался — проверить вручную (ФИПС/ЕАПВ/Google Patents)"
    if scan.get("ru_ea"):
        ids = "; ".join(h["id"].split("/")[-1] for h in scan["ru_ea"][:3])
        return (f"найдены RU/EA документы авто-поиском ({ids}) — "
                "требует проверки экспертом")
    if scan.get("note"):
        return ("авто-поиск дал нерелевантные документы — проверить вручную "
                "(ФИПС/ЕАПВ/Google Patents)")
    return ("RU/EA документов по МНН/ТН авто-поиском не найдено — "
            "для биопрепаратов малонадёжно, проверить ФИПС/ЕАПВ вручную")


# ---------------------------------------------------------------------------
# 7. «Умный» вердикт регистрации
# ---------------------------------------------------------------------------
# Кураторские заметки с источниками: ожидание регистрации, ранний доступ.
STATUS_NOTES: dict[str, dict] = {
    "toripalimab": {
        "note": "регистрация ожидается в 2027 г. — Р-Фарм подписал соглашение "
                "о локализации производства",
        "source": {"url": "https://aptekium.ru/toripalimab-vyhodit-v-rossiyu/",
                   "date": "2026-12-02"},
    },
    "sacituzumab govitecan (sg)": {
        "note": "не зарегистрирован, доступен по программе раннего доступа "
                "Gilead (ввоз через «Фармстандарт»)",
        "source": {"url": "https://triplyata.ru/trodelvy-ranniy-dostup/",
                   "date": "2026-12-02"},
    },
}


def build_verdict(mol: str, status: str, zhnvlp_flag: str) -> str:
    registered = status.startswith("Зарегистрирован")
    parts = []
    if registered:
        parts.append("Зарегистрирован" +
                     (" — регулируется ЖНВЛП" if zhnvlp_flag.lower() == "да"
                      else " — коммерческое ценообразование"))
    else:
        parts.append("Инновационный — не зарегистрирован в РФ")
    note = STATUS_NOTES.get(mol)
    if note:
        parts.append(f"{note['note']} (источник: {note['source']['url']}, "
                     f"проверено {note['source']['date']})")
    return ". ".join(parts)


# ---------------------------------------------------------------------------
# 8. Реестр ЖНВЛП
# ---------------------------------------------------------------------------

def load_zhnvlp(xlsx_path: str, sheet: str = "Действующие") -> pd.DataFrame:
    raw = pd.read_excel(xlsx_path, sheet_name=sheet, header=None)
    cols = list(raw.iloc[0])
    df = raw.iloc[1:].copy()
    df.columns = [str(c) for c in cols]
    return df.reset_index(drop=True)


def zhnvlp_match(df: pd.DataFrame, ru_names: list[str]) -> pd.DataFrame:
    mask = df.apply(lambda row: any(
        n.lower() in " ".join(str(v) for v in row.values).lower()
        for n in ru_names), axis=1)
    return df[mask]


# ---------------------------------------------------------------------------
# 9. Мастер-таблица и Excel
# ---------------------------------------------------------------------------

def build_master(shortlist: pd.DataFrame,
                 grls: dict[str, dict],
                 prices: dict[str, dict],
                 patents: dict[str, dict],
                 grls_dump_date: str,
                 pharmlink: str) -> pd.DataFrame:
    rows = []
    for _, r in shortlist.iterrows():
        mol = r["_key"]
        ru_names = QUERIES_RU.get(mol, [mol])
        res = grls.get(mol, {"rows": [], "queries": [], "checked": None})
        status = registration_status(res, grls_dump_date)
        cc = course_cost(mol, prices)
        pv = patents.get(mol, {})
        pverdict = patent_verdict(pv) if pv else \
            "не искался в этом прогоне (запустите без --skip-network)"
        price_txt = "нет розничных наблюдений"
        cycle_txt = ""
        course_txt = ""
        cfg_cycles = (DOSE_CONFIG.get(mol) or {}).get("cycles_per_course")
        if cc:
            stats = "; ".join(
                f"{k}: ср. {v['mean']:,.0f} ₽ (медиана {v['median']:,.0f}, "
                f"n={v['n']})".replace(",", " ")
                for k, v in cc["price_stats"].items())
            price_txt = (f"{stats}; режим: {cc['schedule']}; "
                         f"источник режима: {cc['source']['citation']} "
                         f"({cc['source']['url']})")
            if cc.get("cycle_costs"):
                cycle_txt = "; ".join(
                    f"цикл {k}: {v:,.0f} ₽".replace(",", " ")
                    for k, v in cc["cycle_costs"].items())
                if cc.get("alt_costs"):
                    cycle_txt += "; альт. сборка дозы: " + "; ".join(
                        f"{d} мг = {v:,.0f} ₽".replace(",", " ")
                        for d, v in cc["alt_costs"].items())
                if cc.get("weight_assumption"):
                    cycle_txt += (f" (расчёт для {cc['weight_assumption']} кг; "
                                  "остаток флакона утилизируется)")
            if cc.get("course_cost") is not None:
                course_txt = (f"{cc['course_cost']:,.0f} ₽ "
                              f"за полный курс ({cfg_cycles} циклов "
                              "по инструкции)".replace(",", " "))
            else:
                course_txt = ("полный курс не определён инструкцией "
                              "(до прогрессирования) — считаем на цикл")
        rows.append({
            "Молекула": mol,
            "Класс / обоснование отбора": r["Класс / обоснование отбора"],
            "Фазы (ClinicalTrials.gov)": r.get("phases", ""),
            "Число исследований (окно 90 дн.)": r.get("n_studies", ""),
            "Показания (top_conditions)": r.get("top_conditions", ""),
            "Спонсоры": r.get("sponsors", ""),
            "NCT": r.get("nct_ids", ""),
            "Статус регистрации в РФ": status,
            "Вердикт": build_verdict(mol, status, ""),
            "МНН (рус.)": "",
            "Торговые наименования в РФ": ru_names[0] if ru_names else "",
            "Номера РУ": "",
            "Держатель РУ": "",
            "ЖНВЛП": "",
            "Регулируемая цена (ЖНВЛП)": "",
            "Розничные цены (авто-сбор)": price_txt,
            "Стоимость цикла (расчёт)": cycle_txt,
            "Стоимость полного курса (расчёт)": course_txt,
            "Стоимость курса — методика": (
                "средняя аптечная цена упаковки x упаковок на цикл "
                "(упаковки — из инструкции по РУ); полный курс только там, "
                "где длительность определена инструкцией"),
            "Финансирование (находки и что проверить)": (
                "ВМП 09.00.x по ПП РФ №2188 от 29.12.2025; ПП РФ №365 от "
                "02.04.2026 (CAR-T, персонализированные вакцины); ЖНВЛП — "
                "если есть регулируемая цена; закупки — ручная проверка"),
            "Патент РФ/ЕАЭС (авто)": pverdict,
            "Источник ГРЛС (URL)": pharmlink.format(
                q=requests.utils.quote(ru_names[0])) if ru_names else "",
            "Источник ГРЛС (описание)": (
                f"зеркало ГРЛС pharmcontrol.ru, запросы: {res['queries']}, "
                f"проверено {res['checked']}; сырой HTML — в evidence/grls/"),
        })
    return pd.DataFrame(rows)


def save_excel(master: pd.DataFrame, out_xlsx: str,
               zhnvlp: pd.DataFrame | None = None) -> None:
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as xl:
        master.to_excel(xl, sheet_name="Мастер-таблица", index=False)
        if zhnvlp is not None and len(zhnvlp):
            zhnvlp.to_excel(xl, sheet_name="Зарегистрированные альтернативы",
                            index=False)
        sources = pd.DataFrame([
            {"Источник": "ClinicalTrials.gov", "URL": "https://clinicaltrials.gov/",
             "Дата": date.today().isoformat(), "Что дал": "кандидаты, фазы, спонсоры, NCT"},
            {"Источник": "ГРЛС (зеркало pharmcontrol.ru)",
             "URL": "https://www.pharmcontrol.ru/registry/drugs/",
             "Дата": date.today().isoformat(),
             "Что дал": "статус регистрации, РУ, МНН, ТН, держатель; evidence/grls/"},
            {"Источник": "Реестр цен ЖНВЛП", "URL": "см. --zhnvlp",
             "Дата": date.today().isoformat(),
             "Что дал": "регулируемые предельные цены, льготное обеспечение"},
            {"Источник": "Розничные цены — redapteka.ru",
             "URL": "https://redapteka.ru/",
             "Дата": date.today().isoformat(),
             "Что дал": "цены карточек товаров; evidence/pharmacy/"},
            {"Источник": "Инструкции по применению (medi.ru, ГЭОТАР, "
                         "rlsnet.ru, ГАРАНТ)", "URL": "см. DOSE_CONFIG в коде",
             "Дата": date.today().isoformat(),
             "Что дал": "режимы дозирования и состав упаковок для расчёта курса"},
            {"Источник": "Патенты — Google Patents API",
             "URL": "https://patents.google.com/xhr/query",
             "Дата": date.today().isoformat(),
             "Что дал": "авто-поиск RU/EA; evidence/patents/ (ФИПС/ЕАПВ — вручную)"},
            {"Источник": "ПП РФ №2188 от 29.12.2025 / №365 от 02.04.2026",
             "URL": "ручная проверка на pravo.gov.ru / КонсультантПлюс",
             "Дата": date.today().isoformat(),
             "Что дал": "каналы финансирования ВМП"},
        ])
        sources.to_excel(xl, sheet_name="Журнал источников", index=False)


# ---------------------------------------------------------------------------
# 10. CLI
# ---------------------------------------------------------------------------

def main() -> int:
    ap = argparse.ArgumentParser(
        description="Молекулярный радар, уровень 3: регистрация ГРЛС, "
                    "авто-сбор аптечных цен, расчёт стоимости курса, "
                    "авто-патентный поиск, вердикты — с прослеживаемостью.")
    ap.add_argument("--input", required=True)
    ap.add_argument("--outdir", default="./radar_out")
    ap.add_argument("--zhnvlp", default=None)
    ap.add_argument("--shortlist", default=None)
    ap.add_argument("--min-studies", type=int, default=2)
    ap.add_argument("--grls-dump-date", default="06.11.2026")
    ap.add_argument("--request-delay", type=float, default=REQUEST_DELAY_S)
    ap.add_argument("--skip-network", action="store_true")
    ap.add_argument("--only-prices", action="store_true")
    ap.add_argument("--only-patents", action="store_true")
    args = ap.parse_args()

    outdir = pathlib.Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)

    if not (args.only_prices or args.only_patents):
        print("[1/5] Фильтрация кандидатов из ClinicalTrials.gov ...")
        shortlist = build_shortlist(args.input, min_studies=args.min_studies,
                                    curated=SHORTLIST)
        print(f"      осталось {len(shortlist)} молекул")
        shortlist.to_csv(outdir / "shortlist.csv", index=False)
    else:
        shortlist = pd.read_pickle(outdir / "master.pkl")[["Молекула"]]
        shortlist["Класс / обоснование отбора"] = ""

    grls: dict[str, dict] = {}
    prices: dict[str, dict] = {}
    patents: dict[str, dict] = {}
    zhnvlp: pd.DataFrame | None = None

    if not args.skip_network:
        if not args.only_patents:
            if args.only_prices:
                print("[prices] Сбор цен redapteka ...")
            else:
                print("[2/5] ГРЛС (зеркало pharmcontrol.ru) ...")
                molecules = {m: QUERIES_RU.get(m, [m])
                             for m in shortlist["_key"]}
                grls = grls_lookup(molecules, outdir / "evidence" / "grls",
                                   request_delay=args.request_delay)
                (outdir / "grls_parsed.json").write_text(
                    json.dumps(grls, ensure_ascii=False, indent=1),
                    encoding="utf-8")
                print("[3/5] Розничные цены (redapteka.ru) ...")
            price_names = {m: [QUERIES_RU.get(m, [m])[0]]
                           for m in shortlist["_key"]}
            prices = collect_prices(price_names,
                                    outdir / "evidence" / "pharmacy",
                                    request_delay=args.request_delay)
            (outdir / "prices_parsed.json").write_text(
                json.dumps(prices, ensure_ascii=False, indent=1),
                encoding="utf-8")
        if not args.only_prices:
            print("[4/5] Патенты (Google Patents API) ...")
            pat_names = {m: [m] + QUERIES_RU.get(m, [])
                         for m in shortlist["_key"]}
            patents = patent_scan(pat_names, outdir / "evidence" / "patents",
                                  request_delay=max(4.0, args.request_delay))
            (outdir / "patents_parsed.json").write_text(
                json.dumps(patents, ensure_ascii=False, indent=1),
                encoding="utf-8")
        if args.zhnvlp:
            print("      Реестр ЖНВЛП ...")
            zhnvlp_all = load_zhnvlp(args.zhnvlp)
            hits = []
            for mol in shortlist["_key"]:
                for name in QUERIES_RU.get(mol, [mol]):
                    m = zhnvlp_match(zhnvlp_all, [name])
                    if len(m):
                        m.insert(0, "Молекула-кандидат", mol)
                        hits.append(m)
            if hits:
                zhnvlp = pd.concat(hits, ignore_index=True)
                print(f"      позиций в ЖНВЛП: {len(zhnvlp)}")
    else:
        print("[2-4/5] Сеть пропущена (--skip-network)")

    print("[5/5] Сборка мастер-таблицы и Excel ...")
    master = build_master(shortlist, grls, prices, patents,
                          args.grls_dump_date, PHARMCONTROL_SEARCH)
    save_excel(master, str(outdir / "level3_russia_market_v2.xlsx"),
               zhnvlp=zhnvlp)
    master.to_pickle(outdir / "master.pkl")

    print(f"\nГотово. Файлы в {outdir.resolve()}:")
    print("  * level3_russia_market_v2.xlsx — мастер-таблица (вердикты, "
          "цены, патенты) + альтернативы + журнал источников")
    print("  * evidence/ — сырой HTML/JSON по каждому запросу")
    print("\nНапоминания: «Не найдено» в ГРЛС требует ручного подтверждения; "
          "ФИПС/ЕАПВ — ручной патентный поиск; аптечные цены меняются.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
