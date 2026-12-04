#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Модуль 1 «Радара перспективных молекул»: первичный поиск новых молекул
и биологических препаратов в онкологии за последние N дней.

Источник (версия 1): ClinicalTrials.gov API v2 — единственная из трёх
юрисдикций с открытым документированным API. Япония (jRCT) и Китай (ChiCTR,
CDE) собираются по полуручному протоколу (см. manual_jp_cn_protocol.md):
jRCT запрещает автоматическую выгрузку, ChiCTR/CDE не имеют открытого API.

Принципы (см. методологию раздела «Конкуренты»):
- детерминированный сбор: LLM не используется;
- каждый сырой ответ API сохраняется неизменным в data_raw/<дата>/;
- каждая строка результата несёт источник, даты и способ получения;
- дедупликация по нормализованному названию вмешательства (правила, не ИИ).
"""

import csv
import datetime as dt
import json
import os
import re
import sys
import time
from collections import Counter

import yaml

try:
    import requests
except ImportError:
    sys.exit("Нужен пакет requests: pip install requests")

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)  # radar_repo/
RUN_ROOT = os.path.join(os.path.dirname(ROOT), "radar_run")

with open(os.path.join(HERE, "config.yaml"), encoding="utf-8") as f:
    CFG = yaml.safe_load(f)

RUN_DATE = dt.date.today()
WINDOW_START = RUN_DATE - dt.timedelta(days=int(CFG["run"]["period_days"]))
DATE_RANGE = f"{WINDOW_START.isoformat()}_{RUN_DATE.isoformat()}"

US = CFG["us_registry"]
RAW_DIR = os.path.join(RUN_ROOT, "data_raw", RUN_DATE.isoformat(), "clinicaltrials")
OUT_DIR = os.path.join(RUN_ROOT, "output")
os.makedirs(RAW_DIR, exist_ok=True)
os.makedirs(OUT_DIR, exist_ok=True)

FIELDS = "|".join([
    "NCTId", "BriefTitle", "BriefSummary", "Condition",
    "InterventionName", "InterventionType", "Phase",
    "LeadSponsorName", "OverallStatus", "StartDate", "StudyFirstPostDate",
    "EnrollmentCount", "LocationCountry",
])


def api_get(params: dict) -> dict:
    """GET-запрос к API с повторами; возвращает JSON ответа."""
    for attempt in range(4):
        r = requests.get(US["base_url"], params=params, timeout=60)
        if r.status_code == 200:
            return r.json()
        if r.status_code in (429, 500, 502, 503):
            time.sleep(5 * (attempt + 1))
            continue
        sys.exit(f"API ответил {r.status_code}: {r.text[:300]}")
    sys.exit("API не отвечает после 4 попыток")


def collect_pass(date_field: str, manifest: list) -> dict:
    """Один проход: все исследования, у которых date_field в окне 90 дней."""
    term = " AND ".join([
        "AREA[Phase]({})".format(" OR ".join(US["phases"])),
        "AREA[InterventionType]({})".format(" OR ".join(US["intervention_types"])),
        "AREA[{}]RANGE[{},{}]".format(date_field, WINDOW_START.isoformat(),
                                      RUN_DATE.isoformat()),
    ])
    params = {
        "query.cond": " OR ".join(US["onco_terms"]),
        "query.term": term,
        "fields": FIELDS,
        "pageSize": US["page_size"],
        "countTotal": "true",
    }
    studies, page, token = {}, 1, None
    while True:
        p = dict(params)
        if token:
            p["pageToken"] = token
        data = api_get(p)
        # снимок сырого ответа — без изменений, с датой загрузки
        raw_name = os.path.join(RAW_DIR, f"{date_field}_page{page:03d}.json")
        with open(raw_name, "w", encoding="utf-8") as f:
            json.dump({"retrieved_at": dt.datetime.now().isoformat(),
                       "request_url": r"https://clinicaltrials.gov/api/v2/studies",
                       "params": {k: v for k, v in p.items()},
                       "response": data}, f, ensure_ascii=False, indent=1)
        total = data.get("totalCount")
        for st in data.get("studies", []):
            nct = st.get("protocolSection", {}).get(
                "identificationModule", {}).get("nctId")
            if nct:
                studies[nct] = st
        manifest.append({"pass_date_field": date_field, "page": page,
                         "params": p, "retrieved_at": dt.datetime.now().isoformat(),
                         "n_in_page": len(data.get("studies", [])),
                         "total_count": total, "raw_file": raw_name})
        token = data.get("nextPageToken")
        if not token:
            print(f"[{date_field}] страниц: {page}, всего по API: {total}, "
                  f"получено: {len(studies)}")
            return {"total": total, "studies": studies}
        page += 1


def flat(st: dict) -> dict:
    """Плоские поля из структуры ответа API v2."""
    p = st["protocolSection"]
    ident = p.get("identificationModule", {})
    status = p.get("statusModule", {})
    sponsor = p.get("sponsorCollaboratorsModule", {})
    desc = p.get("descriptionModule", {})
    cond = p.get("conditionsModule", {})
    arms = p.get("armsInterventionsModule", {})
    design = p.get("designModule", {})
    contacts = p.get("contactsLocationsModule", {})
    return {
        "nct_id": ident.get("nctId", ""),
        "brief_title": ident.get("briefTitle", ""),
        "brief_summary": desc.get("briefSummary", ""),
        "conditions": "; ".join(cond.get("conditions", [])),
        "interventions": arms.get("interventions", []),
        "phase": "; ".join(design.get("phases", [])),
        "lead_sponsor": sponsor.get("leadSponsor", {}).get("name", ""),
        "overall_status": status.get("overallStatus", ""),
        "start_date": (status.get("startDateStruct") or {}).get("date", ""),
        "first_post_date": (status.get("studyFirstPostDateStruct") or {}).get("date", ""),
        "enrollment": design.get("enrollmentInfo", {}).get("count", ""),
        "countries": "; ".join((loc.get("locationFacility", {}).get("locationCountry", "") or "")
                               for loc in contacts.get("locations", [])),
    }


_COHORT = re.compile(r"\((?:arm|cohort|part|group|phase|dose|step|sub[- ]?study)[^)]*\)", re.I)
_DOSE = re.compile(r"\b\d+(?:[.,]\d+)?\s*(?:mg|mcg|µg|ug|g)(?:/kg|/m2|m2)?\b", re.I)


def normalize_name(name: str) -> str:
    """Детерминированная нормализация названия вмешательства.
    Правила, не ИИ: регистр, номера когорт/групп, дозировки."""
    n = name.strip().lower()
    n = _COHORT.sub("", n)
    n = _DOSE.sub("", n)
    n = re.sub(r"\s+", " ", n).strip(" ,-/")
    return n


# Не-молекулы, которые не могут быть кандидатами (детерминированный список)
NON_MOLECULES = {"placebo", "saline", "sham", "no intervention", "standard care"}


def main():
    manifest = []
    t0 = time.time()

    pass_post = collect_pass("StudyFirstPostDate", manifest)
    pass_start = collect_pass("StartDate", manifest)

    # объединение проходов: событие радара = попадание в окно хотя бы по одной дате
    all_nct = set(pass_post["studies"]) | set(pass_start["studies"])
    print(f"Объединение: {len(all_nct)} уникальных исследований "
          f"(по первой публикации: {pass_post['total']}, по старту: {pass_start['total']})")

    # ---------- таблица "исследование × вмешательство" ----------
    study_rows = []
    for nct in sorted(all_nct):
        st = (pass_post["studies"].get(nct) or pass_start["studies"].get(nct))
        f = flat(st)
        matched_by = ("FirstPost" if nct in pass_post["studies"] else "") + \
                     ("+" if nct in pass_post["studies"] and nct in pass_start["studies"] else "") + \
                     ("Start" if nct in pass_start["studies"] else "")
        if not f["interventions"]:
            continue  # наблюдательные без препарата не дают кандидата
        for iv in f["interventions"]:
            iv_name = iv.get("name", "") or "[без названия]"
            iv_type = iv.get("type", "")
            if iv_type not in US["intervention_types"]:
                continue
            if normalize_name(iv_name) in NON_MOLECULES:
                continue  # плацебо и не-молекулы кандидатами не являются
            study_rows.append({
                "candidate_normalized": normalize_name(iv_name),
                "intervention_name_original": iv_name,
                "intervention_type": iv_type,
                "nct_id": f["nct_id"],
                "study_url": f"https://clinicaltrials.gov/study/{f['nct_id']}",
                "phase": f["phase"],
                "conditions": f["conditions"],
                "brief_title": f["brief_title"],
                "brief_summary": f["brief_summary"],
                "lead_sponsor": f["lead_sponsor"],
                "overall_status": f["overall_status"],
                "start_date": f["start_date"],
                "first_post_date": f["first_post_date"],
                "enrollment": f["enrollment"],
                "countries": f["countries"],
                "source_registry": "ClinicalTrials.gov (США)",
                "retrieval_date": RUN_DATE.isoformat(),
                "matched_by": matched_by,
            })

    # ---------- агрегация в кандидатов (правило одного кандидата) ----------
    agg = {}
    for r in study_rows:
        c = agg.setdefault(r["candidate_normalized"], {
            "originals": Counter(), "types": set(), "phases": set(),
            "conditions": Counter(), "sponsors": set(), "ncts": [],
            "statuses": set(), "min_start": "9999-99-99", "max_post": "",
            "titles": [], "first_summary": ""})
        a = agg[r["candidate_normalized"]]
        a["originals"][r["intervention_name_original"]] += 1
        a["types"].add(r["intervention_type"])
        if r["phase"]:
            a["phases"].update(r["phase"].split("; "))
        for cond in r["conditions"].split("; "):
            if cond:
                a["conditions"][cond] += 1
        a["sponsors"].add(r["lead_sponsor"])
        if r["nct_id"] not in a["ncts"]:
            a["ncts"].append(r["nct_id"])
        a["statuses"].add(r["overall_status"])
        if r["start_date"] and r["start_date"] < a["min_start"]:
            a["min_start"] = r["start_date"]
        if r["first_post_date"] and r["first_post_date"] > a["max_post"]:
            a["max_post"] = r["first_post_date"]
        if len(a["titles"]) < 3:
            a["titles"].append(r["brief_title"])
        if not a["first_summary"]:
            a["first_summary"] = r["brief_summary"][:500]

    def csv_set(s):
        return "; ".join(sorted(x for x in s if x))

    candidate_rows = []
    for name, a in agg.items():
        conds = a["conditions"].most_common()
        candidate_rows.append({
            "candidate_name": name,
            "original_names": "; ".join(n for n, _ in a["originals"].most_common(3)),
            "intervention_type": csv_set(a["types"]),
            "phases": csv_set(a["phases"]),
            "n_studies": len(a["ncts"]),
            "top_conditions": "; ".join(c for c, _ in conds[:3]),
            "n_conditions": len(conds),
            "sponsors": "; ".join(sorted(a["sponsors"])[:5]),
            "statuses": csv_set(a["statuses"]),
            "earliest_start_date": "" if a["min_start"] == "9999-99-99" else a["min_start"],
            "latest_first_post_date": a["max_post"],
            "representative_brief_titles": " | ".join(a["titles"]),
            "representative_brief_summary": a["first_summary"],
            "nct_ids": "; ".join(a["ncts"][:20]),
            "source_registry": "ClinicalTrials.gov (США)",
            "retrieval_date": RUN_DATE.isoformat(),
        })
    candidate_rows.sort(key=lambda r: -r["n_studies"])

    # ---------- запись CSV ----------
    studies_path = os.path.join(OUT_DIR, f"studies_onco_90d_{RUN_DATE}.csv")
    cands_path = os.path.join(OUT_DIR, f"new_onco_candidates_90d_{RUN_DATE}.csv")
    for path, rows in ((studies_path, study_rows), (cands_path, candidate_rows)):
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)

    with open(os.path.join(RAW_DIR, "_query_manifest.json"), "w", encoding="utf-8") as f:
        json.dump({"run_date": RUN_DATE.isoformat(), "window": DATE_RANGE,
                   "config": {"phases": US["phases"],
                              "intervention_types": US["intervention_types"],
                              "onco_terms": US["onco_terms"]},
                   "requests": manifest}, f, ensure_ascii=False, indent=1)

    print(f"\nГотово за {time.time() - t0:.0f} c")
    print(f"Исследований: {len(all_nct)}; пар исследование×препарат: {len(study_rows)}; "
          f"кандидатов-молекул: {len(candidate_rows)}")
    print("Файлы:\n ", studies_path, "\n ", cands_path)
    print("\nТоп-10 кандидатов по числу исследований:")
    for r in candidate_rows[:10]:
        print(f"  {r['candidate_name'][:40]:42s} {r['intervention_type'][:12]:12s} "
              f"{r['n_studies']:3d} иссл.  {r['top_conditions'][:60]}")


if __name__ == "__main__":
    main()

