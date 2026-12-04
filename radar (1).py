#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Модуль 1 «Радара перспективных молекул», версия 2.

Что изменилось по сравнению с версией 1:
1. ШАГ 1 — автоматический фильтр старых препаратов, без ручной проверки:
   a) исследование отбрасывается, если оно завершено и PrimaryCompletionDate
      (или CompletionDate) раньше начала заданного периода;
   b) кандидат отбрасывается, если вещество найдено в Drugs@FDA (openFDA API)
      с одобрением/подачей заявки раньше начала периода;
   c) кандидат отбрасывается, если после (a) у него не осталось исследований.
   Каждая отброшенная строка пишется в filtered_out_*.csv с причиной.
2. Новые колонки: inn_or_substance_name (МН/вещество по кодовому названию;
   резолв через ChEMBL -> PubChem, детерминированный, с кэшем) и
   primary_source_url (ссылка на запись первоисточника — карточка исследования
   в исходном реестре).
3. Япония и Китай подключаются только легальными каналами (модуль
   collect_jp_cn.py): выгрузки WHO ICTRP (агрегирует jRCT и ChiCTR) и
   официальные Excel-списки CDE о разрешении клинических исследований.
   Прямой скрейпинг jRCT и CDE не используется: он запрещён правилами
   реестров и блокируется.

Принципы неизменны: детерминированный сбор (без LLM), сырые ответы API
сохраняются в data_raw/, каждая строка несёт источник и дату загрузки,
дедупликация по нормализованному названию вмешательства.

Запуск:  python3 radar.py            # все стадии
         python3 radar.py --stage collect|filter|inn|jp_cn|export
"""

import argparse
import csv
import datetime as dt
import json
import os
import re
import sys
import time
from collections import Counter

import requests
import yaml

HERE = os.path.dirname(os.path.abspath(__file__))
RUN_ROOT = os.environ.get("RADAR_RUN_ROOT", "/workspace/radar_run")
STAGE_DIR = os.path.join(RUN_ROOT, "stage")
OUT_DIR = os.path.join(RUN_ROOT, "output")
RAW_ROOT = os.path.join(RUN_ROOT, "data_raw")

with open(os.path.join(HERE, "config.yaml"), encoding="utf-8") as f:
    CFG = yaml.safe_load(f)

RUN_DATE = dt.date.today()
WINDOW_START = RUN_DATE - dt.timedelta(days=int(CFG["run"]["period_days"]))
DATE_RANGE = f"{WINDOW_START.isoformat()}_{RUN_DATE.isoformat()}"

US = CFG["us_registry"]
FLT = CFG["old_drug_filter"]
INNC = CFG["inn_resolution"]

FIELDS = "|".join([
    "NCTId", "BriefTitle", "BriefSummary", "Condition",
    "InterventionName", "InterventionType", "Phase",
    "LeadSponsorName", "OverallStatus", "StartDate", "StudyFirstPostDate",
    "PrimaryCompletionDate", "CompletionDate", "EnrollmentCount",
    "LocationCountry",
])


_chembl_fail_streak = {"n": 0}  # предохранитель: источник отключается после N сбоев


def api_get(url: str, params: dict, retries: int = 4, exit_on_fail: bool = True,
            timeout: int = 60, headers: dict = None):
    """GET с повторами на 429/5xx; возвращает последний ответ (или None)."""
    r = None
    for attempt in range(retries):
        try:
            r = requests.get(url, params=params, timeout=timeout, headers=headers)
        except requests.RequestException as e:
            print(f"[warn] {url}: сетевая ошибка ({e.__class__.__name__}), "
                  f"попытка {attempt + 1}/{retries}", flush=True)
            time.sleep(5 * (attempt + 1))
            r = None
            continue
        if r.status_code == 200:
            return r
        if r.status_code in (429, 500, 502, 503):
            time.sleep(5 * (attempt + 1))
            continue
        return r  # 404 и т.п. разбирает вызывающая сторона
    if exit_on_fail:
        sys.exit(f"{url} не отвечает после {retries} попыток")
    print(f"[warn] {url}: не ответил после {retries} попыток — пропуск", flush=True)
    return r


def collect_pass(date_field: str, manifest: list) -> dict:
    """Один проход: исследования, у которых date_field попадает в окно."""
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
    raw_dir = os.path.join(RAW_ROOT, RUN_DATE.isoformat(), "clinicaltrials")
    os.makedirs(raw_dir, exist_ok=True)
    studies, page, token = {}, 1, None
    while True:
        p = dict(params)
        if token:
            p["pageToken"] = token
        r = api_get(US["base_url"], p)
        data = r.json()
        raw_name = os.path.join(raw_dir, f"{date_field}_page{page:03d}.json")
        with open(raw_name, "w", encoding="utf-8") as f:
            json.dump({"retrieved_at": dt.datetime.now().isoformat(),
                       "request_url": r.url, "response": data}, f,
                      ensure_ascii=False, indent=1)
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
                  f"получено: {len(studies)}", flush=True)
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
        "primary_completion_date": (status.get("primaryCompletionDateStruct") or {}).get("date", ""),
        "completion_date": (status.get("completionDateStruct") or {}).get("date", ""),
        "enrollment": design.get("enrollmentInfo", {}).get("count", ""),
        "countries": "; ".join((loc.get("locationFacility", {}).get("locationCountry", "") or "")
                               for loc in contacts.get("locations", [])),
    }


_COHORT = re.compile(r"\((?:arm|cohort|part|group|phase|dose|step|sub[- ]?study)[^)]*\)", re.I)
_DOSE = re.compile(r"\b\d+(?:[.,]\d+)?\s*(?:mg|mcg|µg|ug|g)(?:/kg|/m2|m2)?\b", re.I)
_TAIL = re.compile(r"\b(?:at\s+rde[- ]?\d*|injection|infusion|for\s+imaging|radiopharmaceutical)\b", re.I)


def normalize_name(name: str) -> str:
    """Детерминированная нормализация названия вмешательства."""
    n = name.strip().lower()
    n = _COHORT.sub("", n)
    n = _DOSE.sub("", n)
    n = _TAIL.sub(" ", n)
    n = re.sub(r"\s+", " ", n).strip(" ,-/")
    return n


NON_MOLECULES = {"placebo", "saline", "sham", "no intervention", "standard care"}


def stage_collect():
    """Сбор США: два прохода по датам, объединение, сохранение в stage."""
    os.makedirs(STAGE_DIR, exist_ok=True)
    manifest = []
    pass_post = collect_pass("StudyFirstPostDate", manifest)
    pass_start = collect_pass("StartDate", manifest)
    all_nct = set(pass_post["studies"]) | set(pass_start["studies"])
    merged = {}
    for nct in sorted(all_nct):
        st = pass_post["studies"].get(nct) or pass_start["studies"].get(nct)
        matched_by = ("FirstPost" if nct in pass_post["studies"] else "") + \
                     ("+" if nct in pass_post["studies"] and nct in pass_start["studies"] else "") + \
                     ("Start" if nct in pass_start["studies"] else "")
        f = flat(st)
        f["matched_by"] = matched_by
        merged[nct] = f
    with open(os.path.join(STAGE_DIR, "us_studies.json"), "w", encoding="utf-8") as f:
        json.dump({"run_date": RUN_DATE.isoformat(), "window_start": WINDOW_START.isoformat(),
                   "studies": merged}, f, ensure_ascii=False)
    with open(os.path.join(RAW_ROOT, RUN_DATE.isoformat(), "clinicaltrials",
                           "_query_manifest.json"), "w", encoding="utf-8") as f:
        json.dump({"run_date": RUN_DATE.isoformat(), "window": DATE_RANGE,
                   "config": {"phases": US["phases"],
                              "intervention_types": US["intervention_types"],
                              "onco_terms": US["onco_terms"]},
                   "requests": manifest}, f, ensure_ascii=False, indent=1)
    print(f"Собрано исследований США: {len(merged)}")


def study_completed_before_window(f: dict):
    """Дата завершения исследования, если оно завершилось до начала периода."""
    if f.get("overall_status") != "COMPLETED":
        return None
    for d in (f.get("primary_completion_date"), f.get("completion_date")):
        if d and d[:10] < WINDOW_START.isoformat():
            return d[:10]
    return None


def fda_first_approval(names: list, cache: dict):
    """Минимальная дата одобрения/подачи заявки в Drugs@FDA для вещества.

    names — варианты названия; проверяется каждое, возвращается первый
    найденный результат (не None). Если ни один не найден — (None, None).
    """
    url = FLT["openfda_url"]
    fallback = (None, None)
    for name in names:
        if not name or name in NON_MOLECULES:
            continue
        if name in cache:
            if cache[name][0] is not None:
                return cache[name]
            fallback = cache[name]
            continue
        params = {"search": f'products.active_ingredients.name:"{name}"',
                  "limit": 50}
        r = api_get(url, params, exit_on_fail=False)
        if r is None:
            time.sleep(FLT["openfda_min_interval_sec"])
            break
        if r.status_code == 404:
            cache[name] = (None, None)
            time.sleep(FLT["openfda_min_interval_sec"])
            continue
        if r.status_code != 200:
            # временная ошибка API: не кэшируем, перепроверим при перезапуске
            time.sleep(FLT["openfda_min_interval_sec"])
            break
        dates, sponsors, approved_undated = [], set(), False
        for rec in r.json().get("results", []):
            sponsors.add(rec.get("sponsor_name", ""))
            for sub in rec.get("submissions", []):
                if sub.get("submission_status") in ("AP", "APPROVED"):
                    d = sub.get("submission_date", "")
                    if re.fullmatch(r"\d{8}", d or ""):
                        dates.append(f"{d[:4]}-{d[4:6]}-{d[6:]}")
                    else:
                        approved_undated = True
        # дата одобрения известна -> самая ранняя; известен только факт "AP" -> тоже старый
        first = min(dates) if dates else ("date_unknown" if approved_undated else None)
        cache[name] = (first, "; ".join(sorted(s for s in sponsors if s))[:120])
        if first is not None:
            return cache[name]
        time.sleep(FLT["openfda_min_interval_sec"])
    return fallback


def _load_json(path, default):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return default


def looks_like_junk_name(name: str) -> bool:
    """Детерминированный отсев описаний доз/процедур вместо названий препаратов
    (пример: '1 X 10^6 cells/kg', '90-y Ittrium-90')."""
    n = name.strip().lower()
    if re.match(r"^[\d(\[]", n) and not re.match(r"^\d[\w\-]*[a-z]{3,}", n):
        return True
    if re.match(r"^\d+(?:[.,]\d+)?\s*(?:x|×)\s*10", n):
        return True
    return False


def stage_filter():
    """ШАГ 1: отсеивание старых препаратов (детерминированно, с причинами)."""
    os.makedirs(OUT_DIR, exist_ok=True)
    data = _load_json(os.path.join(STAGE_DIR, "us_studies.json"), {})
    studies = data.get("studies", {})
    if not studies:
        sys.exit("Нет собранных данных: сначала запустите --stage collect")

    dropped_studies, kept = [], {}
    for nct, f in studies.items():
        comp = study_completed_before_window(f)
        if comp and FLT["drop_completed_before_window"]:
            dropped_studies.append({"nct_id": nct, "level": "study",
                                    "intervention": "",
                                    "reason": f"research_completed_until_{comp}",
                                    "detail": f"PrimaryCompletion/Completion: {comp}"})
        else:
            kept[nct] = f

    # таблица исследование x вмешательство (только по оставшимся)
    study_rows = []
    cand_names = {}
    for nct, f in kept.items():
        if not f["interventions"]:
            continue
        for iv in f["interventions"]:
            iv_name = iv.get("name", "") or "[no name]"
            iv_type = iv.get("type", "")
            if iv_type not in US["intervention_types"]:
                continue
            if normalize_name(iv_name) in NON_MOLECULES:
                continue
            if looks_like_junk_name(iv_name):
                dropped_studies.append({"nct_id": f["nct_id"], "level": "study",
                                        "intervention": iv_name,
                                        "reason": "not_a_drug_name",
                                        "detail": "описание дозы/процедуры, а не название препарата"})
                continue
            row = {
                "candidate_normalized": normalize_name(iv_name),
                "intervention_name_original": iv_name,
                "intervention_type": iv_type,
                "nct_id": f["nct_id"],
                "study_primary_source_url": f"https://clinicaltrials.gov/study/{f['nct_id']}",
                "phase": f["phase"],
                "conditions": f["conditions"],
                "brief_title": f["brief_title"],
                "brief_summary": f["brief_summary"],
                "lead_sponsor": f["lead_sponsor"],
                "overall_status": f["overall_status"],
                "start_date": f["start_date"],
                "first_post_date": f["first_post_date"],
                "primary_completion_date": f["primary_completion_date"],
                "completion_date": f["completion_date"],
                "enrollment": f["enrollment"],
                "countries": f["countries"],
                "source_registry": "ClinicalTrials.gov (США)",
                "retrieval_date": RUN_DATE.isoformat(),
                "matched_by": f.get("matched_by", ""),
            }
            study_rows.append(row)
            cand_names.setdefault(row["candidate_normalized"], set()).add(iv_name)

    # уникальные кандидаты -> проверка Drugs@FDA
    fda_cache = _load_json(os.path.join(STAGE_DIR, "openfda_cache.json"), {})
    dropped_cands, kept_names = [], []
    for cname in sorted(cand_names):
        names = sorted(cand_names[cname], key=len, reverse=True)
        names = names + [cname]
        extra = []
        for nm in list(names):
            m = re.match(r"^\d+-(\w{6,})$", nm.strip().lower())
            if m:
                extra.append(m.group(1))
        names = names + extra
        first, sponsor = fda_first_approval(names, fda_cache)
        with open(os.path.join(STAGE_DIR, "openfda_cache.json"), "w", encoding="utf-8") as f:
            json.dump(fda_cache, f, ensure_ascii=False, indent=1)
        if first and (first == "date_unknown" or first < WINDOW_START.isoformat()) \
                and FLT["drop_fda_approved_before_window"]:
            reason = (f"approved_by_fda_{first}" if first != "date_unknown"
                      else "approved_by_fda_date_unknown")
            dropped_cands.append({"nct_id": "", "level": "candidate",
                                  "intervention": cname,
                                  "reason": reason,
                                  "detail": f"Drugs@FDA: approved submission {first}, "
                                            f"sponsor: {sponsor or 'n/a'}"})
        else:
            kept_names.append(cname)

    kept_rows = [r for r in study_rows if r["candidate_normalized"] in set(kept_names)]
    for cname, cnt in Counter(r["candidate_normalized"] for r in study_rows).items():
        if cname not in set(kept_names):
            # исследования кандидата ушли вместе с кандидатом (одобрение FDA)
            pass

    with open(os.path.join(STAGE_DIR, "study_rows_kept.json"), "w", encoding="utf-8") as f:
        json.dump(kept_rows, f, ensure_ascii=False)
    with open(os.path.join(STAGE_DIR, "kept_names.json"), "w", encoding="utf-8") as f:
        json.dump({"kept": kept_names, "dropped": [d["intervention"] for d in dropped_cands]}, f, ensure_ascii=False)

    out_f = os.path.join(OUT_DIR, f"filtered_out_{RUN_DATE}.csv")
    rows = dropped_studies + dropped_cands
    with open(out_f, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["level", "nct_id", "intervention", "reason", "detail"])
        w.writeheader()
        w.writerows(rows)
    print(f"Исследований после фильтра завершения: {len(kept)} из {len(studies)}")
    print(f"Пар исследование x препарат после фильтров: {len(kept_rows)} из {len(study_rows)}")
    print(f"Кандидатов отсеяно по Drugs@FDA: {len(dropped_cands)}")
    print(f"Журнал отсеивания: {out_f}")


# ---------------- МН/вещество: ChEMBL -> PubChem ----------------

def chembl_lookup(name: str):
    """ChEMBL: точное pref_name, затем поиск по синонимам.
    После 5 подряд сбоев источник отключается до конца прогона."""
    base = INNC["chembl_base"]
    if _chembl_fail_streak["n"] >= 5:
        return None
    for params in ({"pref_name__iexact": name, "limit": 1},
                   {"molecule_synonyms__synonyms__iexact": name, "limit": 1}):
        r = api_get(base, params, retries=2, exit_on_fail=False, timeout=15)
        if r is not None and r.status_code == 200:
            _chembl_fail_streak["n"] = 0
            mols = r.json().get("molecules", [])
            if mols:
                m = mols[0]
                return {"chembl_id": m.get("molecule_chembl_id", ""),
                        "pref_name": (m.get("pref_name") or "").title(),
                        "first_approval": m.get("first_approval") or ""}
        else:
            _chembl_fail_streak["n"] += 1
            if _chembl_fail_streak["n"] >= 5:
                print("[warn] ChEMBL недоступен, продолжаю через PubChem", flush=True)
        time.sleep(INNC["chembl_min_interval_sec"])
    return None


_WIKIDATA_OK_TYPES = ("compound", "drug", "inhibitor", "antibody", "medicine",
                      "medication", "chemical", "monoclonal")


def wikidata_lookup(name: str):
    """Wikidata: поиск карточки вещества по кодовому названию.
    Берём только карточки-вещества (описание содержит compound/drug/...),
    карточки клинических исследований игнорируем."""
    r = api_get("https://www.wikidata.org/w/api.php",
                {"action": "wbsearchentities", "search": name, "language": "en",
                 "type": "item", "format": "json"},
                retries=2, exit_on_fail=False, timeout=20,
                headers={"User-Agent": "PharmaRadar/2.0 (research use)"})
    if r is None or r.status_code != 200:
        return None
    for res in r.json().get("search", []):
        desc = (res.get("description") or "").lower()
        if any(w in desc for w in _WIKIDATA_OK_TYPES):
            label = res.get("label") or (res.get("match", {}) or {}).get("text", "")
            if label and label.lower() != name.lower():
                return {"qid": res.get("id", ""), "label": label}
    return None


def pubchem_lookup(name: str):
    """PubChem: название -> CID -> синонимы; выбор похожего на МН."""
    base = INNC["pubchem_base"]
    r = api_get(f"{base}/compound/name/{requests.utils.quote(name)}/cids/JSON", {}, retries=2, exit_on_fail=False, timeout=20)
    if r is None or r.status_code != 200:
        return None
    ids = r.json().get("IdentifierList", {}).get("CID", [])
    if not ids:
        return None
    r2 = api_get(f"{base}/compound/cid/{ids[0]}/synonyms/JSON", {}, retries=2, exit_on_fail=False, timeout=20)
    if r2 is None or r2.status_code != 200:
        return None
    syns = r2.json().get("InformationList", {}).get("Information", [{}])[0].get("Synonyms", [])
    stems = tuple(INNC["inn_stems"])
    cands = [s for s in syns
             if s and s.lower() != name.lower()
             and re.fullmatch(r"[A-Za-z][A-Za-z\- ]{4,40}", s)]
    inn = next((s for s in sorted(cands, key=len) if s.lower().endswith(stems)), None)
    if not inn and cands:
        inn = cands[0]
    return {"cid": ids[0], "inn": inn or ""}


def resolve_inn(name: str, cache: dict) -> dict:
    """Детерминированный резолв МН/вещества по кодовому названию."""
    if name in cache:
        return cache[name]
    res = {"inn_or_substance_name": "", "inn_resolution_source": "не определено"}
    ch = chembl_lookup(name)
    if ch and ch.get("pref_name"):
        res = {"inn_or_substance_name": ch["pref_name"],
               "inn_resolution_source": f"ChEMBL {ch['chembl_id']}"
                                        + (f", first_approval={ch['first_approval']}" if ch["first_approval"] else "")}
    else:
        wd = wikidata_lookup(name) or wikidata_lookup(name.upper())
        if wd:
            res = {"inn_or_substance_name": wd["label"].title(),
                   "inn_resolution_source": f"Wikidata {wd['qid']}"}
        else:
            pc = pubchem_lookup(name)
            if pc and pc.get("inn"):
                res = {"inn_or_substance_name": pc["inn"].title(),
                       "inn_resolution_source": f"PubChem CID {pc['cid']}"}
            elif re.search(r"(?:%s)$" % "|".join(INNC["inn_stems"]), name.lower()):
                res = {"inn_or_substance_name": name.title(),
                       "inn_resolution_source": "само название уже МН (суффикс МН)"}
    cache[name] = res
    with open(os.path.join(STAGE_DIR, "inn_cache.json"), "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=1)
    time.sleep(INNC["chembl_min_interval_sec"])
    return res


def stage_inn():
    """Резолв МН для оставшихся кандидатов. Неразрешённые имена
    пересматриваются при каждом запуске (источники могут ожить)."""
    kept = _load_json(os.path.join(STAGE_DIR, "kept_names.json"), {}).get("kept", [])
    cache = _load_json(os.path.join(STAGE_DIR, "inn_cache.json"), {})
    cache = {k: v for k, v in cache.items() if v.get("inn_or_substance_name")}
    for i, cname in enumerate(sorted(kept), 1):
        resolve_inn(cname, cache)
        if i % 50 == 0:
            print(f"МН: {i}/{len(kept)}", flush=True)
    print(f"Резолв МН завершён: {len(kept)} кандидатов")


def stage_jp_cn():
    """Сбор Япония/Китай через легальные каналы."""
    sys.path.insert(0, HERE)
    import collect_jp_cn
    rows = collect_jp_cn.collect(CFG, WINDOW_START, RUN_DATE, RAW_ROOT)
    with open(os.path.join(STAGE_DIR, "jp_cn_rows.json"), "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False)
    print(f"Записей Япония/Китай в окне: {len(rows)}")


def stage_export():
    """Итоговые таблицы: CSV + Excel (кандидаты, исследования, JP/CN, отсеянные, манифест)."""
    import pandas as pd
    study_rows = _load_json(os.path.join(STAGE_DIR, "study_rows_kept.json"), [])
    kept = _load_json(os.path.join(STAGE_DIR, "kept_names.json"), {})
    inn_cache = _load_json(os.path.join(STAGE_DIR, "inn_cache.json"), {})
    jp_cn_rows = _load_json(os.path.join(STAGE_DIR, "jp_cn_rows.json"), [])

    # досье кандидатов
    agg = {}
    for r in study_rows:
        c = agg.setdefault(r["candidate_normalized"], {
            "originals": Counter(), "types": set(), "phases": set(),
            "conditions": Counter(), "sponsors": set(), "ids": [],
            "statuses": set(), "min_start": "9999-99-99", "max_post": "",
            "titles": [], "first_summary": "", "urls": [], "registries": set()})
        a = agg[r["candidate_normalized"]]
        a["originals"][r["intervention_name_original"]] += 1
        a["types"].add(r["intervention_type"])
        if r["phase"]:
            a["phases"].update(r["phase"].split("; "))
        for cond in r["conditions"].split("; "):
            if cond:
                a["conditions"][cond] += 1
        a["sponsors"].add(r["lead_sponsor"])
        if r["nct_id"] and r["nct_id"] not in a["ids"]:
            a["ids"].append(r["nct_id"])
        a["statuses"].add(r["overall_status"])
        a["registries"].add(r["source_registry"])
        if r["start_date"] and r["start_date"] < a["min_start"]:
            a["min_start"] = r["start_date"]
        if r["first_post_date"] and r["first_post_date"] > a["max_post"]:
            a["max_post"] = r["first_post_date"]
        if len(a["titles"]) < 3:
            a["titles"].append(r["brief_title"])
        if not a["first_summary"]:
            a["first_summary"] = r["brief_summary"][:500]
        u = r["study_primary_source_url"]
        if u not in a["urls"] and len(a["urls"]) < 20:
            a["urls"].append(u)

    def csv_set(s):
        return "; ".join(sorted(x for x in s if x))

    candidate_rows = []
    for name, a in agg.items():
        conds = a["conditions"].most_common()
        inn = inn_cache.get(name, {})
        candidate_rows.append({
            "candidate_name": name,
            "inn_or_substance_name": inn.get("inn_or_substance_name", ""),
            "inn_resolution_source": inn.get("inn_resolution_source", ""),
            "original_names": "; ".join(n for n, _ in a["originals"].most_common(3)),
            "intervention_type": csv_set(a["types"]),
            "phases": csv_set(a["phases"]),
            "n_studies": len(a["ids"]),
            "top_conditions": "; ".join(c for c, _ in conds[:3]),
            "n_conditions": len(conds),
            "sponsors": "; ".join(sorted(a["sponsors"])[:5]),
            "statuses": csv_set(a["statuses"]),
            "earliest_start_date": "" if a["min_start"] == "9999-99-99" else a["min_start"],
            "latest_first_post_date": a["max_post"],
            "representative_brief_titles": " | ".join(a["titles"]),
            "representative_brief_summary": a["first_summary"],
            "nct_ids": "; ".join(a["ids"][:20]),
            "primary_source_urls": "; ".join(a["urls"]),
            "source_registry": csv_set(a["registries"]),
            "retrieval_date": RUN_DATE.isoformat(),
        })
    candidate_rows.sort(key=lambda r: -r["n_studies"])

    os.makedirs(OUT_DIR, exist_ok=True)
    studies_path = os.path.join(OUT_DIR, f"studies_onco_90d_{RUN_DATE}.csv")
    cands_path = os.path.join(OUT_DIR, f"new_onco_candidates_90d_{RUN_DATE}.csv")
    for path, rows in ((studies_path, study_rows), (cands_path, candidate_rows)):
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)

    # Excel
    xlsx_path = os.path.join(OUT_DIR, f"pharma_radar_{RUN_DATE}.xlsx")
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as xl:
        pd.DataFrame(candidate_rows).to_excel(xl, sheet_name="Кандидаты", index=False)
        pd.DataFrame(study_rows).to_excel(xl, sheet_name="Исследования", index=False)
        if jp_cn_rows:
            pd.DataFrame(jp_cn_rows).to_excel(xl, sheet_name="События JP_CN", index=False)
        ff = os.path.join(OUT_DIR, f"filtered_out_{RUN_DATE}.csv")
        if os.path.exists(ff):
            pd.read_csv(ff).to_excel(xl, sheet_name="Отсеянные", index=False)
        manifest = {
            "run_date": RUN_DATE.isoformat(),
            "window": DATE_RANGE,
            "sources": ("ClinicalTrials.gov API v2 (США, автоматом); "
                        "WHO ICTRP / jRCT, ChiCTR; Drugs@FDA (openFDA) для фильтра; "
                        "ChEMBL/PubChem для МН"),
            "n_candidates": len(candidate_rows),
            "n_study_rows": len(study_rows),
            "n_jp_cn_rows": len(jp_cn_rows),
            "old_drug_filter": json.dumps(FLT, ensure_ascii=False),
            "note_jp_cn": ("CDE — только события разрешения исследований (без результатов); "
                           "jRCT/ChiCTR — через выгрузку WHO ICTRP"),
        }
        pd.DataFrame([manifest]).to_excel(xl, sheet_name="Манифест", index=False)

    print(f"\nГотово. Кандидатов: {len(candidate_rows)}; пар исследование x препарат: {len(study_rows)}; "
          f"записей JP/CN: {len(jp_cn_rows)}")
    print("Файлы:\n ", studies_path, "\n ", cands_path, "\n ", xlsx_path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--stage", choices=["collect", "filter", "inn", "jp_cn", "export", "all"],
                    default="all")
    args = ap.parse_args()
    t0 = time.time()
    stages = {"collect": stage_collect, "filter": stage_filter, "inn": stage_inn,
              "jp_cn": stage_jp_cn, "export": stage_export}
    if args.stage == "all":
        for name, fn in stages.items():
            print(f"=== {name} ===", flush=True)
            fn()
    else:
        stages[args.stage]()
    print(f"Стадия '{args.stage}' завершена за {time.time() - t0:.0f} c")


if __name__ == "__main__":
    main()
