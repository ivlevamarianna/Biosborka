# -*- coding: utf-8 -*-
"""Полный прогон радара: A) полные карточки + разбор 1257 кандидатов в строки v3,
B) свежие результаты (ResultsFirstPostDate в окне), C) PubMed-слой по всем кандидатам,
D) сборка Excel. Чекпоинты: /mnt/shared-workspace/radar_full/"""
import sys, os, json, re, time, collections, datetime
import requests
import pandas as pd
sys.path.insert(0, '/mnt/results/radar_v2')
from pilot30 import parse_study, fmt_measure, _EP, extract_code, inn_from_scheme
from radar import _CLASS_PATTERNS  # исключать классы/режимы

ST = '/workspace/radar_run/stage'
CK = '/workspace/radar_run/stage_full'  # локально: S3-маунт не поддерживает os.replace
os.makedirs(CK, exist_ok=True)
UA = {'User-Agent': 'PharmaRadar/2.0 (research use; contact nadyamirz37@gmail.com)'}
CTG = 'https://clinicaltrials.gov/api/v2/studies/{}'
TODAY = '2026-12-03'

def api_get(url, params=None, timeout=60, retries=3, sleep=0.34):
    for a in range(retries):
        try:
            r = requests.get(url, params=params, headers=UA, timeout=timeout)
            if r.status_code == 200:
                time.sleep(sleep)
                return r
        except requests.RequestException:
            pass
        time.sleep(sleep * (a + 2))
    return None

def load_ckpt(name):
    p = os.path.join(CK, name)
    return json.load(open(p)) if os.path.exists(p) else {}

def save_ckpt(name, obj):
    tmp = os.path.join(CK, name + '.tmp')
    json.dump(obj, open(tmp, 'w'), ensure_ascii=False)
    os.replace(tmp, os.path.join(CK, name))

# ---------- Статусы конечных точек ----------
def status_for(code, rx, st):
    if st.get('resultsSection'):
        return 'AVAILABLE'
    titles = [o.get('measure','') for o in (st['protocolSection'].get('outcomesModule',{}).get('primaryOutcomes') or [])]
    titles += [o.get('measure','') for o in (st['protocolSection'].get('outcomesModule',{}).get('secondaryOutcomes') or [])]
    if code == 'Безопасность':
        return 'NP'
    return 'NP' if any(rx.search(t) for t in titles) else 'NR'

def endpoint_cells(st, parsed):
    cells = {}
    has_res = bool(st.get('resultsSection'))
    titles = [o.get('measure','') for o in (st['protocolSection'].get('outcomesModule',{}).get('primaryOutcomes') or [])]
    titles += [o.get('measure','') for o in (st['protocolSection'].get('outcomesModule',{}).get('secondaryOutcomes') or [])]
    for code, rx in _EP.items():
        val = ''
        if has_res:
            hits = [m for m in parsed['outcome_measures'] if rx.search(m['title'])]
            if hits:
                val = '; '.join(x for x in (fmt_measure(h) for h in hits) if x)
                has_measurements = any(h['values'] for h in hits)
                stt = 'AVAILABLE' if val else ('NR' if not has_measurements else 'NOT_EXTRACTED')
            else:
                stt = 'NR'  # точка не сообщается в опубликованных результатах
        else:
            if code == 'Безопасность':
                stt = 'NP'
            else:
                stt = 'NP' if any(rx.search(t) for t in titles) else 'NR'
        cells[f'{code} (значение)'] = val
        cells[f'{code} (статус)'] = stt
    if has_res and parsed['ae_present']:
        cells['Безопасность (значение)'] = 'см. секцию AE исследования'
        cells['Безопасность (статус)'] = 'AVAILABLE'
    return cells

# ---------- openFDA: статус одобрения ----------
def fda_status(name, cache):
    n = name.strip().lower()
    variants = [n]
    if '(' in n: variants.append(re.sub(r'\s*\([^)]*\)\s*', ' ', n).strip())
    if n.startswith('nab-'): variants.append(n[4:])
    if re.match(r'^\d+-\w{6,}', n): variants.append(n.split('-', 1)[1])
    for v in variants:
        if v in cache:
            d = cache[v][0]
            return 'одобрен FDA ' + (f'({d[:10]})' if d and d != 'date_unknown' else '(дата неизвестна)') if d else 'нет записи в Drugs@FDA'
    # нет в кэше — проверить API
    for v in variants[:1]:
        r = api_get('https://api.fda.gov/drug/drugsfda.json',
                    params={'search': f'products.active_ingredients.name:"{v}"', 'limit': 1})
        if r is not None and r.json().get('meta', {}).get('results', {}).get('total'):
            subs = r.json().get('results', [{}])[0].get('submissions', [])
            dates = [s.get('submission_status_date','') for s in subs if s.get('submission_status') == 'AP']
            first = min([d for d in dates if d], default='date_unknown')
            cache[v] = [first, '']
            return 'одобрен FDA ' + (f'({first[:10]})' if first != 'date_unknown' else '(дата неизвестна)')
        cache[v] = [None, '']
        return 'нет записи в Drugs@FDA'
    return 'нет записи в Drugs@FDA'

# ================= СТАДИЯ A =================
def stage_a():
    pairs = json.load(open(f'{ST}/study_rows_kept.json'))
    cache = load_ckpt('full_records.json')
    # долить пилотный кэш
    pilot_cache = json.load(open(f'{ST}/full_records_cache.json'))
    for k, v in pilot_cache.items():
        cache.setdefault(k, v)
    ncts = sorted({r['nct_id'] for r in pairs})
    todo = [n for n in ncts if n not in cache]
    print(f'A: карточек {len(cache)}, к загрузке {len(todo)}', flush=True)
    t0 = time.time()
    for i, nct in enumerate(todo):
        r = api_get(CTG.format(nct))
        if r is not None:
            cache[nct] = r.json()
        if (i + 1) % 100 == 0:
            save_ckpt('full_records.json', cache)
            print(f'A: {i+1}/{len(todo)} за {time.time()-t0:.0f} c', flush=True)
    save_ckpt('full_records.json', cache)
    print(f'A: загрузка завершена за {time.time()-t0:.0f} c', flush=True)

    rows = []
    for r0 in pairs:
        st = cache.get(r0['nct_id'])
        if not st: continue
        p = parse_study(st)
        cand = r0['candidate_normalized']
        code = extract_code(r0.get('intervention_name_original',''), p['brief_title'])
        exp = p['experimental'] or r0.get('intervention_name_original','')
        inn = inn_from_scheme(exp)
        row = {
            'МНН': inn.title() if inn else '',
            'Кодовое название': code,
            'Препарат (новый из схемы)': cand,
            'Использован ли поиск': 'извлечено из схемы' if inn else 'не найдено',
            'URL доказательства МН': '',
            'NCT': p['nct_id'], 'Название исследования': p['brief_title'],
            'Фаза': p['phase'], 'Показание': p['conditions'],
            'N включённых': p['enrollment'],
            'Экспериментальная схема': exp, 'Контроль': p['control'],
            'Первичная конечная точка (план)': '; '.join(x for x in p['primary_outcomes'] if x)[:200],
            'Результаты опубликованы': 'да' if p['results_posted'] else 'нет',
            'Первичный источник': r0['study_primary_source_url'],
            'Дата загрузки': TODAY,
        }
        row.update(endpoint_cells(st, p))
        rows.append(row)
    save_ckpt('full_rows.json', rows)
    print(f'A: {len(rows)} строк за {time.time()-t0:.0f} c всего', flush=True)

# ================= СТАДИЯ B =================
def stage_b():
    t0 = time.time()
    onco = ('AREA[ConditionSearch]("oncology" OR "cancer" OR "carcinoma" OR "leukemia" '
            'OR "lymphoma" OR "sarcoma")')
    term = (f'{onco} AND AREA[Phase](PHASE1 OR PHASE2 OR PHASE3) AND '
            f'AREA[InterventionType](DRUG OR BIOLOGICAL) AND '
            f'AREA[ResultsFirstPostDate]RANGE[2026-09-03,2026-12-02]')
    r = api_get('https://clinicaltrials.gov/api/v2/studies',
                params={'query.term': term, 'pageSize': 300}, sleep=0.5)
    studies = r.json().get('studies', []) if r else []
    print(f'B: {len(studies)} исследований с первой публикацией результатов в окне', flush=True)
    cache = load_ckpt('full_records.json')
    fda = load_ckpt('openfda_full.json')
    rows = []
    for s in studies:
        p = parse_study(s)
        st_ = s['protocolSection'].get('statusModule', {})
        res_date = (s.get('resultsSection', {}).get('moreInfoModule', {}) or {})
        # дата первой публикации результатов из протокола недоступна напрямую; берём lastUpdatePostDate
        last_upd = (st_.get('lastUpdatePostDateStruct') or {}).get('date', '')
        drugs = []
        for iv in s['protocolSection'].get('armsInterventionsModule', {}).get('interventions', []):
            if iv.get('type') in ('DRUG', 'BIOLOGICAL'):
                drugs.append(re.sub(r'^[A-Za-z]+:\s*', '', iv.get('name','')))
        fda_marks = [f'{d}: {fda_status(d, fda)}' for d in dict.fromkeys(drugs)][:6]
        p_ = parse_study(s)
        row = {
            'NCT': p['nct_id'], 'Название исследования': p['brief_title'],
            'Фаза': p['phase'], 'Показание': p['conditions'],
            'N включённых': p['enrollment'],
            'Препараты схемы': ' + '.join(drugs),
            'Контроль': p['control'],
            'Результаты опубликованы': 'да',
            'FDA-статус препаратов': '; '.join(fda_marks),
            'Первичный источник': f"https://clinicaltrials.gov/study/{p['nct_id']}",
            'Дата загрузки': TODAY,
        }
        row.update(endpoint_cells(s, p_))
        rows.append(row)
    save_ckpt('fresh_rows.json', rows)
    save_ckpt('openfda_full.json', fda)
    print(f'B: {len(rows)} строк за {time.time()-t0:.0f} c', flush=True)

# ================= СТАДИЯ C =================
EUTILS = 'https://eutils.ncbi.nlm.nih.gov/entrez/eutils'
SENT_SPLIT = re.compile(r'(?<=[.;])\s+(?=[A-Z0-9(])')
NUM = re.compile(r'\d')
SAFETY_RX = re.compile(r'grade\s*3[/-–4]|grade\s*≥\s*3|treatment[- ]related serious', re.I)

def esearch(term, retmax=20):
    r = api_get(f'{EUTILS}/esearch.fcgi', params=dict(db='pubmed', term=term, retmax=retmax,
                sort='relevance', retmode='json'), timeout=30, sleep=0.45)
    if r is None: return []
    return r.json().get('esearchresult', {}).get('idlist', [])

def efetch_parse(pmids):
    import xml.etree.ElementTree as ET
    r = api_get(f'{EUTILS}/efetch.fcgi', params=dict(db='pubmed', id=','.join(pmids[:15]),
                retmode='xml'), timeout=60, sleep=0.45)
    if r is None: return []
    out = []
    try:
        root = ET.fromstring(r.text)
    except ET.ParseError:
        return []
    for a in root.findall('.//PubmedArticle'):
        try:
            out.append(dict(
                pmid=a.findtext('.//MedlineCitation/PMID'),
                title=a.findtext('.//Article/ArticleTitle') or '',
                journal=a.findtext('.//Article/Journal/Title') or '',
                year=a.findtext('.//Article/Journal/JournalIssue/PubDate/Year') or '',
                abstract=' '.join(t.text or '' for t in a.findall('.//Abstract/AbstractText'))))
        except Exception:
            continue
    return out

def extract_sentences(abstract):
    out = collections.defaultdict(list)
    for s in SENT_SPLIT.split(abstract):
        for code, rx in _EP.items():
            if rx.search(s) and NUM.search(s) and len(out[code]) < 3:
                out[code].append(s.strip()[:400])
        if SAFETY_RX.search(s) and NUM.search(s) and len(out['Безопасность']) < 3:
            out['Безопасность'].append(s.strip()[:400])
    return out

def stage_c():
    kept = json.load(open(f'{ST}/kept_names.json'))['kept']
    pub = load_ckpt('publayer_full.json')
    t0 = time.time()
    for i, name in enumerate(kept):
        if name in pub: continue
        term = f'{name}[tiab] AND (cancer OR carcinoma OR tumor OR neoplasm OR lymphoma OR leukemia)[tiab]'
        pmids = esearch(term)
        rows = []
        for art in efetch_parse(pmids):
            for code, ss in extract_sentences(art['abstract']).items():
                for s_ in ss:
                    rows.append(dict(candidate=name, endpoint=code, value=s_,
                                     source=f"{art['journal']} {art['year']}; PMID {art['pmid']}: {art['title'][:120]}",
                                     url=f"https://pubmed.ncbi.nlm.nih.gov/{art['pmid']}/"))
        pub[name] = rows
        if (i + 1) % 50 == 0:
            save_ckpt('publayer_full.json', pub)
            print(f'C: {i+1}/{len(kept)} за {time.time()-t0:.0f} c', flush=True)
    save_ckpt('publayer_full.json', pub)
    print(f'C: готово за {time.time()-t0:.0f} c', flush=True)

if __name__ == '__main__':
    {'a': stage_a, 'b': stage_b, 'c': stage_c}[sys.argv[1]]()
