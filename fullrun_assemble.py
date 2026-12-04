# -*- coding: utf-8 -*-
"""Сборка итогового Excel полного прогона: 2 таблицы + публикации + JP/CN + отсеянные + лог."""
import json, re, collections
import pandas as pd

CK = '/workspace/radar_run/stage_full'
ST = '/workspace/radar_run/stage'
TODAY = '2026-12-03'

full  = json.load(open(f'{CK}/full_rows.json'))
fresh = json.load(open(f'{CK}/fresh_rows.json'))
pub   = json.load(open(f'{CK}/publayer_full.json'))
jpcn  = json.load(open(f'{ST}/jp_cn_rows.json'))

# --- публикации: фильтр значимых предложений ---
VAL = re.compile(r'median|hazard ratio|\bHR\b|95% CI|\d+(?:[.,]\d+)?\s*%|not mature|not reached|grade\s*3', re.I)
pub_rows, seen = [], set()
for cand, rr in pub.items():
    for r in rr:
        if not VAL.search(r['value']): continue
        k = (cand, r['endpoint'], r['url'], r['value'][:80])
        if k in seen: continue
        seen.add(k)
        pub_rows.append({'Препарат (кандидат)': cand, 'Конечная точка': r['endpoint'],
                         'Значение (дословно из аннотации)': r['value'],
                         'Источник (журнал, год, PMID)': r['source'], 'URL': r['url']})
df_pub = pd.DataFrame(pub_rows)

# --- drug-level колонки публикаций для Т1 ---
BEST = re.compile(r'median|hazard ratio|\bHR\b|95% CI|not mature|not reached', re.I)
by_cand = collections.defaultdict(lambda: collections.defaultdict(list))
for cand, rr in pub.items():
    for r in rr:
        by_cand[cand][r['endpoint']].append(r)
def pub_cells(cand):
    cells = {}
    for ep, rr in by_cand.get(cand, {}).items():
        pick = [x for x in rr if (VAL if ep=='Безопасность' else BEST).search(x['value'])][:2]
        cells[ep] = ' || '.join(f"{x['value'][:260]} [{x['url']}]" for x in pick)
    return cells
pub_by_name = {k: pub_cells(k) for k in by_cand}
EPS = ['OS','PFS','rPFS','MFS','ORR','PR rate','PSA-ответ','Безопасность']
df_full = pd.DataFrame(full)
# гарантировать наличие всех колонок конечных точек (Безопасность могла не попасть в строки без результатов)
for ep in EPS:
    for c in (f'{ep} (значение)', f'{ep} (статус)'):
        if c not in df_full.columns:
            df_full[c] = ''
# Значения публикаций -> в основные колонки конечных точек (как в примере реестра).
# Если у самого исследования результатов нет (NP/NR), но по препарату есть опубликованные
# значения — записываем их в колонку значения, статус = 'AVAILABLE (публикации препарата)'.
for ep in EPS:
    vcol, scol = f'{ep} (значение)', f'{ep} (статус)'
    for i, r in df_full.iterrows():
        if r[scol] in ('NP', 'NR'):
            pub_val = pub_by_name.get(r['Препарат (новый из схемы)'], {}).get(ep, '')
            if pub_val:
                df_full.at[i, vcol] = pub_val
                df_full.at[i, scol] = 'AVAILABLE (публикации препарата)'
df_full = df_full.sort_values(['Препарат (новый из схемы)','NCT']).reset_index(drop=True)
df_fresh = pd.DataFrame(fresh)

# --- Кандидаты: сводка по Т1 ---
g = collections.OrderedDict()
for r in full:
    g.setdefault(r['Препарат (новый из схемы)'], []).append(r)
cand_rows = []
for name, rr in g.items():
    inn = next((r['МНН'] for r in rr if r['МНН']), '')
    code = next((r['Кодовое название'] for r in rr if r['Кодовое название']), '')
    ncts = sorted({r['NCT'] for r in rr})
    cand_rows.append({
        'Препарат (кандидат)': name, 'МНН': inn, 'Кодовое название': code,
        'Число исследований': len(ncts), 'ID исследований': '; '.join(ncts),
        'Фазы': '; '.join(sorted({r['Фаза'] for r in rr if r['Фаза']})),
        'Показания': '; '.join(sorted({str(r['Показание']) for r in rr})[:6])[:300],
        'Опубликованные значения (все фазы)': sum(len(by_cand.get(name,{}).get(ep,[])) for ep in EPS),
    })
df_cand = pd.DataFrame(cand_rows).sort_values('Число исследований', ascending=False).reset_index(drop=True)

# --- JP/CN ---
df_jp = pd.DataFrame(jpcn)
# --- Отсеянные ---
df_out = pd.read_csv(f'{ST}/../output/filtered_out_2026-12-03.csv') if False else pd.read_csv('/workspace/radar_run/output/filtered_out_2026-12-03.csv')

log = [
 dict(Параметр='Запуск', Значение=f'{TODAY}; окно 2026-09-03 – 2026-12-02 (period_days=90)'),
 dict(Параметр='Т1: отбор', Значение='исследования фаз 1-3, онкология, дата регистрации/публикации в реестре в окне; фильтры: завершённые до окна, одобренные FDA до окна, классы/режимы'),
 dict(Параметр='Т1: числа', Значение='1384 исследования -> 1563 строки (кандидат x исследование), 1257 кандидатов'),
 dict(Параметр='Т1: статусы конечных точек', Значente='нет секции результатов: NP (точка запланирована) / NR (не запланирована); с результатами: AVAILABLE / NOT_EXTRACTED'),
 dict(Параметр='Т2: отбор', Значение='первая публикация результатов (ResultsFirstPostDate) в окне; фазы 1-3, онкология, препараты/биопрепараты'),
 dict(Параметр='Т2: числа', Значente=f'{len(df_fresh)} исследований, у всех секция результатов заполнена; FDA-статус препаратов помечен, фильтр не применялся'),
 dict(Параметр='Колонки конечных точек', Значение='значения записаны в основные колонки OS/PFS/... ; если результатов самого исследования нет, но препарат имеет опубликованные значения (другие фазы) — они записаны в ту же колонку со статусом AVAILABLE (публикации препарата) и PMID; результаты самого NCT — AVAILABLE без пометки'),
 dict(Параметр='PubMed-слой', Значение=f'esearch+efetch по 1257 кандидатам: публикации у 441, {len(df_pub)} значений после отсева служебных предложений; значения дословно, с PMID/URL'),
 dict(Параметр='Время этапов', Значение='A загрузка 1068 карточек + разбор: 412 c; B свежие результаты: 824 c; C PubMed: 1740 c; итого ~50 мин'),
 dict(Параметр='МНН', Значение='из экспериментальной схемы (колонка «Использован ли поиск»); веб-поиск с URL-доказательством выполнялся на пилоте для 17 кодов; коды без МН — честный пробел'),
 dict(Параметр='Дата загрузки', Значение=f'{TODAY} (дата запуска; даты событий — из реестров раздельно)'),
]
df_log = pd.DataFrame(log)

path = '/workspace/radar_run/output/full_run_2026-12-03_v3.xlsx'
with pd.ExcelWriter(path, engine='openpyxl') as w:
    df_cand.to_excel(w, sheet_name='Кандидаты', index=False)
    df_full.to_excel(w, sheet_name='Т1 Регистрация (90 дней)', index=False)
    df_fresh.to_excel(w, sheet_name='Т2 Свежие результаты', index=False)
    df_pub.to_excel(w, sheet_name='Публикации (все фазы)', index=False)
    df_jp.to_excel(w, sheet_name='События JP_CN', index=False)
    df_out.to_excel(w, sheet_name='Отсеянные', index=False)
    df_log.to_excel(w, sheet_name='Лог', index=False)
print('saved:', path)
print('Кандидаты:', len(df_cand), '| Т1:', len(df_full), '| Т2:', len(df_fresh),
      '| Публикации:', len(df_pub), '| JP/CN:', len(df_jp), '| Отсеянные:', len(df_out))
