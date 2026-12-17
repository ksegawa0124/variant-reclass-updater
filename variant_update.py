#!/usr/bin/env python3
"""
バリアント病原性分類の更新調査ツール

入力エクセル（遺伝子/転写産物/HGVS_c/HGVS_p/ACMG/ClinVar判定 などの列を持つ表）を読み、
  1. ClinVar の最新判定（集約判定・レビュー状況・最終評価日）を取得
  2. LitVar2 と PubMed で、そのバリアントを扱った論文を収集
  3. 表の判定との違い・最近の機能解析論文などをメモにまとめ
結果をエクセルに出力します。

使い方:
  python variant_update.py 入力.xlsx                 # 出力は 入力_update_YYYY-MM-DD.xlsx
  python variant_update.py 入力.xlsx -o 結果.xlsx --since 2025 --api-key XXXXX

必要なもの: Python 3.9+、openpyxl（pip install openpyxl）、NCBI へのインターネット接続
NCBI API キー（任意）を付けると速く動きます（https://www.ncbi.nlm.nih.gov/account/settings/）。
"""
import argparse, datetime, json, re, sys, time, urllib.parse, urllib.request
from collections import OrderedDict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

EUTILS = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/"
LITVAR = "https://www.ncbi.nlm.nih.gov/research/litvar2-api"
AA = {'Ala': 'A', 'Arg': 'R', 'Asn': 'N', 'Asp': 'D', 'Cys': 'C', 'Gln': 'Q', 'Glu': 'E', 'Gly': 'G', 'His': 'H', 'Ile': 'I',
      'Leu': 'L', 'Lys': 'K', 'Met': 'M', 'Phe': 'F', 'Pro': 'P', 'Ser': 'S', 'Thr': 'T', 'Trp': 'W', 'Tyr': 'Y', 'Val': 'V'}
ABBR = {'Pathogenic': 'P', 'Likely pathogenic': 'LP', 'Pathogenic/Likely pathogenic': 'P/LP', 'Uncertain significance': 'VUS',
        'Likely benign': 'LB', 'Benign': 'B', 'Benign/Likely benign': 'B/LB',
        'Conflicting classifications of pathogenicity': 'Conflicting', 'Conflicting interpretations of pathogenicity': 'Conflicting'}
SHEET_NORM = {'Pathogenic': 'P', 'Likely pathogenic': 'LP', 'Uncertain significance': 'VUS', 'Likely benign': 'LB',
              'Benign': 'B', '記載なし': '未登録', 'Conflicting': 'Conflicting'}
FUN = re.compile(r'function|electrophysiolog|patch.clamp|in vitro|mouse|mice|zebrafish|drosophila|knock|model|mechanis|'
                 r'characteriz|assay|structur|kinetic|gating|biochemical|cellular|expression stud|iPSC|organoid', re.I)
CASE = re.compile(r'case|patient|famil|report|cohort|sibling|proband|novel|clinical|phenotyp|exome|sequencing|diagnos|spectrum', re.I)

# ---------------------------------------------------------------- HTTP
class Api:
    def __init__(self, api_key=None, email=None):
        self.key, self.email = api_key, email
        self.wait = 0.12 if api_key else 0.4

    def get(self, url, ncbi=True):
        if ncbi and url.startswith(EUTILS):
            url += ('&api_key=' + self.key if self.key else '') + '&tool=variant_update' + ('&email=' + urllib.parse.quote(self.email) if self.email else '')
        for i in range(4):
            try:
                time.sleep(self.wait)
                with urllib.request.urlopen(url, timeout=60) as r:
                    return json.loads(r.read())
            except Exception as e:  # noqa
                err = e
                time.sleep(2 + 3 * i)
        print(f'  ! 取得失敗: {url[:100]} ({err})', file=sys.stderr)
        return None

# ---------------------------------------------------------------- helpers
def three_to_one(p):
    p = p.replace('Ter', '*')
    for k, v in AA.items():
        p = p.replace(k, v)
    return p

def norm_c(c):
    return re.sub(r'(dup|del)[ACGT]+$', r'\1', c)

def paper_type(t):
    f, c = bool(FUN.search(t)), bool(CASE.search(t))
    return '機能解析' if f and not c else '症例＋機能' if f and c else '症例報告/コホート' if c else 'その他'

def read_input(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    header = [str(c.value).strip() if c.value is not None else '' for c in ws[1]]
    def col(*names, default=None):
        for n in names:
            if n in header:
                return header.index(n)
        return default
    idx = dict(gene=col('遺伝子', 'Gene', default=0), tx=col('転写産物', 'Transcript', default=1),
               c=col('HGVS_c', 'HGVSc', default=2), p=col('HGVS_p', 'HGVSp', default=3),
               acmg=col('ACMG'), cv=col('ClinVar判定', 'ClinVar'))
    variants = OrderedDict()
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        g = lambda k: (str(r[idx[k]]).strip() if idx[k] is not None and idx[k] < len(r) and r[idx[k]] is not None else '')
        if not g('gene'):
            continue
        key = (g('gene'), g('c'))
        v = variants.setdefault(key, dict(gene=g('gene'), tx=g('tx'), c=g('c'), p=g('p').replace(' ', ''),
                                          acmg=g('acmg'), cv=g('cv'), rows=[]))
        v['rows'].append(i)
    return wb, ws, header, list(variants.values())

# ---------------------------------------------------------------- ClinVar
def clinvar_summary(api, ids):
    s = api.get(EUTILS + 'esummary.fcgi?db=clinvar&retmode=json&id=' + ','.join(ids))
    out = []
    for i in ids if s else []:
        d = s['result'].get(i, {})
        g = d.get('germline_classification', {})
        rs = [x['db_id'] for vs in d.get('variation_set', []) for x in vs.get('variation_xrefs', []) if x['db_source'] == 'dbSNP']
        pc = {x.strip() for x in (d.get('protein_change') or '').split(',') if x.strip()}
        al = [a for vs in d.get('variation_set', []) for a in vs.get('aliases', [])]
        out.append(dict(vcv=d.get('accession', ''), title=d.get('title', ''), cls=g.get('description', ''), pc=pc, aliases=al,
                        rev=g.get('review_status', ''), last=g.get('last_evaluated', ''), rs=rs,
                        traits=[t['trait_name'] for t in g.get('trait_set', [])]))
    return out

def clinvar_match(v, c):
    t, p = c['title'], v['p'].replace('*', 'Ter')
    if v['c'] in t or norm_c(v['c']) in t:
        return True
    if p.startswith('p.'):
        core = p.split('fs')[0][2:]
        return f'({core}' in t or f'p.{core})' in t or f'p.{core}' in t
    return False

def search_clinvar(api, v):
    if not v['c'].startswith('c.'):
        return []
    tx = v['tx'].split('.')[0]
    p = v['p'].replace('*', 'Ter')
    terms = [f'{v["gene"]}[gene] AND "{v["c"]}"']
    if norm_c(v['c']) != v['c']:
        terms.append(f'{v["gene"]}[gene] AND "{norm_c(v["c"])}"')
    if p.startswith('p.'):
        terms.append(f'{v["gene"]}[gene] AND "{p.split("fs")[0]}"')
    if tx.startswith('NM_'):  # 遺伝子名が改名されている場合の保険
        terms.append(f'"{tx}" AND "{norm_c(v["c"])}"')
    for t in terms:
        r = api.get(EUTILS + 'esearch.fcgi?db=clinvar&retmode=json&retmax=20&term=' + urllib.parse.quote(t))
        ids = r['esearchresult']['idlist'] if r else []
        if ids:
            cs = clinvar_summary(api, ids)
            hits = [c for c in cs if clinvar_match(v, c)]
            if not hits and v['p'].startswith('p.') and 'fs' not in v['p']:
                # 別の転写産物で登録されている場合（例: MECP2 NM_004992 c.473C>T = NM_001110792 c.509C>T）
                sp = three_to_one(v['p'])[2:]
                hits = [c for c in cs if sp in c['pc']]
            if hits:
                return hits
    return []

# ---------------------------------------------------------------- Literature
def search_literature(api, v, cv):
    res = dict(match=[], abstract=[], rs=[])
    if not v['c'].startswith('c.'):
        return res
    names = {v['c'], norm_c(v['c'])}
    if v['p'].startswith('p.'):
        s = three_to_one(v['p'])
        names |= {s, s.replace('*', 'X'), v['p'], (s.split('fs')[0] + 'fs') if 'fs' in s else s}
    genes = {v['gene']} | {re.search(r'\(([^)]+)\)', c['title']).group(1) for c in cv if re.search(r'\(([^)]+)\)', c['title'])}
    ids = {}
    for g in genes:
        for n in names:
            for x in api.get(LITVAR + '/variant/autocomplete/?query=' + urllib.parse.quote(f'{g} {n}'), ncbi=False) or []:
                if g in x.get('gene', []) and (x.get('name') in names or x.get('hgvs') in names):
                    ids[x['_id']] = x
    pm = set()
    for i in ids:
        r = api.get(LITVAR + '/variant/get/' + urllib.parse.quote(i, safe='') + '/publications', ncbi=False)
        pm |= set(map(str, (r or {}).get('pmids', [])))
    res['match'] = sorted(pm)
    m = re.match(r'p\.([A-Z][a-z]{2})(\d+)([A-Z][a-z]{2})$', v['p'])
    if m and m.group(3) in AA:
        s, l = AA[m.group(1)] + m.group(2) + AA[m.group(3)], m.group(1) + m.group(2) + m.group(3)
        q = f'{v["gene"]}[tiab] AND ({s}[tiab] OR {l}[tiab] OR "p.{s}"[tiab] OR "p.{l}"[tiab])'
        r = api.get(EUTILS + 'esearch.fcgi?db=pubmed&retmode=json&retmax=50&term=' + urllib.parse.quote(q))
        res['abstract'] = [p for p in (r['esearchresult']['idlist'] if r else []) if p not in pm]
    for rs in {r for c in cv for r in c['rs']}:
        if f'litvar@rs{rs}##' in ids:
            continue
        r = api.get(LITVAR + '/variant/get/' + urllib.parse.quote(f'litvar@rs{rs}##', safe='') + '/publications', ncbi=False)
        res['rs'] += [p for p in map(str, (r or {}).get('pmids', [])) if p not in pm and p not in res['abstract']]
    return res

def pubmed_meta(api, pmids):
    meta, pmids = {}, sorted(set(pmids))
    for i in range(0, len(pmids), 150):
        x = api.get(EUTILS + 'esummary.fcgi?db=pubmed&retmode=json&id=' + ','.join(pmids[i:i + 150]))
        for p in pmids[i:i + 150]:
            d = (x or {}).get('result', {}).get(p, {})
            meta[p] = dict(title=d.get('title', ''), year=(d.get('pubdate') or '')[:4], journal=d.get('source', ''),
                           au=(d.get('authors') or [{}])[0].get('name', ''),
                           doi=next((a['value'] for a in d.get('articleids', []) if a['idtype'] == 'doi'), ''))
    return meta

# ---------------------------------------------------------------- judgement
def compare(v, cur):
    old = SHEET_NORM.get(v['cv'], v['cv']) or '（空欄）'
    if not v['c'].startswith('c.') or old == cur or (old == '（空欄）' and cur == '未登録'):
        return ''
    if old == '（空欄）':
        return '表が空欄（記入推奨）'
    if {old, cur} <= {'P', 'P/LP'} or (old == 'LP' and cur == 'P/LP'):
        return '軽微（P/LP表記）'
    return '変化あり'

def make_note(v, c, cur, change, papers, meta, since):
    notes = []
    if change == '変化あり':
        notes.append(f'ClinVar: 表「{v["cv"] or "空欄"}」→ 現在「{cur}」（{c["rev"] if c else ""}）')
    if c and '=)' in c['title'] and v['p'].startswith('p.') and not v['p'].endswith('='):
        notes.append(f'ClinVarでは同義置換（{c["title"].split("(")[-1].rstrip(")")}）。表のHGVS_p「{v["p"]}」と不一致：塩基表記の確認が必要')
    if c and v['c'] not in c['title'] and norm_c(v['c']) not in c['title']:
        notes.append(f'ClinVar上の表記: {c["title"]}')
    if v['acmg'] in ('P', 'LP') and cur in ('VUS', 'LB', 'B'):
        notes.append(f'表はACMG {v["acmg"]}、ClinVarは{cur}：根拠の再確認を推奨')
    rec = [p for p in papers if meta.get(p, {}).get('year', '') >= str(since)]
    fun = [p for p in rec if '機能' in paper_type(meta[p]['title'])]
    if fun:
        notes.append(f'{since}年以降の機能解析を含む論文: PMID ' + ', '.join(fun))
    elif rec:
        notes.append(f'{since}年以降の論文: PMID ' + ', '.join(rec[:5]) + (' ほか' if len(rec) > 5 else ''))
    if not v['c'].startswith('c.'):
        notes.append('CNVなどのため自動検索の対象外')
    return ' / '.join(notes)

# ---------------------------------------------------------------- run (CLI / Web 共通)
def run(src, since=None, api_key=None, email=None, progress=None, source_name=''):
    """src: ファイルパスまたはファイルオブジェクト。progress(i, n, text) で進捗を通知。
    戻り値: (openpyxl.Workbook, 集計dict)"""
    since = since or datetime.date.today().year - 1
    today = datetime.date.today().isoformat()
    api = Api(api_key, email)
    wb_in, ws_in, header, V = read_input(src)
    for n, v in enumerate(V, 1):
        if progress:
            progress(n - 1, len(V), f'{v["gene"]} {v["c"]}')
        v['clinvar'] = search_clinvar(api, v)
        v['lit'] = search_literature(api, v, v['clinvar'])
    if progress:
        progress(len(V), len(V), 'PubMed 書誌情報を取得中')
    meta = pubmed_meta(api, [p for v in V for k in ('match', 'abstract', 'rs') for p in v['lit'][k]])
    rows, papers, by_row = [], [], {}
    for v in V:
        c = v['clinvar'][0] if v['clinvar'] else None
        cur = ABBR.get(c['cls'], c['cls']) if c else ('—' if not v['c'].startswith('c.') else '未登録')
        change = compare(v, cur)
        spa = v['lit']['match'] + v['lit']['abstract']
        for src, lst in (('バリアント一致(LitVar)', v['lit']['match']), ('抄録に記載(PubMed)', v['lit']['abstract']),
                         ('同一位置rsID(別アレル含む可能性)', v['lit']['rs'])):
            for p in lst:
                m = meta.get(p, {})
                papers.append([v['gene'], v['c'], v['p'], src, p, m.get('year', ''), m.get('au', ''), m.get('title', ''),
                               m.get('journal', ''), m.get('doi', ''), paper_type(m.get('title', '')), f'https://pubmed.ncbi.nlm.nih.gov/{p}/'])
        last = c['last'][:10].replace('/', '-') if c and c['last'] and not c['last'].startswith('1/') else ''
        link = f'https://www.ncbi.nlm.nih.gov/clinvar/variation/{int(c["vcv"][3:])}/' if c else ''
        note = make_note(v, c, cur, change, spa, meta, since)
        rows.append([v['gene'], v['tx'], v['c'], v['p'], ', '.join(map(str, v['rows'])), v['acmg'], v['cv'] or '（空欄）', cur,
                     c['rev'] if c else '', last, c['vcv'] if c else '', link, change, len(spa),
                     sum('機能' in paper_type(meta.get(p, {}).get('title', '')) for p in spa),
                     sum(meta.get(p, {}).get('year', '') >= str(since) for p in spa), len(v['lit']['rs']), note])
        for r in v['rows']:
            by_row[r] = (cur, change, len(spa), note)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'バリアント別まとめ'
    ws.append(['遺伝子', '転写産物', 'HGVS_c', 'HGVS_p', '元の表の行', 'ACMG(表)', 'ClinVar判定(表)', f'ClinVar判定({today})',
               'レビュー状況', 'ClinVar最終評価日', 'VCV', 'ClinVarリンク', 'ClinVar変化', '該当論文数', 'うち機能解析を含む',
               f'うち{since}年以降', '同一位置rsIDの論文数(参考)', 'メモ'])
    for r in rows:
        ws.append(r)
    ws2 = wb.create_sheet('論文リスト')
    ws2.append(['遺伝子', 'HGVS_c', 'HGVS_p', '検出方法', 'PMID', '年', '筆頭著者', 'タイトル', '雑誌', 'DOI', '種類(タイトルから推定)', 'PubMedリンク'])
    for p in sorted(papers, key=lambda x: (x[0], x[1], x[3], -int(x[5] or 0))):
        ws2.append(p)
    ws3 = wb.create_sheet('元の表＋更新')
    ws3.append(header + [f'ClinVar判定({today})', 'ClinVar変化', '該当論文数', 'メモ'])
    for i, r in enumerate(ws_in.iter_rows(min_row=2, values_only=True), start=2):
        ws3.append(list(r) + list(by_row.get(i, ('', '', '', ''))))
    ws4 = wb.create_sheet('調査方法')
    for l in [f'調査日: {today}　入力: {source_name}',
              'ClinVar: E-utilities で「遺伝子[gene] AND c.表記」→ 表記ゆれ(dupA→dup) → p.表記 → 転写産物番号 の順に検索。判定はVCV単位の集約判定。',
              '論文: LitVar2（本文中のバリアント記載を抽出）でバリアント一致の論文を取得。ミスセンスはPubMed抄録検索も併用。',
              '「同一位置rsID」の論文は同じ塩基位置の別の置換を扱う可能性があるため参考扱い。',
              '「種類」はタイトルの語句からの自動推定。採否には本文確認が必要。',
              'CNV（HGVS_cがc.で始まらない行）は自動検索の対象外。',
              '転写産物の番号付けが異なる論文は拾えない場合あり。']:
        ws4.append([l])
    ws4.column_dimensions['A'].width = 140
    head, yellow = PatternFill('solid', fgColor='DDEBF7'), PatternFill('solid', fgColor='FFF2CC')
    for w in (ws, ws2, ws3):
        for cell in w[1]:
            cell.font, cell.fill = Font(bold=True), head
            cell.alignment = Alignment(wrap_text=True, vertical='top')
        w.freeze_panes, w.auto_filter.ref = 'A2', w.dimensions
    for r in ws.iter_rows(min_row=2):
        if r[12].value == '変化あり' or (r[17].value and 'ClinVar上の表記' not in r[17].value):
            for cell in r:
                cell.fill = yellow
    for w, widths in ((ws, [10, 16, 18, 20, 10, 8, 14, 16, 30, 12, 14, 40, 12, 8, 8, 8, 10, 70]),
                      (ws2, [10, 18, 20, 22, 10, 6, 16, 70, 24, 28, 14, 38])):
        for i, x in enumerate(widths, 1):
            w.column_dimensions[get_column_letter(i)].width = x
    stats = dict(variants=len(V), changed=sum(r[12] == '変化あり' for r in rows), papers=len(papers),
                 rows=[dict(zip(['遺伝子', 'HGVS_c', 'HGVS_p', 'ClinVar判定(表)', 'ClinVar判定(現在)', '変化', '論文数', 'メモ'],
                                [r[0], r[2], r[3], r[6], r[7], r[12], r[13], r[17]])) for r in rows])
    return wb, stats


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('input')
    ap.add_argument('-o', '--output')
    ap.add_argument('--since', type=int, default=datetime.date.today().year - 1, help='「最近の論文」とみなす年（既定: 昨年）')
    ap.add_argument('--api-key', help='NCBI API キー（任意）')
    ap.add_argument('--email', help='NCBI へ伝える連絡先（任意）')
    a = ap.parse_args()
    out = a.output or re.sub(r'\.xlsx$', '', a.input) + f'_update_{datetime.date.today().isoformat()}.xlsx'
    wb, st = run(a.input, a.since, a.api_key, a.email, source_name=a.input,
                 progress=lambda i, n, t: print(f'[{i + 1}/{n}] {t}') if i < n else print(t))
    wb.save(out)
    print(f'保存しました: {out}（変化あり {st["changed"]}件、論文 {st["papers"]}件）')


if __name__ == '__main__':
    main()
