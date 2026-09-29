# -*- coding: utf-8 -*-
"""パラメータシート（HTML）を SIer 標準様式の Excel ブックに変換する。"""
import re, html as ihtml
from html.parser import HTMLParser
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.comments import Comment

SRC_PARAM = '02_parameter_sheet.html'
SRC_SRC = '03_source_list.html'
SRC_INDEX = 'index.html'
OUT = '02_パラメータシート_Windows端末キッティング方式.xlsx'

F_JP = '游ゴシック'
C_HEAD = '1F4E79'
C_SUB = 'DCE3EC'
C_BAND = 'F4F7FA'
C_WARN = 'FFF2CC'
C_NG = 'FBE4E4'
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------------- HTML → 行データ ----------------
class TableGrab(HTMLParser):
    """table.tbl / table 内の行をテキストで取り出す。"""

    def __init__(self, want_class=None):
        super().__init__(convert_charrefs=True)
        self.want = want_class
        self.tables, self.cur, self.row, self.cell = [], None, None, None
        self.depth_tbl = 0
        self.row_cls = ''

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == 'table':
            cls = a.get('class', '').split()
            self.cur = {'rows': []} if (self.want is None or self.want in cls) else None
            self.depth_tbl += 1
        elif tag == 'tr' and self.cur is not None:
            self.row = []
            self.row_cls = a.get('class', '')
        elif tag in ('td', 'th') and self.cur is not None:
            self.cell = {'txt': [], 'head': tag == 'th', 'href': None}
        elif tag == 'a' and self.cell is not None:
            self.cell['href'] = a.get('href')
        elif tag == 'br' and self.cell is not None:
            self.cell['txt'].append(' ')

    def handle_endtag(self, tag):
        if tag in ('td', 'th') and self.cell is not None and self.row is not None:
            txt = re.sub(r'\s+', ' ', ''.join(self.cell['txt'])).strip()
            self.row.append({'t': txt, 'head': self.cell['head'], 'href': self.cell['href']})
            self.cell = None
        elif tag == 'tr' and self.cur is not None and self.row is not None:
            self.cur['rows'].append({'cells': self.row, 'cls': self.row_cls})
            self.row = None
        elif tag == 'table':
            if self.cur is not None:
                self.tables.append(self.cur)
            self.cur = None
            self.depth_tbl -= 1

    def handle_data(self, data):
        if self.cell is not None:
            self.cell['txt'].append(data)


def grab(path, want='tbl'):
    p = TableGrab(want)
    p.feed(open(path, encoding='utf-8').read())
    return p.tables


# ---- パラメータ 477 行 ----
ptables = grab(SRC_PARAM, 'tbl')
prows = max(ptables, key=lambda t: len(t['rows']))['rows']
GROUP_RE = re.compile(r'^([A-Z]{3})｜(.+?)（(\d+) 件）$')

params, groups, cur_group = [], [], None
for r in prows:
    cells = r['cells']
    if r['cls'] == 'grp' or (len(cells) == 1 and GROUP_RE.match(cells[0]['t'])):
        m = GROUP_RE.match(cells[0]['t'])
        if m:
            cur_group = (m.group(1), m.group(2), int(m.group(3)))
            groups.append(cur_group)
        continue
    if len(cells) < 7 or cells[0]['head']:
        continue
    pid = cells[0]['t']
    if not re.match(r'^[A-Z]{3}-\d{3}$', pid):
        continue
    body = ' '.join(c['t'] for c in cells[1:])
    flags = []
    for f in ('変更不可', '未確認', '非サポート'):
        if f in body:
            flags.append(f)
    params.append({
        'grp': pid[:3],
        'grpname': cur_group[1] if cur_group else '',
        'id': pid,
        'name': cells[1]['t'],
        'default': cells[2]['t'],
        'range': cells[3]['t'],
        'unit': cells[4]['t'],
        'scope': cells[5]['t'],
        'src': cells[6]['t'],
        'flag': '／'.join(flags),
    })

# ---- 出典 51 件 ----
srows = []
for t in grab(SRC_SRC, 'tbl'):
    for r in t['rows']:
        c = r['cells']
        if len(c) >= 5 and re.match(r'^S-\d{2}$', c[0]['t']):
            url = c[4]['href'] or ''
            body = c[4]['t']
            disp = body.split(' ')[0]
            ref = body[len(disp):].strip()
            srows.append({'id': c[0]['t'], 'title': c[1]['t'], 'date': c[2]['t'],
                          'how': c[3]['t'], 'url': url, 'ref': ref})
SRCMAP = {s['id']: s for s in srows}

# ---- 区分サマリ（index.html の区分一覧）----
gsummary = {}
for t in grab(SRC_INDEX, 'tbl'):
    for r in t['rows']:
        c = r['cells']
        if len(c) == 4 and re.match(r'^[A-Z]{3}$', c[0]['t']):
            gsummary[c[0]['t']] = {'target': c[1]['t'], 'n': c[2]['t'], 'desc': c[3]['t']}

print('params=%d groups=%d sources=%d summary=%d' % (len(params), len(groups), len(srows), len(gsummary)))

# ---------------- ブック生成 ----------------
wb = Workbook()
wb.calculation.fullCalcOnLoad = True


def style_header(ws, row, ncol, height=30):
    for i in range(1, ncol + 1):
        c = ws.cell(row=row, column=i)
        c.font = Font(name=F_JP, size=9, bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor=C_HEAD)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = height


def page_setup(ws, cols, landscape=True, repeat='1:1'):
    ws.page_setup.orientation = 'landscape' if landscape else 'portrait'
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = False
    if repeat:
        ws.print_title_rows = repeat
    ws.oddFooter.center.text = "WKT-PARAM-2026-01 v1.4　&P / &N"
    ws.oddFooter.center.size = 8
    ws.oddFooter.center.font = F_JP
    ws.oddHeader.left.text = "Windows OS 端末キッティング方式　パラメータシート"
    ws.oddHeader.left.size = 8
    ws.oddHeader.left.font = F_JP
    ws.sheet_view.showGridLines = False


# ========== 00_表紙 ==========
ws = wb.active
ws.title = '00_表紙'
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 3
ws.column_dimensions['B'].width = 22
ws.column_dimensions['C'].width = 95

def put(r, k, v, bold_v=False):
    ws.cell(row=r, column=2, value=k).font = Font(name=F_JP, size=10, bold=True)
    ws.cell(row=r, column=2).fill = PatternFill('solid', fgColor=C_SUB)
    ws.cell(row=r, column=2).alignment = Alignment(vertical='center')
    ws.cell(row=r, column=2).border = BORDER
    c = ws.cell(row=r, column=3, value=v)
    c.font = Font(name=F_JP, size=10, bold=bold_v)
    c.alignment = Alignment(vertical='center', wrap_text=True)
    c.border = BORDER

ws.cell(row=2, column=2, value='PARAMETER SHEET').font = Font(name=F_JP, size=9, bold=True, color='2B6CB0')
t1 = ws.cell(row=3, column=2, value='Windows OS 端末（パソコン）キッティング方式')
t1.font = Font(name=F_JP, size=18, bold=True, color='16202C')
t2 = ws.cell(row=4, column=2, value='パラメータシート（第II編）')
t2.font = Font(name=F_JP, size=18, bold=True, color='16202C')
ws.row_dimensions[3].height = 26
ws.row_dimensions[4].height = 26

r = 6
for k, v in [
    ('文書番号', 'WKT-PARAM-2026-01（v1.4）'),
    ('文書種別', 'パラメータシート（第II編）'),
    ('作成日', '2026-09-19'),
    ('版数', 'v1.4'),
    ('作成者', '導入推進担当'),
    ('収録件数', '18 区分・477 パラメータ'),
    ('関連文書', '第I編 技術仕様書（WKT-SPEC-2026-01）／別冊 出典一覧表（WKT-SRC-2026-01）'),
    ('出典方針', 'Microsoft 公式ドキュメント（Microsoft Learn）51 件のみ。参照日はすべて 2026-09-19。'),
    ('取扱区分', '社外秘'),
]:
    put(r, k, v)
    r += 1

r += 1
ws.cell(row=r, column=2, value='シート構成').font = Font(name=F_JP, size=11, bold=True, color=C_HEAD)
r += 1
sheets = [
    ('00_表紙', '本シート。文書情報・シート構成・凡例・改訂履歴。'),
    ('01_パラメータ一覧', '全 477 パラメータ。区分・ID・既定値・設定可能範囲・単位・適用スコープ・出典の 12 列。オートフィルター／ウィンドウ枠固定つき。'),
    ('02_区分別サマリ', '18 区分の件数（COUNTIF で自動集計）と主な収録内容。'),
    ('03_要確認一覧', '「未確認」「非サポート」「変更不可」を含むパラメータの抽出。設計レビューの確認対象。'),
    ('04_出典一覧', '出典 51 件の書誌情報と URL。パラメータの出典 ID から追跡する。'),
]
for name, desc in sheets:
    ws.cell(row=r, column=2, value=name).font = Font(name=F_JP, size=10, bold=True)
    ws.cell(row=r, column=2).border = BORDER
    ws.cell(row=r, column=2).fill = PatternFill('solid', fgColor=C_BAND)
    c = ws.cell(row=r, column=3, value=desc)
    c.font = Font(name=F_JP, size=10)
    c.alignment = Alignment(vertical='center', wrap_text=True)
    c.border = BORDER
    r += 1

r += 1
ws.cell(row=r, column=2, value='凡例').font = Font(name=F_JP, size=11, bold=True, color=C_HEAD)
r += 1
for k, v in [
    ('変更不可', '設定変更できない値。設計値として指定しても効果がない。'),
    ('未確認', 'Microsoft 公式ドキュメントで原文を確認できていない値。採用前に一次情報で確認すること。'),
    ('非サポート', 'Microsoft がサポートしないと明記している構成。採用してはならない。'),
    ('—', '該当なし・既定値なし。'),
]:
    ws.cell(row=r, column=2, value=k).font = Font(name=F_JP, size=10, bold=True)
    ws.cell(row=r, column=2).fill = PatternFill('solid', fgColor=C_WARN if k in ('未確認',) else (C_NG if k == '非サポート' else C_BAND))
    ws.cell(row=r, column=2).border = BORDER
    c = ws.cell(row=r, column=3, value=v)
    c.font = Font(name=F_JP, size=10)
    c.alignment = Alignment(vertical='center', wrap_text=True)
    c.border = BORDER
    r += 1

r += 1
ws.cell(row=r, column=2, value='改訂履歴').font = Font(name=F_JP, size=11, bold=True, color=C_HEAD)
r += 1
hdr = ['版数', '改訂日', '改訂内容']
ws.cell(row=r, column=2, value=hdr[0])
ws.cell(row=r, column=3, value='')
hr = r
ws.cell(row=hr, column=2, value='版数／改訂日').font = Font(name=F_JP, size=9, bold=True, color='FFFFFF')
ws.cell(row=hr, column=2).fill = PatternFill('solid', fgColor=C_HEAD)
ws.cell(row=hr, column=2).border = BORDER
ws.cell(row=hr, column=3, value='改訂内容').font = Font(name=F_JP, size=9, bold=True, color='FFFFFF')
ws.cell(row=hr, column=3).fill = PatternFill('solid', fgColor=C_HEAD)
ws.cell(row=hr, column=3).border = BORDER
for ver, note in [
    ('v1.0／2026-09-19', '初版作成。Microsoft 公式ドキュメント 51 件に基づき 18 区分・476 パラメータを収録。'),
    ('v1.1／2026-09-29', 'ADK-025（ADK 10.1.26100.9457（2026-09）のサポート OS）を追加し 477 パラメータへ。'
                        '出典 S-06 が 2026-09-22 に更新され新版が公開されていたため（この 1 件のみ参照日 2026-09-29）。'),
    ('v1.2／2026-09-29', 'SCC-005 の対象 Configuration Manager 版を 2509／2603／2609 に更新。'
                        '出典 S-23 が 2026-09-22 に更新されサポート表の列が変わったため（ADK 各版の可否は変更なし）。'
                        'あわせて S-17 を再取得し、SYS-019〜021 の記述を原文で確認（要約応答の制約を解消）。'),
    ('v1.3／2026-09-29', 'ADK-006 の値を「KB5079391 または KB5079489 以降」から「KB5079489 以降」へ更新。'
                        '出典 S-06 の 2026-09-22 更新版から KB5079391 の記載が無くなったため。'),
    ('v1.4／2026-09-29', 'WDS-012 を出典の記載に合わせて書き直した。S-25 は PowerShell 2.0 を「開発終了'
                        '（PowerShell 5.0 以降への移行を推奨）」として挙げており、同梱終了の時期や更新プログラム番号の記載は無い。'
                        '削除が明記されているのは S-50 の Windows 11 25H2 のみ。'),
]:
    r += 1
    ws.cell(row=r, column=2, value=ver).font = Font(name=F_JP, size=10)
    ws.cell(row=r, column=2).border = BORDER
    c = ws.cell(row=r, column=3, value=note)
    c.font = Font(name=F_JP, size=10)
    c.alignment = Alignment(wrap_text=True, vertical='center')
    c.border = BORDER
r += 1
for _ in range(1):
    ws.cell(row=r, column=2, value='').border = BORDER
    ws.cell(row=r, column=3, value='').border = BORDER
    r += 1

page_setup(ws, 3, landscape=False, repeat=None)

# ========== 01_パラメータ一覧 ==========
ws = wb.create_sheet('01_パラメータ一覧')
cols = [
    ('No', 6), ('区分', 7), ('区分名', 30), ('パラメータID', 12), ('パラメータ', 34),
    ('既定値', 18), ('設定可能範囲・上限', 58), ('単位', 7), ('適用スコープ', 13),
    ('区分フラグ', 14), ('出典ID', 11), ('出典URL', 52),
]
for i, (h, w) in enumerate(cols, start=1):
    ws.cell(row=1, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 1, len(cols), height=32)

band = False
prev = None
for n, p in enumerate(params, start=1):
    row = n + 1
    if prev != p['grp']:
        band = not band
        prev = p['grp']
    sid = re.split(r'[／/]', p['src'])[0].strip()
    url = SRCMAP.get(sid, {}).get('url', '')
    disp = url.replace('https://learn.microsoft.com/en-us/', '') if url else ''
    vals = [n, p['grp'], p['grpname'], p['id'], p['name'], p['default'], p['range'],
            p['unit'], p['scope'], p['flag'], p['src'], disp]
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = Font(name=F_JP, size=9)
        c.border = BORDER
        c.alignment = Alignment(
            vertical='top',
            wrap_text=i in (3, 5, 6, 7, 9, 12),
            horizontal='center' if i in (1, 2, 4, 8, 10, 11) else 'left',
        )
        if band:
            c.fill = PatternFill('solid', fgColor=C_BAND)
    if url:
        cell = ws.cell(row=row, column=12)
        cell.hyperlink = url
        cell.font = Font(name=F_JP, size=9, color='2B6CB0', underline='single')

last = len(params) + 1
ws.auto_filter.ref = f'A1:L{last}'
ws.freeze_panes = 'E2'
rng = f'E2:J{last}'
ws.conditional_formatting.add(rng, FormulaRule(formula=['ISNUMBER(SEARCH("未確認",$J2))'],
                                               fill=PatternFill(start_color=C_WARN, end_color=C_WARN, bgColor=C_WARN,
                                                                fill_type='solid'), stopIfTrue=False))
ws.conditional_formatting.add(rng, FormulaRule(formula=['ISNUMBER(SEARCH("非サポート",$J2))'],
                                               fill=PatternFill(start_color=C_NG, end_color=C_NG, bgColor=C_NG,
                                                                fill_type='solid'), stopIfTrue=False))
ws.cell(row=1, column=12).comment = Comment(
    'https://learn.microsoft.com/en-us/ を省いて表示している。セルのリンクは完全な URL を指す。複数の出典 ID がある場合は先頭の 1 件のリンクを張っている。', 'WKT', width=340, height=80)
ws.cell(row=1, column=10).comment = Comment(
    '本文中に「変更不可」「未確認」「非サポート」の表記を含む行に自動で付与した区分。\n'
    '未確認＝公式ドキュメントで原文を確認できていない値。', 'WKT', width=320, height=90)
page_setup(ws, len(cols))

# ========== 02_区分別サマリ ==========
ws = wb.create_sheet('02_区分別サマリ')
head = ['区分', '対象', '件数（自動集計）', '当初件数', '主な収録内容']
widths = [8, 30, 15, 10, 90]
for i, (h, w) in enumerate(zip(head, widths), start=1):
    ws.cell(row=1, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 1, len(head))
for n, (code, name, cnt) in enumerate(groups, start=2):
    g = gsummary.get(code, {})
    ws.cell(row=n, column=1, value=code)
    ws.cell(row=n, column=2, value=g.get('target', name))
    ws.cell(row=n, column=3, value=f'=COUNTIF(\'01_パラメータ一覧\'!$B$2:$B${last},$A{n})')
    ws.cell(row=n, column=4, value=cnt)
    ws.cell(row=n, column=5, value=g.get('desc', ''))
    for i in range(1, 6):
        c = ws.cell(row=n, column=i)
        c.font = Font(name=F_JP, size=9)
        c.border = BORDER
        c.alignment = Alignment(vertical='top', wrap_text=i in (2, 5),
                                horizontal='center' if i in (1, 3, 4) else 'left')
tot = len(groups) + 2
ws.cell(row=tot, column=2, value='合計').font = Font(name=F_JP, size=9, bold=True)
ws.cell(row=tot, column=3, value=f'=SUM(C2:C{tot - 1})').font = Font(name=F_JP, size=9, bold=True)
ws.cell(row=tot, column=4, value=f'=SUM(D2:D{tot - 1})').font = Font(name=F_JP, size=9, bold=True)
for i in range(1, 6):
    ws.cell(row=tot, column=i).border = BORDER
    ws.cell(row=tot, column=i).fill = PatternFill('solid', fgColor=C_SUB)
    ws.cell(row=tot, column=i).alignment = Alignment(horizontal='center' if i in (1, 3, 4) else 'left')
ws.cell(row=tot + 2, column=2,
        value='「件数（自動集計）」は 01_パラメータ一覧 の区分列を COUNTIF で数えた値。'
              '「当初件数」は作成時に各区分へ割り当てた件数で、両者は一致するのが正常。').font = Font(name=F_JP, size=9, color='44556A')
ws.freeze_panes = 'A2'
page_setup(ws, len(head))

# ========== 03_要確認一覧 ==========
ws = wb.create_sheet('03_要確認一覧')
head = ['No', '区分', 'パラメータID', 'パラメータ', '区分フラグ', '設定可能範囲・上限', '出典ID', '確認結果記入欄', '確認日', '確認者']
widths = [6, 7, 12, 34, 17, 58, 11, 26, 11, 11]
for i, (h, w) in enumerate(zip(head, widths), start=1):
    ws.cell(row=1, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 1, len(head), height=32)
flagged = [p for p in params if p['flag']]
for n, p in enumerate(flagged, start=1):
    row = n + 1
    vals = [n, p['grp'], p['id'], p['name'], p['flag'], p['range'], p['src'], '', '', '']
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = Font(name=F_JP, size=9)
        c.border = BORDER
        c.alignment = Alignment(vertical='top', wrap_text=i in (4, 6, 8),
                                horizontal='center' if i in (1, 2, 3, 5, 7, 9) else 'left')
        if i in (8, 9, 10):
            c.fill = PatternFill('solid', fgColor='FFFFCC')
dv = DataValidation(type='list', formula1='"未確認のまま,一次情報で確認済,設計に採用,対象外"', allow_blank=True)
ws.add_data_validation(dv)
dv.add(f'H2:H{len(flagged) + 1}')
ws.auto_filter.ref = f'A1:J{len(flagged) + 1}'
ws.freeze_panes = 'D2'
ws.cell(row=1, column=8).comment = Comment('黄色の 3 列は記入欄。レビュー時に確認結果・確認日・確認者を記録する。', 'WKT', width=300, height=70)
page_setup(ws, len(head))

# ========== 04_出典一覧 ==========
ws = wb.create_sheet('04_出典一覧')
head = ['出典ID', '原題', '文書更新日', '取得方法', 'URL', '主な参照箇所']
widths = [9, 50, 24, 16, 60, 78]
for i, (h, w) in enumerate(zip(head, widths), start=1):
    ws.cell(row=1, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 1, len(head), height=30)
for n, s in enumerate(srows, start=2):
    vals = [s['id'], s['title'], s['date'], s['how'], s['url'], s['ref']]
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=n, column=i, value=v)
        c.font = Font(name=F_JP, size=9)
        c.border = BORDER
        c.alignment = Alignment(vertical='top', wrap_text=i in (2, 3, 4, 5, 6),
                                horizontal='center' if i in (1, 3, 4) else 'left')
    if s['url']:
        c = ws.cell(row=n, column=5)
        c.hyperlink = s['url']
        c.font = Font(name=F_JP, size=9, color='2B6CB0', underline='single')
ws.auto_filter.ref = f'A1:F{len(srows) + 1}'
ws.freeze_panes = 'B2'
page_setup(ws, len(head))

wb.save(OUT)
print('written:', OUT, 'flagged=', len(flagged))
