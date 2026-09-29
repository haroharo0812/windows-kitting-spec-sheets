# -*- coding: utf-8 -*-
"""01_technical_spec.html を Word 生成用の中間 JSON へ変換する。"""
import json, re, sys
from html.parser import HTMLParser

SRC = sys.argv[1] if len(sys.argv) > 1 else '01_technical_spec.html'
OUT = sys.argv[2] if len(sys.argv) > 2 else 'build/spec_blocks.json'

INLINE = {'strong', 'b', 'em', 'i', 'code', 'a', 'span', 'br'}


class Doc(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []          # 出力ブロック
        self.stack = []           # 要素スタック（タグ名, 属性dict）
        self.mode = None          # 現在収集中のブロック種別
        self.runs = []            # 収集中のインラインラン
        self.fmt = {'b': 0, 'code': 0, 'i': 0}
        self.list_stack = []      # [{'ordered':bool,'items':[]}]
        self.tbl = None
        self.row = None
        self.cell = None
        self.box = None           # note/warn の入れ物
        self.skip_depth = 0       # toc/nav/docmeta など読み飛ばし
        self.in_docmeta = False
        self.meta_rows = []
        self.title_lines = []
        self.in_h1 = False

    # ---------- ラン操作 ----------
    def flush_runs(self):
        runs = [r for r in self.runs if r['text'] != '']
        self.runs = []
        return runs

    def add_text(self, data):
        if self.skip_depth:
            return
        if self.in_h1:
            self.title_lines.append(data)
            return
        if self.mode is None and not self.list_stack and self.cell is None:
            return
        txt = re.sub(r'\s+', ' ', data)
        if not txt.strip() and not self.runs:
            return
        self.runs.append({
            'text': txt,
            'b': bool(self.fmt['b']),
            'code': bool(self.fmt['code']),
            'i': bool(self.fmt['i']),
        })

    # ---------- 開始タグ ----------
    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        cls = a.get('class', '')
        self.stack.append((tag, a))

        if self.skip_depth:
            if tag in ('div', 'nav', 'table', 'ol', 'ul'):
                self.skip_depth += 1
            return

        if tag == 'nav' or (tag == 'div' and 'toc' in cls.split()):
            self.skip_depth = 1
            return
        if tag == 'div' and 'docmeta' in cls.split():
            self.in_docmeta = True
            return
        if tag == 'footer':
            self.skip_depth = 1
            return

        if tag == 'h1':
            self.in_h1 = True
            return

        if self.in_docmeta:
            if tag == 'tr':
                self.row = []
            elif tag in ('th', 'td'):
                self.cell = []
                self.runs = []
            elif tag in INLINE:
                self._inline_start(tag, a)
            return

        if tag in ('h2', 'h3', 'h4'):
            self.mode = tag
            self.runs = []
            self.cur_id = a.get('id', '')
            return

        if tag == 'p':
            if 'tag' in cls.split():
                self.mode = 'tagline'
            else:
                self.mode = 'p'
            self.runs = []
            return

        if tag in ('ul', 'ol'):
            self.list_stack.append({'ordered': tag == 'ol', 'items': []})
            return

        if tag == 'li':
            self.mode = 'li'
            self.runs = []
            return

        if tag == 'div' and ('note' in cls.split() or 'warn' in cls.split()):
            self.box = {'t': 'warn' if 'warn' in cls.split() else 'note', 'blocks': []}
            return

        if tag == 'table':
            self.tbl = {'t': 'table', 'head': [], 'rows': [], 'widths': []}
            return
        if tag == 'tr':
            self.row = []
            return
        if tag in ('th', 'td'):
            self.cell = {'runs': [], 'head': tag == 'th', 'span': int(a.get('colspan', 1))}
            m = re.search(r'width:\s*(\d+)px', a.get('style', ''))
            if m and self.tbl is not None and tag == 'th':
                self.tbl['widths'].append(int(m.group(1)))
            elif m is None and self.tbl is not None and tag == 'th':
                self.tbl['widths'].append(0)
            self.runs = []
            return

        if tag in INLINE:
            self._inline_start(tag, a)

    def _inline_start(self, tag, a):
        if tag in ('strong', 'b'):
            self.fmt['b'] += 1
        elif tag in ('em', 'i'):
            self.fmt['i'] += 1
        elif tag == 'code':
            self.fmt['code'] += 1
        elif tag == 'br':
            self.runs.append({'text': ' ', 'b': False, 'code': False, 'i': False})
        elif tag == 'span':
            cls = a.get('class', '')
            if 'tag' in cls.split():
                self.runs.append({'text': '［', 'b': True, 'code': False, 'i': False})

    # ---------- 終了タグ ----------
    def handle_endtag(self, tag):
        while self.stack and self.stack[-1][0] != tag:
            self.stack.pop()
        a = self.stack.pop()[1] if self.stack else {}
        cls = a.get('class', '')

        if self.skip_depth:
            if tag in ('div', 'nav', 'table', 'ol', 'ul', 'footer'):
                self.skip_depth -= 1
            return

        if tag == 'h1':
            self.in_h1 = False
            return

        if self.in_docmeta:
            if tag in ('th', 'td'):
                self.cell = None
                self.row.append(self.flush_runs())
            elif tag == 'tr':
                self.meta_rows.append(self.row)
                self.row = None
            elif tag == 'div':
                self.in_docmeta = False
            elif tag in ('strong', 'b'):
                self.fmt['b'] = max(0, self.fmt['b'] - 1)
            elif tag == 'code':
                self.fmt['code'] = max(0, self.fmt['code'] - 1)
            elif tag in ('em', 'i'):
                self.fmt['i'] = max(0, self.fmt['i'] - 1)
            elif tag == 'span' and 'tag' in cls.split():
                self.runs.append({'text': '］', 'b': True, 'code': False, 'i': False})
            return

        if tag in ('strong', 'b'):
            self.fmt['b'] = max(0, self.fmt['b'] - 1)
            return
        if tag == 'code':
            self.fmt['code'] = max(0, self.fmt['code'] - 1)
            return
        if tag in ('em', 'i'):
            self.fmt['i'] = max(0, self.fmt['i'] - 1)
            return
        if tag == 'span':
            if 'tag' in cls.split():
                self.runs.append({'text': '］', 'b': True, 'code': False, 'i': False})
            return

        if tag in ('h2', 'h3', 'h4'):
            lvl = {'h2': 'h1', 'h3': 'h2', 'h4': 'h3'}[tag]
            self.emit({'t': lvl, 'runs': self.flush_runs(), 'id': getattr(self, 'cur_id', '')})
            self.mode = None
            return

        if tag == 'p':
            runs = self.flush_runs()
            if runs:
                self.emit({'t': 'tagline' if self.mode == 'tagline' else 'p', 'runs': runs})
            self.mode = None
            return

        if tag == 'li':
            runs = self.flush_runs()
            if self.list_stack and runs:
                self.list_stack[-1]['items'].append(runs)
            self.mode = None
            return

        if tag in ('ul', 'ol'):
            if self.list_stack:
                lst = self.list_stack.pop()
                if lst['items']:
                    self.emit({'t': 'list', 'ordered': lst['ordered'], 'items': lst['items']})
            return

        if tag in ('th', 'td'):
            if self.cell is not None:
                self.cell['runs'] = self.flush_runs()
                self.row.append(self.cell)
                self.cell = None
            return

        if tag == 'tr':
            if self.row is not None and self.tbl is not None:
                if self.row and all(c['head'] for c in self.row):
                    self.tbl['head'].append(self.row)
                else:
                    self.tbl['rows'].append(self.row)
            self.row = None
            return

        if tag == 'table':
            if self.tbl is not None:
                self.emit(self.tbl)
                self.tbl = None
            return

        if tag == 'div':
            if self.box is not None:
                self.emit_box()
            return

    # ---------- 出力 ----------
    def emit(self, blk):
        if self.box is not None and blk['t'] != 'boxend':
            self.box['blocks'].append(blk)
        else:
            self.blocks.append(blk)

    def emit_box(self):
        box = self.box
        self.box = None
        self.blocks.append(box)

    def handle_data(self, data):
        self.add_text(data)


html = open(SRC, encoding='utf-8').read()
d = Doc()
d.feed(html)

meta = []
for r in d.meta_rows:
    if len(r) >= 2:
        k = ''.join(x['text'] for x in r[0]).strip()
        v = ''.join(x['text'] for x in r[1]).strip().replace(' ', ' ')
        meta.append([k, v])

out = {
    'title': [t.strip() for t in ''.join(d.title_lines).split(' ') if t.strip()] or
             [x.strip() for x in re.sub('<[^>]+>', '\n', re.search(r'<h1>(.*?)</h1>', html, re.S).group(1)).split('\n') if x.strip()],
    'meta': meta,
    'blocks': d.blocks,
}
json.dump(out, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print('blocks:', len(d.blocks))
from collections import Counter
print(Counter(b['t'] for b in d.blocks))
print('meta:', meta)
print('title:', out['title'])
