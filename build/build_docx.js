// 技術仕様書（HTML → 中間JSON）を SIer 標準様式の Word 文書に組版する
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, TabStopType,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, VerticalAlign,
  PageBreak, PageNumber, Header, Footer, TableOfContents, LevelFormat,
  convertMillimetersToTwip, TableLayoutType, PageOrientation, Tab,
} = require('docx');

const ROOT = path.resolve(__dirname, '..');
const data = JSON.parse(fs.readFileSync(path.join(ROOT, 'build/spec_blocks.json'), 'utf8'));

// ---------- 体裁の定数 ----------
const F_JP = '游ゴシック';
const F_MONO = 'Consolas';
const ACCENT = '1F4E79';
const ACCENT2 = '2B6CB0';
const LINE = 'BFBFBF';
const HEAD_BG = '1F4E79';
const SUB_BG = 'EAEEF3';
const NOTE_BG = 'EEF4FB';
const WARN_BG = 'FFF8E6';

const MARGIN = {
  top: convertMillimetersToTwip(20),
  bottom: convertMillimetersToTwip(20),
  left: convertMillimetersToTwip(22),
  right: convertMillimetersToTwip(18),
  header: convertMillimetersToTwip(12),
  footer: convertMillimetersToTwip(12),
};
const PAGE_W = 11906; // A4
const USABLE = PAGE_W - MARGIN.left - MARGIN.right; // 本文有効幅

const DOC_NO = 'WKT-SPEC-2026-01';
const DOC_TITLE = 'Windows OS 端末（パソコン）キッティング方式 技術仕様書';
const REV = 'v1.2';
const DATE = '2026-09-19（2026-09-29 改訂）';

// ---------- ラン生成 ----------
function runs(list, opt = {}) {
  const out = [];
  (list || []).forEach((r) => {
    const parts = String(r.text).split(new RegExp(String.fromCharCode(8232) + '|' + String.fromCharCode(10)));
    parts.forEach((p, i) => {
      out.push(new TextRun({
        text: p,
        bold: r.b || opt.bold || false,
        italics: r.i || false,
        font: r.code ? F_MONO : (opt.font || F_JP),
        size: opt.size || 21, // half-point: 21 = 10.5pt
        color: opt.color || (r.code ? '1F3864' : '000000'),
        shading: r.code ? { type: ShadingType.CLEAR, fill: 'F2F4F7' } : undefined,
        break: i > 0 ? 1 : undefined,
      }));
    });
  });
  return out;
}

function plain(text, opt = {}) {
  return runs([{ text, b: !!opt.bold, code: false, i: false }], opt);
}

// ---------- 表 ----------
function colWidths(tbl) {
  let n = 0;
  (tbl.head.concat(tbl.rows)).forEach((r) => {
    n = Math.max(n, r.reduce((a, c) => a + (c.span || 1), 0));
  });
  if (n === 0) return [];
  let w = (tbl.widths || []).slice(0, n);
  while (w.length < n) w.push(0);
  const spec = w.reduce((a, b) => a + b, 0);
  const zeros = w.filter((x) => x === 0).length;
  // px 指定のない列には残り幅を均等配分（px は概ね 1px≒13.3DXA 相当で比率のみ使用）
  const specDxa = spec > 0 ? Math.round(USABLE * 0.5 * (spec / (spec + zeros * 160))) : 0;
  let out;
  if (zeros === 0) {
    out = w.map((x) => Math.round((x / spec) * USABLE));
  } else if (spec === 0) {
    out = w.map(() => Math.round(USABLE / n));
  } else {
    const fixedTotal = Math.min(Math.round(USABLE * 0.78), Math.round(spec * 13.3));
    const rest = USABLE - fixedTotal;
    out = w.map((x) => (x > 0 ? Math.round((x / spec) * fixedTotal) : Math.round(rest / zeros)));
  }
  const diff = USABLE - out.reduce((a, b) => a + b, 0);
  out[out.length - 1] += diff;
  return out;
}

function cellPara(cell, isHead) {
  return new Paragraph({
    spacing: { before: 20, after: 20, line: 250 },
    alignment: isHead ? AlignmentType.CENTER : AlignmentType.LEFT,
    children: runs(cell.runs, {
      size: 18, // 9pt
      bold: isHead,
      color: isHead ? 'FFFFFF' : '000000',
    }),
  });
}

function buildTable(tbl) {
  const widths = colWidths(tbl);
  const border = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const rows = [];

  tbl.head.forEach((r) => {
    rows.push(new TableRow({
      tableHeader: true,
      children: r.map((c, i) => new TableCell({
        width: { size: widths[i] || Math.round(USABLE / r.length), type: WidthType.DXA },
        columnSpan: c.span > 1 ? c.span : undefined,
        shading: { type: ShadingType.CLEAR, fill: HEAD_BG, color: 'auto' },
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 40, bottom: 40, left: 80, right: 80 },
        children: [cellPara(c, true)],
      })),
    }));
  });

  tbl.rows.forEach((r) => {
    let ci = 0;
    rows.push(new TableRow({
      cantSplit: false,
      children: r.map((c) => {
        const span = c.span || 1;
        let w = 0;
        for (let k = 0; k < span; k++) w += widths[ci + k] || 0;
        ci += span;
        return new TableCell({
          width: { size: w || Math.round(USABLE / r.length), type: WidthType.DXA },
          columnSpan: span > 1 ? span : undefined,
          shading: c.head ? { type: ShadingType.CLEAR, fill: SUB_BG, color: 'auto' } : undefined,
          verticalAlign: VerticalAlign.TOP,
          margins: { top: 40, bottom: 40, left: 80, right: 80 },
          children: [cellPara(c, false)],
        });
      }),
    }));
  });

  return new Table({
    columnWidths: widths,
    width: { size: USABLE, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: {
      top: border, bottom: border, left: border, right: border,
      insideHorizontal: border, insideVertical: border,
    },
    rows,
  });
}

// ---------- 本文ブロック ----------
let listInstance = 100;

function blockToParas(b, inBox) {
  const out = [];
  switch (b.t) {
    case 'h1':
      out.push(new Paragraph({
        heading: HeadingLevel.HEADING_1,
        pageBreakBefore: true,
        children: runs(b.runs, { size: 28, bold: true, color: ACCENT }),
      }));
      break;
    case 'h2':
      out.push(new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: runs(b.runs, { size: 23, bold: true, color: '17405F' }),
      }));
      break;
    case 'h3':
      out.push(new Paragraph({
        heading: HeadingLevel.HEADING_3,
        children: runs(b.runs, { size: 21, bold: true, color: ACCENT2 }),
      }));
      break;
    case 'p':
      out.push(new Paragraph({
        spacing: { after: 100, line: 300 },
        indent: inBox ? { left: 200 } : undefined,
        shading: inBox ? { type: ShadingType.CLEAR, fill: inBox } : undefined,
        children: runs(b.runs),
      }));
      break;
    case 'tagline':
      out.push(new Paragraph({
        spacing: { before: 60, after: 240 },
        alignment: AlignmentType.RIGHT,
        children: runs(b.runs, { size: 17, color: '5A6B7D' }),
      }));
      break;
    case 'list': {
      const inst = ++listInstance;
      b.items.forEach((it) => {
        out.push(new Paragraph({
          numbering: { reference: b.ordered ? 'num-list' : 'bullet-list', level: 0, instance: inst },
          spacing: { after: 40, line: 290 },
          indent: inBox ? { left: 800, hanging: 300 } : undefined,
          shading: inBox ? { type: ShadingType.CLEAR, fill: inBox } : undefined,
          children: runs(it),
        }));
      });
      break;
    }
    case 'note':
    case 'warn': {
      const fill = b.t === 'warn' ? WARN_BG : NOTE_BG;
      const label = b.t === 'warn' ? '注意' : '補足';
      const inner = [];
      inner.push(new Paragraph({
        spacing: { before: 60, after: 40 },
        indent: { left: 200 },
        shading: { type: ShadingType.CLEAR, fill },
        children: plain(`【${label}】`, { bold: true, size: 19, color: b.t === 'warn' ? '7A5A12' : '1F4E79' }),
      }));
      b.blocks.forEach((ib) => inner.push(...blockToParas(ib, fill)));
      const border = { style: BorderStyle.SINGLE, size: 4, color: b.t === 'warn' ? 'E0B95C' : 'A9C4E4' };
      out.push(new Table({
        columnWidths: [USABLE],
        width: { size: USABLE, type: WidthType.DXA },
        layout: TableLayoutType.FIXED,
        borders: {
          top: border, bottom: border, right: border,
          left: { style: BorderStyle.SINGLE, size: 18, color: b.t === 'warn' ? 'E0B95C' : ACCENT2 },
          insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
          insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
        },
        rows: [new TableRow({
          children: [new TableCell({
            width: { size: USABLE, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, fill, color: 'auto' },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: inner,
          })],
        })],
      }));
      out.push(new Paragraph({ spacing: { after: 120 }, children: [] }));
      break;
    }
    case 'table':
      out.push(buildTable(b));
      out.push(new Paragraph({ spacing: { after: 160 }, children: [] }));
      break;
    default:
      break;
  }
  return out;
}

// ---------- 表紙 ----------
function coverRow(k, v) {
  const b = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  return new TableRow({
    children: [
      new TableCell({
        width: { size: 2200, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: SUB_BG, color: 'auto' },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: plain(k, { bold: true, size: 19 }) })],
      }),
      new TableCell({
        width: { size: 6000, type: WidthType.DXA },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: plain(v, { size: 19 }) })],
      }),
    ],
  });
}

function cover() {
  const b = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const metaRows = [
    coverRow('文書番号', `${DOC_NO}（${REV}）`),
    coverRow('文書種別', '技術仕様書（第I編）'),
    coverRow('作成日', DATE),
    coverRow('版数', REV),
    coverRow('作成者', '導入推進担当'),
    coverRow('関連文書', '第II編 パラメータシート（WKT-PARAM-2026-01）／別冊 出典一覧表（WKT-SRC-2026-01）'),
    coverRow('取扱区分', '社外秘'),
  ];
  return [
    new Paragraph({ spacing: { before: 2400, after: 0 }, children: [] }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 120 },
      children: plain('TECHNICAL SPECIFICATION', { size: 19, color: ACCENT2, bold: true }),
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 60 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 8 } },
      children: plain('Windows OS 端末（パソコン）', { size: 36, bold: true, color: '16202C' }),
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 1200 },
      children: plain('キッティング方式　技術仕様書', { size: 36, bold: true, color: '16202C' }),
    }),
    new Table({
      columnWidths: [2200, 6000],
      width: { size: 8200, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      alignment: AlignmentType.CENTER,
      borders: { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b },
      rows: metaRows,
    }),
    new Paragraph({ spacing: { before: 2000 }, alignment: AlignmentType.CENTER, children: plain('2026 年 9 月', { size: 21 }) }),
  ];
}

// ---------- 改訂履歴 ----------
function history() {
  const b = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const w = [1200, 1600, 4600, 1755];
  const head = ['版数', '改訂日', '改訂内容', '作成者'].map((t, i) => new TableCell({
    width: { size: w[i], type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: HEAD_BG, color: 'auto' },
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: plain(t, { bold: true, size: 18, color: 'FFFFFF' }) })],
  }));
  const REVISIONS = [
    ['v1.0', '2026-09-19', '初版作成。Microsoft 公式ドキュメント 51 件に基づき全 25 章を作成。', '導入推進担当'],
    ['v1.1', '2026-09-29', '第13章の ADK サポート表と第25章の年表で、対象 Configuration Manager 版を 2503／2509／2603 から 2509／2603／2609 へ更新（出典 S-23 の 2026-09-22 更新版を反映）。', '導入推進担当'],
    ['v1.2', '2026-09-29', '第6章と第25章の年表で、CVE-2026-25166 対応の ADK 必須パッチを「KB5079391 または KB5079489 以降」から「KB5079489 以降」へ更新（出典 S-06 の 2026-09-22 更新版を反映）。', '導入推進担当'],
  ];
  const cells = (r) => r.map((t, i) => new TableCell({
    width: { size: w[i], type: WidthType.DXA },
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    children: [new Paragraph({ children: plain(t, { size: 18 }) })],
  }));
  const empty = () => new TableRow({
    children: w.map((x) => new TableCell({
      width: { size: x, type: WidthType.DXA },
      margins: { top: 60, bottom: 60, left: 80, right: 80 },
      children: [new Paragraph({ children: plain(' ', { size: 18 }) })],
    })),
  });
  return [
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { after: 200 },
      children: plain('改訂履歴', { size: 28, bold: true, color: ACCENT }),
    }),
    new Table({
      columnWidths: w,
      width: { size: USABLE, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b },
      rows: [new TableRow({ tableHeader: true, children: head }),
        ...REVISIONS.map((r) => new TableRow({ children: cells(r) })), empty()],
    }),
  ];
}

// ---------- 文書情報 ----------
function docInfo() {
  const b = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const rows = data.meta.map(([k, v]) => new TableRow({
    children: [
      new TableCell({
        width: { size: 1900, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: SUB_BG, color: 'auto' },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: plain(k, { bold: true, size: 18 }) })],
      }),
      new TableCell({
        width: { size: USABLE - 1900, type: WidthType.DXA },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ spacing: { line: 260 }, children: plain(v, { size: 18 }) })],
      }),
    ],
  }));
  return [
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 400, after: 200 },
      children: plain('文書情報', { size: 28, bold: true, color: ACCENT }),
    }),
    new Table({
      columnWidths: [1900, USABLE - 1900],
      width: { size: USABLE, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b },
      rows,
    }),
  ];
}

// ---------- 組み立て ----------
const body = [];
data.blocks.forEach((b) => body.push(...blockToParas(b, null)));

const headerBar = new Header({
  children: [new Paragraph({
    tabStops: [{ type: TabStopType.RIGHT, position: USABLE }],
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 4 } },
    children: [
      ...plain(DOC_TITLE, { size: 16, color: '44556A' }),
      new TextRun({ children: [new Tab()] }),
      ...plain(`${DOC_NO}　${REV}`, { size: 16, color: '44556A' }),
    ],
  })],
});

const footerBar = new Footer({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 6, color: LINE, space: 4 } },
    children: [
      new TextRun({ text: '- ', size: 16, font: F_JP, color: '44556A' }),
      new TextRun({ children: [PageNumber.CURRENT], size: 16, font: F_JP, color: '44556A' }),
      new TextRun({ text: ' / ', size: 16, font: F_JP, color: '44556A' }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, font: F_JP, color: '44556A' }),
      new TextRun({ text: ' -', size: 16, font: F_JP, color: '44556A' }),
    ],
  })],
});

const doc = new Document({
  creator: '導入推進担当',
  title: DOC_TITLE,
  description: `${DOC_NO} ${REV}`,
  features: { updateFields: true },
  styles: {
    default: {
      document: {
        run: { font: F_JP, size: 21, color: '000000' },
        paragraph: { spacing: { line: 300, after: 80 } },
      },
      heading1: {
        run: { font: F_JP, size: 28, bold: true, color: ACCENT },
        paragraph: { spacing: { before: 240, after: 200 }, outlineLevel: 0 },
      },
      heading2: {
        run: { font: F_JP, size: 23, bold: true, color: '17405F' },
        paragraph: { spacing: { before: 280, after: 140 }, outlineLevel: 1 },
      },
      heading3: {
        run: { font: F_JP, size: 21, bold: true, color: ACCENT2 },
        paragraph: { spacing: { before: 220, after: 120 }, outlineLevel: 2 },
      },
    },
  },
  numbering: {
    config: [
      {
        reference: 'bullet-list',
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: '■', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 460, hanging: 240 } }, run: { color: ACCENT2, size: 16 } },
        }],
      },
      {
        reference: 'num-list',
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: '(%1)', alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 560, hanging: 340 } } },
        }],
      },
    ],
  },
  sections: [
    { // 表紙
      properties: {
        page: { margin: MARGIN, size: { width: 11906, height: 16838, orientation: PageOrientation.PORTRAIT } },
      },
      children: cover(),
    },
    { // 改訂履歴・文書情報・目次
      properties: {
        page: { margin: MARGIN, size: { width: 11906, height: 16838 } },
      },
      headers: { default: headerBar },
      footers: { default: footerBar },
      children: [
        ...history(),
        ...docInfo(),
        new Paragraph({ children: [new PageBreak()] }),
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          spacing: { after: 200 },
          children: plain('目次', { size: 28, bold: true, color: ACCENT }),
        }),
        new TableOfContents('目次', {
          hyperlink: true,
          headingStyleRange: '1-3',
          stylesWithLevels: [],
        }),
      ],
    },
    { // 本文
      properties: {
        page: {
          margin: MARGIN,
          size: { width: 11906, height: 16838 },
          pageNumbers: { start: 1 },
        },
      },
      headers: { default: headerBar },
      footers: { default: footerBar },
      children: body,
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  const out = path.join(ROOT, '01_技術仕様書_Windows端末キッティング方式.docx');
  fs.writeFileSync(out, buf);
  console.log('written:', out, (buf.length / 1024).toFixed(0) + 'KB');
});
