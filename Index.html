const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, LevelFormat, TabStopType,
  TabStopPosition, PageBreak, UnderlineType
} = require('docx');
const fs = require('fs');

const W = 9360;
const DARK = "1A1A2E";
const ACCENT = "2E5BBA";
const LIGHT_BLUE = "E8EEF8";
const LIGHT_GRAY = "F5F5F5";
const MID_GRAY = "CCCCCC";
const AMBER = "B8860B";
const AMBER_BG = "FFF8E1";
const RED = "A32D2D";
const RED_BG = "FDEAEA";
const GREEN = "2E7D32";
const GREEN_BG = "E8F5E9";
const TEAL = "0F6E56";
const TEAL_BG = "E0F2ED";

const border = { style: BorderStyle.SINGLE, size: 1, color: MID_GRAY };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 6 } },
    children: [new TextRun({ text, font: "Arial", size: 32, bold: true, color: DARK })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 120 },
    children: [new TextRun({ text, font: "Arial", size: 26, bold: true, color: ACCENT })]
  });
}

function h3(text) {
  return new Paragraph({
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 22, bold: true, color: DARK })]
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 22, color: "333333", ...opts })]
  });
}

function rule(num, text, boldParts = []) {
  const runs = [];
  let remaining = text;
  const allBold = boldParts;
 
  runs.push(new TextRun({ text: num + "  ", font: "Arial Narrow", size: 20, bold: true, color: ACCENT }));

  if (allBold.length === 0) {
    runs.push(new TextRun({ text, font: "Arial", size: 22, color: "333333" }));
  } else {
    let cursor = 0;
    for (const bp of allBold) {
      const idx = text.indexOf(bp, cursor);
      if (idx === -1) continue;
      if (idx > cursor) runs.push(new TextRun({ text: text.slice(cursor, idx), font: "Arial", size: 22, color: "333333" }));
      runs.push(new TextRun({ text: bp, font: "Arial", size: 22, bold: true, color: "333333" }));
      cursor = idx + bp.length;
    }
    if (cursor < text.length) runs.push(new TextRun({ text: text.slice(cursor), font: "Arial", size: 22, color: "333333" }));
  }

  return new Paragraph({
    spacing: { before: 80, after: 80 },
    indent: { left: 360, hanging: 360 },
    children: runs
  });
}

function callout(text, color = LIGHT_BLUE, borderColor = ACCENT) {
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [W],
    rows: [new TableRow({
      children: [new TableCell({
        borders: { top: noBorder, bottom: noBorder, right: noBorder, left: { style: BorderStyle.SINGLE, size: 12, color: borderColor } },
        shading: { fill: color, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 180, right: 120 },
        width: { size: W, type: WidthType.DXA },
        children: [new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text, font: "Arial", size: 20, italics: true, color: "444444" })] })]
      })]
    })]
  });
}

function spacer(n = 1) {
  return Array.from({ length: n }, () => new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun("")] }));
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function sectionTag(text, color = ACCENT) {
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [W],
    rows: [new TableRow({
      children: [new TableCell({
        borders: noBorders,
        shading: { fill: color, type: ShadingType.CLEAR },
        margins: { top: 100, bottom: 100, left: 200, right: 200 },
        width: { size: W, type: WidthType.DXA },
        children: [new Paragraph({
          spacing: { before: 0, after: 0 },
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text, font: "Arial", size: 26, bold: true, color: "FFFFFF" })]
        })]
      })]
    })]
  });
}

function statTable(stats) {
  const colW = Math.floor(W / stats.length);
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: stats.map(() => colW),
    rows: [
      new TableRow({
        children: stats.map(s => new TableCell({
          borders,
          shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 120, right: 120 },
          width: { size: colW, type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 }, children: [new TextRun({ text: s.val, font: "Arial", size: 36, bold: true, color: ACCENT })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: s.label, font: "Arial", size: 16, color: "666666" })] }),
          ]
        }))
      })
    ]
  });
}

function roleTable(roles) {
  const col1 = 2200, col2 = 1200, col3 = W - 2200 - 1200;
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [col1, col2, col3],
    rows: [
      new TableRow({
        children: [
          new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: col1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Role", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: col2, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Required?", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: col3, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Responsibilities", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
        ]
      }),
      ...roles.map((r, i) => new TableRow({
        children: [
          new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: col1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: r.role, font: "Arial", size: 20, bold: true, color: DARK })] })] }),
          new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: col2, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: r.req, font: "Arial", size: 20, bold: r.req === "Yes", color: r.req === "Yes" ? GREEN : "888888" })] })] }),
          new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: col3, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: r.desc, font: "Arial", size: 20, color: "333333" })] })] }),
        ]
      }))
    ]
  });
}

function scheduleRow(time, dur, label, desc, fill = "FFFFFF") {
  const c1 = 1100, c2 = 800, c3 = W - 1100 - 800;
  return new TableRow({
    children: [
      new TableCell({ borders, shading: { fill, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: time, font: "Arial Narrow", size: 20, bold: true, color: DARK })] })] }),
      new TableCell({ borders, shading: { fill, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c2, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: dur, font: "Arial", size: 18, color: "888888" })] })] }),
      new TableCell({ borders, shading: { fill, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c3, type: WidthType.DXA }, children: [
        new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: label, font: "Arial", size: 20, bold: true, color: DARK })] }),
        new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: desc, font: "Arial", size: 18, color: "555555" })] }),
      ] }),
    ]
  });
}

function crisisTable(crises) {
  const c1 = 900, c2 = 1800, c3 = W - c1 - c2;
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [c1, c2, c3],
    rows: [
      new TableRow({ children: [
        new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Tier", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
        new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c2, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Scope & Severity", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
        new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c3, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Example Events", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
      ]}),
      ...crises.map((c, i) => new TableRow({ children: [
        new TableCell({ borders, shading: { fill: c.fill, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c1, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: c.tier, font: "Arial", size: 22, bold: true, color: c.color })] })] }),
        new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c2, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: c.scope, font: "Arial", size: 20, color: "333333" })] })] }),
        new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c3, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: c.examples, font: "Arial", size: 20, color: "555555" })] })] }),
      ]}))
    ]
  });
}

function scoreTable() {
  const c1 = 2800, c2 = 1200, c3 = W - c1 - c2;
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [c1, c2, c3],
    rows: [
      new TableRow({ children: [
        new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Component", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
        new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c2, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Weight", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
        new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c3, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Notes", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
      ]}),
      ...[
        ["Cumulative Solvency Score", "50%", "Sum of end-of-round solvency scores across all 5 rounds"],
        ["Total Equity Growth", "25%", "Net change in equity from opening to final balance sheet"],
        ["Rationale & Form Quality", "15%", "Judge-scored across all submitted CFO Action Forms"],
        ["Analyst Challenge Score", "10%", "5-minute oral defense scored by judge panel at end of day"],
      ].map(([a, b, c], i) => new TableRow({ children: [
        new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c1, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: a, font: "Arial", size: 20, bold: true, color: DARK })] })] }),
        new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c2, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: b, font: "Arial", size: 22, bold: true, color: ACCENT })] })] }),
        new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: c3, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20, color: "555555" })] })] }),
      ]}))
    ]
  });
}

function formMock() {
  const c1 = 4680, c2 = W - 4680;
  const fieldRow = (label, val, fill = "FFFFFF") => new TableRow({ children: [
    new TableCell({ borders, shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, width: { size: c1, type: WidthType.DXA }, children: [
      new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: label, font: "Arial", size: 17, bold: true, color: "888888" })] }),
      new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: val, font: "Arial", size: 20, color: DARK })] }),
    ]}),
    new TableCell({ borders, shading: { fill, type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, width: { size: c2, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun("")]  })] }),
  ]});

  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [W],
    rows: [
      new TableRow({ children: [new TableCell({
        borders: noBorders,
        shading: { fill: DARK, type: ShadingType.CLEAR },
        margins: { top: 120, bottom: 120, left: 200, right: 200 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "MOCKSTOCK EXCHANGE", font: "Arial", size: 28, bold: true, color: "FFFFFF" })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "CFO ACTION FORM — Conference Round ____", font: "Arial", size: 20, color: "AAAAAA" })] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "COMPANY NAME", font: "Arial", size: 17, bold: true, color: "888888" })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "_________________________________________________", font: "Arial", size: 20, color: DARK })] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "ACTION TYPE  (circle one)", font: "Arial", size: 17, bold: true, color: "888888" })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Stock Issuance     Debt Management     Asset Sale     Dividend     R&D Investment     Acquisition     Layoff / Hire     Other: ______", font: "Arial", size: 20, color: DARK })] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "ACTION DETAILS — Describe the specific action: amount, quantity, rate, counterparty, or terms", font: "Arial", size: 17, bold: true, color: "888888" })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "_________________________________________________\n_________________________________________________", font: "Arial", size: 20, color: DARK })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "___________________________________________", font: "Arial", size: 20, color: DARK })] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "FINANCIAL RATIONALE — Why is this in the company's best interest? (min. 2 sentences required)", font: "Arial", size: 17, bold: true, color: "888888" })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "___________________________________________", font: "Arial", size: 20, color: DARK })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "___________________________________________", font: "Arial", size: 20, color: DARK })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "___________________________________________", font: "Arial", size: 20, color: DARK })] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "EXPECTED BALANCE SHEET IMPACT", font: "Arial", size: 17, bold: true, color: "888888" })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "___________________________________________", font: "Arial", size: 20, color: DARK })] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 10 }, children: [new TextRun({ text: "CFO SIGNATURE", font: "Arial", size: 17, bold: true, color: "888888" })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [
            new TextRun({ text: "Signed: _______________________________   ", font: "Arial", size: 20, color: DARK }),
            new TextRun({ text: "  Time Submitted: __________", font: "Arial", size: 20, color: DARK }),
          ] }),
        ]
      })] }),
      new TableRow({ children: [new TableCell({
        borders,
        shading: { fill: "FFFDE7", type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 160, right: 160 },
        width: { size: W, type: WidthType.DXA },
        children: [
          new Paragraph({ spacing: { before: 0, after: 10 }, children: [new TextRun({ text: "CHAIR / JUDGE USE ONLY", font: "Arial", size: 17, bold: true, color: AMBER })] }),
          new Paragraph({ spacing: { before: 0, after: 10 }, children: [new TextRun({ text: "Decision:   [ ] Approved     [ ] Approved with Conditions     [ ] Request Revision     [ ] Denied", font: "Arial", size: 20, color: DARK })] }),
          new Paragraph({ spacing: { before: 0, after: 10 }, children: [new TextRun({ text: "Rationale Score (0–20 pts): ________", font: "Arial", size: 20, color: DARK })] }),
          new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Chair Notes: ___________________________________________", font: "Arial", size: 20, color: DARK })] }),
        ]
      })] }),
    ]
  });
}

const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "-", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 600, hanging: 300 } } } }] },
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 32, bold: true, font: "Arial", color: DARK }, paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 26, bold: true, font: "Arial", color: ACCENT }, paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }
      }
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: ACCENT, space: 6 } },
          spacing: { before: 0, after: 120 },
          tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
          children: [
            new TextRun({ text: "MockStock Exchange", font: "Arial", size: 18, bold: true, color: ACCENT }),
            new TextRun({ text: "\tRules & Conventions — Conference Edition", font: "Arial", size: 18, color: "888888" }),
          ]
        })]
      })
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          border: { top: { style: BorderStyle.SINGLE, size: 4, color: MID_GRAY, space: 6 } },
          spacing: { before: 120, after: 0 },
          tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
          children: [
            new TextRun({ text: "CONFIDENTIAL — For participant and judge use only", font: "Arial", size: 16, color: "AAAAAA" }),
            new TextRun({ text: "\tPage ", font: "Arial", size: 16, color: "AAAAAA" }),
            new PageNumber({ font: "Arial", size: 16, color: "AAAAAA" }),
          ]
        })]
      })
    },
    children: [

      // ── COVER ──────────────────────────────────────────────────────
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [W],
        rows: [new TableRow({ children: [new TableCell({
          borders: noBorders,
          shading: { fill: DARK, type: ShadingType.CLEAR },
          margins: { top: 600, bottom: 600, left: 400, right: 400 },
          width: { size: W, type: WidthType.DXA },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "MOCKSTOCK EXCHANGE", font: "Arial", size: 48, bold: true, color: "FFFFFF" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Official Rules & Conventions", font: "Arial", size: 32, color: "AAAAAA" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 200 }, children: [new TextRun({ text: "High School Conference Edition  |  Rev 2.0", font: "Arial", size: 22, color: "666666" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "5–8 Teams  \u00B7  3–5 Members Each  \u00B7  Full-Day Conference (~9 Hours)", font: "Arial", size: 22, color: "888888" })] }),
          ]
        })]})],
      }),
      ...spacer(2),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Conference Name: ___________________________________________", font: "Arial", size: 22, color: "333333" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Date: _______________________   Location: ___________________________________", font: "Arial", size: 22, color: "333333" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Chair / Head Judge: ___________________________________________", font: "Arial", size: 22, color: "333333" })] }),
      ...spacer(1),
      pageBreak(),

      // ── §1 OVERVIEW ────────────────────────────────────────────────
      sectionTag("§1  General Overview"),
      ...spacer(1),
      h2("1.1  What Is MockStock?"),
      body("MockStock is a competitive financial simulation designed for high school students. Each team takes on the role of executive leadership at a fictional publicly traded company, competing against 4–7 other teams within a single conference. The team's primary mission: manage the company's finances intelligently across multiple timed rounds, respond to market events and crises, and make strategic decisions that maximize long-term solvency and equity value."),
      body("Unlike standardized tests or trivia competitions, MockStock rewards reasoning, creativity, and financial judgment — not just who knows the right answer. You can make the wrong call and still score high if you explain your thinking well."),
      ...spacer(1),
      h2("1.2  Core Objective"),
      body("Each team acts as the company's CFO (Chief Financial Officer). The CFO's job is to:"),
      new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: "Keep the company solvent (able to pay its bills)", font: "Arial", size: 22, color: "333333" })] }),
      new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: "Grow equity value over time", font: "Arial", size: 22, color: "333333" })] }),
      new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: "Respond intelligently to market events, crises, and media news", font: "Arial", size: 22, color: "333333" })] }),
      new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: "Submit well-reasoned CFO Action Forms for Chair approval", font: "Arial", size: 22, color: "333333" })] }),
      new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 80 }, children: [new TextRun({ text: "Defend your strategy in the final Analyst Challenge", font: "Arial", size: 22, color: "333333" })] }),
      ...spacer(1),
      h2("1.3  At-a-Glance Stats"),
      statTable([
        { val: "$500K", label: "Starting Cash" },
        { val: "3–5", label: "Members / Team" },
        { val: "5–8", label: "Teams / Conference" },
        { val: "5", label: "Rounds Total" },
        { val: "~9 hrs", label: "Conference Day" },
      ]),
      ...spacer(1),
      callout("MockStock is a learning environment first. Making a poor financial decision is part of the game. Act in good faith, reason clearly, and the experience will be valuable regardless of where your team places."),
      ...spacer(1),
      pageBreak(),

      // ── §2 TEAM STRUCTURE ──────────────────────────────────────────
      sectionTag("§2  Team Structure & Roles"),
      ...spacer(1),
      h2("2.1  Team Composition"),
      body("Each team consists of 3–5 members from the same school or organization. Teams are assigned a fictional company name and sector at the start of the conference. All members are considered co-executives of their company and may contribute to any decision — but roles define primary responsibilities during active rounds."),
      ...spacer(1),
      h2("2.2  Official Roles"),
      roleTable([
        { role: "CFO — Chief Financial Officer", req: "Yes", desc: "Signs all CFO Action Forms. Final say on all financial decisions. Speaks at the Analyst Challenge." },
        { role: "VP of Finance", req: "No", desc: "Maintains the balance sheet each round. Checks math on CFO Action Forms before submission." },
        { role: "IR Officer — Investor Relations", req: "No", desc: "Prepares rationale statements for forms. Co-presents at the Analyst Challenge." },
        { role: "Communications Lead", req: "Yes", desc: "Monitors all Media Updates. Briefs the team on press developments at the start of each round." },
        { role: "Risk Officer", req: "No", desc: "Tracks Crisis Alert history. Advises on Hedge Token use and defensive financial strategy." },
      ]),
      ...spacer(1),
      callout("On teams of 3, roles may be shared. The CFO and Communications Lead are always required — all other roles can be combined. On teams of 4–5, it is recommended that each role be held by one person only."),
      ...spacer(1),
      h2("2.3  Company Sectors"),
      body("At the opening ceremony, each company is assigned one of five sectors. Sector assignments affect which Crisis Alerts and Media Updates are most relevant to your team, and may change available decision types in certain rounds."),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [1800, 1800, 1800, 1980, 1980],
        rows: [
          new TableRow({ children: ["Technology", "Retail", "Energy", "Healthcare", "Manufacturing"].map((s, i) => new TableCell({
            borders,
            shading: { fill: [LIGHT_BLUE, LIGHT_GRAY, AMBER_BG, GREEN_BG, TEAL_BG][i], type: ShadingType.CLEAR },
            margins: { top: 100, bottom: 100, left: 120, right: 120 },
            width: { size: [1800,1800,1800,1980,1980][i], type: WidthType.DXA },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 30 }, children: [new TextRun({ text: s, font: "Arial", size: 22, bold: true, color: DARK })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: ["High R&D", "High Volume", "Volatile", "Regulated", "Capital-Heavy"][i], font: "Arial", size: 18, color: "666666" })] }),
            ]
          }))])
        ]
      }),
      ...spacer(2),
      pageBreak(),

      // ── §3 BALANCE SHEET ───────────────────────────────────────────
      sectionTag("§3  The Balance Sheet & Solvency"),
      ...spacer(1),
      h2("3.1  Starting Balance Sheet"),
      body("All teams begin each conference with an identical starting balance sheet. The VP of Finance is responsible for maintaining this document throughout the conference, updating it after each approved CFO Action Form and at the end of every round."),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [W / 2, W / 2],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 160, right: 160 }, width: { size: W/2, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "ASSETS", font: "Arial", size: 22, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 160, right: 160 }, width: { size: W/2, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "LIABILITIES & EQUITY", font: "Arial", size: 22, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["Cash", "$500,000", "Short-Term Debt", "$100,000"],
            ["Receivables", "$150,000", "Long-Term Debt", "$200,000"],
            ["Inventory", "$200,000", "Other Liabilities", "$50,000"],
            ["Fixed Assets", "$500,000", "Shareholder Equity", "$1,000,000"],
          ].map(([a, av, l, lv], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 70, bottom: 70, left: 160, right: 160 }, width: { size: W/2, type: WidthType.DXA }, children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 4000 }], children: [new TextRun({ text: a + "\t" + av, font: "Arial", size: 20, color: "333333" })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 70, bottom: 70, left: 160, right: 160 }, width: { size: W/2, type: WidthType.DXA }, children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 4000 }], children: [new TextRun({ text: l + "\t" + lv, font: "Arial", size: 20, color: "333333" })] })] }),
          ]})),
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 160, right: 160 }, width: { size: W/2, type: WidthType.DXA }, children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 4000 }], children: [new TextRun({ text: "TOTAL ASSETS\t$1,350,000", font: "Arial", size: 22, bold: true, color: DARK })] })] }),
            new TableCell({ borders, shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 160, right: 160 }, width: { size: W/2, type: WidthType.DXA }, children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 4000 }], children: [new TextRun({ text: "TOTAL L + E\t$1,350,000", font: "Arial", size: 22, bold: true, color: DARK })] })] }),
          ]}),
        ]
      }),
      ...spacer(1),
      h2("3.2  The Solvency Score"),
      body("The Solvency Score is the primary ranking metric. It is calculated by the Chair at the end of every round using each team's submitted balance sheet. The formula is:"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [W],
        rows: [new TableRow({ children: [new TableCell({
          borders: noBorders,
          shading: { fill: DARK, type: ShadingType.CLEAR },
          margins: { top: 200, bottom: 200, left: 300, right: 300 },
          width: { size: W, type: WidthType.DXA },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Solvency Score  =", font: "Arial", size: 22, color: "AAAAAA" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "(Current Assets \u00F7 Current Liabilities) \u00D7 100", font: "Arial", size: 26, bold: true, color: "FFFFFF" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "+  (Net Income \u00F7 Revenue) \u00D7 50", font: "Arial", size: 26, bold: true, color: "FFFFFF" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "+  (Equity Growth %) \u00D7 25", font: "Arial", size: 26, bold: true, color: "FFFFFF" })] }),
          ]
        })]})],
      }),
      ...spacer(1),
      h2("3.3  Solvency Status Thresholds"),
      rule("3.3.1", "A Solvency Score of 80 or above is considered healthy. No action required.", []),
      rule("3.3.2", "A score below 80 triggers Watch Status. The Chair will publicly flag the company on the Exchange Board. Watch-status teams must submit a Recovery Plan CFO Action Form by the end of the following round.", ["Watch Status", "Recovery Plan"]),
      rule("3.3.3", "A score below 50 triggers Insolvency. The Chair may eliminate a team that holds Insolvency status for two consecutive rounds. Elimination is at the Chair's discretion and will be announced before the following round begins.", ["Insolvency"]),
      rule("3.3.4", "Balance sheets must be submitted to the Chair within 3 minutes of the round timer ending. Late submissions incur a -15 point penalty on that round's score.", ["-15 point penalty"]),
      ...spacer(2),
      pageBreak(),

      // ── §4 CFO ACTION FORM ─────────────────────────────────────────
      sectionTag("§4  CFO Action Form"),
      ...spacer(1),
      h2("4.1  What Is a CFO Action Form?"),
      body("The CFO Action Form is the core mechanic of MockStock. It is a physical document that teams fill out by hand and physically deliver to the Chair whenever they want to take a financial action. No action takes effect unless it is approved on a submitted form. Think of it as the official paperwork your company needs to file before doing anything significant."),
      ...spacer(1),
      h2("4.2  When to Submit a Form"),
      body("A CFO Action Form is required for any of the following actions:"),
      ...["Issuing new stock", "Taking on or paying off debt", "Selling or acquiring assets", "Declaring a dividend", "Investing in R&D", "Laying off or hiring significant staff", "Hedging against a Crisis Alert", "Any other action that changes the balance sheet"].map(item => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: item, font: "Arial", size: 22, color: "333333" })] })),
      ...spacer(1),
      h2("4.3  Form Rules"),
      rule("4.3.1", "All forms must be signed by the CFO. Unsigned forms will be returned unprocessed.", ["signed by the CFO"]),
      rule("4.3.2", "All forms must include a written rationale of at least two complete sentences explaining why the action benefits the company. Forms without rationale will be returned.", ["at least two complete sentences"]),
      rule("4.3.3", "Teams may submit a maximum of 3 forms per round. Plan accordingly.", ["maximum of 3 forms per round"]),
      rule("4.3.4", "Forms must be submitted before the round timer expires. A form received after the buzzer will only be accepted at a -10 point deduction, at the Chair's discretion.", ["-10 point deduction"]),
      rule("4.3.5", "The Chair may Approve, Approve with Conditions, Request Revision, or Deny any form. Denied forms have no effect on the balance sheet.", []),
      rule("4.3.6", "If a Revision is requested, teams have 3 minutes to resubmit. The revised form uses one of the team's 3 form slots for the round.", []),
      rule("4.3.7", "The Chair's decision is final. Teams may not dispute a ruling during an active round. Post-round feedback may be requested during the inter-round debrief.", ["final"]),
      ...spacer(1),
      h2("4.4  Rationale Scoring"),
      body("Judges score each form's rationale section on a 0–20 point scale, even if the action is denied. Strong rationale can significantly boost a team's final score. Judges look for:"),
      ...["Correct use of financial terminology (current ratio, equity, liabilities, etc.)", "Clear cause-and-effect reasoning (\"This action will improve X because Y\")", "Acknowledgment of trade-offs (\"The downside is Z, but we believe...\")", "Connection to current market conditions, crisis alerts, or media updates"].map(item => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: item, font: "Arial", size: 22, color: "333333" })] })),
      ...spacer(1),
      callout("A team that submits a beautifully reasoned form for a denied action can outperform a team that got every action approved but never explained their thinking. Reasoning is the game within the game."),
      ...spacer(2),
      h2("4.5  Official Form Template"),
      body("Below is the official CFO Action Form. Print one copy per team member per round, or prepare a stack in advance. Forms must be completed in pen."),
      ...spacer(1),
      formMock(),
      ...spacer(2),
      pageBreak(),

      // ── §5 DECISION ROUNDS ─────────────────────────────────────────
      sectionTag("§5  Decision Rounds"),
      ...spacer(1),
      h2("5.1  Round Structure"),
      body("Each committee session contains multiple timed rounds. Every round follows the same format:"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [600, W - 600],
        rows: [
          ["1. Round Start", "Chair announces the round has begun. Media Update is released. Round timer starts (45 minutes)."],
          ["2. Decision Window", "Teams review Media Updates, discuss strategy, and prepare CFO Action Forms. Forms may be submitted to the Chair at any time during this window."],
          ["3. Crisis Window", "At any point during the round, the Chair may issue a Crisis Alert. Teams have 5 minutes to respond with a form if they choose."],
          ["4. Round End", "Timer expires. Final forms must be physically delivered to the Chair. Balance sheets submitted within 3 minutes."],
          ["5. Inter-Round Debrief", "Chair posts updated leaderboard. Balance sheets reconciled. Teams may ask one clarifying question per round."],
        ].map(([step, desc], i) => new TableRow({ children: [
          new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_BLUE : LIGHT_GRAY, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 600, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: step, font: "Arial", size: 18, bold: true, color: DARK })] })] }),
          new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 140, right: 120 }, width: { size: W - 600, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: desc, font: "Arial", size: 20, color: "444444" })] })] }),
        ]}))
      }),
      ...spacer(1),
      h2("5.2  Available Decision Types"),
      body("During each round, teams may take any of the following actions via CFO Action Form. The Chair will advise if a particular action type is unavailable due to market conditions."),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [2200, W - 2200],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2200, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Action Type", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2200, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Description & Example", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["Stock Issuance", "Issue new shares to raise equity capital. E.g. \"Issue 10,000 shares at $12.50 to raise $125,000.\""],
            ["Debt Management", "Take on new loans or pay down existing debt. Affects interest expense each round."],
            ["Asset Sale / Acquisition", "Sell fixed assets for cash, or purchase assets to build long-term capacity."],
            ["Dividend Declaration", "Pay shareholders a cash dividend. Bonus points available; reduces cash on hand."],
            ["R&D Investment", "Allocate funds to research. Provides a Competitive Advantage token usable in future rounds."],
            ["Layoff / Hiring", "Reduce payroll to cut costs, or hire to boost capacity. Both affect revenue projections."],
            ["Inventory Management", "Adjust inventory levels in response to market events or Crisis Alerts."],
            ["Debt Refinancing", "Convert variable-rate debt to fixed-rate (or vice versa). Timing-sensitive."],
          ].map(([a, d], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2200, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: a, font: "Arial", size: 20, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2200, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: d, font: "Arial", size: 20, color: "444444" })] })] }),
          ]}))
        ]
      }),
      ...spacer(2),
      pageBreak(),

      // ── §6 CRISIS ALERTS ───────────────────────────────────────────
      sectionTag("§6  Crisis Alerts"),
      ...spacer(1),
      h2("6.1  What Is a Crisis Alert?"),
      body("A Crisis Alert is a breaking market event issued by the Chair at any point during a round — sometimes at the very beginning, sometimes mid-round. Crises simulate the unpredictable nature of real financial markets: interest rate hikes, supply chain disruptions, regulatory investigations, and more. All teams must incorporate the crisis into their strategy immediately."),
      ...spacer(1),
      h2("6.2  Crisis Tiers"),
      crisisTable([
        { tier: "Tier 1", fill: GREEN_BG, color: GREEN, scope: "Market-wide, minor impact. Applies to all sectors equally.", examples: "Consumer confidence rises 5%; mild GDP growth reported; unemployment ticks down." },
        { tier: "Tier 2", fill: AMBER_BG, color: AMBER, scope: "Sector-specific or moderate market-wide impact.", examples: "Supplier halt (Tech/Manufacturing); rate increase of 0.5%; new regulation (Healthcare/Energy)." },
        { tier: "Tier 3", fill: RED_BG, color: RED, scope: "Major event, company-threatening. May affect all or specific sectors severely.", examples: "Fed raises rates 1.5%; global recession signal; major regulatory investigation opened." },
      ]),
      ...spacer(1),
      h2("6.3  Crisis Response Rules"),
      rule("6.3.1", "When a Crisis Alert is issued, the Chair reads the full alert aloud and posts it on the Exchange Board. All teams receive the same information simultaneously.", []),
      rule("6.3.2", "Teams have 5 minutes to decide whether to respond. A response requires submitting a CFO Action Form specifically addressing the crisis.", ["5 minutes"]),
      rule("6.3.3", "Teams are not required to respond to a Crisis Alert. However, teams that respond with strong, well-reasoned forms may earn Resilience Bonus Points from the Chair, regardless of whether the action is approved.", ["Resilience Bonus Points"]),
      rule("6.3.4", "The Hedge Token may be declared before the Chair reads the crisis details. A team that declares their Hedge Token reduces the financial impact of the crisis by 40%. Each team receives exactly one Hedge Token per conference, awarded at the start of Round 1.", ["Hedge Token", "40%", "one Hedge Token"]),
      rule("6.3.5", "Tier 1 crises are handled automatically — the Chair applies the impact to all balance sheets without requiring team action.", []),
      ...spacer(1),
      callout("Crisis Alerts are designed to reward preparation and fast thinking. Teams that have maintained healthy cash reserves and low debt going into a Tier 3 crisis will always have more options than teams that are already overleveraged."),
      ...spacer(2),
      pageBreak(),

      // ── §7 MEDIA UPDATES ───────────────────────────────────────────
      sectionTag("§7  Media Updates"),
      ...spacer(1),
      h2("7.1  What Is a Media Update?"),
      body("Media Updates are simulated news headlines, analyst reports, and market bulletins released by the Chair at the start of each round and occasionally mid-round. They represent the flow of public market information that real CFOs track daily — earnings reports, regulatory news, commodity prices, and macroeconomic indicators. Not all media updates will affect your sector, and not all headlines are equally credible."),
      ...spacer(1),
      h2("7.2  Types of Media Updates"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [1800, W - 1800],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Update Type", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Description", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["MockStock Financial Wire", "Real-time market data and macro indicators. Released every round. Always relevant to all sectors."],
            ["The Mock Street Journal", "In-depth sector analysis and editorial opinion. May or may not apply to your company. Requires judgment."],
            ["Analyst Note", "Ratings and recommendations from fictional analyst firms. Forward-looking; teams may choose to act or ignore."],
            ["Regulatory Bulletin", "Government or regulatory agency announcements. Often precedes a related Crisis Alert."],
            ["Earnings Flash", "Rival company earnings results. Signals sector health and competitive positioning."],
          ].map(([t, d], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: t, font: "Arial", size: 20, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: d, font: "Arial", size: 20, color: "444444" })] })] }),
          ]}))
        ]
      }),
      ...spacer(1),
      h2("7.3  Media Update Rules"),
      rule("7.3.1", "The Communications Lead is responsible for reading all Media Updates aloud to the team within the first 3 minutes of each round. This is a required role responsibility.", ["Communications Lead", "required"]),
      rule("7.3.2", "Teams that act on a Media Update with a well-timed CFO Action Form — for example, reducing inventory before a reported demand slump — may earn Market Intelligence Bonus Points at the Chair's discretion.", ["Market Intelligence Bonus Points"]),
      rule("7.3.3", "Not every Media Update requires a response. Part of the simulation is learning to distinguish signal from noise. Judges take note of teams that respond to irrelevant updates as well as teams that miss critical ones.", []),
      rule("7.3.4", "Media Updates may be positive, negative, or ambiguous. Teams should always discuss as a group before acting.", []),
      ...spacer(2),
      pageBreak(),

      // ── §8 CONFERENCE SCHEDULE ─────────────────────────────────────
      sectionTag("§8  Conference Day Schedule"),
      ...spacer(1),
      h2("8.1  Full-Day Timeline"),
      body("All MockStock conferences follow this standardized structure. Local chairs may adjust round times within the allowed ranges, but the overall structure — opening, two sessions, lunch, and awards — must be preserved."),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [1100, 800, W - 1100 - 800],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1100, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Time", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Duration", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-1900, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Block", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          scheduleRow("8:00 – 9:00 AM", "1 hour", "Opening Ceremony", "Welcome, team introductions, rules overview, sector assignments, packet distribution.", LIGHT_BLUE),
          scheduleRow("9:00 – 9:15 AM", "15 min", "Transition & Team Prep", "Move to committee rooms. Assign roles, review balance sheets.", LIGHT_GRAY),
          scheduleRow("9:15 AM – 12:15 PM", "3 hours", "Committee Session 1", "Rounds 1, 2, and 3. Inter-round debriefs between each round.", LIGHT_BLUE),
          scheduleRow("12:15 – 1:15 PM", "1 hour", "Lunch Break", "Full break. No forms accepted. Judges score Session 1 forms. Leaderboard frozen.", GREEN_BG),
          scheduleRow("1:15 – 4:15 PM", "3 hours", "Committee Session 2", "Rounds 4 and 5, followed by the Analyst Challenge and final scoring.", LIGHT_BLUE),
          scheduleRow("4:15 – 4:30 PM", "15 min", "Transition to Awards", "All participants gather in main hall. Final rankings sealed.", LIGHT_GRAY),
          scheduleRow("4:30 – 5:00 PM", "30 min", "Awards Ceremony", "Rankings announced, all awards presented. Chair closing remarks.", AMBER_BG),
        ]
      }),
      ...spacer(1),
      h2("8.2  Session 1 Round Breakdown"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [600, 1800, W - 600 - 1800],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 600, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Round", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Name", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Key Details", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["R1", "Market Open (45 min)", "Decision Packet issued. First Media Update released. No Crisis Alert in Round 1 — teams get oriented. Up to 3 CFO Action Forms accepted."],
            ["Debrief", "Inter-Round (10 min)", "Leaderboard posted. Balance sheets reconciled. One clarifying question per team allowed."],
            ["R2", "First Crisis (45 min)", "Tier 1 or Tier 2 Crisis Alert issued mid-round. Second Media Update released at round start. Hedge Token may be used."],
            ["Debrief", "Inter-Round (10 min)", "Chair reviews a notable CFO Action Form publicly (company anonymized). Good learning moment."],
            ["R3", "Escalation (45 min)", "Tier 2 or Tier 3 Crisis Alert guaranteed. Third Media Update includes sector-specific intelligence. Dividend bonus window opens."],
            ["Close", "Session 1 Close (10 min)", "Final leaderboard for Session 1. Watch/Insolvency flags announced. All balance sheets collected."],
          ].map(([r, n, d], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 600, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: r, font: "Arial", size: 20, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: n, font: "Arial", size: 20, bold: true, color: DARK })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: d, font: "Arial", size: 20, color: "444444" })] })] }),
          ]}))
        ]
      }),
      ...spacer(1),
      h2("8.3  Session 2 Round Breakdown"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [600, 1800, W - 600 - 1800],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 600, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Round", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Name", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Key Details", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["R4", "Mid-Game Pivot (45 min)", "Sector-specific Media Update. Watch-status teams must submit a Recovery Plan form. Remaining Hedge Tokens may still be used."],
            ["Debrief", "Inter-Round (10 min)", "Full leaderboard posted. Insolvency reviews conducted. Chair may announce eliminations here."],
            ["R5", "Final Push (45 min)", "Major Tier 3 Crisis Alert guaranteed. All Hedge Tokens expire. Last opportunity for dividend bonus. Most consequential round."],
            ["Debrief", "Inter-Round (10 min)", "Penultimate leaderboard. Teams use this window to prepare Analyst Challenge remarks."],
            ["A.C.", "Analyst Challenge (40–50 min)", "CFO + IR Officer from each team present a 3-minute strategy defense. Judges ask up to 2 follow-up questions. Scored on clarity, reasoning, and terminology."],
            ["Final", "Scoring & Tabulation (20 min)", "Judges finalize composite scores in private. Exchange Board updated. Teams transition to main hall."],
          ].map(([r, n, d], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 600, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: r, font: "Arial", size: 20, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 1800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: n, font: "Arial", size: 20, bold: true, color: DARK })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: d, font: "Arial", size: 20, color: "444444" })] })] }),
          ]}))
        ]
      }),
      ...spacer(2),
      pageBreak(),

      // ── §9 SCORING ────────────────────────────────────────────────
      sectionTag("§9  Scoring & Final Rankings"),
      ...spacer(1),
      h2("9.1  Final Score Formula"),
      body("After the Analyst Challenge, judges calculate each team's Final Score using the following weighted composite:"),
      ...spacer(1),
      scoreTable(),
      ...spacer(1),
      h2("9.2  Bonus Points"),
      body("Bonus points are additive and can meaningfully shift final rankings. Judges award them at their discretion throughout the conference:"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [2400, 800, W - 2400 - 800],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Bonus Category", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Max Pts", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-3200, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "How Earned", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["Rationale Bonus", "20 pts / form", "Strong financial reasoning on any CFO Action Form, even denied ones."],
            ["Resilience Bonus", "25 pts / crisis", "Responding to a Crisis Alert with a well-reasoned form."],
            ["Market Intelligence Bonus", "20 pts / round", "Acting on a Media Update with a timely, accurate CFO Action Form."],
            ["Dividend Bonus", "15 pts total", "Declaring at least one dividend across any round."],
            ["Solvency Excellence Bonus", "10 pts / round", "Achieving a Solvency Score above 150 in any single round."],
            ["Recovery Bonus", "20 pts", "Exiting Watch Status within one round of being flagged."],
          ].map(([a, b, c], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: a, font: "Arial", size: 20, bold: true, color: DARK })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 800, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: b, font: "Arial", size: 20, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-3200, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20, color: "444444" })] })] }),
          ]}))
        ]
      }),
      ...spacer(1),
      h2("9.3  Tiebreakers"),
      rule("9.3.1", "Ties are broken by highest single-round Solvency Score.", []),
      rule("9.3.2", "If still tied: total cumulative equity across all rounds.", []),
      rule("9.3.3", "If still tied: Analyst Challenge score.", []),
      rule("9.3.4", "If still tied: coin flip conducted by the Chair.", []),
      ...spacer(2),
      pageBreak(),

      // ── §10 AWARDS ────────────────────────────────────────────────
      sectionTag("§10  Awards Ceremony"),
      ...spacer(1),
      h2("10.1  Structure"),
      body("The awards ceremony is held in the main hall following final scoring. All participants, judges, and guests attend. The Chair presides. Awards are announced in reverse order of prestige, with the Conference Champion announced last. Estimated duration: 30–45 minutes."),
      ...spacer(1),
      h2("10.2  Official Awards"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [400, 2400, W - 400 - 2400],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "#", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Award", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
            new TableCell({ borders, shading: { fill: DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: "Criteria", font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })] }),
          ]}),
          ...[
            ["1", "Chair's Special Recognition", "Awarded at Chair's discretion for exceptional professionalism, creativity, or teamwork."],
            ["2", "Outstanding Rationale Award", "Best single CFO Action Form of the conference, as selected by judges."],
            ["3", "Most Improved Solvency", "Largest positive Solvency Score swing from Session 1 to Session 2 close."],
            ["4", "Best Crisis Response", "Judge-selected team demonstrating the strongest response to any Crisis Alert."],
            ["5", "Third Place", "Third highest composite Final Score."],
            ["6", "Runner-Up", "Second highest composite Final Score. Full team recognized."],
            ["7", "Best CFO Award", "Highest individual Analyst Challenge score. Presented to the CFO personally."],
            ["8", "Conference Champion", "Highest composite Final Score across all five rounds. Full team recognized. Announced last."],
          ].map(([n, a, c], i) => new TableRow({ children: [
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 400, type: WidthType.DXA }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: n, font: "Arial", size: 22, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: 2400, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: a, font: "Arial", size: 20, bold: true, color: DARK })] })] }),
            new TableCell({ borders, shading: { fill: i % 2 === 0 ? LIGHT_GRAY : "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, width: { size: W-2800, type: WidthType.DXA }, children: [new Paragraph({ children: [new TextRun({ text: c, font: "Arial", size: 20, color: "444444" })] })] }),
          ]}))
        ]
      }),
      ...spacer(2),
      pageBreak(),

      // ── §11 CHAIR GUIDE ──────────────────────────────────────────
      sectionTag("§11  Chair & Judge Guide"),
      ...spacer(1),
      h2("11.1  Chair Responsibilities"),
      rule("11.1.1", "The Chair serves as the head judge and conference director. All game decisions, form rulings, crisis alerts, and leaderboard updates flow through the Chair.", []),
      rule("11.1.2", "Conferences with 6 or more teams should have at least one additional judge. One judge per 3 teams is recommended.", []),
      rule("11.1.3", "The Chair controls the round clock. Announce the start and end of each round clearly. Post the timer visibly if possible.", []),
      rule("11.1.4", "The Chair maintains the Exchange Board — a public leaderboard updated after every round. This can be a physical whiteboard or a projected spreadsheet.", ["Exchange Board"]),
      rule("11.1.5", "A judge who advises a team during an active round must recuse from scoring that team's forms for the remainder of the conference.", []),
      ...spacer(1),
      h2("11.2  CFO Action Form Review Process"),
      ...spacer(1),
      new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: Array(5).fill(W / 5),
        rows: [new TableRow({ children: [
          ["1. Receive", "Team delivers signed form to Chair"],
          ["2. Review", "Check: CFO signature, rationale (2+ sentences), financial accuracy"],
          ["3. Decide", "Approve / Conditions / Revision / Deny. Mark on form."],
          ["4. Score", "Award 0–20 rationale points. Note reasoning."],
          ["5. Return", "Hand form back with notes. Update balance sheet if approved."],
        ].map(([title, desc], i) => new TableCell({
          borders,
          shading: { fill: i % 2 === 0 ? LIGHT_BLUE : LIGHT_GRAY, type: ShadingType.CLEAR },
          margins: { top: 100, bottom: 100, left: 120, right: 120 },
          width: { size: W / 5, type: WidthType.DXA },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 40 }, children: [new TextRun({ text: title, font: "Arial", size: 18, bold: true, color: ACCENT })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }, children: [new TextRun({ text: desc, font: "Arial", size: 17, color: "444444" })] }),
          ]
        }))]})],
      }),
      ...spacer(1),
      h2("11.3  Issuing a Crisis Alert"),
      rule("11.3.1", "Before the alert: Decide the tier and scope. Have the full text written out. Know which teams are affected.", []),
      rule("11.3.2", "Announce clearly: \"Attention all teams — a Crisis Alert has been issued.\" Read the full text aloud and post it on the Exchange Board.", []),
      rule("11.3.3", "Ask: \"Does any team wish to declare their Hedge Token?\" Wait 30 seconds before proceeding.", []),
      rule("11.3.4", "Start a visible 5-minute window for teams to prepare and submit crisis-response forms.", []),
      rule("11.3.5", "After the window closes, process all crisis-response forms in order received.", []),
      ...spacer(2),
      pageBreak(),

      // ── §12 CONDUCT ───────────────────────────────────────────────
      sectionTag("§12  Conduct & Integrity"),
      ...spacer(1),
      h2("12.1  Participant Standards"),
      rule("12.1.1", "Teams may not share Decision Packet information, crisis strategy, or Media Update interpretations with other teams during any active round.", []),
      rule("12.1.2", "CFO Action Forms must reflect genuine financial strategy. Forms submitted in bad faith — including intentionally false balance sheet entries — result in immediate disqualification.", ["immediate disqualification"]),
      rule("12.1.3", "All participants are expected to engage respectfully with the Chair, judges, and competing teams at all times.", []),
      rule("12.1.4", "The Chair may issue a formal Conduct Warning for any violation of these standards. A team that receives two Conduct Warnings in a single conference incurs a -50 point penalty on their Final Score.", ["Conduct Warning", "-50 point penalty"]),
      rule("12.1.5", "Violations of academic integrity — such as using outside financial resources, unauthorized devices, or receiving coaching from non-participants during active rounds — will be treated as disqualification-level offenses.", []),
      ...spacer(1),
      h2("12.2  Spirit of the Competition"),
      body("MockStock is designed to teach high school students how to think like financial leaders. That means learning from bad calls, adapting to unexpected conditions, communicating clearly under pressure, and understanding that real companies navigate these same challenges every single day. The rules exist to make the simulation realistic and fair — not to trip anyone up."),
      ...spacer(1),
      callout("If you ever feel lost, unsure of a rule, or overwhelmed by a decision — that's normal. That feeling is the simulation working. Take a breath, talk it through with your team, and submit your best reasoning. That's all any CFO can do."),
      ...spacer(2),

      // ── GLOSSARY ──────────────────────────────────────────────────
      sectionTag("Appendix A — Glossary of Key Terms"),
      ...spacer(1),
      ...[
        ["Analyst Challenge", "A 5-minute oral defense at the end of the conference in which each team's CFO and IR Officer present and defend their overall financial strategy to the judge panel."],
        ["Balance Sheet", "The financial document showing a company's assets, liabilities, and equity at a point in time. Must balance: Assets = Liabilities + Equity."],
        ["CFO Action Form", "The official document teams use to submit proposed financial actions to the Chair for review and approval."],
        ["Conduct Warning", "A formal warning issued by the Chair for behavior that violates conference standards. Two warnings result in a -50 point penalty."],
        ["Conference Champion", "The team with the highest composite Final Score at the end of the conference."],
        ["Crisis Alert", "A breaking market event issued by the Chair during a round. Three tiers: Tier 1 (minor), Tier 2 (moderate), Tier 3 (major)."],
        ["Current Ratio", "Current Assets divided by Current Liabilities. A ratio above 1.0 means the company can cover its short-term obligations. Key component of the Solvency Score."],
        ["Equity", "The value of the company owned by shareholders. Equal to Total Assets minus Total Liabilities. Growing equity is a primary goal."],
        ["Exchange Board", "The public leaderboard maintained by the Chair, updated after each round to show all teams' current Solvency Scores and rankings."],
        ["Hedge Token", "A one-time-use protection mechanism each team receives at the start of Round 1. Declaring it before a Crisis Alert reduces the crisis's financial impact by 40%."],
        ["Insolvent / Insolvency", "A Solvency Score below 50. A team on Insolvency status for two consecutive rounds may be eliminated by the Chair."],
        ["Market Intelligence Bonus", "Bonus points awarded when a team acts on a Media Update with a well-timed, accurate CFO Action Form."],
        ["Media Update", "A simulated news article, analyst note, or market bulletin released by the Chair each round to provide market intelligence."],
        ["Recovery Plan", "A required CFO Action Form that Watch-status teams must submit within one round of being flagged, outlining how they plan to improve their Solvency Score."],
        ["Resilience Bonus", "Bonus points awarded for responding to a Crisis Alert with a well-reasoned CFO Action Form, regardless of whether it is approved."],
        ["Solvency Score", "The primary ranking metric, calculated each round from current ratio, net income margin, and equity growth. Scores above 80 are healthy."],
        ["Watch Status", "Triggered by a Solvency Score below 80. The company is publicly flagged on the Exchange Board and must submit a Recovery Plan."],
      ].flatMap(([term, def], i) => [
        new Paragraph({
          spacing: { before: i === 0 ? 0 : 100, after: 30 },
          children: [new TextRun({ text: term, font: "Arial", size: 22, bold: true, color: ACCENT })]
        }),
        new Paragraph({
          spacing: { before: 0, after: 60 },
          indent: { left: 360 },
          children: [new TextRun({ text: def, font: "Arial", size: 20, color: "444444" })]
        }),
      ]),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('/home/claude/MockStock_Rules_and_Conventions.docx', buf);
  console.log('Done');
});
