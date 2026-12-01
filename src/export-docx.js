const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun,
  Table, TableRow, TableCell, WidthType, ShadingType, PageBreak
} = require('docx');
const { STATUS_COLORS } = require('./visual');

// A4 with default margins leaves about 600px of usable width at 96 dpi.
const IMAGE_WIDTH = 600;
const IMAGE_MAX_HEIGHT = 820;
const COLUMNS = [6, 12, 34, 22, 26]; // percent widths
const DISMISSED_FILL = '98A2B3';

function cell(children, { width, fill, color, bold } = {}) {
  const paragraphs = (Array.isArray(children) ? children : [children]).map(item =>
    item instanceof Paragraph ? item : new Paragraph({ children: [new TextRun({ text: String(item ?? ''), color, bold, size: 18 })] }));
  return new TableCell({
    width: { size: width, type: WidthType.PERCENTAGE },
    shading: fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined,
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    children: paragraphs
  });
}

function labelled(label, text) {
  return new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text: `${label}: `, bold: true, size: 18 }), new TextRun({ text, size: 18 })]
  });
}

function issueTable(issues) {
  const header = new TableRow({
    tableHeader: true,
    children: ['#', 'Status', 'Text', 'What to do', 'Content to provide']
      .map((title, index) => cell(title, { width: COLUMNS[index], fill: '1F2937', color: 'FFFFFF', bold: true }))
  });
  const rows = issues.map(issue => {
    const text = [];
    if (issue.docxText) text.push(labelled('Document', issue.docxText));
    if (issue.websiteText) text.push(labelled('Website', issue.websiteText));
    // Reviewed and marked as not an issue: kept so its box in the screenshot
    // is explained, but greyed out with nothing to do.
    const status = issue.dismissed
      ? cell([issue.status.toUpperCase(), 'NOT AN ISSUE'], { width: COLUMNS[1], fill: DISMISSED_FILL, color: 'FFFFFF', bold: true })
      : cell(issue.status.toUpperCase(), { width: COLUMNS[1], fill: STATUS_COLORS[issue.status]?.slice(1), color: 'FFFFFF', bold: true });
    return new TableRow({
      cantSplit: true,
      children: [
        cell(issue.number ?? '', { width: COLUMNS[0], bold: true }),
        status,
        cell(text.length ? text : '', { width: COLUMNS[2] }),
        cell(issue.dismissed ? 'Marked as not an issue. Nothing to do.' : issue.note, { width: COLUMNS[3] }),
        cell(issue.dismissed ? 'Not needed' : '', { width: COLUMNS[4], color: issue.dismissed ? '667085' : undefined })
      ]
    });
  });
  return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [header, ...rows] });
}

// Every page section with its result, so OK sections are visible too.
function outlineTable(outline) {
  const widths = [8, 62, 30];
  const header = new TableRow({
    tableHeader: true,
    children: ['#', 'Page section', 'Result'].map((title, index) => cell(title, { width: widths[index], fill: '1F2937', color: 'FFFFFF', bold: true }))
  });
  const rows = outline.map((item, index) => {
    const ok = !item.issueNumbers.length;
    const marked = item.dismissedNumbers?.length ? `${ok ? ' ' : '; '}(${item.dismissedNumbers.join(', ')} marked as not an issue)` : '';
    const result = (ok ? 'OK' : `Items ${item.issueNumbers.join(', ')}`) + marked;
    return new TableRow({
      cantSplit: true,
      children: [
        cell(index + 1, { width: widths[0] }),
        cell(item.heading || 'Untitled section', { width: widths[1] }),
        cell(result, { width: widths[2], fill: ok ? 'E7F6EC' : 'FFF1E3', color: ok ? '15803D' : 'C2580A', bold: !ok })
      ]
    });
  });
  return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: [header, ...rows] });
}

function sectionImage(section) {
  let width = Math.min(IMAGE_WIDTH, section.width);
  let height = Math.round(section.height * (width / section.width));
  if (height > IMAGE_MAX_HEIGHT) {
    width = Math.round(width * (IMAGE_MAX_HEIGHT / height));
    height = IMAGE_MAX_HEIGHT;
  }
  return new Paragraph({
    spacing: { before: 120, after: 160 },
    children: [new ImageRun({ type: 'jpg', data: Buffer.from(section.image, 'base64'), transformation: { width, height } })]
  });
}

const VIEW_TITLES = {
  both: 'Both checks: document → website and website → document',
  doc: 'Document → website only: is everything in the document on the page?',
  site: 'Website → document only: does the page have text the document does not cover?'
};
const LEGEND = {
  extra: [' = on the website but not in the document, so content is needed. ', 'Blue (EXTRA)'],
  missing: [' = in the document but not on the website; the dashed line shows where it belongs. ', 'Red (MISSING)'],
  modified: [' = the wording differs. ', 'Orange (MODIFIED)'],
  'no text': [' = a section with no copy at all. ', 'Purple (NO TEXT)']
};
const VIEW_STATUSES = {
  both: ['extra', 'missing', 'modified', 'no text'],
  doc: ['missing', 'modified'],
  site: ['extra', 'modified', 'no text']
};

const NO_ISSUES = {
  both: 'No issues found. The page matches the document.',
  doc: 'No issues found. Everything in the document is on the page.',
  site: 'No issues found. All text on the page is in the document.'
};

async function buildVisualDocx(results, view = 'both') {
  if (!VIEW_STATUSES[view]) view = 'both';
  const issuesOf = visual => visual && !visual.error && Array.isArray(visual.sections)
    ? [...visual.sections.flatMap(section => section.issues), ...(visual.pageMeta || []), ...(visual.unplaced || [])]
    : [];
  const hasDismissed = results.some(result => issuesOf(result.visual).some(issue => issue.dismissed));
  const children = [
    new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun('Website content review')] }),
    new Paragraph({ children: [new TextRun({ text: `Generated ${new Date().toLocaleString()}`, color: '667085', size: 18 })] }),
    new Paragraph({ spacing: { before: 120 }, children: [new TextRun({ text: 'Shows: ', bold: true }), new TextRun(VIEW_TITLES[view])] }),
    new Paragraph({
      spacing: { before: 200, after: 200 },
      children: [
        new TextRun({ text: 'How to read this: ', bold: true }),
        new TextRun('each screenshot shows a page section with numbered boxes. '),
        ...VIEW_STATUSES[view].flatMap(status => [
          new TextRun({ text: LEGEND[status][1], bold: true, color: STATUS_COLORS[status].slice(1) }),
          new TextRun(LEGEND[status][0])
        ]),
        ...(hasDismissed ? [
          new TextRun({ text: 'Grey (NOT AN ISSUE)', bold: true, color: DISMISSED_FILL }),
          new TextRun(' = reviewed and fine as it is; nothing to do. ')
        ] : []),
        new TextRun('Use the last column to write the content.')
      ]
    })
  ];

  results.forEach((result, index) => {
    if (index > 0) children.push(new Paragraph({ children: [new PageBreak()] }));
    children.push(
      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(result.fileName.replace(/\.docx$/i, ''))] }),
      new Paragraph({ children: [new TextRun({ text: result.url, color: '2563EB', size: 18 })] })
    );

    const visual = result.visual;
    if (result.error || !visual || visual.error) {
      children.push(new Paragraph({ children: [new TextRun({ text: result.error || visual?.error || 'No visual report for this page.', color: 'B42318' })] }));
      return;
    }
    const total = issuesOf(visual).filter(issue => !issue.dismissed).length;
    const markedCount = issuesOf(visual).length - total;
    const markedNote = markedCount ? ` ${markedCount} item(s) marked as not an issue.` : '';
    children.push(new Paragraph({
      spacing: { after: 200 },
      children: [new TextRun({ text: (total ? `${total} item(s) need attention.` : NO_ISSUES[view]) + markedNote, bold: true })]
    }));

    (result.warnings || []).forEach(text => children.push(new Paragraph({ children: [new TextRun({ text, color: '7A4D00', size: 18 })] })));
    if (visual.outline?.length) {
      children.push(
        new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun('Page sections')] }),
        outlineTable(visual.outline),
        new Paragraph({ children: [] })
      );
    }
    if (visual.pageMeta.length) {
      children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun('Page title and description')] }), issueTable(visual.pageMeta));
    }
    visual.sections.forEach(section => {
      const position = (visual.outline || []).findIndex(item => item.sectionId === section.sectionId);
      children.push(
        new Paragraph({ heading: HeadingLevel.HEADING_2, keepNext: true, children: [new TextRun(`${position >= 0 ? `Section ${position + 1}: ` : 'Section: '}${section.heading}`)] }),
        sectionImage(section),
        issueTable(section.issues)
      );
    });
    if (visual.unplaced.length) {
      children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun('Could not be located on the page')] }), issueTable(visual.unplaced));
    }
  });

  const doc = new Document({
    styles: { default: { document: { run: { font: 'Calibri', size: 20 } } } },
    sections: [{ children }]
  });
  return Packer.toBuffer(doc);
}

module.exports = { buildVisualDocx };
