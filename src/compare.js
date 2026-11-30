const { normalizeForMatch } = require('./extract');

const MODIFIED_THRESHOLD = 0.6;

function words(text) {
  return normalizeForMatch(text).toLowerCase().match(/[\p{L}\p{N}']+/gu) || [];
}

// Dice similarity of the two sentences' word sets (0 = nothing shared, 1 = same words).
function similarity(a, b) {
  const left = new Set(words(a));
  const right = new Set(words(b));
  if (!left.size || !right.size) return 0;
  let shared = 0;
  left.forEach(word => { if (right.has(word)) shared += 1; });
  return (2 * shared) / (left.size + right.size);
}

// docxResults: every DOCX sentence with matched / hidden / missing status.
// extra: website sentences not found in the DOCX.
// A missing DOCX sentence that closely resembles an extra website sentence is
// reported once as "modified" (the text was edited) instead of twice.
function buildReport(docxResults, extra) {
  const unusedExtra = new Set(extra);
  const rows = docxResults.map(result => {
    const docx = { type: result.type, text: result.text };
    if (result.status !== 'missing') {
      return { status: result.status, docx, website: { type: result.type, text: result.text }, matchRef: result.matchRef };
    }
    if (result.actual !== undefined) {
      return { status: 'missing', docx, website: { type: result.type, text: result.actual || '(empty)' } };
    }

    let best = null;
    let bestScore = MODIFIED_THRESHOLD;
    unusedExtra.forEach(candidate => {
      const score = similarity(result.text, candidate.text);
      if (score >= bestScore) {
        best = candidate;
        bestScore = score;
      }
    });
    if (!best) return { status: 'missing', docx, website: null };

    unusedExtra.delete(best);
    return { status: 'modified', docx, website: { type: best.type, text: best.text, blockIndex: best.blockIndex, visible: best.visible } };
  });

  const extraRows = extra.filter(item => unusedExtra.has(item));
  const counts = { matched: 0, hidden: 0, modified: 0, missing: 0, extra: extraRows.length };
  rows.forEach(row => { counts[row.status] += 1; });

  return { counts, rows, extra: extraRows };
}

module.exports = { buildReport };
