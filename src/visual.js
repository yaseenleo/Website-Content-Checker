// Builds the "Visual" report: one screenshot per page section that has an
// issue, with numbered boxes drawn on the page before the screenshot is taken.

const MAX_CLIP_HEIGHT = 2200;
const STATUS_COLORS = { missing: '#d92d20', modified: '#dc6803', extra: '#2563eb', 'no text': '#7a5af8' };
// Statuses that belong to only one check. "modified" belongs to both.
const DOC_ONLY = new Set(['missing']);
const SITE_ONLY = new Set(['extra', 'no text']);

const NOTES = {
  extra: 'On the website, but not in the document. Content needed.',
  modified: 'Wording on the website differs from the document.',
  missing: 'In the document, but not on the website.',
  'no text': 'This section has no text on the website, and nothing in the document belongs here. Check whether it needs copy (for example a heading or description).'
};

function shorten(text, length = 70) {
  return text.length > length ? `${text.slice(0, length - 1)}…` : text;
}

// Turn report rows into issues that each point at something on the page.
// A missing sentence is not on the page, so it points at the sentence that
// comes before it in the document (where it should be inserted).
function collectIssues(report) {
  const issues = [];
  const pageMeta = [];
  let anchor = null;
  let anchorText = '';

  for (const row of report.rows) {
    if (row.status === 'matched' && row.matchRef !== undefined) {
      anchor = row.matchRef;
      anchorText = row.docx.text;
    } else if (row.status === 'modified') {
      issues.push({
        status: 'modified',
        docxText: row.docx.text,
        websiteText: row.website.text,
        note: NOTES.modified,
        target: { block: row.website.blockIndex }
      });
    } else if (row.status === 'missing' && row.docx.type.startsWith('meta')) {
      pageMeta.push({
        status: 'missing',
        docxText: row.docx.text,
        websiteText: row.website?.text || '',
        note: `Page ${row.docx.type.replace('meta ', '')} does not match the document.`
      });
    } else if (row.status === 'missing') {
      issues.push({
        status: 'missing',
        docxText: row.docx.text,
        websiteText: '',
        note: anchor === null
          ? `${NOTES.missing} Should appear near the top of the page.`
          : `${NOTES.missing} Should appear after: "${shorten(anchorText)}"`,
        target: anchor === null ? { top: true } : { match: anchor }
      });
    }
  }

  for (const item of report.extra) {
    const times = item.alsoAt.length + 1;
    issues.push({
      status: 'extra',
      docxText: '',
      websiteText: item.text,
      // The heading above the text, so the same text in two sections stays two items.
      section: item.section || '',
      note: (item.kind === 'button/link' ? 'Button or link label on the website, but not in the document.' : NOTES.extra)
        + (times > 1 ? ` Appears ${times} times in this section.` : ''),
      target: { block: item.blockIndex },
      alsoAt: item.alsoAt.map(block => ({ block }))
    });
  }

  return { issues, pageMeta };
}

// In the browser: list every top-level section of <main> in page order, so
// the report can show sections that have no issues too.
function listSections() {
  const qa = window.__contentQa;
  const main = document.querySelector('main') || document.body;
  const outermost = [...main.querySelectorAll('section')]
    .filter(section => !main.contains(section.parentElement.closest('section')));
  // Content blocks placed directly in <main> without a <section> wrapper.
  const loose = [...main.children].filter(child => !child.matches('section') && !child.querySelector('section'));
  qa.sections = [...outermost, ...loose]
    .filter(el => el.getBoundingClientRect().height > 0)
    .sort((a, b) => (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1));

  return qa.sections.map((section, sectionId) => {
    const heading = section.querySelector('h1, h2, h3, h4');
    const text = (section.innerText || '').replace(/\s+/g, ' ').trim();
    return {
      sectionId,
      heading: heading ? heading.textContent.replace(/\s+/g, ' ').trim() : '',
      snippet: text.slice(0, 60),
      hasText: (text.match(/\p{L}/gu) || []).length >= 2,
      top: section.getBoundingClientRect().top + window.scrollY
    };
  });
}

// In the browser: find the element and page section for every issue.
function locateTargets(targets) {
  const qa = window.__contentQa;
  const main = document.querySelector('main') || document.body;
  const hasBox = el => {
    const rect = el.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
  };
  const sectionOf = el => qa.sections.find(section => section.contains(el)) || main;

  qa.targets = [];
  const targetIds = new Map();
  const rangeOf = ref => {
    if (ref.range) return ref.range;
    if (!ref.firstNode) return null;
    const range = document.createRange();
    range.setStartBefore(ref.firstNode);
    range.setEndAfter(ref.lastNode);
    return range;
  };

  return targets.map(target => {
    const ref = target.top ? { el: qa.sections[0] || main }
      : target.section !== undefined ? { el: qa.sections[target.section] }
        : target.match !== undefined ? qa.matched[target.match]
          : qa.blocks[target.block];
    if (!ref) return null;

    // Content inside a closed tab or accordion has no box: point at the
    // nearest ancestor that is drawn on the page.
    let el = ref.el;
    let hidden = false;
    while (el !== main && !hasBox(el) && el.parentElement) {
      el = el.parentElement;
      hidden = true;
    }
    // Measure the text itself when it is visible, so the box hugs the words.
    const key = hidden ? el : ref;
    let targetId = targetIds.get(key);
    if (targetId === undefined) {
      targetId = qa.targets.push({ el, range: hidden ? null : rangeOf(ref) }) - 1;
      targetIds.set(key, targetId);
    }
    const box = (qa.targets[targetId].range || el).getBoundingClientRect();

    const section = sectionOf(el);
    let sectionId = qa.sections.indexOf(section);
    if (sectionId < 0) sectionId = qa.sections.push(section) - 1;

    const heading = section.querySelector('h1, h2, h3, h4');
    const sectionRect = section.getBoundingClientRect();
    return {
      targetId,
      sectionId,
      sectionTop: sectionRect.top + window.scrollY,
      top: box.top + window.scrollY,
      heading: heading ? heading.textContent.replace(/\s+/g, ' ').trim() : '',
      hidden
    };
  });
}

// In the browser: draw numbered boxes for one section and return the area to capture.
function drawMarks({ sectionId, marks, colors, maxHeight }) {
  const qa = window.__contentQa;
  document.querySelector('#content-qa-overlay')?.remove();
  window.CSS?.highlights?.get('content-qa-current')?.clear();

  const overlay = document.createElement('div');
  overlay.id = 'content-qa-overlay';
  overlay.style.cssText = 'position:absolute;top:0;left:0;width:0;height:0;z-index:2147483647;pointer-events:none;';
  document.body.appendChild(overlay);

  const toPage = rect => ({
    top: rect.top + window.scrollY,
    left: rect.left + window.scrollX,
    width: rect.width,
    height: rect.height
  });
  const add = (style, text = '') => {
    const node = document.createElement('div');
    node.style.cssText = `position:absolute;box-sizing:border-box;${style}`;
    node.textContent = text;
    overlay.appendChild(node);
    return node;
  };

  const markBoxes = [];
  const badges = [];
  for (const mark of marks) {
    const target = qa.targets[mark.targetId];
    const box = toPage((target.range || target.el).getBoundingClientRect());
    const color = colors[mark.status];
    const label = mark.numbers.join(', ');
    const badge = `background:${color};color:#fff;font:700 13px/1 Arial,sans-serif;padding:5px 8px;border-radius:12px;white-space:nowrap;box-shadow:0 1px 4px #0005;z-index:1;`;

    if (mark.status === 'no text') {
      add(`top:${box.top + 6}px;left:${box.left + 6}px;width:${box.width - 12}px;height:${box.height - 12}px;border:4px dashed ${color};border-radius:6px;`);
      badges.push(add(`top:${box.top + 14}px;left:${box.left + 14}px;${badge}`, `${label} no text in this section`));
      markBoxes.push({ top: box.top, bottom: box.top + Math.min(box.height, 400) });
    } else if (mark.status === 'missing') {
      // An insertion line under the sentence the missing text should follow.
      const top = box.top + box.height + 4;
      add(`top:${top}px;left:${box.left}px;width:${Math.max(box.width, 120)}px;height:0;border-top:4px dashed ${color};`);
      badges.push(add(`top:${top - 12}px;left:${box.left - 10}px;${badge}`, `${label} missing here`));
      markBoxes.push({ top: box.top, bottom: top + 16 });
    } else {
      const pad = 4;
      add(`top:${box.top - pad}px;left:${box.left - pad}px;width:${box.width + pad * 2}px;height:${box.height + pad * 2}px;border:3px ${mark.hidden ? 'dashed' : 'solid'} ${color};background:${color}1f;border-radius:4px;`);
      badges.push(add(`top:${box.top - pad - 13}px;left:${box.left - pad - 10}px;${badge}`, label));
      markBoxes.push({ top: box.top - pad - 13, bottom: box.top + box.height + pad });
    }
  }

  // Badges of marks on neighbouring lines can land on top of each other:
  // move a badge to the right of any badge it would cover. Badges are drawn
  // above the boxes and lines (z-index), so a line never crosses a label.
  const placed = [];
  for (const node of badges) {
    let rect = node.getBoundingClientRect();
    // Keep it inside the screenshot when the text starts at the page edge.
    if (rect.left < 2) {
      node.style.left = `${parseFloat(node.style.left) + 2 - rect.left}px`;
      rect = node.getBoundingClientRect();
    }
    for (let tries = 0; tries < 20; tries += 1) {
      const hit = placed.find(other => rect.left < other.right + 4 && rect.right + 4 > other.left
        && rect.top < other.bottom && rect.bottom > other.top);
      if (!hit) break;
      node.style.left = `${parseFloat(node.style.left) + hit.right + 6 - rect.left}px`;
      rect = node.getBoundingClientRect();
    }
    placed.push(rect);
  }

  // Capture the whole section, or the part around the marks if it is very tall.
  const section = toPage(qa.sections[sectionId].getBoundingClientRect());
  let top = section.top;
  let bottom = section.top + section.height;
  if (bottom - top > maxHeight) {
    top = Math.max(section.top, Math.min(...markBoxes.map(b => b.top)) - 150);
    bottom = Math.min(top + maxHeight, Math.max(...markBoxes.map(b => b.bottom)) + 150);
  }
  // Never return an empty area, even if a mark sits outside the section box.
  if (bottom <= top + 10 && markBoxes.length) {
    top = Math.min(...markBoxes.map(b => b.top)) - 150;
    bottom = Math.max(...markBoxes.map(b => b.bottom)) + 150;
  }
  top = Math.max(0, top - 20);
  const width = document.documentElement.clientWidth;
  return { x: 0, y: Math.round(top), width, height: Math.round(bottom - top + 20) };
}

async function captureSections(page, report) {
  const { issues, pageMeta } = collectIssues(report);

  // Load lazy images so they appear in the screenshots.
  await page.evaluate(() => document.querySelectorAll('img[loading="lazy"]').forEach(img => { img.loading = 'eager'; }));
  await page.waitForLoadState('networkidle', { timeout: 8000 }).catch(() => {});

  // Hide everything outside <main> (header, footer, chat buttons) without
  // changing the layout, so nothing covers the sections in the screenshots.
  await page.evaluate(() => {
    const style = document.createElement('style');
    style.id = 'content-qa-capture';
    style.textContent = `
      body *:not(main, main *, #content-qa-overlay, #content-qa-overlay *) { visibility: hidden !important; }
      main, #content-qa-overlay { visibility: visible !important; }`;
    document.head.appendChild(style);
  });

  const outlineSections = await page.evaluate(listSections);
  outlineSections.filter(section => !section.hasText).forEach(section => {
    issues.push({ status: 'no text', docxText: '', websiteText: '', note: NOTES['no text'], target: { section: section.sectionId } });
  });

  // One target per issue, then the extra places a repeated text appears.
  const targets = issues.map(issue => issue.target);
  issues.forEach(issue => {
    issue.alsoAtIds = (issue.alsoAt || []).map(target => targets.push(target) - 1);
  });
  const placements = await page.evaluate(locateTargets, targets);
  const unplaced = [];
  const sections = new Map();

  issues.forEach((issue, index) => {
    const place = placements[index];
    if (!place) {
      unplaced.push(issue);
      return;
    }
    if (!sections.has(place.sectionId)) {
      const known = outlineSections[place.sectionId];
      sections.set(place.sectionId, {
        sectionId: place.sectionId,
        sectionTop: place.sectionTop,
        heading: place.heading || (known && !known.hasText ? 'Section without text' : known?.snippet) || '',
        items: []
      });
    }
    sections.get(place.sectionId).items.push({ issue, place, order: index });
  });

  // Number issues top to bottom down the page.
  const ordered = [...sections.values()].sort((a, b) => a.sectionTop - b.sectionTop);
  let number = 0;
  ordered.forEach(section => {
    section.items.sort((a, b) => a.place.top - b.place.top || a.order - b.order);
    section.items.forEach(item => { item.issue.number = ++number; });
  });

  const result = [];
  for (const section of ordered) {
    // Several issues on one element share one box with a combined label.
    const marks = new Map();
    for (const { issue, place } of section.items) {
      const places = [place, ...issue.alsoAtIds.map(id => placements[id])]
        .filter(other => other && other.sectionId === place.sectionId);
      for (const at of places) {
        const key = `${at.targetId}:${issue.status}`;
        if (!marks.has(key)) marks.set(key, { targetId: at.targetId, status: issue.status, hidden: at.hidden, numbers: [] });
        if (!marks.get(key).numbers.includes(issue.number)) marks.get(key).numbers.push(issue.number);
      }
      if (place.hidden) issue.note += ' It is inside a closed tab or accordion, so the box marks the area that contains it.';
    }

    await page.evaluate(id => window.__contentQa.sections[id].scrollIntoView({ block: 'start' }), section.sectionId);
    await page.waitForTimeout(400);
    const shoot = async sectionMarks => {
      const clip = await page.evaluate(drawMarks, {
        sectionId: section.sectionId,
        marks: sectionMarks,
        colors: STATUS_COLORS,
        maxHeight: MAX_CLIP_HEIGHT
      });
      const image = await page.screenshot({ fullPage: true, clip, type: 'jpeg', quality: 75, scale: 'css', animations: 'disabled' });
      return { image: image.toString('base64'), width: clip.width, height: clip.height };
    };
    const allMarks = [...marks.values()];
    const shot = await shoot(allMarks);
    // A section with issues from both checks also gets one screenshot per
    // check, so a filtered view never shows boxes from the other check.
    let views;
    if (allMarks.some(mark => DOC_ONLY.has(mark.status)) && allMarks.some(mark => SITE_ONLY.has(mark.status))) {
      views = {
        doc: await shoot(allMarks.filter(mark => !SITE_ONLY.has(mark.status))),
        site: await shoot(allMarks.filter(mark => !DOC_ONLY.has(mark.status)))
      };
    }

    result.push({
      sectionId: section.sectionId,
      heading: section.heading || '(section without a heading)',
      ...shot,
      views,
      issues: section.items.map(({ issue }) => {
        const { target, alsoAt, alsoAtIds, ...rest } = issue;
        return rest;
      })
    });
  }
  await page.evaluate(() => {
    document.querySelector('#content-qa-overlay')?.remove();
    document.querySelector('#content-qa-capture')?.remove();
  });

  // Every section of the page, in order, with its issue numbers (empty = OK).
  const outline = outlineSections.map(section => {
    const shot = result.find(item => item.sectionId === section.sectionId);
    return {
      sectionId: section.sectionId,
      heading: section.heading || (section.hasText ? section.snippet : 'Section without text'),
      hasText: section.hasText,
      issueNumbers: shot ? shot.issues.map(issue => issue.number) : []
    };
  });

  return { outline, sections: result, pageMeta, unplaced: unplaced.map(({ target, alsoAt, alsoAtIds, ...rest }) => rest) };
}

module.exports = { captureSections, STATUS_COLORS };
