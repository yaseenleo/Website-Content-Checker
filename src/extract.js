// Turn text into a consistent format before comparing it.
function cleanText(value) {
  return String(value || '').replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
}

function normalizeForMatch(value) {
  return cleanText(
    String(value || '')
      .replace(/[­​‌‍﻿]/g, '')
      .replace(/[‘’]/g, "'")
      .replace(/[“”]/g, '"')
      .replace(/[‐-―]/g, '-')
      .replace(/…/g, '...')
      .replace(/●/g, '')
  );
}

function splitSentences(text) {
  if (typeof Intl.Segmenter === 'function') {
    return Array.from(new Intl.Segmenter('en', { granularity: 'sentence' }).segment(text))
      .map(sentence => cleanText(sentence.segment))
      .filter(Boolean);
  }
  return text.split(/(?<=[.!?])\s+/).map(cleanText).filter(Boolean);
}

// Text of an element with a space between child blocks (table cells, <br>),
// so "Cell 1" + "Cell 2" does not become "Cell 1Cell 2".
function spacedText($, element) {
  const clone = $(element).clone();
  clone.find('ul, ol').remove();
  clone.find('br').replaceWith('\n');
  clone.find('td, th, p, div').each((_, child) => { $(child).append('\n'); });
  return clone.text();
}

// Writers put buttons that sit side by side on one line, separated by tabs
// or a run of spaces ("GET FREE QUOTE<tab>CALL"). Each one is its own item.
const WIDE_GAP = /\t+|[  ]{3,}/;

// Keep meaningful content blocks in their document order.
function rawBlocksFromHtml(html, cheerio, rootSelector = 'body') {
  const $ = cheerio.load(html);
  const root = $(rootSelector).first().length ? $(rootSelector).first() : $('body');
  const blocks = [];

  root.find('h1, h2, h3, h4, h5, h6, p, li, td, th').each((_, element) => {
    const item = $(element);
    // Paragraphs inside list items or cells are read as part of that item.
    if (element.tagName.toLowerCase() === 'p' && item.parents('li, td, th').length) return;

    const raw = spacedText($, element);
    const text = cleanText(raw);
    if (!text) return;
    // Lines as shown in Word (split at line breaks), used to match short
    // website labels such as a card title.
    const lines = raw.split('\n').flatMap(line => line.split(WIDE_GAP)).map(cleanText).filter(Boolean);
    const parts = raw.split(WIDE_GAP).map(cleanText).filter(Boolean);

    let type = element.tagName.toLowerCase();
    if (type === 'td' || type === 'th') type = 'table cell';
    blocks.push({ type, text, lines, parts });
  });

  return blocks;
}

async function extractDocxContent(buffer, mammoth, cheerio) {
  const result = await mammoth.convertToHtml({ buffer });
  const extracted = rawBlocksFromHtml(result.value, cheerio, 'body');
  const blocks = [];

  for (let index = 0; index < extracted.length; index += 1) {
    const current = extracted[index];
    const next = extracted[index + 1];
    if (/^title$/i.test(current.text) && next) {
      blocks.push({ type: 'meta title', text: next.text });
      index += 1;
    } else if (/^descript(?:ion)?$/i.test(current.text) && next) {
      blocks.push({ type: 'meta description', text: next.text });
      index += 1;
    } else {
      // "Free Proof | Rapid Production" lists are shown as separate items on the page.
      (current.parts || [current.text])
        .flatMap(part => part.split(/\s+\|\s+/))
        .flatMap(splitSentences)
        // Bare list numbers ("2.") come from Word numbering, not page copy.
        .filter(text => !/^\d+[.)]?$/.test(text))
        .forEach(text => blocks.push({ type: current.type, text }));
    }
  }

  // Every line of the document in order, for the website -> document check.
  const lines = extracted.flatMap(block => block.lines);
  return { blocks, lines };
}

// Runs in the browser. Builds one searchable string of the whole page (for the
// DOCX -> website check) and a list of the page's own content blocks inside
// <main> (for the website -> DOCX check).
async function preparePageIndex(page) {
  return page.evaluate(() => {
    const skipped = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'SVG']);
    const textBlocks = 'p, li, h1, h2, h3, h4, h5, h6, td, th, blockquote, figcaption, dt, dd, summary, label, legend, caption';
    const uiBlocks = 'a, button';
    const boxBlocks = 'div, section, article, aside, header, footer, nav, form, main, ul, ol, table';
    const normalizeChar = character => {
      if (/[­​‌‍﻿●]/.test(character)) return '';
      if (character === '‘' || character === '’') return "'";
      if (character === '“' || character === '”') return '"';
      if (/[‐-―]/.test(character)) return '-';
      if (character === '…') return '...';
      if (/\s/.test(character)) return ' ';
      return character;
    };
    const blockOf = parent =>
      parent.closest(textBlocks) || parent.closest(uiBlocks) || parent.closest(boxBlocks) || document.body;

    const parts = [];
    const map = [];
    let lastSpace = true;
    let previousBlock = null;
    let previousEntry = null;
    const add = (character, entry) => {
      for (const ch of normalizeChar(character)) {
        if (ch === ' ' && lastSpace) continue;
        lastSpace = ch === ' ';
        parts.push(ch);
        previousEntry = entry;
        map.push(entry);
      }
    };

    const main = document.querySelector('main') || document.body;
    const siteBlocks = [];
    const blockRecords = new Map();
    let currentSection = '';

    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const parent = node.parentElement;
      if (!parent || skipped.has(parent.tagName.toUpperCase()) || parent.closest('svg')) continue;
      const block = blockOf(parent);
      const visible = parent.checkVisibility ? parent.checkVisibility({ checkVisibilityCSS: true }) : true;

      // Separate blocks with a space, but not before closing punctuation
      // ("see <a>our guide</a>." must stay "see our guide.").
      const firstChar = node.data.trimStart()[0] || '';
      if (previousBlock && block !== previousBlock && !lastSpace && !/[.,;:!?)\]]/.test(firstChar)) {
        add(' ', previousEntry);
      }
      for (let offset = 0; offset < node.data.length; offset += 1) {
        add(node.data[offset], { node, offset, visible });
      }
      previousBlock = block;

      // Website-side content, limited to <main> so the shared header and
      // footer are not reported on every page.
      if (!main.contains(node)) continue;
      if (/^H[1-4]$/.test(block.tagName) && !blockRecords.has(block)) {
        currentSection = block.textContent.replace(/\s+/g, ' ').trim() || currentSection;
      }
      let record = blockRecords.get(block);
      if (!record) {
        const tag = block.tagName.toLowerCase();
        record = {
          el: block,
          tag,
          kind: /^h[1-6]$/.test(tag) ? 'heading' : block.matches(uiBlocks) ? 'button/link' : 'text',
          section: currentSection,
          raw: '',
          visible: false,
          clone: Boolean(block.closest('[class*="clone"]'))
        };
        blockRecords.set(block, record);
        siteBlocks.push(record);
      }
      // Text from neighbouring block-level children (e.g. flex items) needs a space.
      const isBlockLevel = el => getComputedStyle(el).display !== 'inline';
      if (record.lastParent && record.lastParent !== parent && !/\s$/.test(record.raw) && !/^[\s.,;:!?)\]]/.test(node.data)
        && (isBlockLevel(parent) || isBlockLevel(record.lastParent))) {
        record.raw += ' ';
      }
      record.raw += node.data;
      record.lastParent = parent;
      if (node.data.trim()) {
        record.firstNode = record.firstNode || node;
        record.lastNode = node;
      }
      record.visible = record.visible || visible;
    }

    const style = document.createElement('style');
    style.textContent = '::highlight(content-qa-current) { background: #facc15; color: #000; }';
    document.head.appendChild(style);
    window.__contentQa = { text: parts.join(''), map, blocks: siteBlocks.map(({ el, firstNode, lastNode }) => ({ el, firstNode, lastNode })), matched: [] };
    if (window.CSS?.highlights) CSS.highlights.set('content-qa-current', new Highlight());

    return siteBlocks
      .map(({ tag, kind, section, raw, visible, clone }, blockIndex) => ({ blockIndex, tag, kind, section, clone, text: raw.replace(/\s+/g, ' ').trim(), visible }))
      .filter(block => block.text);
  });
}

async function findAndHighlight(page, sentence) {
  return page.evaluate(needle => {
    const index = window.__contentQa;
    const highlight = window.CSS?.highlights?.get('content-qa-current');
    if (highlight) highlight.clear();

    // Prefer a visible occurrence inside <main> (pages repeat text in the
    // header, footer and mobile-only markup), then any visible one.
    const main = document.querySelector('main') || document.body;
    // Text typed in capitals in the document ("CHAT NOW") is a label whose
    // capitals are only styling, so it also matches "Chat Now" on the page.
    const letters = needle.match(/\p{L}/gu) || [];
    const ignoreCase = letters.length >= 2 && needle === needle.toUpperCase() && needle !== needle.toLowerCase();
    const occurrences = [];
    if (ignoreCase) {
      const pattern = new RegExp(needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'giu');
      for (let found = pattern.exec(index.text); found; found = pattern.exec(index.text)) {
        occurrences.push([found.index, found[0].length]);
        pattern.lastIndex = found.index + 1;
      }
    } else {
      for (let start = index.text.indexOf(needle); start >= 0; start = index.text.indexOf(needle, start + 1)) {
        occurrences.push([start, needle.length]);
      }
    }

    let firstHidden = -1;
    let fallback = -1;
    let chosen = -1;
    let length = needle.length;
    for (const [start, size] of occurrences) {
      let visible = true;
      for (let offset = start; offset < start + size; offset += 1) {
        if (!index.map[offset].visible) { visible = false; break; }
      }
      if (!visible) {
        if (firstHidden < 0) firstHidden = start;
      } else if (main.contains(index.map[start].node)) {
        chosen = start;
        length = size;
        break;
      } else if (fallback < 0) {
        fallback = start;
        length = size;
      }
    }
    if (chosen < 0) chosen = fallback;
    if (chosen < 0) return { status: firstHidden >= 0 ? 'hidden' : 'missing' };

    const first = index.map[chosen];
    const last = index.map[chosen + length - 1];
    const range = document.createRange();
    range.setStart(first.node, first.offset);
    range.setEnd(last.node, last.offset + 1);
    if (highlight) highlight.add(range);
    range.startContainer.parentElement?.scrollIntoView({ block: 'center', behavior: 'smooth' });
    // Remember where it was found inside <main>, so the visual report can
    // place a missing sentence after it.
    if (!main.contains(first.node)) return { status: 'matched' };
    index.matched.push({ el: first.node.parentElement, range });
    return { status: 'matched', matchRef: index.matched.length - 1 };
  }, normalizeForMatch(sentence));
}

// Website sentences that do not appear anywhere in the DOCX.
const SHORT_TEXT_WORDS = 6;
const stripEndPunctuation = text => text.replace(/[\s.,:;!?]+$/, '');

// Decides whether a website sentence is covered by the document.
// Long text may appear inside a document sentence. Short text (labels,
// titles, buttons) must match a whole document line or segment; otherwise
// "Durable" would count as present just because a sentence mentions it.
function documentMatcher(docxBlocks, docxLines) {
  const corpus = normalizeForMatch(docxBlocks.map(block => block.text).join(' ')).toLowerCase();
  const original = docxLines.length ? docxLines : docxBlocks.map(block => block.text);
  const lines = original.map(line => normalizeForMatch(line).toLowerCase());
  const segments = new Set();
  const addSegments = text => {
    [text, ...text.split(/\s+[|–—-]\s+|:\s+|\s*\|\s*/)]
      .map(part => stripEndPunctuation(part.trim()))
      .filter(Boolean)
      .forEach(part => segments.add(part));
  };
  lines.forEach((line, index) => {
    addSegments(line);
    // Split before lowercasing: the sentence splitter needs the capitals.
    splitSentences(normalizeForMatch(original[index])).forEach(sentence => addSegments(sentence.toLowerCase()));
    // A website line can join lines the document splits ("Free Shipping" +
    // "At Your Doorstep" -> "Free Shipping At Your Doorstep").
    if (lines[index + 1]) addSegments(`${line} ${lines[index + 1]}`);
    if (lines[index + 2]) addSegments(`${line} ${lines[index + 1]} ${lines[index + 2]}`);
  });

  return key => {
    const text = stripEndPunctuation(key);
    if (segments.has(text)) return true;
    return text.split(' ').length >= SHORT_TEXT_WORDS && corpus.includes(text);
  };
}

function findExtraContent(siteBlocks, docxBlocks, docxLines = []) {
  const inDocument = documentMatcher(docxBlocks, docxLines);
  const seen = new Set();
  const bySection = new Map();
  const extra = [];
  // Visible blocks first, so a hidden copy (e.g. mobile-only markup) of
  // visible text is recognised as a repeat. Slider clones are skipped.
  const ordered = [...siteBlocks.filter(b => b.visible), ...siteBlocks.filter(b => !b.visible)].filter(b => !b.clone);

  for (const block of ordered) {
    for (const sentence of splitSentences(block.text)) {
      const key = normalizeForMatch(sentence).toLowerCase();
      // Skip text with fewer than two letters (numbers, star ratings, avatar
      // initials such as "M").
      if ((key.match(/\p{L}/gu) || []).length < 2 || inDocument(key)) continue;
      // Hidden repeats (mobile-only copies) are skipped. Visible repeats in
      // the same section become one item listing every place it appears;
      // in another section they are a new item (e.g. a "Content Required"
      // placeholder used in several sections).
      if (seen.has(key) && !block.visible) continue;
      seen.add(key);
      const sectionKey = `${block.section}
${key}`;
      if (bySection.has(sectionKey)) {
        const item = bySection.get(sectionKey);
        if (item.blockIndex !== block.blockIndex) item.alsoAt.push(block.blockIndex);
        continue;
      }
      const item = { type: block.tag, kind: block.kind, section: block.section, visible: block.visible, blockIndex: block.blockIndex, alsoAt: [], text: sentence };
      bySection.set(sectionKey, item);
      extra.push(item);
    }
  }
  // Back into page order for the report.
  return extra.sort((a, b) => a.blockIndex - b.blockIndex);
}

async function openPage(browser, url) {
  const page = await browser.newPage({ viewport: null });
  // Note stylesheets that fail to load: the screenshots would look unstyled.
  page.qaWarnings = [];
  const cssFailed = request => {
    if (request.resourceType() === 'stylesheet') {
      page.qaWarnings.push(`Stylesheet did not load: ${request.url()}`);
    }
  };
  page.on('requestfailed', cssFailed);
  page.on('response', response => { if (response.status() >= 400) cssFailed(response.request()); });
  try {
    await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 45000 });
    // Give client-rendered page content a moment to appear.
    await page.waitForTimeout(2000);
    return page;
  } catch (error) {
    await page.close();
    throw error;
  }
}

async function checkPage(page, docxBlocks, docxLines = []) {
  const siteBlocks = await preparePageIndex(page);
  const meta = await page.evaluate(() => ({
    title: document.title,
    description: document.querySelector('meta[name="description"]')?.content || ''
  }));
  const docxResults = [];

  for (const block of docxBlocks) {
    if (block.type === 'meta title' || block.type === 'meta description') {
      const actual = block.type === 'meta title' ? meta.title : meta.description;
      const status = normalizeForMatch(actual) === normalizeForMatch(block.text) ? 'matched' : 'missing';
      docxResults.push({ ...block, status, actual });
      continue;
    }
    const { status, matchRef } = await findAndHighlight(page, block.text);
    docxResults.push({ ...block, status, matchRef });
    await page.waitForTimeout(700);
  }

  return { docxResults, extra: findExtraContent(siteBlocks, docxBlocks, docxLines) };
}

module.exports = {
  cleanText,
  normalizeForMatch,
  splitSentences,
  extractDocxContent,
  openPage,
  checkPage
};
