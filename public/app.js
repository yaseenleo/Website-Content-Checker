const $ = selector => document.querySelector(selector);
const folderInput = $('#folderInput');
const dropZone = $('#dropZone');
const urlStep = $('#urlStep');
const fileList = $('#fileList');
const compareButton = $('#compareButton');
const message = $('#message');
const resultsSection = $('#resultsSection');
const reportResults = $('#results');
const visualResults = $('#visualResults');
const tabs = { visual: [$('#tabVisual'), $('#visualPanel')], report: [$('#tabReport'), $('#reportPanel')] };
const lightbox = $('#lightbox');

let selectedFiles = [];
let lastResults = [];

const ISSUE_STATUSES = ['missing', 'modified', 'extra', 'no text'];
const css = status => status.replace(' ', '-');

// Which check the results show. Both checks always run; this only filters
// what is shown and exported. "Modified" belongs to both checks.
const VIEWS = {
  both: {
    title: 'Both checks',
    hint: 'Text from the document that is missing on the page, and page text the document does not cover.',
    issues: ['missing', 'modified', 'extra', 'no text'],
    stats: ['missing', 'modified', 'extra', 'no text', 'hidden', 'matched']
  },
  doc: {
    title: 'Document → website',
    hint: 'Is everything in the document on the page? Shows Missing and Modified.',
    issues: ['missing', 'modified'],
    stats: ['missing', 'modified', 'hidden', 'matched']
  },
  site: {
    title: 'Website → document',
    hint: 'Does the page have text the document does not cover? Shows Extra, Modified and No text.',
    issues: ['extra', 'modified', 'no text'],
    stats: ['extra', 'modified', 'no text']
  }
};
const STAT_LABELS = { missing: 'Missing', modified: 'Modified', extra: 'Extra', 'no text': 'No text', hidden: 'Hidden', matched: 'Matched' };
let currentView = 'both';
const inView = status => VIEWS[currentView].issues.includes(status);

function make(tag, className, text) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function pill(status, text = status) {
  return make('span', `pill ${css(status)}`, text);
}

// ---------------------------------------------------------------- Files

function renderFileList() {
  fileList.innerHTML = '';
  selectedFiles.forEach((entry, index) => {
    const row = make('div', 'file-row');
    const name = make('div', 'file-name');
    name.append(make('span', 'file-icon', 'DOCX'), make('span', '', entry.file.relativePath || entry.file.name));
    name.title = entry.file.relativePath || entry.file.name;
    const url = make('input');
    url.type = 'url';
    url.required = true;
    url.placeholder = 'https://example.com/page';
    url.value = entry.url;
    url.setAttribute('aria-label', `Page URL for ${entry.file.name}`);
    url.addEventListener('input', () => { entry.url = url.value; });
    const remove = make('button', 'remove-file', '×');
    remove.type = 'button';
    remove.setAttribute('aria-label', `Remove ${entry.file.name}`);
    remove.addEventListener('click', () => {
      selectedFiles.splice(index, 1);
      renderFileList();
    });
    row.append(name, url, remove);
    fileList.append(row);
  });

  urlStep.hidden = selectedFiles.length === 0;
  compareButton.disabled = selectedFiles.length === 0;
  message.textContent = selectedFiles.length
    ? `${selectedFiles.length} document(s) ready. Add a URL beside each one.`
    : '';
}

function addFiles(files) {
  const docx = files
    .filter(file => file.name.toLowerCase().endsWith('.docx') && !file.name.startsWith('~$'))
    .sort((a, b) => (a.relativePath || a.name).localeCompare(b.relativePath || b.name));
  if (!docx.length) {
    message.textContent = 'No DOCX files found. Only .docx files are used (not .doc).';
    return;
  }
  // Add to the list, keeping URLs already typed; replace a file with the same name.
  docx.forEach(file => {
    const key = file.relativePath || file.name;
    const existing = selectedFiles.find(entry => (entry.file.relativePath || entry.file.name) === key);
    if (existing) existing.file = file;
    else selectedFiles.push({ file, url: '' });
  });
  renderFileList();
}

folderInput.addEventListener('change', () => {
  addFiles(Array.from(folderInput.files));
  folderInput.value = '';
});

// Read a dropped folder, including subfolders.
async function filesFromEntry(entry, prefix = '') {
  if (entry.isFile) {
    const file = await new Promise((resolve, reject) => entry.file(resolve, reject));
    file.relativePath = prefix + file.name;
    return [file];
  }
  const reader = entry.createReader();
  const children = [];
  // readEntries returns results in batches until it returns an empty list.
  for (let batch = await readBatch(reader); batch.length; batch = await readBatch(reader)) {
    children.push(...batch);
  }
  const nested = await Promise.all(children.map(child => filesFromEntry(child, `${prefix}${entry.name}/`)));
  return nested.flat();
}

function readBatch(reader) {
  return new Promise((resolve, reject) => reader.readEntries(resolve, reject));
}

['dragenter', 'dragover'].forEach(type => dropZone.addEventListener(type, event => {
  event.preventDefault();
  dropZone.classList.add('is-dragging');
}));
['dragleave', 'drop'].forEach(type => dropZone.addEventListener(type, () => dropZone.classList.remove('is-dragging')));

dropZone.addEventListener('drop', async event => {
  event.preventDefault();
  // Entries must be read synchronously, before the first await.
  const entries = Array.from(event.dataTransfer.items || [])
    .map(item => item.webkitGetAsEntry?.())
    .filter(Boolean);
  try {
    const files = entries.length
      ? (await Promise.all(entries.map(entry => filesFromEntry(entry)))).flat()
      : Array.from(event.dataTransfer.files);
    addFiles(files);
  } catch (error) {
    message.textContent = `Could not read the dropped items: ${error.message}`;
  }
});

// Stop the browser from opening a file dropped just outside the zone.
['dragover', 'drop'].forEach(type => window.addEventListener(type, event => event.preventDefault()));

// ---------------------------------------------------------------- Compare

function setBusy(busy) {
  compareButton.disabled = busy;
  compareButton.classList.toggle('is-busy', busy);
  compareButton.querySelector('.btn-label').textContent = busy ? 'Comparing…' : 'Compare content';
}

compareButton.addEventListener('click', async () => {
  if (selectedFiles.some(entry => !entry.url.trim())) {
    message.textContent = 'Please enter a page URL for every document.';
    return;
  }

  const formData = new FormData();
  selectedFiles.forEach(entry => formData.append('documents', entry.file, entry.file.name));
  formData.append('urlRows', JSON.stringify(selectedFiles.map(entry => entry.url.trim())));
  setBusy(true);
  message.textContent = 'Comparing… a browser window opens and highlights each sentence it checks.';

  try {
    const response = await fetch('/api/compare', { method: 'POST', body: formData });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || 'The comparison failed.');
    lastResults = data.results;
    renderVisual(lastResults);
    renderReport(lastResults);
    resultsSection.hidden = false;
    showTab('visual');
    message.textContent = 'Comparison finished.';
    resultsSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (error) {
    message.textContent = error.message;
  } finally {
    setBusy(false);
  }
});

$('#clearButton').addEventListener('click', () => {
  reportResults.innerHTML = '';
  visualResults.innerHTML = '';
  lastResults = [];
  resultsSection.hidden = true;
});

// ---------------------------------------------------------------- Tabs

function showTab(name) {
  Object.entries(tabs).forEach(([key, [tab, panel]]) => {
    const active = key === name;
    tab.classList.toggle('is-active', active);
    tab.setAttribute('aria-selected', String(active));
    panel.hidden = !active;
  });
}
Object.keys(tabs).forEach(name => tabs[name][0].addEventListener('click', () => showTab(name)));

// ---------------------------------------------------------------- Which check to show

const segments = document.querySelectorAll('.segment');

function setView(view) {
  currentView = view;
  segments.forEach(segment => {
    const active = segment.dataset.view === view;
    segment.classList.toggle('is-active', active);
    segment.setAttribute('aria-checked', String(active));
    segment.tabIndex = active ? 0 : -1;
  });
  $('#viewHint').textContent = VIEWS[view].hint;
  $('#printView').textContent = `Shows: ${VIEWS[view].title}. ${VIEWS[view].hint}`;
  document.querySelectorAll('.legend [data-status]').forEach(item => { item.hidden = !inView(item.dataset.status); });
  if (lastResults.length) {
    renderVisual(lastResults);
    renderReport(lastResults);
  }
}

segments.forEach(segment => {
  segment.addEventListener('click', () => setView(segment.dataset.view));
  // Arrow keys move between the options, as in any radio group.
  segment.addEventListener('keydown', event => {
    const step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key];
    if (!step) return;
    event.preventDefault();
    const list = [...segments];
    const next = list[(list.indexOf(segment) + step + list.length) % list.length];
    setView(next.dataset.view);
    next.focus();
  });
});
setView('both');

// ---------------------------------------------------------------- Shared page card

function countIssues(result) {
  const visual = result.visual || {};
  const counts = { ...result.counts, 'no text': 0 };
  (visual.sections || []).forEach(section => section.issues.forEach(issue => {
    if (issue.status === 'no text') counts['no text'] += 1;
  }));
  return counts;
}

function pageCard(result, showStats) {
  const card = make('article', 'card page-card');
  const head = make('div', 'page-head');
  const title = make('div');
  title.append(make('h3', '', result.fileName.replace(/\.docx$/i, '')));
  const link = make('a', 'page-url', result.url);
  link.href = result.url;
  link.target = '_blank';
  link.rel = 'noopener';
  title.append(link);
  head.append(title);

  if (showStats && !result.error) {
    const counts = countIssues(result);
    const stats = make('div', 'stats');
    VIEWS[currentView].stats.forEach(status => {
      const stat = make('div', `stat ${css(status)}`);
      stat.append(make('b', '', counts[status] || 0), make('span', '', STAT_LABELS[status]));
      stats.append(stat);
    });
    head.append(stats);
  }

  const body = make('div', 'page-body');
  (result.warnings || []).forEach(text => body.append(make('p', 'notice warn', text)));
  card.append(head, body);
  return { card, body };
}

// ---------------------------------------------------------------- Visual tab

function issueTable(issues) {
  const table = make('table', 'issue-table');
  const head = make('tr');
  ['#', 'Status', 'Text', 'What to do'].forEach(title => head.append(make('th', '', title)));
  table.createTHead().append(head);
  const body = table.createTBody();
  issues.forEach(issue => {
    const row = make('tr');
    const num = make('td');
    if (issue.number !== undefined) num.append(make('span', `issue-num ${css(issue.status)}`, issue.number));
    const status = make('td');
    status.append(pill(issue.status));
    const text = make('td', 'issue-text');
    [['DOCUMENT', issue.docxText], ['WEBSITE', issue.websiteText]].forEach(([label, value]) => {
      if (!value) return;
      const line = make('div');
      line.append(make('b', '', label), document.createTextNode(value));
      text.append(line);
    });
    if (!text.childNodes.length) text.append(make('span', 'row-type', '—'));
    row.append(num, status, text, make('td', 'issue-note', issue.note));
    body.append(row);
  });
  return table;
}

function outlineBlock(visual, pageIndex) {
  const block = make('div', 'outline');
  const outline = visual.outline || [];
  const withIssues = outline.filter(item => item.issueNumbers.length).length;
  block.append(make('h4', 'block-title', `Page sections (${outline.length})`));
  const okText = currentView === 'both' ? 'match the document' : 'have no issues for this check';
  const numbering = currentView === 'both' ? '' : ' Item numbers stay the same in every view, so some numbers are skipped here.';
  block.append(make('p', 'block-hint', `${withIssues} section(s) need attention, ${outline.length - withIssues} ${okText}. Click a section to jump to its screenshot.${numbering}`));

  // A strip showing where on the page the issues are.
  const bar = make('div', 'outline-bar');
  bar.setAttribute('aria-hidden', 'true');
  outline.forEach(item => {
    const shot = visual.sections.find(section => section.sectionId === item.sectionId);
    const seg = make('span', 'bar-seg');
    seg.style.flex = '1';
    if (shot) {
      const order = ['no text', 'missing', 'modified', 'extra'];
      const worst = order.find(status => shot.issues.some(issue => issue.status === status));
      seg.classList.add(css(worst));
    }
    bar.append(seg);
  });
  block.append(bar);

  const list = make('ol', 'outline-list');
  outline.forEach((item, index) => {
    const li = make('li');
    const shot = visual.sections.find(section => section.sectionId === item.sectionId);
    const entry = make(shot ? 'button' : 'div', `outline-item${shot ? '' : ' is-ok'}`);
    entry.append(make('span', 'outline-num', index + 1), make('span', 'outline-name', item.heading || 'Untitled section'));
    entry.title = item.heading;
    if (shot) {
      const statuses = ISSUE_STATUSES.filter(status => shot.issues.some(issue => issue.status === status));
      statuses.forEach(status => entry.append(pill(status, `${shot.issues.filter(issue => issue.status === status).length} ${status}`)));
      entry.type = 'button';
      entry.addEventListener('click', () => document.getElementById(`shot-${pageIndex}-${item.sectionId}`)?.scrollIntoView({ behavior: 'smooth' }));
    } else {
      entry.append(pill('ok', 'OK'));
    }
    li.append(entry);
    list.append(li);
  });
  block.append(list);
  return block;
}

// The visual report limited to the current view. A section with issues from
// both checks has a screenshot per check, so the boxes match the table.
function viewVisual(visual) {
  const sections = visual.sections.map(({ views, ...section }) => {
    const issues = section.issues.filter(issue => inView(issue.status));
    if (!issues.length) return null;
    return { ...section, ...(currentView !== 'both' && views?.[currentView]), issues };
  }).filter(Boolean);
  const kept = new Set(sections.flatMap(section => section.issues.map(issue => issue.number)));
  return {
    outline: (visual.outline || []).map(item => ({ ...item, issueNumbers: item.issueNumbers.filter(number => kept.has(number)) })),
    sections,
    pageMeta: visual.pageMeta.filter(issue => inView(issue.status)),
    unplaced: visual.unplaced.filter(issue => inView(issue.status))
  };
}

const NO_ISSUES = {
  both: 'No issues found. Every section matches the document.',
  doc: 'No issues found. Everything in the document is on the page.',
  site: 'No issues found. All text on the page is in the document.'
};

function renderVisual(results) {
  visualResults.innerHTML = '';
  results.forEach((result, pageIndex) => {
    const { card, body } = pageCard(result, true);
    const visual = result.visual?.sections && !result.visual.error ? viewVisual(result.visual) : result.visual;
    if (result.error || !visual || visual.error) {
      const reason = result.error || visual?.error
        || 'No screenshot data was returned. The checker server is probably an older copy: stop it (Ctrl+C), run "npm start" again, then rerun the comparison.';
      body.append(make('p', 'notice error', reason));
      visualResults.append(card);
      return;
    }

    const total = visual.sections.reduce((sum, section) => sum + section.issues.length, 0) + visual.pageMeta.length + visual.unplaced.length;
    if (!total) body.append(make('p', 'notice ok', NO_ISSUES[currentView]));
    if (visual.outline?.length) body.append(outlineBlock(visual, pageIndex));

    if (visual.pageMeta.length) {
      const block = make('section', 'shot-section');
      block.append(make('h4', 'block-title', 'Page title and description'), issueTable(visual.pageMeta));
      body.append(block);
    }

    visual.sections.forEach(section => {
      const block = make('section', 'shot-section');
      block.id = `shot-${pageIndex}-${section.sectionId}`;
      const position = (visual.outline || []).findIndex(item => item.sectionId === section.sectionId);
      const head = make('div', 'shot-head');
      const h4 = make('h4');
      if (position >= 0) h4.append(make('span', 'shot-index', `Section ${position + 1} · `));
      h4.append(document.createTextNode(section.heading));
      head.append(h4);
      ISSUE_STATUSES.forEach(status => {
        const count = section.issues.filter(issue => issue.status === status).length;
        if (count) head.append(pill(status, `${count} ${status}`));
      });

      const shot = make('button', 'shot');
      shot.type = 'button';
      shot.setAttribute('aria-label', `Open full-size screenshot of "${section.heading}"`);
      const image = make('img');
      image.src = `data:image/jpeg;base64,${section.image}`;
      image.alt = `Screenshot of the "${section.heading}" section with issues marked`;
      image.width = section.width;
      image.height = section.height;
      shot.append(image);
      shot.addEventListener('click', () => openLightbox(image.src, section.heading));

      block.append(head, shot, issueTable(section.issues));
      body.append(block);
    });

    if (visual.unplaced.length) {
      const block = make('section', 'shot-section');
      block.append(make('h4', 'block-title', 'Could not be located on the page'), issueTable(visual.unplaced));
      body.append(block);
    }
    visualResults.append(card);
  });
}

function openLightbox(src, title) {
  $('#lightboxImage').src = src;
  $('#lightboxImage').alt = `Full-size screenshot of "${title}"`;
  $('#lightboxTitle').textContent = title;
  lightbox.showModal();
}
$('#lightboxClose').addEventListener('click', () => lightbox.close());
lightbox.addEventListener('click', event => { if (event.target === lightbox) lightbox.close(); });

// ---------------------------------------------------------------- Detailed report tab

// [key, label, test, views the chip appears in]
const FILTERS = [
  ['issues', 'Issues only', row => ['missing', 'modified', 'extra'].includes(row.status), ['both', 'doc', 'site']],
  ['all', 'All', () => true, ['both', 'doc']],
  ['missing', 'Missing', row => row.status === 'missing', ['both', 'doc']],
  ['modified', 'Modified', row => row.status === 'modified', ['both', 'doc', 'site']],
  ['extra', 'Extra', row => row.status === 'extra', ['both', 'site']],
  ['hidden', 'Hidden', row => row.status === 'hidden', ['both', 'doc']],
  ['matched', 'Matched', row => row.status === 'matched', ['both', 'doc']]
];

function reportRow(status, label, docxText, websiteText) {
  const row = make('div', 'row');
  const meta = make('div', 'row-meta');
  meta.append(pill(status), make('span', 'row-type', label));
  const box = (title, text) => {
    const node = make('div', `row-text${text ? '' : ' empty'}`);
    node.append(make('b', '', title), document.createTextNode(text || '—'));
    return node;
  };
  row.append(meta, box('DOCUMENT', docxText), box('WEBSITE', websiteText));
  return row;
}

function renderReport(results) {
  reportResults.innerHTML = '';
  results.forEach(result => {
    const { card, body } = pageCard(result, true);
    if (result.error) {
      body.append(make('p', 'notice error', result.error));
      reportResults.append(card);
      return;
    }

    // Every row in one list, so the filter applies to both directions.
    // Website → document only: modified rows move into that block, because
    // they are page text worded differently from the document.
    const showDoc = currentView !== 'site';
    const showSite = currentView !== 'doc';
    const rows = [
      ...(showDoc ? result.rows.map(row => ({ status: row.status, direction: 'doc', row })) : []),
      ...(currentView === 'site' ? result.rows.filter(row => row.status === 'modified').map(row => ({ status: 'modified', direction: 'site', row })) : []),
      ...(showSite ? result.extra.map(item => ({ status: 'extra', direction: 'site', item })) : [])
    ];
    const filters = make('div', 'filters');
    filters.setAttribute('role', 'group');
    filters.setAttribute('aria-label', 'Filter rows');
    const content = make('div');

    const draw = key => {
      const test = FILTERS.find(([name]) => name === key)[2];
      filters.querySelectorAll('.chip').forEach(chip => {
        chip.classList.toggle('is-active', chip.dataset.filter === key);
        chip.setAttribute('aria-pressed', String(chip.dataset.filter === key));
      });
      content.innerHTML = '';
      const visible = rows.filter(test);

      if (showDoc) {
        const docRows = visible.filter(entry => entry.direction === 'doc');
        const docBlock = make('div', 'report-block');
        docBlock.append(make('h4', 'block-title', 'Document → website'),
          make('p', 'block-hint', 'Sentences from the document and whether the page has them. Hidden = on the page but not visible (closed tab or accordion).'));
        if (!docRows.length) docBlock.append(make('p', 'empty-state', 'Nothing to show for this filter.'));
        docRows.forEach(({ row }) => docBlock.append(reportRow(row.status, row.docx?.type || 'content', row.docx?.text, row.website?.text)));
        content.append(docBlock);
      }

      if (showSite) {
        const siteRows = visible.filter(entry => entry.direction === 'site');
        const siteBlock = make('div', 'report-block');
        siteBlock.append(make('h4', 'block-title', 'Website → document'),
          make('p', 'block-hint', currentView === 'site'
            ? 'Text on the page (inside <main>) that the document does not have, or has with different wording.'
            : 'Text on the page (inside <main>) that the document does not have, grouped by the heading above it.'));
        if (!siteRows.length) siteBlock.append(make('p', 'empty-state', ['issues', 'extra', 'all'].includes(key) ? 'Nothing extra: all page text was found in the document.' : 'Nothing to show for this filter.'));

        const modifiedRows = siteRows.filter(entry => entry.row);
        if (modifiedRows.length) siteBlock.append(make('p', 'group-title', 'Worded differently from the document'));
        modifiedRows.forEach(({ row }) => siteBlock.append(reportRow('modified', row.docx?.type || 'content', row.docx?.text, row.website?.text)));

        let section;
        siteRows.filter(entry => entry.item).forEach(({ item }) => {
          if (item.section !== section) {
            section = item.section;
            siteBlock.append(make('p', 'group-title', section || 'Before the first heading'));
          }
          const times = (item.alsoAt?.length || 0) + 1;
          const where = `${item.kind}${item.visible ? '' : ' · not visible'}${times > 1 ? ` · ${times}×` : ''}`;
          siteBlock.append(reportRow('extra', where, null, item.text));
        });
        content.append(siteBlock);
      }
    };

    FILTERS.filter(filter => filter[3].includes(currentView)).forEach(([key, label, test]) => {
      const chip = make('button', 'chip', label);
      chip.type = 'button';
      chip.dataset.filter = key;
      chip.append(make('span', 'count', rows.filter(test).length));
      chip.addEventListener('click', () => draw(key));
      filters.append(chip);
    });

    body.append(filters, content);
    draw('issues');
    reportResults.append(card);
  });
}

// ---------------------------------------------------------------- Exports

$('#exportPdf').addEventListener('click', () => {
  showTab('visual');
  window.print();
});

$('#exportWord').addEventListener('click', async event => {
  const button = event.currentTarget;
  if (!lastResults.length) return;
  button.disabled = true;
  const label = button.textContent;
  button.textContent = 'Creating Word file…';
  try {
    // Export what the current view shows.
    const payload = lastResults.map(({ fileName, url, error, visual, warnings }) => ({
      fileName, url, error, warnings,
      visual: visual?.sections && !visual.error ? viewVisual(visual) : visual
    }));
    const response = await fetch('/api/export-docx', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ results: payload, view: currentView })
    });
    if (!response.ok) throw new Error((await response.json().catch(() => ({}))).error || 'Export failed.');
    const blob = await response.blob();
    const name = /filename="([^"]+)"/.exec(response.headers.get('Content-Disposition') || '')?.[1] || 'content-review.docx';
    const link = make('a');
    link.href = URL.createObjectURL(blob);
    link.download = name;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href), 10000);
  } catch (error) {
    message.textContent = error.message;
    alert(error.message);
  } finally {
    button.disabled = false;
    button.textContent = label;
  }
});
