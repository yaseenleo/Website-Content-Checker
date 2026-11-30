const express = require('express');
const multer = require('multer');
const path = require('path');
const mammoth = require('mammoth');
const cheerio = require('cheerio');
const { chromium } = require('playwright');
const { buildReport } = require('./src/compare');
const { extractDocxContent, openPage, checkPage } = require('./src/extract');
const { captureSections } = require('./src/visual');
const { buildVisualDocx } = require('./src/export-docx');

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024, files: 30 }
});
const PORT = Number(process.env.PORT) || 3000;
const PLAYWRIGHT_SLOW_MO = 10;
const PLAYWRIGHT_CLOSE_DELAY = 4000;

app.use(express.static(path.join(__dirname, 'public')));

app.post('/api/compare', upload.array('documents', 30), async (req, res) => {
  const files = req.files || [];
  let urlRows;

  try {
    urlRows = JSON.parse(req.body.urlRows || '[]');
  } catch {
    return res.status(400).json({ error: 'The page URL information was not valid.' });
  }

  if (!files.length) return res.status(400).json({ error: 'Choose at least one DOCX file.' });
  if (urlRows.length !== files.length) {
    return res.status(400).json({ error: 'Please provide a website URL for every DOCX file.' });
  }

  let browser;
  try {
    browser = await chromium.launch({
      headless: false,
      slowMo: PLAYWRIGHT_SLOW_MO,
      timeout: 60000,
      args: ['--start-maximized']
    });
    const results = [];

    for (let index = 0; index < files.length; index += 1) {
      const file = files[index];
      const url = String(urlRows[index] || '').trim();

      if (!/^https?:\/\//i.test(url)) {
        results.push({ fileName: file.originalname, url, error: 'Enter a complete URL beginning with http:// or https://.' });
        continue;
      }

      try {
        const docxContent = await extractDocxContent(file.buffer, mammoth, cheerio);
        const page = await openPage(browser, url);
        try {
          const { docxResults, extra } = await checkPage(page, docxContent.blocks, docxContent.lines);
          const report = buildReport(docxResults, extra);
          // A screenshot failure should not lose the text report.
          const visual = await captureSections(page, report)
            .catch(error => ({ error: `Could not capture screenshots: ${error.message}` }));
          const warnings = page.qaWarnings.length
            ? [`The page's styles did not load, so screenshots may look unstyled. If this is a local site, check that its asset server is running. ${page.qaWarnings.join(' · ')}`]
            : [];
          results.push({ fileName: file.originalname, url, ...report, visual, warnings });
        } finally {
          await page.close();
        }
      } catch (error) {
        results.push({ fileName: file.originalname, url, error: error.message || 'Could not compare this page.' });
      }
    }

    res.json({ results });
  } catch (error) {
    res.status(500).json({ error: `Could not start the browser. Run "npx playwright install chromium" and try again. Details: ${error.message}` });
  } finally {
      if (browser) {
          await new Promise(resolve => setTimeout(resolve, PLAYWRIGHT_CLOSE_DELAY));
          await browser.close().catch(console.error);
      }
  }
});

// The browser sends back the visual report it already has (screenshots
// included), so nothing needs to be stored on the server.
app.post('/api/export-docx', express.json({ limit: '300mb' }), async (req, res) => {
  const results = Array.isArray(req.body?.results) ? req.body.results : [];
  if (!results.length) return res.status(400).json({ error: 'There is no report to export.' });
  try {
    const view = ['both', 'doc', 'site'].includes(req.body.view) ? req.body.view : 'both';
    const buffer = await buildVisualDocx(results, view);
    const stamp = new Date().toISOString().slice(0, 10);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="content-review-${view === 'both' ? '' : `${view === 'doc' ? 'document-to-website' : 'website-to-document'}-`}${stamp}.docx"`);
    res.send(buffer);
  } catch (error) {
    res.status(500).json({ error: `Could not create the Word file: ${error.message}` });
  }
});

app.listen(PORT, () => {
  console.log(`DOCX Website Checker is running at http://localhost:${PORT}`);
});
