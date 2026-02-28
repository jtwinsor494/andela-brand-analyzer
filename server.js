require('dotenv').config({ override: true });
const express = require('express');
const path = require('path');
const multer = require('multer');
const JSZip = require('jszip');
const { XMLParser } = require('fast-xml-parser');
const { analyze } = require('./analyzer');

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } });

app.use(express.json({ limit: '5mb' }));
app.use(express.static(path.join(__dirname, 'public')));

// --- File Parsing Helpers ---

async function extractTextFromPptx(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const parser = new XMLParser({ ignoreAttributes: false });
  const texts = [];

  const slideFiles = Object.keys(zip.files)
    .filter(name => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => {
      const numA = parseInt(a.match(/slide(\d+)/)[1]);
      const numB = parseInt(b.match(/slide(\d+)/)[1]);
      return numA - numB;
    });

  for (const slideFile of slideFiles) {
    const xml = await zip.file(slideFile).async('string');
    const parsed = parser.parse(xml);
    const slideTexts = [];
    extractTextsFromObj(parsed, slideTexts);
    if (slideTexts.length > 0) {
      texts.push(slideTexts.join(' '));
    }
  }

  return texts.join('\n\n');
}

async function extractTextFromDocx(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const parser = new XMLParser({ ignoreAttributes: false });
  const docXml = await zip.file('word/document.xml').async('string');
  const parsed = parser.parse(docXml);
  const texts = [];
  extractTextsFromObj(parsed, texts);
  return texts.join(' ');
}

function extractTextsFromObj(obj, results) {
  if (obj === null || obj === undefined) return;
  if (typeof obj === 'string') {
    const trimmed = obj.trim();
    if (trimmed) results.push(trimmed);
    return;
  }
  if (typeof obj === 'number') {
    results.push(String(obj));
    return;
  }
  if (Array.isArray(obj)) {
    for (const item of obj) extractTextsFromObj(item, results);
    return;
  }
  if (typeof obj === 'object') {
    // Look for text nodes in Office XML
    if ('a:t' in obj) {
      extractTextsFromObj(obj['a:t'], results);
    } else if ('w:t' in obj) {
      extractTextsFromObj(obj['w:t'], results);
    } else if ('#text' in obj) {
      extractTextsFromObj(obj['#text'], results);
    } else {
      for (const key of Object.keys(obj)) {
        if (!key.startsWith('@_')) {
          extractTextsFromObj(obj[key], results);
        }
      }
    }
  }
}

async function extractTextFromPdf(buffer) {
  const { getDocumentProxy } = await import('unpdf');
  const doc = await getDocumentProxy(new Uint8Array(buffer));
  const texts = [];

  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const content = await page.getTextContent();
    const pageText = content.items
      .filter(item => item.str)
      .map(item => item.str)
      .join(' ');
    if (pageText.trim()) texts.push(pageText.trim());
  }

  return texts.join('\n\n');
}

function extractTextFromTxt(buffer) {
  return buffer.toString('utf-8');
}

async function extractText(buffer, filename) {
  const ext = path.extname(filename).toLowerCase();
  switch (ext) {
    case '.pptx': return extractTextFromPptx(buffer);
    case '.docx': return extractTextFromDocx(buffer);
    case '.pdf': return extractTextFromPdf(buffer);
    case '.txt':
    case '.md': return extractTextFromTxt(buffer);
    default: throw new Error(`Unsupported file type: ${ext}`);
  }
}

// --- Routes ---

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.post('/upload', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded' });
    }
    const text = await extractText(req.file.buffer, req.file.originalname);
    res.json({ text });
  } catch (err) {
    console.error('File extraction error:', err);
    res.status(500).json({ error: `Failed to extract text: ${err.message}` });
  }
});

app.post('/analyze', async (req, res) => {
  const { text, includeRewrite } = req.body;

  if (!text || !text.trim()) {
    return res.status(400).json({ error: 'No text provided' });
  }

  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');
  res.flushHeaders();

  try {
    for await (const chunk of analyze(text, { includeRewrite })) {
      res.write(`data: ${JSON.stringify({ text: chunk })}\n\n`);
    }
    res.write('data: [DONE]\n\n');
    res.end();
  } catch (err) {
    console.error('Analysis error:', err);
    res.write(`data: ${JSON.stringify({ error: err.message })}\n\n`);
    res.write('data: [DONE]\n\n');
    res.end();
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Talent Analyzer running on http://localhost:${PORT}`);
  console.log(`ANTHROPIC_API_KEY is ${process.env.ANTHROPIC_API_KEY ? 'set (' + process.env.ANTHROPIC_API_KEY.substring(0, 10) + '...)' : 'NOT SET'}`);
});
