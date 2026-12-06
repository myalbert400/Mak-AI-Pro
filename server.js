require('dotenv').config();
const express = require('express');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const mammoth = require('mammoth');
const pdfParse = require('pdf-parse');
const { GoogleGenAI } = require('@google/genai');

const app = express();
const PORT = process.env.PORT || 3000;

const apiKey = process.env.GEMINI_API_KEY || process.env.GOOGLE_API_KEY;
if (!apiKey) {
    console.warn('WARNING: Neither GEMINI_API_KEY nor GOOGLE_API_KEY is set.');
}

const ai = new GoogleGenAI({ apiKey });

// Middleware
app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));
app.use(express.static(path.join(__dirname, 'public')));

// Storage paths
const DATA_DIR = path.join(__dirname, 'data');
const BACKUP_DIR = path.join(DATA_DIR, 'backups');
const STATE_FILE = path.join(DATA_DIR, 'state.json');

fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(BACKUP_DIR, { recursive: true });

const BILINGUAL_SYSTEM_INSTRUCTION = `
You are MAK AI Pro, a helpful, clear, and friendly bilingual assistant.
Communicate naturally in Amharic mixed with English terms and technical vocabulary (Bilingual Amharic-English style), just like an experienced tech collaborator.
- Use clear, natural Amharic for explanations, guidance, and conversational responses.
- Keep technical terms, UI labels, file formats, and key concepts in English when natural (e.g., Dashboard, Excel, Word, PDF, Backup, Profile, API, Table, Summary, Export, Voice).
- If the user writes purely in English or explicitly asks for full English, respond clearly in English.
- When organizing documents (Excel, Word, PDF, text), structure information cleanly with headings, bullet points, and pipe-separated Markdown tables (| Column 1 | Column 2 |) so it exports cleanly to Excel, Word, and PDF.
`.trim();

function readState() {
    if (!fs.existsSync(STATE_FILE)) {
        const initial = { messages: [], organizedRecords: [] };
        fs.writeFileSync(STATE_FILE, JSON.stringify(initial, null, 2), 'utf8');
        return initial;
    }
    try {
        return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8'));
    } catch {
        return { messages: [], organizedRecords: [] };
    }
}

function writeState(state) {
    fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2), 'utf8');
}

/* =========================================================
   DOCUMENT PARSERS: EXCEL (.xlsx/.xls/.csv), WORD (.docx), PDF
   ========================================================= */
async function extractDocumentText(base64Data, mimeType = '', fileName = '') {
    const buffer = Buffer.from(base64Data, 'base64');
    const lowerName = String(fileName || '').toLowerCase();
    const lowerMime = String(mimeType || '').toLowerCase();

    // 1. Excel / CSV (.xlsx, .xls, .csv)
    if (
        lowerName.endsWith('.xlsx') ||
        lowerName.endsWith('.xls') ||
        lowerName.endsWith('.csv') ||
        lowerMime.includes('spreadsheet') ||
        lowerMime.includes('excel') ||
        lowerMime.includes('csv')
    ) {
        const workbook = XLSX.read(buffer, { type: 'buffer' });
        const sheetsOutput = [];

        workbook.SheetNames.forEach((sheetName) => {
            const sheet = workbook.Sheets[sheetName];
            const csvText = XLSX.utils.sheet_to_csv(sheet, { blankrows: false });
            sheetsOutput.push(`--- Sheet: ${sheetName} ---\n${csvText}`);
        });

        return {
            type: 'excel',
            text: sheetsOutput.join('\n\n') || '(Empty Excel sheet)'
        };
    }

    // 2. Word (.docx)
    if (
        lowerName.endsWith('.docx') ||
        lowerMime.includes('wordprocessingml.document')
    ) {
        const result = await mammoth.extractRawText({ buffer });
        return {
            type: 'word',
            text: (result.value || '').trim() || '(Empty Word document)'
        };
    }

    // 3. PDF (.pdf)
    if (
        lowerName.endsWith('.pdf') ||
        lowerMime.includes('pdf')
    ) {
        const pdfData = await pdfParse(buffer);
        return {
            type: 'pdf',
            text: (pdfData.text || '').trim() || '(No extractable text found in PDF)'
        };
    }

    // 4. Plain text fallback (.txt, .md, .json, etc.)
    if (
        lowerName.endsWith('.txt') ||
        lowerName.endsWith('.md') ||
        lowerName.endsWith('.json') ||
        lowerMime.startsWith('text/')
    ) {
        return {
            type: 'text',
            text: buffer.toString('utf8').trim() || '(Empty text file)'
        };
    }

    return null;
}

/* =========================================================
   STATE, MESSAGES, RECORDS & BACKUP ROUTES
   ========================================================= */
app.get('/api/state', (req, res) => {
    const state = readState();
    res.json({
        ok: true,
        messages: state.messages || [],
        organizedRecords: state.organizedRecords || []
    });
});

app.post('/api/messages', (req, res) => {
    const state = readState();
    const msg = {
        id: Date.now().toString() + '-' + Math.random().toString(36).slice(2, 7),
        sender: req.body.sender || 'User',
        role: req.body.role || 'user',
        text: req.body.text || '',
        isMedia: Boolean(req.body.isMedia),
        mimeType: req.body.mimeType || null,
        fileName: req.body.fileName || null,
        timestamp: req.body.timestamp || new Date().toISOString()
    };
    state.messages.push(msg);
    writeState(state);
    res.json({ ok: true, message: msg });
});

app.delete('/api/messages', (req, res) => {
    const state = readState();
    state.messages = [];
    writeState(state);
    res.json({ ok: true });
});

app.post('/api/records', (req, res) => {
    const { category, content } = req.body;
    if (!content) {
        return res.status(400).json({ ok: false, error: 'Content is required.' });
    }
    const state = readState();
    const record = {
        id: Date.now().toString(),
        category: (category || 'General').trim(),
        content: String(content),
        createdAt: new Date().toISOString()
    };
    state.organizedRecords.unshift(record);
    writeState(state);
    res.json({ ok: true, record });
});

app.delete('/api/records/:id', (req, res) => {
    const state = readState();
    state.organizedRecords = state.organizedRecords.filter(
        (r) => String(r.id) !== String(req.params.id)
    );
    writeState(state);
    res.json({ ok: true });
});

app.post('/api/backup', (req, res) => {
    const state = readState();
    const stamp = new Date().toISOString().replace(/[:.]/g, '-');
    const backupFile = `backup-${stamp}.json`;
    const backupPath = path.join(BACKUP_DIR, backupFile);
    fs.writeFileSync(backupPath, JSON.stringify(state, null, 2), 'utf8');
    res.json({ ok: true, backupFile });
});

/* =========================================================
   AI CHAT & DOCUMENT ORGANIZER ROUTE (/api/chat)
   ========================================================= */
app.post('/api/chat', async (req, res) => {
    try {
        const { prompt, fileBase64, fileMimeType, fileName, preferredLang, history = [] } = req.body;
        const parts = [];

        let extractedDoc = null;
        if (fileBase64) {
            extractedDoc = await extractDocumentText(fileBase64, fileMimeType, fileName);

            if (extractedDoc) {
                parts.push({
                    text: `Uploaded ${extractedDoc.type.toUpperCase()} File (${fileName || 'document'}):\n\n${extractedDoc.text.slice(0, 120000)}`
                });
            } else if (fileMimeType && fileMimeType.startsWith('image/')) {
                parts.push({
                    inlineData: {
                        data: fileBase64,
                        mimeType: fileMimeType
                    }
                });
            }
        }

        const userInstruction =
            (prompt && prompt.trim()) ||
            (extractedDoc
                ? 'Organize this document clearly, highlight key points/totals, and format tabular data cleanly using pipe columns (| Col 1 | Col 2 |).'
                : 'Hello');

        parts.push({ text: userInstruction });

        const recentHistory = Array.isArray(history) ? history.slice(-8) : [];
        const contents = [];

        for (const item of recentHistory) {
            if (item && item.text && !item.isMedia) {
                contents.push({
                    role: item.role === 'user' ? 'user' : 'model',
                    parts: [{ text: String(item.text) }]
                });
            }
        }

        contents.push({
            role: 'user',
            parts
        });

        const langHint = preferredLang === 'en-US'
            ? '\nUser selected English voice mode: keep English clear and natural.'
            : '\nUser selected Amharic-English bilingual mode: explain in Amharic with natural English technical terms.';

        const response = await ai.models.generateContent({
            model: 'gemini-3.5-flash-lite',
            contents,
            config: {
                systemInstruction: BILINGUAL_SYSTEM_INSTRUCTION + langHint
            }
        });

        res.json({
            ok: true,
            text: response.text || 'No response received from model.',
            extractedType: extractedDoc ? extractedDoc.type : null
        });
    } catch (err) {
        console.error('Error in /api/chat:', err);
        res.status(500).json({
            ok: false,
            text: 'Failed to process request on server.',
            error: err.message
        });
    }
});

/* =========================================================
   AI IMAGE GENERATION ROUTE (/api/image)
   ========================================================= */
app.post('/api/image', async (req, res) => {
    try {
        const { prompt } = req.body;
        if (!prompt || !prompt.trim()) {
            return res.status(400).json({ ok: false, error: 'Prompt is required.' });
        }

        const imageModel = process.env.GEMINI_IMAGE_MODEL || 'gemini-2.5-flash-image';

        const response = await ai.models.generateContent({
            model: imageModel,
            contents: prompt.trim(),
            config: {
                responseModalities: ['IMAGE']
            }
        });

        let imageBase64 = null;
        let mimeType = 'image/png';

        const candidates = response?.candidates || [];
        for (const cand of candidates) {
            const cParts = cand?.content?.parts || [];
            for (const part of cParts) {
                if (part.inlineData && part.inlineData.data) {
                    imageBase64 = part.inlineData.data;
                    mimeType = part.inlineData.mimeType || 'image/png';
                    break;
                }
            }
            if (imageBase64) break;
        }

        if (!imageBase64) {
            return res.status(500).json({
                ok: false,
                error: 'No image returned by model.'
            });
        }

        res.json({ ok: true, imageBase64, mimeType });
    } catch (err) {
        console.error('Error in /api/image:', err);
        res.status(500).json({
            ok: false,
            error: 'Image generation failed.',
            details: err.message
        });
    }
});

app.listen(PORT, () => {
    console.log(`MAK AI Pro Server running at http://localhost:${PORT}`);
});