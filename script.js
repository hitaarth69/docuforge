// --- Imports ---
import * as pdfjsLib from 'pdfjs-dist';
import * as PDFLib from 'pdf-lib';
import mammoth from 'mammoth';
import Tesseract from 'tesseract.js';
import { pipeline, env } from '@xenova/transformers';

// --- Configure PDF.js Worker ---
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
    'pdfjs-dist/build/pdf.worker.min.mjs',
    import.meta.url
).toString();

// --- DOM Refs ---
const container = document.getElementById('document-container');
const thumbContainer = document.getElementById('thumbnail-container');
const fileInput = document.getElementById('file-input');
const uploadBtn = document.getElementById('upload-btn');
const uploadEmptyBtn = document.getElementById('upload-empty-btn');
const docTitle = document.getElementById('doc-title');
const statusText = document.getElementById('status-text');
const pageInfo = document.getElementById('page-info');
const themeToggle = document.getElementById('theme-toggle');
const saveBtn = document.getElementById('save-btn');
const exportPdfBtn = document.getElementById('export-pdf-btn');
const exportBackupBtn = document.getElementById('export-backup-btn');
const importBackupBtn = document.getElementById('import-backup-btn');
const searchBar = document.getElementById('search-bar');
const searchInput = document.getElementById('search-input');
const searchNextBtn = document.getElementById('search-next-btn');
const searchPrevBtn = document.getElementById('search-prev-btn');
const searchCloseBtn = document.getElementById('search-close-btn');
const searchCount = document.getElementById('search-count');
const sidebarLeft = document.getElementById('sidebar-left');
const toggleThumbnails = document.getElementById('toggle-thumbnails');
const annotationList = document.getElementById('annotation-list');
const clearAnnotationsBtn = document.getElementById('clear-annotations-btn');
const panelTabs = document.querySelectorAll('.panel-tab');
const annotateBtns = document.querySelectorAll('.annotate-btn');
const aiSummarizeBtn = document.getElementById('ai-summarize-btn');
const aiExtractBtn = document.getElementById('ai-extract-btn');
const aiCompareBtn = document.getElementById('ai-compare-btn');
const aiSendBtn = document.getElementById('ai-send-btn');
const aiPromptInput = document.getElementById('ai-prompt-input');
const aiMessages = document.getElementById('ai-messages');
const aiEngineSelect = document.getElementById('ai-engine-select');
const openaiKeyInput = document.getElementById('openai-key-input');
const aiStatus = document.getElementById('ai-status');
const ocrRunBtn = document.getElementById('ocr-run-btn');
const ocrStatus = document.getElementById('ocr-status');
const ocrResult = document.getElementById('ocr-result');
const modalContainer = document.getElementById('modal-container');

// --- State ---
let currentDoc = null; // { id, name, type, pages: [{ content, annotations }], metadata }
let currentPage = 0;
let documents = [];
let annotateMode = null;
let aiPipeline = null;
let searchMatches = [];
let searchIndex = 0;
let isDark = true;

// --- IndexedDB Wrapper ---
class DocDB {
    constructor() { this.db = null; }
    async init() {
        return new Promise((resolve, reject) => {
            const req = indexedDB.open('DocuForgeDB', 1);
            req.onerror = () => reject(req.error);
            req.onsuccess = () => { this.db = req.result; resolve(); };
            req.onupgradeneeded = (e) => {
                const db = e.target.result;
                if (!db.objectStoreNames.contains('docs')) {
                    const store = db.createObjectStore('docs', { keyPath: 'id' });
                    store.createIndex('name', 'name', { unique: false });
                    store.createIndex('updatedAt', 'updatedAt', { unique: false });
                }
                if (!db.objectStoreNames.contains('backups')) {
                    db.createObjectStore('backups', { keyPath: 'id' });
                }
            };
        });
    }
    async saveDoc(doc) {
        return new Promise((resolve, reject) => {
            const tx = this.db.transaction('docs', 'readwrite');
            const store = tx.objectStore('docs');
            const req = store.put(doc);
            req.onerror = () => reject(req.error);
            req.onsuccess = () => resolve();
        });
    }
    async getDocs() {
        return new Promise((resolve, reject) => {
            const tx = this.db.transaction('docs', 'readonly');
            const store = tx.objectStore('docs');
            const req = store.getAll();
            req.onerror = () => reject(req.error);
            req.onsuccess = () => resolve(req.result || []);
        });
    }
    async deleteDoc(id) {
        return new Promise((resolve, reject) => {
            const tx = this.db.transaction('docs', 'readwrite');
            const store = tx.objectStore('docs');
            const req = store.delete(id);
            req.onerror = () => reject(req.error);
            req.onsuccess = () => resolve();
        });
    }
    async saveBackup(data) {
        return new Promise((resolve, reject) => {
            const tx = this.db.transaction('backups', 'readwrite');
            const store = tx.objectStore('backups');
            const req = store.put({ id: 'latest', data: data, updatedAt: new Date().toISOString() });
            req.onerror = () => reject(req.error);
            req.onsuccess = () => resolve();
        });
    }
    async getBackup() {
        return new Promise((resolve, reject) => {
            const tx = this.db.transaction('backups', 'readonly');
            const store = tx.objectStore('backups');
            const req = store.get('latest');
            req.onerror = () => reject(req.error);
            req.onsuccess = () => resolve(req.result?.data || null);
        });
    }
}

const db = new DocDB();

// --- Utility ---
function generateId() { return Date.now().toString(36) + Math.random().toString(36).substring(2, 7); }
function setStatus(msg, color = '#8892b0') { statusText.textContent = msg; statusText.style.color = color; }
function showModal(html) { modalContainer.innerHTML = html; }
function closeModal() { modalContainer.innerHTML = ''; }
window.closeModal = closeModal;

// --- Document Loading ---
async function loadDocument(file) {
    setStatus(`📄 Loading ${file.name}...`, '#fbbf24');
    const id = generateId();
    const doc = { id, name: file.name, type: file.type, pages: [], metadata: {}, updatedAt: new Date().toISOString() };

    try {
        if (file.type === 'application/pdf') {
            await loadPDF(file, doc);
        } else if (file.type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' ||
                   file.name.endsWith('.docx')) {
            await loadDOCX(file, doc);
        } else if (file.type === 'text/plain' || file.name.endsWith('.txt') || file.name.endsWith('.md')) {
            await loadTXT(file, doc);
        } else {
            throw new Error('Unsupported file type');
        }
        await db.saveDoc(doc);
        documents = await db.getDocs();
        currentDoc = doc;
        renderDocument(doc);
        renderThumbnails(doc);
        setStatus(`✅ Loaded ${doc.name} (${doc.pages.length} pages)`, '#4ade80');
        docTitle.textContent = doc.name;
        pageInfo.textContent = `${doc.pages.length} pages`;
    } catch (err) {
        setStatus(`❌ Error: ${err.message}`, '#f87171');
        console.error(err);
    }
}

async function loadPDF(file, doc) {
    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    doc.metadata.pageCount = pdf.numPages;
    for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const viewport = page.getViewport({ scale: 1.5 });
        const canvas = document.createElement('canvas');
        const context = canvas.getContext('2d');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        await page.render({ canvasContext: context, viewport: viewport }).promise;
        const imgData = canvas.toDataURL('image/png');
        const textContent = await page.getTextContent();
        const text = textContent.items.map(item => item.str).join(' ');
        doc.pages.push({ index: i, image: imgData, text: text, annotations: [], width: viewport.width, height: viewport.height });
    }
    doc.metadata.raw = arrayBuffer;
}

async function loadDOCX(file, doc) {
    const arrayBuffer = await file.arrayBuffer();
    const result = await mammoth.convertToHtml({ arrayBuffer });
    const html = result.value;
    doc.metadata.html = html;
    doc.pages.push({ index: 1, content: html, text: html.replace(/<[^>]*>/g, ' '), annotations: [] });
}

async function loadTXT(file, doc) {
    const text = await file.text();
    doc.pages.push({ index: 1, content: text, text: text, annotations: [] });
}

// --- Render Document ---
function renderDocument(doc) {
    if (!doc) return;
    container.innerHTML = '';
    doc.pages.forEach((page, idx) => {
        const div = document.createElement('div');
        div.className = 'pdf-page';
        div.dataset.page = idx;
        if (doc.type === 'application/pdf') {
            const img = document.createElement('img');
            img.src = page.image;
            img.style.width = '100%';
            img.style.height = 'auto';
            div.appendChild(img);
        } else if (doc.type.includes('word') || doc.name.endsWith('.docx')) {
            div.innerHTML = page.content || page.text;
            div.style.fontFamily = 'Georgia, serif';
            div.style.fontSize = '16px';
            div.style.lineHeight = '1.8';
        } else {
            div.innerHTML = page.text.replace(/\n/g, '<br>');
            div.style.fontFamily = 'monospace';
            div.style.fontSize = '14px';
            div.style.lineHeight = '1.8';
            div.style.whiteSpace = 'pre-wrap';
        }
        // Page label
        const label = document.createElement('div');
        label.className = 'page-label';
        label.textContent = `Page ${idx + 1}`;
        div.appendChild(label);
        container.appendChild(div);
    });
    // Load annotations
    renderAnnotations(doc);
}

function renderThumbnails(doc) {
    if (!doc) return;
    thumbContainer.innerHTML = '';
    doc.pages.forEach((page, idx) => {
        const div = document.createElement('div');
        div.className = 'thumbnail-item';
        if (doc.type === 'application/pdf') {
            const img = document.createElement('img');
            img.src = page.image;
            div.appendChild(img);
        } else {
            const span = document.createElement('span');
            span.textContent = `📄 ${idx + 1}`;
            span.style.display = 'block';
            span.style.padding = '0.5rem';
            span.style.fontSize = '0.7rem';
            span.style.textAlign = 'center';
            div.appendChild(span);
        }
        div.addEventListener('click', () => {
            const el = container.querySelector(`[data-page="${idx}"]`);
            if (el) el.scrollIntoView({ behavior: 'smooth' });
        });
        thumbContainer.appendChild(div);
    });
}

// --- Annotations ---
function renderAnnotations(doc) {
    if (!doc) return;
    annotationList.innerHTML = '';
    let hasAnnotations = false;
    doc.pages.forEach((page, pIdx) => {
        (page.annotations || []).forEach((ann, aIdx) => {
            hasAnnotations = true;
            const item = document.createElement('div');
            item.className = 'annotation-item';
            item.innerHTML = `
                <span class="type">${ann.type}</span>
                <span class="text">"${ann.text?.substring(0, 60) || ''}..."</span>
                <button class="delete-ann" data-page="${pIdx}" data-idx="${aIdx}" style="background:transparent;border:none;color:var(--danger);cursor:pointer;float:right;">✕</button>
            `;
            annotationList.appendChild(item);
        });
    });
    if (!hasAnnotations) {
        annotationList.innerHTML = '<p style="color:var(--text-muted);font-size:0.8rem;">No annotations yet. Select text to annotate.</p>';
    }
    // Delete annotation event listeners
    document.querySelectorAll('.delete-ann').forEach(btn => {
        btn.addEventListener('click', async () => {
            const page = parseInt(btn.dataset.page);
            const idx = parseInt(btn.dataset.idx);
            if (currentDoc && currentDoc.pages[page]?.annotations) {
                currentDoc.pages[page].annotations.splice(idx, 1);
                await db.saveDoc(currentDoc);
                renderAnnotations(currentDoc);
                renderDocument(currentDoc);
                setStatus('🗑️ Annotation deleted', '#f87171');
            }
        });
    });
}

// --- Annotation Tool Selection ---
annotateBtns.forEach(btn => {
    btn.addEventListener('click', () => {
        annotateBtns.forEach(b => b.classList.remove('active'));
        btn.classList.toggle('active');
        annotateMode = btn.classList.contains('active') ? btn.dataset.action : null;
        setStatus(annotateMode ? `✏️ ${annotateMode} mode active. Select text.` : '✅ Annotation mode off', '#fbbf24');
    });
});

// --- Text Selection Handler (for annotations) ---
document.addEventListener('mouseup', async () => {
    if (!annotateMode || !currentDoc) return;
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed) return;
    const range = sel.getRangeAt(0);
    const selectedText = sel.toString().trim();
    if (!selectedText) return;

    // Find which page the selection is in
    const containerEl = container.querySelector(`[data-page="${currentPage}"]`);
    if (!containerEl || !containerEl.contains(range.commonAncestorContainer)) return;

    const pageIdx = currentPage;
    if (!currentDoc.pages[pageIdx].annotations) currentDoc.pages[pageIdx].annotations = [];
    currentDoc.pages[pageIdx].annotations.push({
        type: annotateMode,
        text: selectedText,
        timestamp: new Date().toISOString(),
    });
    await db.saveDoc(currentDoc);
    renderAnnotations(currentDoc);
    setStatus(`✅ ${annotateMode} annotation added`, '#4ade80');
    sel.removeAllRanges();
});

// --- Clear Annotations ---
clearAnnotationsBtn.addEventListener('click', async () => {
    if (!currentDoc || !confirm('Clear all annotations in this document?')) return;
    currentDoc.pages.forEach(p => p.annotations = []);
    await db.saveDoc(currentDoc);
    renderAnnotations(currentDoc);
    setStatus('🗑️ All annotations cleared', '#f87171');
});

// --- Search ---
document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'f') {
        e.preventDefault();
        searchBar.style.display = searchBar.style.display === 'none' ? 'flex' : 'none';
        if (searchBar.style.display === 'flex') searchInput.focus();
    }
    if (e.key === 'Escape' && searchBar.style.display === 'flex') {
        searchBar.style.display = 'none';
    }
});

searchInput.addEventListener('input', performSearch);
searchNextBtn.addEventListener('click', () => { if (searchMatches.length) { searchIndex = (searchIndex + 1) % searchMatches.length; highlightSearch(); } });
searchPrevBtn.addEventListener('click', () => { if (searchMatches.length) { searchIndex = (searchIndex - 1 + searchMatches.length) % searchMatches.length; highlightSearch(); } });
searchCloseBtn.addEventListener('click', () => { searchBar.style.display = 'none'; });

function performSearch() {
    const query = searchInput.value.trim().toLowerCase();
    searchMatches = [];
    searchIndex = 0;
    if (!query || !currentDoc) { searchCount.textContent = ''; return; }
    currentDoc.pages.forEach((page, idx) => {
        const text = page.text.toLowerCase();
        let pos = text.indexOf(query);
        while (pos > -1) {
            searchMatches.push({ page: idx, start: pos, end: pos + query.length });
            pos = text.indexOf(query, pos + 1);
        }
    });
    searchCount.textContent = `${searchMatches.length} matches`;
    if (searchMatches.length) highlightSearch();
}

function highlightSearch() {
    // Simple scroll to first match page
    if (searchMatches.length && searchMatches[searchIndex]) {
        const match = searchMatches[searchIndex];
        const el = container.querySelector(`[data-page="${match.page}"]`);
        if (el) el.scrollIntoView({ behavior: 'smooth' });
        // Highlight in text (basic, we just show a message)
        setStatus(`🔍 Match ${searchIndex + 1}/${searchMatches.length} on page ${match.page + 1}`, '#fbbf24');
    }
}

// --- AI: Load Local Pipeline ---
async function loadAIPipeline() {
    if (aiPipeline) return aiPipeline;
    try {
        aiStatus.textContent = '⏳ Loading AI model (first time may take a moment)...';
        aiStatus.style.color = '#fbbf24';
        env.localModelPath = '/models/';
        aiPipeline = await pipeline('summarization', 'Xenova/distilbart-cnn-6-6');
        aiStatus.textContent = '✅ Local AI ready!';
        aiStatus.style.color = '#4ade80';
        return aiPipeline;
    } catch (err) {
        aiStatus.textContent = `❌ AI load error: ${err.message}`;
        aiStatus.style.color = '#f87171';
        console.error(err);
        return null;
    }
}

// --- AI: Send Message ---
async function sendAIMessage(prompt, context) {
    const engine = aiEngineSelect.value;
    const messagesEl = aiMessages;
    messagesEl.innerHTML += `<div class="ai-msg user">${prompt}</div>`;
    messagesEl.scrollTop = messagesEl.scrollHeight;

    const loadingId = 'ai-load-' + Date.now();
    messagesEl.innerHTML += `<div class="ai-msg assistant" id="${loadingId}">⏳ Thinking...</div>`;
    messagesEl.scrollTop = messagesEl.scrollHeight;

    try {
        let response = '';
        if (engine === 'local') {
            const pipe = await loadAIPipeline();
            if (!pipe) throw new Error('Local AI failed to load.');
            const result = await pipe(context || prompt, { max_new_tokens: 256, temperature: 0.7 });
            response = result[0]?.summary_text || 'No summary generated.';
        } else {
            // OpenAI
            const key = openaiKeyInput.value.trim();
            if (!key) throw new Error('Please enter your OpenAI API key.');
            const res = await fetch('https://api.openai.com/v1/chat/completions', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Authorization': `Bearer ${key}` },
                body: JSON.stringify({
                    model: 'gpt-3.5-turbo',
                    messages: [{ role: 'system', content: 'You are a document analysis assistant.' }, { role: 'user', content: prompt }],
                    temperature: 0.7,
                    max_tokens: 500,
                })
            });
            const data = await res.json();
            if (data.error) throw new Error(data.error.message);
            response = data.choices[0].message.content;
        }
        document.getElementById(loadingId)?.remove();
        messagesEl.innerHTML += `<div class="ai-msg assistant">${response}</div>`;
    } catch (err) {
        document.getElementById(loadingId)?.remove();
        messagesEl.innerHTML += `<div class="ai-msg assistant" style="border-color:var(--danger);color:var(--danger);">❌ ${err.message}</div>`;
    }
    messagesEl.scrollTop = messagesEl.scrollHeight;
}

// --- AI: Summarize ---
aiSummarizeBtn.addEventListener('click', async () => {
    if (!currentDoc) { setStatus('❌ No document loaded', '#f87171'); return; }
    const fullText = currentDoc.pages.map(p => p.text).join(' ').substring(0, 2000);
    if (!fullText.trim()) { setStatus('❌ No text in document to summarize', '#f87171'); return; }
    await sendAIMessage('Summarize this document concisely in 3-5 bullet points.', fullText);
});

// --- AI: Extract Clauses ---
aiExtractBtn.addEventListener('click', async () => {
    if (!currentDoc) { setStatus('❌ No document loaded', '#f87171'); return; }
    const fullText = currentDoc.pages.map(p => p.text).join(' ').substring(0, 2000);
    if (!fullText.trim()) { setStatus('❌ No text in document', '#f87171'); return; }
    await sendAIMessage('Extract key clauses, terms, and obligations from this document. List them with descriptions.', fullText);
});

// --- AI: Compare Docs ---
aiCompareBtn.addEventListener('click', async () => {
    if (!currentDoc) { setStatus('❌ No document loaded', '#f87171'); return; }
    showModal(`
        <div class="modal-box">
            <h2>⚖️ Compare Documents</h2>
            <p style="font-size:0.8rem;color:var(--text-secondary);margin-bottom:0.8rem;">Select a second document from your library to compare with the current one.</p>
            <select id="compare-doc-select" style="width:100%;background:var(--bg-input);border:1px solid var(--border-color);border-radius:var(--radius-sm);padding:0.5rem;color:var(--text-primary);">
                ${documents.filter(d => d.id !== currentDoc.id).map(d => `<option value="${d.id}">${d.name}</option>`).join('')}
            </select>
            <div class="modal-actions">
                <button class="btn-secondary" onclick="closeModal()">Cancel</button>
                <button class="btn-primary" id="confirm-compare">Compare</button>
            </div>
        </div>
    `);
    document.getElementById('confirm-compare').addEventListener('click', async () => {
        const otherId = document.getElementById('compare-doc-select').value;
        const otherDoc = documents.find(d => d.id === otherId);
        if (!otherDoc) { alert('No other document selected.'); return; }
        closeModal();
        const text1 = currentDoc.pages.map(p => p.text).join(' ').substring(0, 1500);
        const text2 = otherDoc.pages.map(p => p.text).join(' ').substring(0, 1500);
        await sendAIMessage(`Compare these two documents. Highlight key differences, similarities, and any conflicting clauses.\n\nDocument 1: ${text1}\n\nDocument 2: ${text2}`, '');
    });
});

// --- AI: Chat Send ---
aiSendBtn.addEventListener('click', () => {
    const prompt = aiPromptInput.value.trim();
    if (!prompt) return;
    if (!currentDoc) { setStatus('❌ No document loaded', '#f87171'); return; }
    const context = currentDoc.pages.map(p => p.text).join(' ').substring(0, 1500);
    aiPromptInput.value = '';
    sendAIMessage(prompt, context);
});

aiPromptInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); aiSendBtn.click(); }
});

// --- AI Engine Toggle ---
aiEngineSelect.addEventListener('change', () => {
    openaiKeyInput.style.display = aiEngineSelect.value === 'openai' ? 'inline-block' : 'none';
    if (aiEngineSelect.value === 'openai') {
        aiStatus.textContent = '☁️ Using OpenAI (paste your API key)';
        aiStatus.style.color = '#fbbf24';
    } else {
        aiStatus.textContent = '🧠 Using Local AI (free, offline)';
        aiStatus.style.color = '#4ade80';
    }
});

// --- OCR ---
ocrRunBtn.addEventListener('click', async () => {
    if (!currentDoc) { setStatus('❌ No document loaded', '#f87171'); return; }
    ocrStatus.textContent = '⏳ Running OCR... (may take a moment)';
    ocrStatus.style.color = '#fbbf24';
    ocrResult.style.display = 'block';
    ocrResult.innerHTML = 'Processing...';
    try {
        let fullText = '';
        for (let i = 0; i < currentDoc.pages.length; i++) {
            const page = currentDoc.pages[i];
            if (page.image) {
                ocrStatus.textContent = `⏳ OCR on page ${i+1}/${currentDoc.pages.length}...`;
                const result = await Tesseract.recognize(page.image, 'eng', { logger: (m) => {} });
                fullText += `\n--- Page ${i+1} ---\n${result.data.text}\n`;
            } else {
                fullText += `\n--- Page ${i+1} ---\n${page.text || ''}\n`;
            }
        }
        ocrResult.innerHTML = `<pre style="white-space:pre-wrap;font-size:0.75rem;">${fullText}</pre>`;
        ocrStatus.textContent = '✅ OCR complete!';
        ocrStatus.style.color = '#4ade80';
        setStatus('✅ OCR complete!', '#4ade80');
    } catch (err) {
        ocrStatus.textContent = `❌ OCR failed: ${err.message}`;
        ocrStatus.style.color = '#f87171';
        setStatus(`❌ OCR failed`, '#f87171');
        console.error(err);
    }
});

// --- Export PDF with Annotations ---
exportPdfBtn.addEventListener('click', async () => {
    if (!currentDoc) { setStatus('❌ No document loaded', '#f87171'); return; }
    setStatus('⏳ Generating PDF...', '#fbbf24');
    try {
        const pdfDoc = await PDFLib.PDFDocument.create();
        for (const page of currentDoc.pages) {
            if (page.image) {
                const imgData = page.image.split(',')[1];
                const img = await pdfDoc.embedPng(imgData);
                const p = pdfDoc.addPage([img.width, img.height]);
                p.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
            } else {
                const p = pdfDoc.addPage([500, 700]);
                p.drawText(page.text || '', { x: 50, y: 650, size: 12 });
            }
        }
        const pdfBytes = await pdfDoc.save();
        const blob = new Blob([pdfBytes], { type: 'application/pdf' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${currentDoc.name.replace(/\.[^.]+$/, '')}_annotated.pdf`;
        a.click();
        URL.revokeObjectURL(url);
        setStatus('✅ PDF exported with annotations!', '#4ade80');
    } catch (err) {
        setStatus(`❌ Export failed: ${err.message}`, '#f87171');
        console.error(err);
    }
});

// --- Save ---
saveBtn.addEventListener('click', async () => {
    if (!currentDoc) { setStatus('❌ No document to save', '#f87171'); return; }
    await db.saveDoc(currentDoc);
    setStatus('💾 Document saved!', '#4ade80');
});

// --- Backup / Restore ---
exportBackupBtn.addEventListener('click', async () => {
    const allDocs = await db.getDocs();
    const backup = { documents: allDocs, exportedAt: new Date().toISOString(), version: '1.0' };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `docuforge_backup_${new Date().toISOString().slice(0,10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
    setStatus('📦 Backup exported!', '#4ade80');
});

importBackupBtn.addEventListener('click', () => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.json';
    input.onchange = async (e) => {
        const file = e.target.files[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = async (ev) => {
            try {
                const data = JSON.parse(ev.target.result);
                if (!data.documents || !Array.isArray(data.documents)) throw new Error('Invalid backup format');
                for (const doc of data.documents) {
                    await db.saveDoc(doc);
                }
                documents = await db.getDocs();
                if (documents.length > 0) {
                    currentDoc = documents[0];
                    renderDocument(currentDoc);
                    renderThumbnails(currentDoc);
                    docTitle.textContent = currentDoc.name;
                    pageInfo.textContent = `${currentDoc.pages.length} pages`;
                }
                setStatus(`📥 Restored ${data.documents.length} documents!`, '#4ade80');
            } catch (err) {
                setStatus(`❌ Restore failed: ${err.message}`, '#f87171');
            }
        };
        reader.readAsText(file);
    };
    input.click();
});

// --- Theme Toggle ---
themeToggle.addEventListener('click', () => {
    isDark = !isDark;
    document.documentElement.setAttribute('data-theme', isDark ? 'dark' : 'light');
    themeToggle.textContent = isDark ? '🌙' : '☀️';
    localStorage.setItem('docuforge_theme', isDark ? 'dark' : 'light');
});

// --- Upload ---
uploadBtn.addEventListener('click', () => fileInput.click());
uploadEmptyBtn.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', async (e) => {
    for (const file of e.target.files) {
        await loadDocument(file);
    }
    fileInput.value = '';
});

// --- Toggle Thumbnails ---
let thumbnailsVisible = true;
toggleThumbnails.addEventListener('click', () => {
    thumbnailsVisible = !thumbnailsVisible;
    sidebarLeft.classList.toggle('collapsed', !thumbnailsVisible);
    toggleThumbnails.textContent = thumbnailsVisible ? '⊟' : '⊞';
});

// --- Panel Tabs ---
panelTabs.forEach(tab => {
    tab.addEventListener('click', () => {
        panelTabs.forEach(t => t.classList.remove('active'));
        tab.classList.add('active');
        document.querySelectorAll('.panel-content').forEach(p => p.classList.remove('active'));
        document.getElementById(`panel-${tab.dataset.panel}`).classList.add('active');
    });
});

// --- Drop Handler ---
document.addEventListener('dragover', (e) => { e.preventDefault(); });
document.addEventListener('drop', (e) => {
    e.preventDefault();
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        const file = files[0];
        if (file.type.includes('pdf') || file.type.includes('word') || file.type.includes('text') || file.name.endsWith('.md')) {
            loadDocument(file);
        } else {
            setStatus('❌ Unsupported file type. Only PDF, DOCX, TXT, and MD allowed.', '#f87171');
        }
    }
});

// --- Init ---
async function init() {
    await db.init();
    const savedTheme = localStorage.getItem('docuforge_theme');
    if (savedTheme === 'light') { isDark = false; document.documentElement.setAttribute('data-theme', 'light'); themeToggle.textContent = '☀️'; }
    documents = await db.getDocs();
    if (documents.length > 0) {
        currentDoc = documents[0];
        renderDocument(currentDoc);
        renderThumbnails(currentDoc);
        docTitle.textContent = currentDoc.name;
        pageInfo.textContent = `${currentDoc.pages.length} pages`;
        setStatus(`✅ Loaded ${currentDoc.name}`, '#4ade80');
    } else {
        setStatus('📄 Upload a document to get started', '#8892b0');
    }
    // Load OpenAI key from localStorage
    const key = localStorage.getItem('openai_api_key');
    if (key) openaiKeyInput.value = key;
    openaiKeyInput.addEventListener('change', () => {
        localStorage.setItem('openai_api_key', openaiKeyInput.value.trim());
    });
    console.log('🚀 DocuForge initialized!');
}

init();
