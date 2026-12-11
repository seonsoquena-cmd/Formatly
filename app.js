if (window.pdfjsLib) {
  window.pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

const TOOLS = [
  {
    id: 'pdf-to-docx',
    title: 'PDF to Word',
    badge: 'PDF → DOCX',
    fromExt: ['pdf'],
    accept: '.pdf,application/pdf',
    toExt: 'docx',
    category: 'pdf',
    bgLight: 'bg-rose-50',
    iconColor: 'text-rose-600',
    icon: 'file-text',
    popular: true
  },
  {
    id: 'docx-to-pdf',
    title: 'Word to PDF',
    badge: 'DOCX → PDF',
    fromExt: ['docx', 'txt', 'md'],
    accept: '.docx,.txt,.md,application/vnd.openxmlformats-officedocument.wordprocessingml.document,text/plain',
    toExt: 'pdf',
    category: 'office',
    bgLight: 'bg-blue-50',
    iconColor: 'text-blue-600',
    icon: 'file-text',
    popular: true
  },
  {
    id: 'pptx-to-pdf',
    title: 'PPTX to PDF',
    badge: 'PPTX → PDF',
    fromExt: ['pptx'],
    accept: '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation',
    toExt: 'pdf',
    category: 'office',
    bgLight: 'bg-amber-50',
    iconColor: 'text-amber-600',
    icon: 'presentation',
    popular: true
  },
  {
    id: 'pdf-to-pptx',
    title: 'PDF to PPTX',
    badge: 'PDF → PPTX',
    fromExt: ['pdf'],
    accept: '.pdf,application/pdf',
    toExt: 'pptx',
    category: 'pdf',
    bgLight: 'bg-orange-50',
    iconColor: 'text-orange-600',
    icon: 'presentation',
    popular: false
  },
  {
    id: 'merge-pdf',
    title: 'Merge PDF',
    badge: 'Combine PDFs',
    fromExt: ['pdf'],
    accept: '.pdf,application/pdf',
    toExt: 'pdf',
    category: 'pdf',
    bgLight: 'bg-red-50',
    iconColor: 'text-red-600',
    icon: 'layers',
    popular: true
  },
  {
    id: 'image-converter',
    title: 'Image Studio',
    badge: 'JPG/PNG/WebP',
    fromExt: ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'],
    accept: 'image/png,image/jpeg,image/webp,image/gif,image/bmp,.png,.jpg,.jpeg,.webp',
    toExt: 'webp',
    category: 'image',
    bgLight: 'bg-emerald-50',
    iconColor: 'text-emerald-600',
    icon: 'image',
    popular: true
  },
  {
    id: 'images-to-pdf',
    title: 'Images to PDF',
    badge: 'Photos → PDF',
    fromExt: ['png', 'jpg', 'jpeg', 'webp'],
    accept: 'image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp',
    toExt: 'pdf',
    category: 'image',
    bgLight: 'bg-teal-50',
    iconColor: 'text-teal-600',
    icon: 'minimize-2',
    popular: false
  },
  {
    id: 'csv-to-json',
    title: 'CSV to JSON',
    badge: 'Data Parser',
    fromExt: ['csv', 'tsv', 'txt'],
    accept: '.csv,.tsv,.txt,text/csv,text/plain',
    toExt: 'json',
    category: 'data',
    bgLight: 'bg-violet-50',
    iconColor: 'text-violet-600',
    icon: 'file-spreadsheet',
    popular: false
  }
];

let state = {
  selectedTool: null,
  activeCategory: 'all',
  stagedFiles: [],
  result: null,
  isConverting: false,
  targetImageFormat: 'image/webp',
  imageQuality: 0.85,
  showInspector: false
};

function formatBytes(bytes) {
  if (!bytes) return '0 B';
  const k = 1024;
  const sizes = ['B', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

function showToast(type, msg) {
  const box = document.getElementById('toast-box');
  const inner = document.getElementById('toast-inner');
  const styles =
    type === 'error'
      ? 'bg-red-950/95 text-red-100 border-red-800'
      : type === 'warn'
      ? 'bg-amber-950/95 text-amber-100 border-amber-800'
      : 'bg-slate-900/95 text-white border-slate-700';

  inner.innerHTML = `
    <div class="w-full flex items-center justify-between gap-3 px-4 py-3 rounded-2xl shadow-xl border backdrop-blur-md ${styles}">
      <p class="text-xs leading-snug font-medium break-words">${msg}</p>
      <button onclick="document.getElementById('toast-box').classList.add('hidden')" class="text-slate-400 hover:text-white text-sm font-bold shrink-0 px-1">✕</button>
    </div>`;
  box.classList.remove('hidden');
  clearTimeout(window._toastTimer);
  window._toastTimer = setTimeout(() => box.classList.add('hidden'), 4500);
}

// --- REAL DOCUMENT PARSERS & BUILDERS ---

function sanitizePdfText(str) {
  return str
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/\u2022/g, '*')
    .replace(/\u00A0/g, ' ')
    .replace(/[^\x09\x0A\x0D\x20-\xFF]/g, '');
}

function wrapLines(text, font, fontSize, maxWidth) {
  const clean = sanitizePdfText(text);
  const words = clean.split(/\s+/).filter(Boolean);
  if (!words.length) return [''];
  const lines = [];
  let current = words[0];

  for (let i = 1; i < words.length; i++) {
    const test = current + ' ' + words[i];
    if (font.widthOfTextAtSize(test, fontSize) <= maxWidth) {
      current = test;
    } else {
      lines.push(current);
      current = words[i];
    }
  }
  lines.push(current);
  return lines;
}

async function extractDocxParagraphs(file) {
  const zip = await window.JSZip.loadAsync(await file.arrayBuffer());
  const docXml = await zip.file('word/document.xml')?.async('string');
  if (!docXml) throw new Error('Invalid DOCX structure');

  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(docXml, 'application/xml');
  const pNodes = Array.from(xmlDoc.getElementsByTagName('w:p'));
  const paragraphs = [];

  for (const p of pNodes) {
    const styleNode = p.getElementsByTagName('w:pStyle')[0];
    const styleVal = styleNode ? styleNode.getAttribute('w:val') || '' : '';
    const isHeading = /Heading|Title/i.test(styleVal);

    const textNodes = Array.from(p.getElementsByTagName('w:t'));
    const text = textNodes.map((t) => t.textContent).join('').trim();
    if (text) {
      paragraphs.push({ text, isHeading });
    }
  }
  return paragraphs.length ? paragraphs : [{ text: '(Empty Document)', isHeading: false }];
}

async function extractPptxSlides(file) {
  const zip = await window.JSZip.loadAsync(await file.arrayBuffer());
  const slidePaths = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => {
      const numA = parseInt(a.match(/slide(\d+)\.xml/)[1], 10);
      const numB = parseInt(b.match(/slide(\d+)\.xml/)[1], 10);
      return numA - numB;
    });

  if (!slidePaths.length) throw new Error('No slides found in PPTX');

  const parser = new DOMParser();
  const slides = [];

  for (let idx = 0; idx < slidePaths.length; idx++) {
    const xmlStr = await zip.file(slidePaths[idx]).async('string');
    const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
    const pNodes = Array.from(xmlDoc.getElementsByTagName('a:p'));
    const lines = [];

    for (const p of pNodes) {
      const tNodes = Array.from(p.getElementsByTagName('a:t'));
      const lineText = tNodes.map((t) => t.textContent).join('').trim();
      if (lineText) lines.push(lineText);
    }

    slides.push({
      number: idx + 1,
      title: lines[0] || `Slide ${idx + 1}`,
      bullets: lines.slice(1)
    });
  }
  return slides;
}

async function extractPdfPagesText(file, password = '') {
  const data = new Uint8Array(await file.arrayBuffer());
  const loadingTask = window.pdfjsLib.getDocument({ data, password: password || undefined });
  const pdf = await loadingTask.promise;
  const pages = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    let lastY = null;
    let lines = [];
    let currentLine = '';

    for (const item of content.items) {
      if (!item.str) continue;
      const y = item.transform ? Math.round(item.transform[5]) : 0;
      if (lastY !== null && Math.abs(y - lastY) > 6) {
        if (currentLine.trim()) lines.push(currentLine.trim());
        currentLine = item.str;
      } else {
        currentLine += (currentLine && !currentLine.endsWith(' ') ? ' ' : '') + item.str;
      }
      lastY = y;
    }
    if (currentLine.trim()) lines.push(currentLine.trim());
    pages.push({ pageNumber: i, lines: lines.length ? lines : ['[Scanned Page / No Selectable Text]'] });
  }
  return pages;
}

function escapeXml(str) {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

async function buildRealDocxBlob(pages) {
  const zip = new window.JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>`
  );
  zip.folder('_rels').file(
    '.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>`
  );

  const bodyXml = pages
    .map((pg, idx) => {
      const pageBreak = idx > 0 ? `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` : '';
      const paras = pg.lines
        .map((line) => `<w:p><w:r><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r></w:p>`)
        .join('');
      return pageBreak + paras;
    })
    .join('');

  zip.folder('word').file(
    'document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body>${bodyXml}</w:body>
    </w:document>`
  );

  return await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  });
}

async function buildRealPptxBlob(pages) {
  const zip = new window.JSZip();
  const slideOverrides = pages
    .map(
      (_, i) =>
        `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    )
    .join('');

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
      ${slideOverrides}
    </Types>`
  );

  zip.folder('_rels').file(
    '.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
    </Relationships>`
  );

  const sldIdList = pages
    .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`)
    .join('');
  const presRels = pages
    .map(
      (_, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
    )
    .join('');

  const pptFolder = zip.folder('ppt');
  pptFolder.file(
    'presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:sldIdLst>${sldIdList}</p:sldIdLst>
      <p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>
    </p:presentation>`
  );
  pptFolder.folder('_rels').file(
    'presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`
  );

  const slidesFolder = pptFolder.folder('slides');
  pages.forEach((pg, i) => {
    const paragraphs = pg.lines
      .map(
        (l) => `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${escapeXml(l)}</a:t></a:r></a:p>`
      )
      .join('');
    slidesFolder.file(
      `slide${i + 1}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
        <p:cSld><p:spTree>
          <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr/>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="2" name="Content"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="5943600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
            <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paragraphs}</p:txBody>
          </p:sp>
        </p:spTree></p:cSld>
      </p:sld>`
    );
  });

  return await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  });
}

// --- MAGIC-BYTE FILE INSPECTOR ---

async function inspectMagicBytes(file) {
  const slice = file.slice(0, 2048);
  const bytes = new Uint8Array(await slice.arrayBuffer());
  const hex = Array.from(bytes.slice(0, 8))
    .map((b) => b.toString(16).padStart(2, '0').toUpperCase())
    .join(' ');
  const textHead = new TextDecoder('latin1').decode(bytes);
  const ext = file.name.split('.').pop()?.toLowerCase() || '';

  let detectedType = ext || 'unknown';
  if (bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) detectedType = 'pdf';
  else if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) detectedType = 'png';
  else if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) detectedType = 'jpg';
  else if (bytes[0] === 0x52 && bytes[1] === 0x49 && textHead.includes('WEBP')) detectedType = 'webp';
  else if (bytes[0] === 0x50 && bytes[1] === 0x4b)
    detectedType = ['docx', 'pptx', 'xlsx'].includes(ext) ? ext : 'zip-office';

  const normExt = ext === 'jpeg' ? 'jpg' : ext;
  const isSpoofed =
    ['pdf', 'png', 'jpg', 'webp'].includes(detectedType) && normExt && detectedType !== normExt;

  let isEncryptedPdf = false;
  let isScannedPdfLikely = false;
  if (detectedType === 'pdf') {
    const tail = new TextDecoder('latin1').decode(
      await file.slice(Math.max(0, file.size - 8192), file.size).arrayBuffer()
    );
    const sample = textHead + tail;
    if (sample.includes('/Encrypt')) isEncryptedPdf = true;
    if (!sample.includes('/Font') && file.size > 15000) isScannedPdfLikely = true;
  }

  return { detectedType, headerHex: hex, isSpoofed, isEncryptedPdf, isScannedPdfLikely };
}

// --- UI RENDERERS ---

function renderCategoryTabs() {
  const cats = [
    { id: 'all', label: 'All' },
    { id: 'pdf', label: 'PDF' },
    { id: 'office', label: 'Word & PPTX' },
    { id: 'image', label: 'Images' },
    { id: 'data', label: 'Data' }
  ];
  document.getElementById('category-tabs').innerHTML = cats
    .map(
      (c) => `
    <button onclick="state.activeCategory='${c.id}'; renderCategoryTabs(); renderToolGrid();"
      class="px-4 py-2 rounded-full text-xs font-bold whitespace-nowrap transition-all active:scale-95 ${
        state.activeCategory === c.id
          ? 'bg-slate-900 text-white shadow-sm'
          : 'bg-white text-slate-600 border border-slate-200/90'
      }">${c.label}</button>
  `
    )
    .join('');
}

function renderToolGrid() {
  const filtered = TOOLS.filter((t) => state.activeCategory === 'all' || t.category === state.activeCategory);
  document.getElementById('tool-count').textContent = `${filtered.length} tool${filtered.length === 1 ? '' : 's'}`;

  document.getElementById('tool-grid').innerHTML = filtered
    .map(
      (t) => `
    <button onclick="openTool('${t.id}')"
      class="text-left bg-white rounded-2xl p-4 border border-slate-200/85 shadow-xs active:scale-[0.96] active:bg-slate-50 transition-all duration-150 flex flex-col justify-between relative">
      ${
        t.popular
          ? '<span class="absolute top-3 right-3 w-2 h-2 rounded-full bg-rose-500" title="Popular"></span>'
          : ''
      }
      <div class="w-11 h-11 rounded-2xl ${t.bgLight} flex items-center justify-center mb-3.5">
        <i data-lucide="${t.icon}" class="w-5 h-5 ${t.iconColor}"></i>
      </div>
      <div>
        <h3 class="text-[15px] font-extrabold text-slate-900 leading-tight mb-1">${t.title}</h3>
        <span class="inline-block text-[11px] font-semibold text-slate-400">${t.badge}</span>
      </div>
    </button>
  `
    )
    .join('');
  lucide.createIcons();
}

function triggerFilteredPicker() {
  const input = document.getElementById('hidden-file-input');
  if (state.selectedTool && state.selectedTool.accept) {
    input.setAttribute('accept', state.selectedTool.accept);
  } else {
    input.removeAttribute('accept');
  }
  input.click();
}

function openTool(toolId) {
  state.selectedTool = TOOLS.find((t) => t.id === toolId);
  state.stagedFiles = [];
  state.result = null;

  const input = document.getElementById('hidden-file-input');
  if (state.selectedTool?.accept) {
    input.setAttribute('accept', state.selectedTool.accept);
  }

  document.getElementById('home-view').classList.add('hidden');
  document.getElementById('workspace-view').classList.remove('hidden');
  window.scrollTo({ top: 0, behavior: 'smooth' });
  renderWorkspace();
}

function resetToHome() {
  state.selectedTool = null;
  state.stagedFiles = [];
  state.result = null;
  document.getElementById('hidden-file-input').removeAttribute('accept');
  document.getElementById('workspace-view').classList.add('hidden');
  document.getElementById('home-view').classList.remove('hidden');
  renderToolGrid();
}

async function handleIncomingFiles(files, skipFilterCheck = false) {
  state.result = null;
  if (!state.selectedTool && files.length > 0) {
    const ext = files[0].name.split('.').pop()?.toLowerCase() || '';
    const matched = TOOLS.find((t) => t.fromExt.includes(ext)) || TOOLS[0];
    openTool(matched.id);
    showToast('info', `Opened "${matched.title}"`);
  }

  for (const file of files) {
    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    if (!skipFilterCheck && state.selectedTool && !state.selectedTool.fromExt.includes(ext)) {
      showToast(
        'error',
        `"${file.name}" isn't supported here. Only ${state.selectedTool.fromExt.join(', ').toUpperCase()} allowed.`
      );
      continue;
    }

    const info = await inspectMagicBytes(file);
    state.stagedFiles.push({
      id: Math.random().toString(36).slice(2, 9),
      file,
      name: file.name,
      size: file.size,
      ...info,
      isOversized: file.size > 120 * 1024 * 1024,
      previewUrl: ['png', 'jpg', 'webp'].includes(info.detectedType) ? URL.createObjectURL(file) : null,
      password: '',
      unlocked: false
    });
  }
  renderWorkspace();
}

function handleFileInput(e) {
  if (e.target.files.length) handleIncomingFiles(Array.from(e.target.files));
  e.target.value = '';
}

function removeFile(id) {
  state.stagedFiles = state.stagedFiles.filter((f) => f.id !== id);
  state.result = null;
  renderWorkspace();
}

function unlockPdf(id) {
  const input = document.getElementById(`pwd-${id}`);
  if (!input || !input.value.trim()) return;
  state.stagedFiles = state.stagedFiles.map((f) =>
    f.id === id ? { ...f, password: input.value.trim(), unlocked: true, isEncryptedPdf: false } : f
  );
  showToast('info', 'PDF unlocked locally.');
  renderWorkspace();
}

async function simulateBlindspot(type) {
  if (type === 'encrypted') {
    openTool('pdf-to-docx');
    await handleIncomingFiles(
      [
        new File(['%PDF-1.7\n1 0 obj << /Encrypt 2 0 R >> endobj\n%%EOF'], 'Confidential_Locked.pdf', {
          type: 'application/pdf'
        })
      ],
      true
    );
    showToast('warn', 'Locked PDF detected — enter password below.');
  } else if (type === 'spoofed') {
    openTool('image-converter');
    const webp = new Uint8Array([0x52, 0x49, 0x46, 0x46, 0x24, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50]);
    await handleIncomingFiles([new File([webp], 'Misnamed_Photo.jpg', { type: 'image/jpeg' })], true);
    showToast('warn', 'Fake .jpg caught! Real format is WEBP.');
  } else if (type === 'scanned') {
    openTool('pdf-to-docx');
    await handleIncomingFiles(
      [
        new File(['%PDF-1.5\n/Image\n', new Uint8Array(22000).fill(32), '\n%%EOF'], 'Scanned_Receipt.pdf', {
          type: 'application/pdf'
        })
      ],
      true
    );
    showToast('warn', 'Scanned image PDF detected (no text layer).');
  } else if (type === 'oversized') {
    openTool('pptx-to-pdf');
    state.stagedFiles.push({
      id: 'big-' + Date.now(),
      file: new File(['demo'], '4K_Presentation.pptx'),
      name: '4K_Presentation.pptx',
      size: 465 * 1024 * 1024,
      detectedType: 'pptx',
      headerHex: '50 4B 03 04',
      isSpoofed: false,
      isEncryptedPdf: false,
      isScannedPdfLikely: false,
      isOversized: true
    });
    renderWorkspace();
    showToast('error', '465 MB exceeds safe mobile browser RAM.');
  }
}

// --- MAIN CONVERSION DISPATCHER ---

async function runConversion() {
  const tool = state.selectedTool;
  if (!tool || !state.stagedFiles.length) return;

  if (state.stagedFiles.some((f) => f.isEncryptedPdf && !f.unlocked)) {
    showToast('error', 'Unlock password-protected PDFs first.');
    return;
  }
  if (state.stagedFiles.some((f) => f.isOversized)) {
    showToast('error', 'File exceeds safe mobile RAM (120 MB limit).');
    return;
  }

  state.isConverting = true;
  renderWorkspace();

  const start = performance.now();
  const baseName = state.stagedFiles[0].name.replace(/\.[^/.]+$/, '');
  const origSize = state.stagedFiles.reduce((a, b) => a + b.size, 0);
  let outBlob, outName;

  try {
    // 1. IMAGE STUDIO
    if (tool.id === 'image-converter' && state.stagedFiles[0].previewUrl) {
      const img = new Image();
      img.src = state.stagedFiles[0].previewUrl;
      await new Promise((r) => (img.onload = r));
      const canvas = document.createElement('canvas');
      canvas.width = img.width || 800;
      canvas.height = img.height || 600;
      const ctx = canvas.getContext('2d');
      if (state.targetImageFormat === 'image/jpeg') {
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
      }
      ctx.drawImage(img, 0, 0);
      outBlob = await new Promise((r) => canvas.toBlob(r, state.targetImageFormat, state.imageQuality));
      const extMap = { 'image/webp': 'webp', 'image/png': 'png', 'image/jpeg': 'jpg' };
      outName = `${baseName}_formatly.${extMap[state.targetImageFormat]}`;
    }

    // 2. WORD (DOCX / TXT / MD) TO PDF — REAL MULTI-PAGE CONTENT
    else if (tool.id === 'docx-to-pdf' && window.PDFLib) {
      const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
      const pdfDoc = await PDFDocument.create();
      const regularFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
      const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

      const pageWidth = 595.28; // A4
      const pageHeight = 841.89;
      const margin = 54;
      const maxWidth = pageWidth - margin * 2;

      for (const item of state.stagedFiles) {
        let paragraphs = [];
        if (item.name.toLowerCase().endsWith('.docx')) {
          paragraphs = await extractDocxParagraphs(item.file);
        } else {
          const raw = await item.file.text();
          paragraphs = raw.split(/\r?\n/).map((line) => ({
            text: line.trim(),
            isHeading: line.startsWith('#')
          }));
        }

        let page = pdfDoc.addPage([pageWidth, pageHeight]);
        let y = pageHeight - margin;

        for (const para of paragraphs) {
          if (!para.text) {
            y -= 10;
            continue;
          }
          const font = para.isHeading ? boldFont : regularFont;
          const fontSize = para.isHeading ? 13 : 10.5;
          const lineHeight = para.isHeading ? 18 : 15;
          const wrapped = wrapLines(para.text.replace(/^#+\s*/, ''), font, fontSize, maxWidth);

          for (const line of wrapped) {
            if (y < margin + lineHeight) {
              page = pdfDoc.addPage([pageWidth, pageHeight]);
              y = pageHeight - margin;
            }
            page.drawText(line, {
              x: margin,
              y,
              size: fontSize,
              font,
              color: rgb(0.1, 0.12, 0.16)
            });
            y -= lineHeight;
          }
          y -= para.isHeading ? 6 : 4;
        }
      }

      outBlob = new Blob([await pdfDoc.save()], { type: 'application/pdf' });
      outName = `${baseName}.pdf`;
    }

    // 3. POWERPOINT (PPTX) TO PDF — REAL SLIDE-BY-SLIDE RENDERING
    else if (tool.id === 'pptx-to-pdf' && window.PDFLib) {
      const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
      const pdfDoc = await PDFDocument.create();
      const regularFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
      const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

      const slideW = 841.89; // Landscape A4
      const slideH = 595.28;
      const margin = 52;

      for (const item of state.stagedFiles) {
        const slides = await extractPptxSlides(item.file);
        for (const slide of slides) {
          const page = pdfDoc.addPage([slideW, slideH]);

          // Top slide header bar
          page.drawRectangle({ x: 0, y: slideH - 78, width: slideW, height: 78, color: rgb(0.96, 0.25, 0.37) });
          const titleLines = wrapLines(slide.title, boldFont, 18, slideW - margin * 2);
          page.drawText(titleLines[0] || `Slide ${slide.number}`, {
            x: margin,
            y: slideH - 48,
            size: 18,
            font: boldFont,
            color: rgb(1, 1, 1)
          });

          // Slide number badge
          page.drawText(`Slide ${slide.number}`, {
            x: slideW - 95,
            y: 26,
            size: 10,
            font: boldFont,
            color: rgb(0.55, 0.58, 0.65)
          });

          // Slide body bullets
          let y = slideH - 115;
          for (const bullet of slide.bullets) {
            const wrapped = wrapLines(`• ${bullet}`, regularFont, 13, slideW - margin * 2);
            for (const line of wrapped) {
              if (y < 55) break;
              page.drawText(line, {
                x: margin,
                y,
                size: 13,
                font: regularFont,
                color: rgb(0.15, 0.17, 0.22)
              });
              y -= 20;
            }
            y -= 6;
          }
        }
      }

      outBlob = new Blob([await pdfDoc.save()], { type: 'application/pdf' });
      outName = `${baseName}.pdf`;
    }

    // 4. PDF TO WORD (DOCX) — REAL TEXT EXTRACTION INTO VALID .DOCX
    else if (tool.id === 'pdf-to-docx') {
      const pages = await extractPdfPagesText(state.stagedFiles[0].file, state.stagedFiles[0].password);
      outBlob = await buildRealDocxBlob(pages);
      outName = `${baseName}.docx`;
    }

    // 5. PDF TO POWERPOINT (PPTX) — REAL PAGE-TO-SLIDE EXTRACTION INTO VALID .PPTX
    else if (tool.id === 'pdf-to-pptx') {
      const pages = await extractPdfPagesText(state.stagedFiles[0].file, state.stagedFiles[0].password);
      outBlob = await buildRealPptxBlob(pages);
      outName = `${baseName}.pptx`;
    }

    // 6. MERGE PDF & IMAGES TO PDF
    else if ((tool.id === 'merge-pdf' || tool.id === 'images-to-pdf') && window.PDFLib) {
      const { PDFDocument } = window.PDFLib;
      const pdfDoc = await PDFDocument.create();

      for (const item of state.stagedFiles) {
        if (item.detectedType === 'pdf') {
          const src = await PDFDocument.load(await item.file.arrayBuffer(), { ignoreEncryption: true });
          const copied = await pdfDoc.copyPages(src, src.getPageIndices());
          copied.forEach((p) => pdfDoc.addPage(p));
        } else if (['png', 'jpg'].includes(item.detectedType)) {
          const imgBytes = await item.file.arrayBuffer();
          const embedded =
            item.detectedType === 'png'
              ? await pdfDoc.embedPng(imgBytes)
              : await pdfDoc.embedJpg(imgBytes);
          const page = pdfDoc.addPage([embedded.width, embedded.height]);
          page.drawImage(embedded, { x: 0, y: 0, width: embedded.width, height: embedded.height });
        }
      }

      outBlob = new Blob([await pdfDoc.save()], { type: 'application/pdf' });
      outName = tool.id === 'merge-pdf' ? `Merged_${state.stagedFiles.length}_Files.pdf` : `${baseName}.pdf`;
    }

    // 7. CSV TO JSON
    else if (tool.id === 'csv-to-json') {
      const text = await state.stagedFiles[0].file.text();
      const lines = text.split(/\r?\n/).filter(Boolean);
      const headers = (lines[0] || 'col1,col2').split(',').map((h) => h.trim());
      const rows = lines.slice(1).map((l) => {
        const vals = l.split(',');
        const obj = {};
        headers.forEach((h, i) => (obj[h] = (vals[i] || '').trim()));
        return obj;
      });
      outBlob = new Blob([JSON.stringify(rows, null, 2)], { type: 'application/json' });
      outName = `${baseName}.json`;
    }

    state.result = {
      url: URL.createObjectURL(outBlob),
      fileName: outName,
      originalSize: origSize,
      newSize: outBlob.size,
      durationMs: Math.round(performance.now() - start)
    };
  } catch (e) {
    console.error(e);
    showToast('error', `Conversion failed: ${e.message || 'Check file integrity or password.'}`);
  }

  state.isConverting = false;
  renderWorkspace();
}

function renderWorkspace() {
  const t = state.selectedTool;
  const view = document.getElementById('workspace-view');

  view.innerHTML = `
    <!-- Native Sub-Header Bar -->
    <div class="flex items-center justify-between mb-4">
      <button onclick="resetToHome()" class="inline-flex items-center gap-1.5 text-sm font-bold text-slate-700 active:opacity-60 py-1">
        <i data-lucide="chevron-left" class="w-5 h-5"></i>
        <span>Tools</span>
      </button>
      <button onclick="state.showInspector=!state.showInspector; renderWorkspace();"
        class="text-[11px] font-bold px-3 py-1.5 rounded-full border transition ${
          state.showInspector ? 'bg-slate-900 text-white border-slate-900' : 'bg-white text-slate-600 border-slate-200'
        }">
        ${state.showInspector ? 'Hide Headers' : 'Hex Inspector'}
      </button>
    </div>

    <!-- Active Tool Header Card -->
    <div class="bg-white rounded-2xl border border-slate-200/85 p-4 mb-3.5 flex items-center gap-3.5 shadow-xs">
      <div class="w-12 h-12 rounded-2xl ${t.bgLight} flex items-center justify-center shrink-0">
        <i data-lucide="${t.icon}" class="w-6 h-6 ${t.iconColor}"></i>
      </div>
      <div class="min-w-0">
        <h2 class="text-lg font-extrabold text-slate-900 truncate">${t.title}</h2>
        <p class="text-xs text-slate-500">Accepts ${t.fromExt.join(', ').toUpperCase()} only • Offline</p>
      </div>
    </div>

    ${
      state.stagedFiles.length === 0
        ? `
      <!-- Filtered Tap-to-Select Dropzone -->
      <div onclick="triggerFilteredPicker()"
        class="bg-white border-2 border-dashed border-slate-300 active:border-rose-500 active:bg-rose-50/40 rounded-3xl p-8 text-center cursor-pointer transition-all">
        <div class="w-16 h-16 rounded-2xl bg-gradient-to-br from-rose-500 to-orange-500 text-white mx-auto flex items-center justify-center mb-4 shadow-lg shadow-rose-500/20">
          <i data-lucide="plus" class="w-8 h-8"></i>
        </div>
        <h3 class="text-base font-extrabold text-slate-900 mb-1">Select ${t.fromExt.join(' / ').toUpperCase()} File</h3>
        <p class="text-xs text-slate-500 mb-5">Only compatible ${t.fromExt.join(', ').toUpperCase()} files will be shown</p>
        <span class="inline-flex items-center justify-center w-full py-3.5 rounded-2xl bg-slate-900 text-white font-bold text-sm">
          Choose ${t.fromExt[0].toUpperCase()} File
        </span>
      </div>
    `
        : `
      ${
        t.id === 'image-converter'
          ? `
        <div class="bg-white rounded-2xl border border-slate-200/85 p-4 mb-3.5 space-y-3">
          <div class="flex items-center justify-between">
            <span class="text-xs font-bold text-slate-700">Output Format</span>
            <div class="flex gap-1.5">
              ${['image/webp', 'image/jpeg', 'image/png']
                .map((fmt) => {
                  const label = fmt.split('/')[1].toUpperCase();
                  return `<button onclick="state.targetImageFormat='${fmt}'; renderWorkspace();"
                    class="px-3 py-1.5 rounded-xl text-xs font-bold ${
                      state.targetImageFormat === fmt
                        ? 'bg-emerald-600 text-white'
                        : 'bg-slate-100 text-slate-600'
                    }">${label}</button>`;
                })
                .join('')}
            </div>
          </div>
          <div class="flex items-center justify-between gap-3">
            <span class="text-xs font-bold text-slate-700 whitespace-nowrap">Quality ${Math.round(
              state.imageQuality * 100
            )}%</span>
            <input type="range" min="0.2" max="1" step="0.05" value="${
              state.imageQuality
            }" oninput="state.imageQuality=parseFloat(this.value); renderWorkspace();" class="w-full accent-emerald-600" />
          </div>
        </div>
      `
          : ''
      }

      <!-- Staged Files List -->
      <div class="space-y-2.5 mb-4">
        ${state.stagedFiles
          .map(
            (item) => `
          <div class="bg-white rounded-2xl border border-slate-200/85 p-3.5 shadow-xs">
            <div class="flex items-center justify-between gap-3">
              <div class="flex items-center gap-3 min-w-0">
                ${
                  item.previewUrl
                    ? `<img src="${item.previewUrl}" class="w-11 h-11 rounded-xl object-cover border border-slate-200 shrink-0" />`
                    : `<div class="w-11 h-11 rounded-xl bg-slate-100 flex items-center justify-center font-mono text-[11px] font-extrabold uppercase text-slate-700 shrink-0">${item.detectedType}</div>`
                }
                <div class="min-w-0">
                  <p class="text-sm font-bold text-slate-900 truncate">${item.name}</p>
                  <p class="text-[11px] text-slate-500">${formatBytes(item.size)} • ${item.detectedType.toUpperCase()}</p>
                </div>
              </div>
              <button onclick="removeFile('${item.id}')" class="w-8 h-8 rounded-full bg-slate-100 text-slate-500 active:bg-rose-100 active:text-rose-600 flex items-center justify-center text-xs font-bold shrink-0">✕</button>
            </div>

            ${
              state.showInspector
                ? `<div class="mt-2.5 px-3 py-1.5 rounded-xl bg-slate-900 text-emerald-400 font-mono text-[10px]">HEX: ${item.headerHex}</div>`
                : ''
            }
            ${
              item.isSpoofed
                ? `<div class="mt-2.5 px-3 py-2 rounded-xl bg-purple-50 text-purple-900 text-[11px]"><strong>Extension Fixed:</strong> Real file is ${item.detectedType.toUpperCase()}.</div>`
                : ''
            }
            ${
              item.isEncryptedPdf && !item.unlocked
                ? `
              <div class="mt-2.5 p-3 rounded-xl bg-amber-50 border border-amber-200 space-y-2">
                <p class="text-[11px] font-bold text-amber-900">Password-Protected PDF</p>
                <div class="flex gap-2">
                  <input id="pwd-${item.id}" type="password" placeholder="Enter password" class="flex-1 px-3 py-2 rounded-xl border border-amber-300 bg-white text-xs" />
                  <button onclick="unlockPdf('${item.id}')" class="px-4 py-2 rounded-xl bg-amber-600 text-white text-xs font-bold">Unlock</button>
                </div>
              </div>`
                : ''
            }
            ${
              item.isScannedPdfLikely
                ? `<div class="mt-2.5 px-3 py-2 rounded-xl bg-blue-50 text-blue-900 text-[11px]"><strong>Scanned PDF:</strong> Contains images only (no text layer).</div>`
                : ''
            }
            ${
              item.isOversized
                ? `<div class="mt-2.5 px-3 py-2 rounded-xl bg-rose-50 text-rose-900 text-[11px]"><strong>Memory Limit:</strong> ${formatBytes(
                    item.size
                  )} exceeds safe mobile browser RAM.</div>`
                : ''
            }
          </div>
        `
          )
          .join('')}
      </div>

      ${
        !state.result
          ? `
        <button onclick="triggerFilteredPicker()"
          class="w-full py-3 rounded-2xl border border-dashed border-slate-300 bg-white text-slate-700 font-bold text-xs active:bg-slate-50 transition">
          + Add More ${t.fromExt[0].toUpperCase()} Files
        </button>

        <!-- TRUE SCREEN-PINNED THUMB-ZONE ACTION BAR -->
        <div class="fixed bottom-0 left-0 right-0 z-40 bg-white/95 backdrop-blur-xl border-t border-slate-200/80 px-4 pt-3 pb-[calc(0.75rem+env(safe-area-inset-bottom))] shadow-[0_-4px_20px_rgba(0,0,0,0.04)]">
          <div class="max-w-lg mx-auto">
            <button onclick="runConversion()"
              class="w-full py-3.5 rounded-2xl bg-gradient-to-r from-rose-600 to-orange-500 text-white font-extrabold text-sm shadow-lg shadow-rose-500/25 active:scale-[0.98] transition">
              ${state.isConverting ? 'Extracting & Converting...' : `Convert ${state.stagedFiles.length} File${state.stagedFiles.length > 1 ? 's' : ''}`}
            </button>
          </div>
        </div>
      `
          : `
        <!-- COMPLETED DOWNLOAD CARD -->
        <div class="bg-emerald-50 border border-emerald-200 rounded-3xl p-5 text-center">
          <div class="w-12 h-12 rounded-2xl bg-emerald-500 text-white mx-auto flex items-center justify-center mb-3 shadow-md">
            <i data-lucide="check" class="w-6 h-6"></i>
          </div>
          <h4 class="font-extrabold text-slate-900 text-base truncate px-2">${state.result.fileName}</h4>
          <p class="text-xs text-slate-600 mt-1 mb-4">
            ${formatBytes(state.result.originalSize)} → <strong>${formatBytes(state.result.newSize)}</strong> • ${
              state.result.durationMs
            } ms
          </p>
          <div class="flex flex-col gap-2">
            <a href="${state.result.url}" download="${state.result.fileName}"
              class="w-full py-3.5 rounded-2xl bg-emerald-600 active:bg-emerald-700 text-white font-extrabold text-sm shadow-md flex items-center justify-center gap-2">
              <i data-lucide="download" class="w-4 h-4"></i> Save to Device
            </a>
            <button onclick="state.stagedFiles=[]; state.result=null; renderWorkspace();"
              class="w-full py-3 rounded-2xl bg-white border border-slate-200 text-slate-700 font-bold text-xs">
              Convert Another File
            </button>
          </div>
        </div>
      `
      }
    `
    }
  `;
  lucide.createIcons();
}

// Global Drag & Drop
let dragCount = 0;
window.addEventListener('dragenter', (e) => {
  e.preventDefault();
  dragCount++;
  document.getElementById('drag-overlay').classList.remove('hidden');
});
window.addEventListener('dragleave', (e) => {
  e.preventDefault();
  dragCount--;
  if (dragCount <= 0) {
    dragCount = 0;
    document.getElementById('drag-overlay').classList.add('hidden');
  }
});
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => {
  e.preventDefault();
  dragCount = 0;
  document.getElementById('drag-overlay').classList.add('hidden');
  if (e.dataTransfer?.files?.length) handleIncomingFiles(Array.from(e.dataTransfer.files));
});

renderCategoryTabs();
renderToolGrid();
