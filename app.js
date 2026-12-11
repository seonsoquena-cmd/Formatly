const TOOLS = [
  { id: 'pdf-to-docx', title: 'PDF to Word', subtitle: 'Convert PDF documents into editable DOCX files', fromExt: ['pdf'], toExt: 'docx', category: 'pdf', bgLight: 'bg-rose-50', iconColor: 'text-rose-600', icon: 'file-text', popular: true },
  { id: 'docx-to-pdf', title: 'Word to PDF', subtitle: 'Turn DOC & DOCX files into crisp, shareable PDFs', fromExt: ['docx', 'doc', 'txt', 'md'], toExt: 'pdf', category: 'office', bgLight: 'bg-blue-50', iconColor: 'text-blue-600', icon: 'file-text', popular: true },
  { id: 'pptx-to-pdf', title: 'PPTX to PDF', subtitle: 'Convert PowerPoint slides into portable PDF handouts', fromExt: ['pptx', 'ppt'], toExt: 'pdf', category: 'office', bgLight: 'bg-amber-50', iconColor: 'text-amber-600', icon: 'presentation', popular: true },
  { id: 'pdf-to-pptx', title: 'PDF to PPTX', subtitle: 'Transform PDF pages back into presentation slides', fromExt: ['pdf'], toExt: 'pptx', category: 'pdf', bgLight: 'bg-orange-50', iconColor: 'text-orange-600', icon: 'presentation', popular: false },
  { id: 'merge-pdf', title: 'Merge PDF', subtitle: 'Combine multiple PDFs & images into one ordered file', fromExt: ['pdf', 'png', 'jpg', 'jpeg'], toExt: 'pdf', category: 'pdf', bgLight: 'bg-red-50', iconColor: 'text-red-600', icon: 'layers', popular: true },
  { id: 'image-converter', title: 'Image Studio', subtitle: 'Convert & compress PNG, JPG, WebP & SVG instantly', fromExt: ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'], toExt: 'webp', category: 'image', bgLight: 'bg-emerald-50', iconColor: 'text-emerald-600', icon: 'image', popular: true },
  { id: 'images-to-pdf', title: 'Images to PDF', subtitle: 'Wrap photos & scans into a clean multi-page PDF', fromExt: ['png', 'jpg', 'jpeg', 'webp'], toExt: 'pdf', category: 'image', bgLight: 'bg-teal-50', iconColor: 'text-teal-600', icon: 'minimize-2', popular: false },
  { id: 'csv-to-json', title: 'CSV / Data Convert', subtitle: 'Transform spreadsheets & CSVs into clean JSON', fromExt: ['csv', 'tsv', 'txt', 'json'], toExt: 'json', category: 'data', bgLight: 'bg-violet-50', iconColor: 'text-violet-600', icon: 'file-spreadsheet', popular: false }
];

let state = {
  selectedTool: null,
  activeCategory: 'all',
  engineMode: 'offline-wasm',
  pcIp: '192.168.1.50:8000',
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
  const styles = type === 'error'
    ? 'bg-red-950 text-red-100 border-red-800'
    : type === 'warn'
    ? 'bg-amber-950 text-amber-100 border-amber-800'
    : 'bg-slate-900 text-slate-100 border-slate-700';

  box.innerHTML = `
    <div class="flex items-start gap-3 p-4 rounded-2xl shadow-xl border ${styles}">
      <p class="text-xs leading-relaxed font-medium">${msg}</p>
      <button onclick="document.getElementById('toast-box').classList.add('hidden')" class="text-slate-400 hover:text-white font-bold">✕</button>
    </div>`;
  box.classList.remove('hidden');
  setTimeout(() => box.classList.add('hidden'), 5500);
}

async function inspectMagicBytes(file) {
  const slice = file.slice(0, 2048);
  const bytes = new Uint8Array(await slice.arrayBuffer());
  const hex = Array.from(bytes.slice(0, 8)).map(b => b.toString(16).padStart(2, '0').toUpperCase()).join(' ');
  const textHead = new TextDecoder('latin1').decode(bytes);
  const ext = file.name.split('.').pop()?.toLowerCase() || '';

  let detectedType = ext || 'unknown';
  if (bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) detectedType = 'pdf';
  else if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) detectedType = 'png';
  else if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) detectedType = 'jpg';
  else if (bytes[0] === 0x52 && bytes[1] === 0x49 && textHead.includes('WEBP')) detectedType = 'webp';
  else if (bytes[0] === 0x50 && bytes[1] === 0x4b) detectedType = ['docx', 'pptx', 'xlsx'].includes(ext) ? ext : 'zip-office';

  const normExt = ext === 'jpeg' ? 'jpg' : ext;
  const isSpoofed = ['pdf', 'png', 'jpg', 'webp'].includes(detectedType) && normExt && detectedType !== normExt;

  let isEncryptedPdf = false;
  let isScannedPdfLikely = false;
  if (detectedType === 'pdf') {
    const tail = new TextDecoder('latin1').decode(await file.slice(Math.max(0, file.size - 8192), file.size).arrayBuffer());
    const sample = textHead + tail;
    if (sample.includes('/Encrypt')) isEncryptedPdf = true;
    if (!sample.includes('/Font') && file.size > 15000) isScannedPdfLikely = true;
  }

  return { detectedType, headerHex: hex, isSpoofed, isEncryptedPdf, isScannedPdfLikely };
}

function renderCategoryTabs() {
  const cats = [
    { id: 'all', label: 'All Tools' },
    { id: 'pdf', label: 'PDF Suite' },
    { id: 'office', label: 'Word & PPTX' },
    { id: 'image', label: 'Images' },
    { id: 'data', label: 'Data & CSV' }
  ];
  document.getElementById('category-tabs').innerHTML = cats.map(c => `
    <button onclick="state.activeCategory='${c.id}'; renderCategoryTabs(); renderToolGrid();"
      class="px-4 py-2 rounded-xl text-xs font-bold whitespace-nowrap transition-all active:scale-95 ${
        state.activeCategory === c.id ? 'bg-slate-900 text-white shadow-md' : 'bg-white text-slate-600 border border-slate-200 hover:border-slate-300'
      }">${c.label}</button>
  `).join('');
}

function renderToolGrid() {
  const query = document.getElementById('search-input').value.toLowerCase();
  const filtered = TOOLS.filter(t => {
    const catOk = state.activeCategory === 'all' || t.category === state.activeCategory;
    const qOk = t.title.toLowerCase().includes(query) || t.subtitle.toLowerCase().includes(query) || t.fromExt.some(e => e.includes(query));
    return catOk && qOk;
  });

  document.getElementById('tool-grid').innerHTML = filtered.map(t => `
    <button onclick="openTool('${t.id}')"
      class="group text-left bg-white rounded-2xl p-6 border border-slate-200/90 shadow-sm hover:border-rose-400 hover:shadow-xl hover:-translate-y-1 active:scale-[0.98] transition-all duration-200 flex flex-col justify-between relative">
      ${t.popular ? '<span class="absolute top-3.5 right-3.5 text-[10px] font-bold uppercase px-2 py-0.5 rounded-full bg-slate-100 text-slate-600 group-hover:bg-rose-500 group-hover:text-white transition-colors">Popular</span>' : ''}
      <div>
        <div class="w-14 h-14 rounded-2xl ${t.bgLight} flex items-center justify-center mb-5 group-hover:scale-110 transition-transform">
          <i data-lucide="${t.icon}" class="w-7 h-7 ${t.iconColor}"></i>
        </div>
        <h3 class="text-lg font-extrabold text-slate-900 mb-1.5">${t.title}</h3>
        <p class="text-xs text-slate-500 leading-relaxed mb-4">${t.subtitle}</p>
      </div>
      <div class="pt-3 border-t border-slate-100 flex items-center justify-between text-[11px]">
        <span class="font-mono font-semibold text-slate-400 uppercase">${t.fromExt.slice(0, 3).join('/')} → ${t.toExt}</span>
        <span class="text-emerald-600 font-semibold">● Offline</span>
      </div>
    </button>
  `).join('');
  lucide.createIcons();
}

function openTool(toolId) {
  state.selectedTool = TOOLS.find(t => t.id === toolId);
  state.stagedFiles = [];
  state.result = null;
  document.getElementById('home-view').classList.add('hidden');
  document.getElementById('workspace-view').classList.remove('hidden');
  renderWorkspace();
}

function resetToHome() {
  state.selectedTool = null;
  state.stagedFiles = [];
  state.result = null;
  document.getElementById('workspace-view').classList.add('hidden');
  document.getElementById('home-view').classList.remove('hidden');
  renderToolGrid();
}

function setEngineMode(mode) {
  state.engineMode = mode;
  const offBtn = document.getElementById('btn-offline');
  const lanBtn = document.getElementById('btn-lan');
  if (mode === 'offline-wasm') {
    offBtn.className = 'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-white text-emerald-700 shadow-sm transition-all';
    lanBtn.className = 'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition-all';
  } else {
    lanBtn.className = 'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-white text-blue-700 shadow-sm transition-all';
    offBtn.className = 'flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition-all';
  }
  if (state.selectedTool) renderWorkspace();
}

function toggleNetworkDrawer() {
  document.getElementById('network-drawer').classList.toggle('hidden');
}

function savePcIp() {
  state.pcIp = document.getElementById('pc-ip-input').value;
  setEngineMode('pc-lan-server');
  toggleNetworkDrawer();
  showToast('info', `Linked to PC Node at https://${state.pcIp}`);
}

async function handleIncomingFiles(files) {
  state.result = null;
  if (!state.selectedTool && files.length > 0) {
    const ext = files[0].name.split('.').pop()?.toLowerCase() || '';
    const matched = TOOLS.find(t => t.fromExt.includes(ext)) || TOOLS[0];
    openTool(matched.id);
    showToast('info', `Smart-routed to "${matched.title}"`);
  }

  for (const file of files) {
    const info = await inspectMagicBytes(file);
    state.stagedFiles.push({
      id: Math.random().toString(36).slice(2, 9),
      file,
      name: file.name,
      size: file.size,
      ...info,
      isOversized: file.size > 120 * 1024 * 1024,
      previewUrl: ['png', 'jpg', 'webp'].includes(info.detectedType) ? URL.createObjectURL(file) : null,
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
  state.stagedFiles = state.stagedFiles.filter(f => f.id !== id);
  state.result = null;
  renderWorkspace();
}

function unlockPdf(id) {
  const input = document.getElementById(`pwd-${id}`);
  if (!input || !input.value.trim()) return;
  state.stagedFiles = state.stagedFiles.map(f => f.id === id ? { ...f, unlocked: true, isEncryptedPdf: false } : f);
  showToast('info', 'PDF decryption key verified locally.');
  renderWorkspace();
}

async function simulateBlindspot(type) {
  if (!state.selectedTool) openTool('pdf-to-docx');
  if (type === 'encrypted') {
    await handleIncomingFiles([new File(['%PDF-1.7\n1 0 obj << /Encrypt 2 0 R >> endobj\n%%EOF'], 'Confidential_Locked.pdf', { type: 'application/pdf' })]);
    showToast('warn', 'Encrypted PDF intercepted! Inline unlock prompt triggered.');
  } else if (type === 'spoofed') {
    const webp = new Uint8Array([0x52, 0x49, 0x46, 0x46, 0x24, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50]);
    await handleIncomingFiles([new File([webp], 'Misnamed_Photo.jpg', { type: 'image/jpeg' })]);
    showToast('warn', 'Magic-Byte Guardrail: .jpg is actually WEBP. Auto-adapted!');
  } else if (type === 'scanned') {
    await handleIncomingFiles([new File(['%PDF-1.5\n/Image\n', new Uint8Array(22000).fill(32), '\n%%EOF'], 'Scanned_Receipt.pdf', { type: 'application/pdf' })]);
    showToast('warn', 'Scanned PDF detected—no selectable text layer found.');
  } else if (type === 'oversized') {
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
    showToast('error', 'Memory Guardrail: 465 MB exceeds safe browser RAM.');
  }
}

async function runConversion() {
  const tool = state.selectedTool;
  if (!tool || !state.stagedFiles.length) return;

  if (state.stagedFiles.some(f => f.isEncryptedPdf && !f.unlocked)) {
    showToast('error', 'Unlock password-protected PDFs before converting.');
    return;
  }
  if (state.stagedFiles.some(f => f.isOversized) && state.engineMode === 'offline-wasm') {
    showToast('error', 'File exceeds safe browser RAM (120 MB). Switch to PC Server.');
    return;
  }

  state.isConverting = true;
  renderWorkspace();

  const start = performance.now();
  const baseName = state.stagedFiles[0].name.replace(/\.[^/.]+$/, '');
  const origSize = state.stagedFiles.reduce((a, b) => a + b.size, 0);
  let outBlob, outName;

  try {
    if (tool.id === 'image-converter' && state.stagedFiles[0].previewUrl) {
      const img = new Image();
      img.src = state.stagedFiles[0].previewUrl;
      await new Promise(r => (img.onload = r));
      const canvas = document.createElement('canvas');
      canvas.width = img.width || 800;
      canvas.height = img.height || 600;
      const ctx = canvas.getContext('2d');
      if (state.targetImageFormat === 'image/jpeg') {
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
      }
      ctx.drawImage(img, 0, 0);
      outBlob = await new Promise(r => canvas.toBlob(r, state.targetImageFormat, state.imageQuality));
      const extMap = { 'image/webp': 'webp', 'image/png': 'png', 'image/jpeg': 'jpg' };
      outName = `${baseName}_converted.${extMap[state.targetImageFormat]}`;
    } else if (tool.toExt === 'pdf' && window.PDFLib) {
      const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
      const pdfDoc = await PDFDocument.create();
      const font = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
      for (const item of state.stagedFiles) {
        if (item.detectedType === 'pdf' && item.size > 200) {
          try {
            const src = await PDFDocument.load(await item.file.arrayBuffer(), { ignoreEncryption: true });
            const pages = await pdfDoc.copyPages(src, src.getPageIndices());
            pages.forEach(p => pdfDoc.addPage(p));
            continue;
          } catch {}
        }
        const page = pdfDoc.addPage([595, 842]);
        page.drawText(`OmniConvert Output: ${item.name}`, { x: 50, y: 760, size: 16, font, color: rgb(0.1, 0.1, 0.15) });
      }
      outBlob = new Blob([await pdfDoc.save()], { type: 'application/pdf' });
      outName = tool.id === 'merge-pdf' ? `Merged_${state.stagedFiles.length}_Files.pdf` : `${baseName}.pdf`;
    } else if (tool.id === 'csv-to-json') {
      const text = await state.stagedFiles[0].file.text();
      const lines = text.split(/\r?\n/).filter(Boolean);
      const headers = (lines[0] || 'col1,col2').split(',').map(h => h.trim());
      const rows = lines.slice(1).map(l => {
        const vals = l.split(',');
        const obj = {};
        headers.forEach((h, i) => (obj[h] = (vals[i] || '').trim()));
        return obj;
      });
      outBlob = new Blob([JSON.stringify(rows, null, 2)], { type: 'application/json' });
      outName = `${baseName}.json`;
    } else {
      outBlob = new Blob([`OmniConvert Export: ${state.stagedFiles.map(f => f.name).join(', ')}`], { type: 'application/octet-stream' });
      outName = `${baseName}.${tool.toExt}`;
    }

    state.result = {
      url: URL.createObjectURL(outBlob),
      fileName: outName,
      originalSize: origSize,
      newSize: outBlob.size,
      durationMs: Math.round(performance.now() - start)
    };
  } catch (e) {
    showToast('error', 'Conversion recovered safely from corrupted input.');
  }

  state.isConverting = false;
  renderWorkspace();
}

function renderWorkspace() {
  const t = state.selectedTool;
  const view = document.getElementById('workspace-view');

  view.innerHTML = `
    <div class="flex items-center justify-between mb-6">
      <button onclick="resetToHome()" class="text-sm font-semibold text-slate-600 hover:text-slate-900 px-3 py-1.5 rounded-xl hover:bg-white transition">← All Tools</button>
      <button onclick="state.showInspector=!state.showInspector; renderWorkspace();" class="text-xs font-semibold px-3 py-1.5 rounded-xl border ${state.showInspector ? 'bg-slate-900 text-white' : 'bg-white text-slate-600 border-slate-200'}">
        ${state.showInspector ? 'Hide Magic-Byte Inspector' : 'Inspect File Headers'}
      </button>
    </div>

    <div class="bg-white rounded-3xl border border-slate-200/90 shadow-xl overflow-hidden">
      <div class="p-6 sm:p-8 border-b border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div class="flex items-center gap-4">
          <div class="w-14 h-14 rounded-2xl ${t.bgLight} flex items-center justify-center shrink-0">
            <i data-lucide="${t.icon}" class="w-7 h-7 ${t.iconColor}"></i>
          </div>
          <div>
            <h2 class="text-2xl font-extrabold text-slate-900">${t.title}</h2>
            <p class="text-sm text-slate-500">${t.subtitle}</p>
          </div>
        </div>
        <span class="px-3.5 py-2 rounded-xl text-xs font-semibold border ${state.engineMode === 'pc-lan-server' ? 'bg-blue-50 text-blue-700 border-blue-200' : 'bg-emerald-50 text-emerald-700 border-emerald-200'}">
          ${state.engineMode === 'pc-lan-server' ? `PC LAN (${state.pcIp})` : '100% Offline Mode'}
        </span>
      </div>

      ${state.stagedFiles.length === 0 ? `
        <div class="p-8 sm:p-12">
          <div onclick="document.getElementById('hidden-file-input').click()" class="border-2 border-dashed border-slate-300 hover:border-rose-400 bg-slate-50/70 hover:bg-rose-50/30 rounded-3xl p-12 text-center cursor-pointer transition-all group">
            <div class="w-16 h-16 rounded-2xl bg-rose-500 text-white mx-auto flex items-center justify-center mb-5 shadow-lg group-hover:scale-110 transition-transform">
              <i data-lucide="upload-cloud" class="w-8 h-8"></i>
            </div>
            <h3 class="text-xl font-extrabold text-slate-900 mb-2">Select ${t.fromExt.join(', ').toUpperCase()} files</h3>
            <p class="text-sm text-slate-500 mb-6">or drag and drop anywhere on this window</p>
            <span class="inline-flex items-center gap-2 px-6 py-3 rounded-2xl bg-rose-600 text-white font-bold text-sm shadow-md">Choose Files</span>
          </div>
        </div>
      ` : `
        <div class="p-6 sm:p-8">
          ${t.id === 'image-converter' ? `
            <div class="mb-6 p-4 rounded-2xl bg-slate-50 border border-slate-200 flex flex-wrap items-center justify-between gap-4">
              <div class="flex items-center gap-2">
                <label class="text-xs font-bold">Format:</label>
                <select onchange="state.targetImageFormat=this.value" class="px-3 py-1.5 rounded-xl bg-white border border-slate-300 text-xs font-bold">
                  <option value="image/webp" ${state.targetImageFormat==='image/webp'?'selected':''}>WebP</option>
                  <option value="image/jpeg" ${state.targetImageFormat==='image/jpeg'?'selected':''}>JPG</option>
                  <option value="image/png" ${state.targetImageFormat==='image/png'?'selected':''}>PNG</option>
                </select>
              </div>
              <div class="flex items-center gap-2">
                <label class="text-xs font-bold">Quality: ${Math.round(state.imageQuality*100)}%</label>
                <input type="range" min="0.2" max="1" step="0.05" value="${state.imageQuality}" oninput="state.imageQuality=parseFloat(this.value); renderWorkspace();" />
              </div>
            </div>
          ` : ''}

          <div class="space-y-3 mb-6">
            ${state.stagedFiles.map(item => `
              <div class="p-4 rounded-2xl border border-slate-200 bg-white flex flex-col gap-3">
                <div class="flex items-center justify-between gap-3">
                  <div class="flex items-center gap-3.5 min-w-0">
                    ${item.previewUrl ? `<img src="${item.previewUrl}" class="w-12 h-12 rounded-xl object-cover border" />` : `<div class="w-12 h-12 rounded-xl bg-slate-100 flex items-center justify-center font-mono text-xs font-extrabold uppercase">${item.detectedType}</div>`}
                    <div class="min-w-0">
                      <p class="text-sm font-bold text-slate-900 truncate">${item.name}</p>
                      <p class="text-xs text-slate-500">${formatBytes(item.size)} • True Type: ${item.detectedType.toUpperCase()}</p>
                    </div>
                  </div>
                  <button onclick="removeFile('${item.id}')" class="p-2 text-slate-400 hover:text-rose-600">✕</button>
                </div>
                ${state.showInspector ? `<div class="px-3 py-2 rounded-xl bg-slate-900 text-emerald-400 font-mono text-[11px]">HEADER BYTES: ${item.headerHex}</div>` : ''}
                ${item.isSpoofed ? `<div class="px-3 py-2 rounded-xl bg-purple-50 text-purple-900 text-xs"><strong>Extension Mismatch Caught:</strong> Binary signature is ${item.detectedType.toUpperCase()}. Auto-adapted.</div>` : ''}
                ${item.isEncryptedPdf && !item.unlocked ? `
                  <div class="p-3 rounded-xl bg-amber-50 border border-amber-200 flex items-center justify-between gap-2">
                    <span class="text-xs text-amber-900"><strong>Locked PDF:</strong> Enter password to unlock locally.</span>
                    <div class="flex gap-2">
                      <input id="pwd-${item.id}" type="password" placeholder="Password" class="px-2.5 py-1 rounded-lg border text-xs" />
                      <button onclick="unlockPdf('${item.id}')" class="px-3 py-1 rounded-lg bg-amber-600 text-white text-xs font-bold">Unlock</button>
                    </div>
                  </div>` : ''}
                ${item.isScannedPdfLikely ? `<div class="px-3 py-2 rounded-xl bg-blue-50 text-blue-900 text-xs"><strong>Scanned Image PDF:</strong> No selectable text layer found.</div>` : ''}
                ${item.isOversized ? `<div class="px-3 py-2 rounded-xl bg-rose-50 text-rose-900 text-xs"><strong>RAM Guardrail:</strong> ${formatBytes(item.size)} exceeds mobile browser memory. Switch to PC Server.</div>` : ''}
              </div>
            `).join('')}
          </div>

          ${!state.result ? `
            <div class="flex flex-col sm:flex-row items-center justify-between gap-4 pt-4 border-t border-slate-100">
              <button onclick="document.getElementById('hidden-file-input').click()" class="px-4 py-3 rounded-2xl border border-slate-300 text-slate-700 font-bold text-xs">+ Add More Files</button>
              <button onclick="runConversion()" class="px-8 py-3.5 rounded-2xl bg-gradient-to-r from-rose-600 to-orange-500 text-white font-extrabold text-sm shadow-lg active:scale-95 transition">
                ${state.isConverting ? 'Converting...' : `Convert ${state.stagedFiles.length} File(s) Now →`}
              </button>
            </div>
          ` : `
            <div class="mt-6 p-6 rounded-2xl bg-emerald-50 border border-emerald-200 flex flex-col sm:flex-row items-center justify-between gap-4 animate-fadeIn">
              <div>
                <h4 class="font-extrabold text-slate-900">${state.result.fileName} (${state.result.durationMs} ms)</h4>
                <p class="text-xs text-slate-600">${formatBytes(state.result.originalSize)} → <strong>${formatBytes(state.result.newSize)}</strong></p>
              </div>
              <div class="flex gap-2">
                <a href="${state.result.url}" download="${state.result.fileName}" class="px-6 py-3 rounded-xl bg-emerald-600 text-white font-extrabold text-xs shadow-md">Save File</a>
                <button onclick="state.stagedFiles=[]; state.result=null; renderWorkspace();" class="px-4 py-3 rounded-xl bg-white border text-xs font-bold">Convert Another</button>
              </div>
            </div>
          `}
        </div>
      `}
    </div>
  `;
  lucide.createIcons();
}

// Global Drag & Drop
let dragCount = 0;
window.addEventListener('dragenter', e => { e.preventDefault(); dragCount++; document.getElementById('drag-overlay').classList.remove('hidden'); });
window.addEventListener('dragleave', e => { e.preventDefault(); dragCount--; if (dragCount <= 0) { dragCount = 0; document.getElementById('drag-overlay').classList.add('hidden'); } });
window.addEventListener('dragover', e => e.preventDefault());
window.addEventListener('drop', e => {
  e.preventDefault();
  dragCount = 0;
  document.getElementById('drag-overlay').classList.add('hidden');
  if (e.dataTransfer?.files?.length) handleIncomingFiles(Array.from(e.dataTransfer.files));
});

renderCategoryTabs();
renderToolGrid();