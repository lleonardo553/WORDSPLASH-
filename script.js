let Document, Packer, Paragraph, TextRun, AlignmentType, PageBreak, Table, TableRow, TableCell, WidthType;
async function loadDocxLibrary() {
  if (!Document) ({ Document, Packer, Paragraph, TextRun, AlignmentType, PageBreak, Table, TableRow, TableCell, WidthType } = await import('docx'));
}

const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];
const DB_NAME = 'wordsplash-db';
const DB_VERSION = 2;
const STORE = 'documents';
const FONT_STORE = 'fonts';
const SETTINGS_KEY = 'wordsplash-settings';
const state = { db: null, dbPromise: null, memoryDocs: new Map(), memoryFonts: new Map(), current: null, dirty: false, saveTimer: null, savedRange: null, zoom: 100, zoomMode: 'fit', toastTimer: null, findCursor: 0, settings: { theme: 'light', uiScale: '100', autosave: 'on' } };
const homeView = $('#homeView'), editorView = $('#editorView'), editor = $('#editor'), paper = $('#paper');

function openDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE, { keyPath: 'id' });
      if (!db.objectStoreNames.contains(FONT_STORE)) db.createObjectStore(FONT_STORE, { keyPath: 'family' });
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('IndexedDB indisponível'));
    request.onblocked = () => reject(new Error('IndexedDB bloqueado por outra aba'));
  });
}
function storeRequest(mode, operation, storeName = STORE) {
  return new Promise((resolve, reject) => {
    const tx = state.db.transaction(storeName, mode), request = operation(tx.objectStore(storeName));
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
const getAllDocuments = () => state.db ? storeRequest('readonly', store => store.getAll()) : Promise.resolve([...state.memoryDocs.values()]);
const getDocument = id => state.db ? storeRequest('readonly', store => store.get(id)) : Promise.resolve(state.memoryDocs.get(id));
const putDocument = doc => state.db ? storeRequest('readwrite', store => store.put(doc)) : Promise.resolve(state.memoryDocs.set(doc.id, JSON.parse(JSON.stringify(doc))));
const deleteDocument = id => state.db ? storeRequest('readwrite', store => store.delete(id)) : Promise.resolve(state.memoryDocs.delete(id));
const getAllFonts = () => state.db ? storeRequest('readonly', store => store.getAll(), FONT_STORE) : Promise.resolve([...state.memoryFonts.values()]);
const putFont = font => state.db ? storeRequest('readwrite', store => store.put(font), FONT_STORE) : Promise.resolve(state.memoryFonts.set(font.family, font));
function loadSettings() {
  try { state.settings = { ...state.settings, ...JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}') }; } catch { /* Ignore malformed preference data. */ }
  document.body.classList.toggle('dark', state.settings.theme === 'dark');
  document.documentElement.style.fontSize = `${state.settings.uiScale || 100}%`;
}
function saveSettings() {
  try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(state.settings)); }
  catch (error) { console.warn('Preferências não puderam ser gravadas:', error); toast('O navegador bloqueou o salvamento das preferências.'); }
}
function makeId() {
  if (globalThis.crypto?.randomUUID) return globalThis.crypto.randomUUID();
  return `doc-${Date.now()}-${Math.random().toString(36).slice(2, 11)}`;
}
function newDocument(name = 'Documento sem título') {
  const now = new Date().toISOString();
  return { id: makeId(), name, content: '', header: '', footer: '', settings: { orientation: 'portrait', margins: 25.4, pageSize: 'A4', pageNumbers: false }, createdAt: now, updatedAt: now };
}
const documentTemplates = {
  letter: { name: 'Carta', fields: ['[Seu nome e contato]', '[Cidade], [data]', '[Nome da pessoa destinatária]', 'Assunto: [escreva o assunto]', 'Prezada(o) [nome], escreva aqui o conteúdo da sua carta.', 'Atenciosamente,', '[Seu nome]'] },
  resume: { name: 'Currículo', fields: ['[SEU NOME COMPLETO]', '[Cidade] · [telefone] · [e-mail] · [LinkedIn]', 'RESUMO PROFISSIONAL', '[Descreva sua experiência e seus principais objetivos.]', 'EXPERIÊNCIA PROFISSIONAL', '[Cargo] — [Empresa] · [período]', '[Descreva suas atividades e resultados.]', 'FORMAÇÃO', '[Curso] — [Instituição] · [ano]', 'COMPETÊNCIAS', '[Liste suas principais habilidades.]'] },
  meeting: { name: 'Ata de reunião', fields: ['ATA DE REUNIÃO', 'Data: [dd/mm/aaaa] · Horário: [início–fim]', 'Participantes: [nomes]', 'PAUTA', '[Liste os assuntos discutidos.]', 'DECISÕES', '[Registre as decisões tomadas.]', 'PRÓXIMOS PASSOS', '[Ação] — [responsável] — [prazo]'] },
  school: { name: 'Trabalho escolar', fields: ['[NOME DA INSTITUIÇÃO]', '[SEU NOME]', '[TÍTULO DO TRABALHO]', '[Cidade] · [ano]', 'INTRODUÇÃO', '[Apresente o tema e o objetivo do trabalho.]', 'DESENVOLVIMENTO', '[Organize aqui os tópicos da pesquisa.]', 'CONCLUSÃO', '[Resuma os principais aprendizados.]', 'REFERÊNCIAS', '[Informe as fontes consultadas.]'] }
};
function createTemplateHtml(template) {
  return template.fields.map((text, index) => {
    const isHeading = /^(RESUMO|EXPERIÊNCIA|FORMAÇÃO|COMPETÊNCIAS|PAUTA|DECISÕES|PRÓXIMOS PASSOS|INTRODUÇÃO|DESENVOLVIMENTO|CONCLUSÃO|REFERÊNCIAS|ATA DE REUNIÃO)$/.test(text);
    const tag = isHeading ? 'h2' : 'p';
    return `<${tag} class="template-hint" data-template-placeholder data-template-default="${escapeAttr(text)}">${escapeHtml(text)}</${tag}>`;
  }).join('');
}
function createFromTemplate(templateId) {
  const template = documentTemplates[templateId]; if (!template) return;
  createAndOpen(template.name, createTemplateHtml(template));
}
function showHome() { editorView.hidden = true; homeView.hidden = false; $('#floatingMenu').hidden = true; renderRecent(); }
async function renderRecent() {
  const docs = (await getAllDocuments()).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  const list = $('#recentList'); list.replaceChildren();
  $('#emptyState').hidden = docs.length > 0;
  docs.forEach(doc => {
    const row = document.createElement('article'); row.className = 'doc-row';
    const icon = document.createElement('div'); icon.className = 'doc-icon'; icon.textContent = '▤';
    const meta = document.createElement('div'); meta.className = 'doc-meta';
    const title = document.createElement('strong'); title.textContent = doc.name;
    const date = document.createElement('span'); date.textContent = `Editado ${formatDate(doc.updatedAt)}`;
    meta.append(title, date);
    const count = document.createElement('span'); count.className = 'doc-wordcount'; count.textContent = `${wordCount(cleanTemplateContent(doc.content || ''))} palavras`;
    const menuWrap = document.createElement('div'); menuWrap.className = 'doc-menu-wrap';
    const menuButton = document.createElement('button'); menuButton.className = 'doc-menu-btn'; menuButton.setAttribute('aria-label', `Opções de ${doc.name}`); menuButton.textContent = '⋯';
    const menu = document.createElement('div'); menu.className = 'doc-menu'; menu.hidden = true;
    [['Abrir', 'open'], ['Renomear', 'rename'], ['Duplicar', 'duplicate'], ['Excluir', 'delete']].forEach(([label, action]) => {
      const button = document.createElement('button'); button.textContent = label; if (action === 'delete') button.className = 'danger';
      button.addEventListener('click', async event => { event.stopPropagation(); menu.hidden = true; await handleDocumentAction(action, doc); }); menu.append(button);
    });
    menuButton.addEventListener('click', event => { event.stopPropagation(); $$('.doc-menu').forEach(other => other.hidden = true); menu.hidden = !menu.hidden; });
    menuWrap.append(menuButton, menu);
    row.addEventListener('click', () => openDocument(doc.id));
    menuWrap.addEventListener('click', event => event.stopPropagation());
    row.append(icon, meta, count, menuWrap); list.append(row);
  });
}
function formatDate(value) { return new Intl.DateTimeFormat('pt-BR', { dateStyle: 'medium', timeStyle: 'short' }).format(new Date(value)); }
function wordCount(text) { return (text.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').trim().match(/[\p{L}\p{N}]+(?:['’.-][\p{L}\p{N}]+)*/gu) || []).length; }
function plainText(html) { const node = document.createElement('div'); node.innerHTML = html || ''; return node.innerText || node.textContent || ''; }
async function createAndOpen(name = 'Documento sem título', content = '') {
  try { if (state.dbPromise) await state.dbPromise.catch(() => {}); const doc = newDocument(name); doc.content = content; await putDocument(doc); await openDocument(doc.id); }
  catch (error) { console.error('Falha ao criar documento:', error); toast('Não foi possível criar o documento. Tente recarregar a página.'); }
}
async function openDocument(id) {
  await saveCurrent(); const doc = await getDocument(id); if (!doc) return;
  state.current = doc; state.dirty = false; state.savedRange = null;
  $('#docName').value = doc.name; editor.innerHTML = doc.content || ''; $('#pageHeader').innerHTML = doc.header || ''; $('#pageFooter').innerHTML = doc.footer || '';
  applyPageSettings(doc.settings || {}); homeView.hidden = true; editorView.hidden = false;
  updateStatus(); updateCounts(); setTimeout(fitZoom, 40); editor.focus();
}
function applyPageSettings(settings) {
  const margin = Number(settings.margins || 25.4); paper.style.width = settings.orientation === 'landscape' ? '1123px' : '794px';
  paper.style.minHeight = settings.orientation === 'landscape' ? '794px' : '1123px';
  editor.style.minHeight = settings.orientation === 'landscape' ? '602px' : '970px';
  paper.style.padding = `${Math.max(10, margin)}mm`; paper.style.setProperty('--page-margin', `${margin}mm`);
  const inset = `${Math.max(10, margin)}mm`; $('#pageHeader').style.left = inset; $('#pageHeader').style.right = inset; $('#pageFooter').style.left = inset; $('#pageFooter').style.right = inset;
}
function setDirty() {
  if (!state.current) return;
  state.dirty = true; updateStatus(); clearTimeout(state.saveTimer);
  if (state.settings.autosave !== 'off') state.saveTimer = setTimeout(() => saveCurrent(), 700);
}
function updateStatus() {
  const status = $('.save-status'); status.classList.toggle('unsaved', state.dirty);
  $('#saveLabel').textContent = state.dirty ? 'Alterações não salvas' : 'Salvo neste dispositivo';
}
async function saveCurrent(showToast = false) {
  if (!state.current) return;
  clearTimeout(state.saveTimer);
  state.current.name = $('#docName').value.trim() || 'Documento sem título';
  state.current.content = editor.innerHTML; state.current.header = $('#pageHeader').innerHTML; state.current.footer = $('#pageFooter').innerHTML;
  state.current.updatedAt = new Date().toISOString(); state.current.settings = { ...state.current.settings, ...(state.current.settings || {}) };
  await putDocument(state.current); state.dirty = false; updateStatus();
  if (showToast) toast('Documento salvo neste dispositivo');
}
function updateCounts() {
  const text = plainText(cleanTemplateContent(editor.innerHTML)); const words = wordCount(text); const chars = [...text].length;
  $('#wordCount').textContent = `${words} ${words === 1 ? 'palavra' : 'palavras'}`;
  $('#charCount').textContent = `${chars} ${chars === 1 ? 'caractere' : 'caracteres'}`;
  const availableHeight = Math.max(500, paper.clientHeight - 150); const pages = Math.max(1, Math.ceil(editor.scrollHeight / availableHeight) + editor.querySelectorAll('.manual-page-break').length);
  $('#pageCount').textContent = `Página 1 de ${pages}`;
}
function toast(message) {
  const node = $('#toast'); node.textContent = message; node.classList.add('show'); clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => node.classList.remove('show'), 2300);
}
function rememberSelection() {
  const selection = window.getSelection(); if (!selection?.rangeCount) return;
  const range = selection.getRangeAt(0); if (editor.contains(range.commonAncestorContainer)) state.savedRange = range.cloneRange();
}
function restoreSelection() {
  editor.focus(); if (!state.savedRange || !editor.contains(state.savedRange.commonAncestorContainer)) { state.savedRange = null; return; }
  const selection = window.getSelection(); selection.removeAllRanges(); selection.addRange(state.savedRange);
}
function execute(command, value = null) { restoreSelection(); document.execCommand(command, false, value); rememberSelection(); setDirty(); updateCounts(); }
function setFontSize(size) {
  restoreSelection(); document.execCommand('fontSize', false, '7');
  $$('font[size="7"]', editor).forEach(node => { const span = document.createElement('span'); span.style.fontSize = `${size}pt`; span.innerHTML = node.innerHTML; node.replaceWith(span); });
  rememberSelection(); setDirty(); updateCounts();
}
function setFontFamily(font) { execute('fontName', font); }
function insertHtml(html) { restoreSelection(); document.execCommand('insertHTML', false, html); rememberSelection(); setDirty(); updateCounts(); }
function showDialog(title, bodyHTML, buttons = []) {
  $('#dialogTitle').textContent = title; $('#dialogBody').innerHTML = bodyHTML;
  const actions = $('#dialogActions'); actions.replaceChildren();
  buttons.forEach(item => { const button = document.createElement('button'); button.textContent = item.label; button.className = item.className || 'btn-secondary'; button.addEventListener('click', () => { if (item.action) item.action(); if (item.close !== false) $('#appDialog').close(); }); actions.append(button); });
  $('#appDialog').showModal();
}
async function handleDocumentAction(action, doc) {
  if (action === 'open') return openDocument(doc.id);
  if (action === 'rename') return showDialog('Renomear documento', `<div class="dialog-field"><label for="renameInput">Nome do documento</label><input id="renameInput" value="${escapeAttr(doc.name)}" maxlength="120"></div>`, [{ label: 'Cancelar', className: 'btn-secondary' }, { label: 'Salvar nome', className: 'btn-primary', action: async () => { const name = $('#renameInput').value.trim(); if (name) { doc.name = name; doc.updatedAt = new Date().toISOString(); await putDocument(doc); renderRecent(); } } }]);
  if (action === 'duplicate') { const copy = { ...doc, id: crypto.randomUUID(), name: `${doc.name} (cópia)`, createdAt: new Date().toISOString(), updatedAt: new Date().toISOString() }; await putDocument(copy); renderRecent(); toast('Cópia criada'); }
  if (action === 'delete') showDialog('Excluir documento?', `<p>“${escapeHtml(doc.name)}” será removido permanentemente deste dispositivo.</p>`, [{ label: 'Cancelar', className: 'btn-secondary' }, { label: 'Excluir', className: 'btn-danger', action: async () => { await deleteDocument(doc.id); renderRecent(); } }]);
}
function escapeHtml(value) { return String(value).replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char])); }
function escapeAttr(value) { return escapeHtml(value); }
function menuAction(action) {
  $('#floatingMenu').hidden = true;
  if (action === 'export') return exportDialog();
  if (action === 'page') return pageSettingsDialog();
  if (action === 'print') return printDialog();
  if (action === 'about') return aboutDialog();
  if (action === 'tutorial') return openTutorial();
  if (action === 'share') return shareDocument();
  if (action === 'undo') execute('undo');
  if (action === 'redo') execute('redo');
  if (action === 'selectAll') execute('selectAll');
}
function exportDialog() {
  showDialog('Exportar documento', `<div class="dialog-field"><label for="exportName">Nome do arquivo</label><input id="exportName" value="${escapeAttr(state.current.name.replace(/\.[^.]+$/, ''))}"></div><div class="dialog-field"><label for="exportFormat">Formato</label><select id="exportFormat"><option value="docx">Word (.docx)</option><option value="pdf">PDF via impressão</option><option value="html">HTML</option><option value="txt">Texto simples (.txt)</option><option value="doc">DOC legado</option></select></div><p class="dialog-note">PDF é criado pelo diálogo de impressão do navegador. O formato DOC legado não é gerado: use DOCX para compatibilidade com Word.</p>`, [{ label: 'Cancelar', className: 'btn-secondary' }, { label: 'Exportar', className: 'btn-primary', action: () => runExport() }]);
}
async function runExport() {
  const name = ($('#exportName').value.trim() || 'Documento').replace(/[\\/:*?"<>|]/g, '_'); const format = $('#exportFormat').value;
  await saveCurrent();
  if (format === 'docx') { try { const blob = await createDocx(); downloadBlob(blob, `${name}.docx`); toast('Arquivo DOCX exportado'); } catch (error) { console.error(error); toast('Não foi possível gerar o DOCX'); } }
  else if (format === 'pdf') printDocument();
  else if (format === 'html') downloadBlob(new Blob([buildHtmlExport()], { type: 'text/html;charset=utf-8' }), `${name}.html`);
  else if (format === 'txt') downloadBlob(new Blob([plainText(cleanTemplateContent(editor.innerHTML))], { type: 'text/plain;charset=utf-8' }), `${name}.txt`);
  else toast('DOC legado não é compatível com geração web. Exporte como DOCX.');
}
function cleanTemplateContent(html) {
  const container = document.createElement('div'); container.innerHTML = html || '';
  $$('[data-template-placeholder]', container).forEach(node => {
    const expected = node.getAttribute('data-template-default') || '';
    const actual = (node.textContent || '').replace(/\s+/g, ' ').trim();
    if (actual === expected.replace(/\s+/g, ' ').trim()) node.remove();
    else { node.removeAttribute('data-template-placeholder'); node.removeAttribute('data-template-default'); node.classList.remove('template-hint'); }
  });
  return container.innerHTML;
}
function cleanEditedTemplateHints() {
  $$('[data-template-placeholder]', editor).forEach(node => {
    const expected = node.getAttribute('data-template-default') || '';
    if ((node.textContent || '').replace(/\s+/g, ' ').trim() !== expected.replace(/\s+/g, ' ').trim()) {
      node.removeAttribute('data-template-placeholder'); node.removeAttribute('data-template-default'); node.classList.remove('template-hint');
    }
  });
}
function buildHtmlExport() { return `<!doctype html><html lang="pt-BR"><meta charset="utf-8"><title>${escapeHtml(state.current.name)}</title><body><header>${$('#pageHeader').innerHTML}</header><main>${cleanTemplateContent(editor.innerHTML)}</main><footer>${$('#pageFooter').innerHTML}</footer></body></html>`; }
function downloadBlob(blob, filename) { const url = URL.createObjectURL(blob), anchor = document.createElement('a'); anchor.href = url; anchor.download = filename; anchor.click(); setTimeout(() => URL.revokeObjectURL(url), 1000); }
function inlineRuns(node, inherited = {}) {
  if (node.nodeType === Node.TEXT_NODE) return node.nodeValue ? [new TextRun({ text: node.nodeValue, ...inherited })] : [];
  if (node.nodeType !== Node.ELEMENT_NODE) return [];
  const tag = node.tagName.toLowerCase(); if (tag === 'br') return [new TextRun({ text: '', break: 1, ...inherited })];
  const styles = { ...inherited };
  if (['b', 'strong'].includes(tag)) styles.bold = true;
  if (['i', 'em'].includes(tag)) styles.italics = true;
  if (tag === 'u') styles.underline = {};
  if (['s', 'strike', 'del'].includes(tag)) styles.strike = true;
  const color = node.style?.color?.replace('#', '').toUpperCase(); if (color && /^[0-9A-F]{6}$/.test(color)) styles.color = color;
  if (node.style?.backgroundColor && node.style.backgroundColor !== 'transparent') styles.shading = { fill: 'FFF0A6' };
  return [...node.childNodes].flatMap(child => inlineRuns(child, styles));
}
function htmlToDocxBlocks(html) {
  const root = document.createElement('div'); root.innerHTML = html;
  const blocks = [];
  const addNode = node => {
    if (node.nodeType !== Node.ELEMENT_NODE) { if (node.textContent.trim()) blocks.push(new Paragraph({ children: [new TextRun(node.textContent)] })); return; }
    const tag = node.tagName.toLowerCase();
    if (tag === 'table') {
      const rows = $$('tr', node).map(row => new TableRow({ children: [...row.children].map(cell => new TableCell({ width: { size: 100 / Math.max(1, row.children.length), type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun(cell.innerText || '')] })] })) }));
      if (rows.length) blocks.push(new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } })); return;
    }
    if (node.classList.contains('manual-page-break')) { blocks.push(new Paragraph({ children: [new PageBreak()] })); return; }
    if (['ul', 'ol'].includes(tag)) { [...node.children].forEach(li => blocks.push(new Paragraph({ text: li.innerText, bullet: tag === 'ul' ? { level: 0 } : undefined, numbering: tag === 'ol' ? { reference: 'default-numbering', level: 0 } : undefined }))); return; }
    if (['div', 'section'].includes(tag) && [...node.children].some(child => ['p', 'div', 'table', 'ul', 'ol'].includes(child.tagName.toLowerCase()))) { [...node.childNodes].forEach(addNode); return; }
    const align = { left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED }[node.style?.textAlign] || AlignmentType.LEFT;
    blocks.push(new Paragraph({ children: [...node.childNodes].flatMap(inlineRuns), alignment: align, spacing: { after: 160 } }));
  };
  [...root.childNodes].forEach(addNode); return blocks.length ? blocks : [new Paragraph('')];
}
async function createDocx() {
  await loadDocxLibrary();
  const marginTwips = Math.round((Number(state.current.settings?.margins) || 25.4) / 25.4 * 1440);
  const landscape = state.current.settings?.orientation === 'landscape';
  const docx = new Document({ sections: [{ properties: { page: { size: { width: landscape ? 16838 : 11906, height: landscape ? 11906 : 16838 }, margin: { top: marginTwips, right: marginTwips, bottom: marginTwips, left: marginTwips } } }, children: htmlToDocxBlocks(cleanTemplateContent(editor.innerHTML)) }] });
  return Packer.toBlob(docx);
}
async function importFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (ext === 'doc') { toast('DOC legado não pode ser importado com segurança. Converta para DOCX.'); return; }
  let content = '';
  try {
    if (ext === 'docx') { const { default: mammoth } = await import('mammoth/mammoth.browser'); content = (await mammoth.convertToHtml({ arrayBuffer: await file.arrayBuffer() }, { includeDefaultStyleMap: true })).value; }
    else if (['html', 'htm'].includes(ext)) content = new DOMParser().parseFromString(await file.text(), 'text/html').body.innerHTML;
    else if (ext === 'txt') content = `<p>${escapeHtml(await file.text()).replace(/\r?\n/g, '</p><p>')}</p>`;
    else { toast('Formato de arquivo não suportado'); return; }
    const doc = newDocument(file.name.replace(/\.[^.]+$/, '') || 'Documento importado'); doc.content = sanitizeImportedHtml(content); await putDocument(doc); await openDocument(doc.id); toast('Documento importado');
  } catch (error) { console.error(error); toast('Falha ao abrir arquivo. Verifique se está íntegro.'); }
}
function sanitizeImportedHtml(html) {
  const template = document.createElement('template'); template.innerHTML = html;
  $$('script, iframe, object, embed, link, meta, style', template.content).forEach(node => node.remove());
  $$('*', template.content).forEach(node => [...node.attributes].forEach(attr => { if (/^on/i.test(attr.name) || (['href', 'src'].includes(attr.name) && /^javascript:/i.test(attr.value))) node.removeAttribute(attr.name); }));
  return template.innerHTML;
}
async function shareDocument() {
  await saveCurrent();
  try {
    const blob = await createDocx(); const file = new File([blob], `${state.current.name}.docx`, { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    if (navigator.canShare?.({ files: [file] })) await navigator.share({ files: [file], title: state.current.name });
    else if (navigator.share) await navigator.share({ title: state.current.name, text: plainText(editor.innerHTML) });
    else { downloadBlob(blob, `${state.current.name}.docx`); toast('DOCX baixado para compartilhar'); }
  } catch (error) { if (error.name !== 'AbortError') { console.error(error); toast('Compartilhamento indisponível neste navegador'); } }
}
function printDialog() {
  showDialog('Imprimir documento', `<p>O navegador ou serviço de impressão do Android controla a impressora, as cópias e a seleção de páginas. Essa interface varia conforme o dispositivo e a impressora instalada.</p><div class="dialog-field"><label for="printOrientation">Orientação</label><select id="printOrientation"><option value="portrait">Retrato</option><option value="landscape">Paisagem</option></select></div><div class="dialog-field"><label for="printMargins">Margens</label><select id="printMargins"><option value="default">Padrão do documento</option><option value="narrow">Estreitas (12,7 mm)</option></select></div><p class="dialog-note">Impressoras USB, Wi-Fi ou Bluetooth só aparecem se estiverem configuradas no Android/navegador. A Web não controla diretamente o protocolo da impressora.</p>`, [{ label: 'Cancelar', className: 'btn-secondary' }, { label: 'Visualizar / imprimir', className: 'btn-primary', action: () => printDocument() }]);
}
function printDocument() {
  const orientation = $('#printOrientation')?.value || state.current?.settings?.orientation || 'portrait';
  const margin = $('#printMargins')?.value === 'narrow' ? '12.7mm' : `${state.current?.settings?.margins || 25.4}mm`;
  if (window.WordSpLashAndroid?.printDocument) { window.WordSpLashAndroid.printDocument(JSON.stringify({ orientation, margin, html: buildHtmlExport() })); return; }
  const style = document.createElement('style'); style.id = 'runtimePrintStyle'; style.textContent = `@media print{@page{size:A4 ${orientation};margin:${margin}}}`; document.head.append(style);
  window.print(); setTimeout(() => style.remove(), 1500);
}
function pageSettingsDialog() {
  const settings = state.current.settings || {};
  showDialog('Configuração da página', `<div class="dialog-grid"><div class="dialog-field"><label for="orientationSelect">Orientação</label><select id="orientationSelect"><option value="portrait" ${settings.orientation !== 'landscape' ? 'selected' : ''}>Retrato</option><option value="landscape" ${settings.orientation === 'landscape' ? 'selected' : ''}>Paisagem</option></select></div><div class="dialog-field"><label for="pageSizeSelect">Papel</label><select id="pageSizeSelect"><option>A4</option><option disabled>Outros tamanhos (em breve)</option></select></div></div><div class="dialog-field"><label for="marginInput">Margens (mm)</label><input id="marginInput" type="number" min="10" max="50" step="1" value="${settings.margins || 25.4}"></div><div class="dialog-note">Cabeçalho e rodapé: clique nas áreas superiores/inferiores da folha. A numeração automática e a paginação dinâmica dependem do motor de impressão do navegador.</div>`, [{ label: 'Cancelar', className: 'btn-secondary' }, { label: 'Aplicar', className: 'btn-primary', action: () => { state.current.settings = { ...state.current.settings, orientation: $('#orientationSelect').value, margins: Number($('#marginInput').value) || 25.4, pageSize: 'A4' }; applyPageSettings(state.current.settings); if (state.zoomMode === 'fit') fitZoom(); setDirty(); updateCounts(); } }]);
}
function showSettings() {
  showDialog('Configurações', `<div class="setting-row"><span>Tema do aplicativo</span><select id="themeSetting"><option value="light" ${state.settings.theme === 'light' ? 'selected' : ''}>Claro</option><option value="dark" ${state.settings.theme === 'dark' ? 'selected' : ''}>Escuro</option></select></div><div class="setting-row"><span>Tamanho da interface</span><select id="scaleSetting"><option value="90">Compacto</option><option value="100">Padrão</option><option value="110">Ampliado</option><option value="120">Extra grande</option></select></div><div class="setting-row"><span>Salvamento automático</span><select id="autosaveSetting"><option value="on">Ativado</option><option value="off">Desativado</option></select></div><div class="preview-box"><strong>Armazenamento local</strong><p class="dialog-note">Os documentos ficam guardados no IndexedDB deste dispositivo e navegador. Limpar os dados do navegador pode removê-los; exporte cópias importantes.</p></div>`, [{ label: 'Fechar', className: 'btn-secondary' }, { label: 'Salvar preferências', className: 'btn-primary', action: () => { state.settings = { ...state.settings, theme: $('#themeSetting').value, uiScale: $('#scaleSetting').value, autosave: $('#autosaveSetting').value }; saveSettings(); loadSettings(); } }]);
  $('#scaleSetting').value = state.settings.uiScale || '100'; $('#autosaveSetting').value = state.settings.autosave || 'on';
}
function aboutDialog() { showDialog('Sobre o WordSpLash', `<p><strong>WordSpLash 1.0</strong></p><p>Desenvolvedor: Leonardo Marcelino | IA.</p><p class="dialog-note">Editor web preparado para uso em smartphones e WebView Android. Alguns recursos de sistema, como impressão e compartilhamento, dependem do navegador ou de uma ponte nativa configurada.</p>`, [{ label: 'Fechar', className: 'btn-primary' }]); }
const tutorialSteps = [
  { title: 'Sua biblioteca de documentos', icon: '▤', text: 'Na tela inicial, toque em <strong>Novo documento</strong> para começar ou em <strong>Abrir arquivo</strong> para importar DOCX, HTML ou texto. Os documentos recentes ficam listados nesta tela.' },
  { title: 'Escreva e formate', icon: '✎', text: 'Toque na página branca para digitar. Selecione um trecho e use a faixa superior para escolher fonte, tamanho, negrito, itálico, alinhamento, listas, cores e espaçamento. No celular, deslize a faixa de ferramentas para ver os outros comandos.' },
  { title: 'Insira conteúdo e revise', icon: '＋', text: 'Use os ícones ☺, Ω, ▦ e ▧ para adicionar emoji, símbolos, tabelas e imagens. O ícone ↵ adiciona uma quebra de página. A lupa localiza e substitui palavras; o menu Revisão também abre essa ferramenta.' },
  { title: 'Salve e organize', icon: '▣', text: 'O salvamento automático grava alterações neste navegador. O ponto verde indica que está salvo; laranja indica alterações pendentes. Ctrl+S salva manualmente. Volte à biblioteca para renomear, duplicar ou excluir documentos.' },
  { title: 'Exporte ou imprima', icon: '⇧', text: 'No menu •••, escolha Exportar para DOCX, HTML ou texto, ou use PDF via impressão do navegador. DOC legado não é suportado. Impressora, páginas e cópias dependem do serviço de impressão do Android ou do navegador.' },
  { title: 'Atalhos e preferências', icon: '⌘', text: 'Com teclado físico: Ctrl+B/I/U formata; Ctrl+Z/Y desfaz/refaz; Ctrl+F localiza; Ctrl+S salva; Ctrl+P imprime. Use Configurações para tema, tamanho da interface e salvamento automático. Os arquivos ficam no armazenamento local do navegador.' }
];
function renderTutorialStep(index) {
  const step = tutorialSteps[index];
  $('#dialogKicker').textContent = `TUTORIAL · ${index + 1} DE ${tutorialSteps.length}`;
  $('#dialogTitle').textContent = step.title;
  $('#dialogBody').innerHTML = `<div class="tutorial-step"><div class="tutorial-icon">${step.icon}</div><div class="tutorial-progress">${tutorialSteps.map((_, i) => `<span class="${i === index ? 'current' : ''}"></span>`).join('')}</div><p>${step.text}</p></div>`;
  const actions = $('#dialogActions'); actions.replaceChildren();
  if (index > 0) { const previous = document.createElement('button'); previous.textContent = 'Anterior'; previous.className = 'btn-secondary'; previous.addEventListener('click', () => renderTutorialStep(index - 1)); actions.append(previous); }
  if (index < tutorialSteps.length - 1) { const next = document.createElement('button'); next.textContent = 'Próximo'; next.className = 'btn-primary'; next.addEventListener('click', () => renderTutorialStep(index + 1)); actions.append(next); }
  else { const finish = document.createElement('button'); finish.textContent = 'Começar a escrever'; finish.className = 'btn-primary'; finish.addEventListener('click', () => $('#appDialog').close()); actions.append(finish); }
}
function openTutorial() {
  renderTutorialStep(0);
  if (!$('#appDialog').open) $('#appDialog').showModal();
}
function setZoom(value, manual = true) {
  if (manual) state.zoomMode = 'manual';
  state.zoom = Math.max(25, Math.min(130, value));
  const scale = state.zoom / 100;
  paper.style.transform = `scale(${scale})`;
  paper.style.marginBottom = `${paper.offsetHeight * (scale - 1)}px`;
  paper.style.marginRight = `${paper.offsetWidth * (scale - 1)}px`;
  $('#zoomLabel').textContent = `${state.zoom}%`;
}
function fitZoom() {
  state.zoomMode = 'fit';
  const stage = $('#paperStage');
  const available = Math.max(200, stage.clientWidth - 44);
  const width = paper.offsetWidth || (state.current?.settings?.orientation === 'landscape' ? 1123 : 794);
  setZoom(Math.min(100, Math.floor(available / width * 100)), false);
}
function openFind() { $('#findBar').hidden = false; $('#findText').focus(); }
function findNext() {
  const term = $('#findText').value; if (!term) return;
  const text = editor.innerText || ''; const index = text.toLocaleLowerCase().indexOf(term.toLocaleLowerCase(), state.findCursor);
  if (index < 0) { state.findCursor = 0; $('#findResult').textContent = 'Nenhuma ocorrência (busca reiniciada)'; return; }
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT); let node, offset = index, startNode, startOffset, endNode, endOffset;
  while ((node = walker.nextNode())) { if (offset <= node.length) { startNode = node; startOffset = offset; break; } offset -= node.length; }
  let remaining = term.length; let current = startNode, pos = startOffset;
  while (current && remaining > 0) { const available = current.length - pos; if (remaining <= available) { endNode = current; endOffset = pos + remaining; break; } remaining -= available; current = walker.nextNode(); pos = 0; }
  if (startNode && endNode) { const range = document.createRange(); range.setStart(startNode, startOffset); range.setEnd(endNode, endOffset); const selection = getSelection(); selection.removeAllRanges(); selection.addRange(range); editor.focus(); state.findCursor = index + term.length; $('#findResult').textContent = `Encontrado na posição ${index + 1}`; }
}
function replaceCurrent() { if (!getSelection()?.toString()) findNext(); if (getSelection()?.toString()) { document.execCommand('insertText', false, $('#replaceText').value); setDirty(); updateCounts(); } }
function replaceAll() {
  const term = $('#findText').value; if (!term) return;
  const replacement = $('#replaceText').value; const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT); const nodes = []; let node;
  while ((node = walker.nextNode())) nodes.push(node);
  let count = 0; nodes.forEach(textNode => { const original = textNode.nodeValue; const replaced = original.replace(new RegExp(escapeRegExp(term), 'gi'), () => { count++; return replacement; }); if (replaced !== original) textNode.nodeValue = replaced; });
  setDirty(); updateCounts(); $('#findResult').textContent = `${count} substituição(ões)`;
}
function escapeRegExp(text) { return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function insertTable() {
  showDialog('Inserir tabela', `<div class="dialog-grid"><div class="dialog-field"><label for="tableRows">Linhas</label><input id="tableRows" type="number" min="1" max="20" value="3"></div><div class="dialog-field"><label for="tableCols">Colunas</label><input id="tableCols" type="number" min="1" max="10" value="3"></div></div>`, [{ label: 'Cancelar', className: 'btn-secondary' }, { label: 'Inserir tabela', className: 'btn-primary', action: () => { const rows = Math.min(20, Math.max(1, +$('#tableRows').value)), cols = Math.min(10, Math.max(1, +$('#tableCols').value)); let html = '<table><tbody>'; for (let r = 0; r < rows; r++) { html += '<tr>'; for (let c = 0; c < cols; c++) html += '<td>&nbsp;</td>'; html += '</tr>'; } insertHtml(`${html}</tbody></table><p><br></p>`); } }]);
}
function showCharacterPicker(emoji = false) {
  const chars = emoji ? ['😀','😃','😄','😁','😅','😂','🥰','😍','🤔','🙌','👏','✨','❤️','👍','🎉','🌟','☀️','📚','✍️','💡','🌈','🔥','😊','🙏','✅','💻','🚀','☕','🎯','📌','🌻','💬'] : ['©','®','™','§','¶','†','‡','•','…','—','–','“','”','‘','’','€','£','¥','±','×','÷','≠','≤','≥','∞','√','π','°','→','←','↑','↓'];
  const grid = `<div class="${emoji ? 'emoji-grid' : 'symbol-grid'}">${chars.map((char, index) => `<button data-char-index="${index}" type="button">${char}</button>`).join('')}</div>`;
  showDialog(emoji ? 'Inserir emoji' : 'Caracteres especiais', grid, [{ label: 'Concluído', className: 'btn-secondary' }]);
  $$('.emoji-grid button, .symbol-grid button').forEach((button, index) => button.addEventListener('click', () => { insertHtml(chars[index]); $('#appDialog').close(); }));
}
function addImage(file) {
  if (!file || !file.type.startsWith('image/')) return;
  const reader = new FileReader(); reader.onload = () => insertHtml(`<img src="${reader.result}" alt="${escapeAttr(file.name)}"><p><br></p>`); reader.readAsDataURL(file);
}
function importFont(file) {
  if (!file || !/\.(ttf|otf)$/i.test(file.name)) { toast('Selecione um arquivo TTF ou OTF'); return; }
  const reader = new FileReader(); reader.onload = async () => {
    try { const family = file.name.replace(/\.(ttf|otf)$/i, '').replace(/[^\w -]/g, '').trim() || 'Fonte personalizada'; const dataUrl = reader.result; const face = new FontFace(family, `url(${JSON.stringify(dataUrl)})`); await face.load(); document.fonts.add(face); const option = new Option(`${family} (importada)`, family); $('#fontSelect').add(option); $('#fontSelect').value = family; setFontFamily(family); await putFont({ family, dataUrl, filename: file.name }); toast('Fonte carregada e armazenada neste navegador'); }
    catch (error) { console.error(error); toast('Não foi possível carregar esta fonte'); }
  }; reader.readAsDataURL(file);
}
async function restoreFonts() {
  try { const fonts = await getAllFonts(); for (const font of fonts) { const face = new FontFace(font.family, `url(${JSON.stringify(font.dataUrl)})`); await face.load(); document.fonts.add(face); $('#fontSelect').add(new Option(`${font.family} (importada)`, font.family)); } } catch (error) { console.warn('Fonte personalizada não pôde ser restaurada', error); }
}
function restoreEditorFocus() { if (state.current && !editorView.hidden) editor.focus(); }
function bindEvents() {
  $('#createBtn').addEventListener('click', () => createAndOpen()); $('#emptyCreateBtn').addEventListener('click', () => createAndOpen()); $('#openBtn').addEventListener('click', () => $('#fileInput').click());
  $('#fileInput').addEventListener('change', event => { if (event.target.files[0]) importFile(event.target.files[0]); event.target.value = ''; });
  $('#backBtn').addEventListener('click', async () => { await saveCurrent(); showHome(); }); $('#saveBtn').addEventListener('click', () => saveCurrent(true));
  $('#docName').addEventListener('input', () => { setDirty(); }); $('#shareBtn').addEventListener('click', shareDocument);
  $('#moreBtn').addEventListener('click', event => { const menu = $('#floatingMenu'); menu.hidden = !menu.hidden; event.stopPropagation(); });
  $('#floatingMenu').innerHTML = '<button data-action="export">⇩　Exportar documento…</button><button data-action="print">⎙　Imprimir…</button><button data-action="page">▣　Configurar página…</button><button data-action="undo">↶　Desfazer</button><button data-action="redo">↷　Refazer</button><button data-action="selectAll">▣　Selecionar tudo</button><button data-action="tutorial">?　Tutorial de uso</button><button data-action="about">ⓘ　Sobre WordSpLash</button>';
  $$('#floatingMenu button').forEach(button => button.addEventListener('click', () => menuAction(button.dataset.action)));
  $('#settingsBtn').addEventListener('click', showSettings); $('#themeToggle').addEventListener('click', () => { state.settings.theme = state.settings.theme === 'dark' ? 'light' : 'dark'; saveSettings(); loadSettings(); });
  $('#aboutBtn').addEventListener('click', aboutDialog); $('#tutorialBtn').addEventListener('click', openTutorial); $('#dialogClose').addEventListener('click', () => $('#appDialog').close()); $('#appDialog').addEventListener('click', event => { if (event.target === $('#appDialog')) $('#appDialog').close(); });
  editor.addEventListener('input', () => { cleanEditedTemplateHints(); setDirty(); updateCounts(); }); $$('.template-card').forEach(button => button.addEventListener('click', () => createFromTemplate(button.dataset.template))); $('#pageHeader').addEventListener('input', setDirty); $('#pageFooter').addEventListener('input', setDirty);
  [editor, $('#pageHeader'), $('#pageFooter')].forEach(node => node.addEventListener('keyup', rememberSelection)); document.addEventListener('selectionchange', rememberSelection);
  $$('.tool-btn[data-command]').forEach(button => button.addEventListener('mousedown', event => event.preventDefault()));
  $$('.tool-btn[data-command]').forEach(button => button.addEventListener('click', () => execute(button.dataset.command)));
  $('#fontSelect').addEventListener('change', event => setFontFamily(event.target.value)); $('#fontSize').addEventListener('change', event => setFontSize(event.target.value));
  $('#textColor').addEventListener('input', event => execute('foreColor', event.target.value)); $('#highlightColor').addEventListener('input', event => { restoreSelection(); document.execCommand('hiliteColor', false, event.target.value); setDirty(); });
  $('#lineSpacing').addEventListener('change', event => { restoreSelection(); const selection = getSelection(); if (!selection.rangeCount || selection.isCollapsed) { editor.style.lineHeight = event.target.value; } else { const range = selection.getRangeAt(0); const span = document.createElement('span'); span.style.lineHeight = event.target.value; try { range.surroundContents(span); } catch { document.execCommand('formatBlock', false, 'p'); } } rememberSelection(); setDirty(); });
  $('#fontUploadBtn').addEventListener('click', () => $('#fontInput').click()); $('#fontInput').addEventListener('change', event => { importFont(event.target.files[0]); event.target.value = ''; });
  $('#emojiBtn').addEventListener('mousedown', event => event.preventDefault()); $('#emojiBtn').addEventListener('click', () => showCharacterPicker(true)); $('#symbolBtn').addEventListener('mousedown', event => event.preventDefault()); $('#symbolBtn').addEventListener('click', () => showCharacterPicker(false));
  $('#tableBtn').addEventListener('mousedown', event => event.preventDefault()); $('#tableBtn').addEventListener('click', insertTable);
  $('#imageBtn').addEventListener('mousedown', event => event.preventDefault()); $('#imageBtn').addEventListener('click', () => $('#imageInput').click()); $('#imageInput').addEventListener('change', event => { if (event.target.files[0]) addImage(event.target.files[0]); event.target.value = ''; });
  $('#pageBreakBtn').addEventListener('mousedown', event => event.preventDefault()); $('#pageBreakBtn').addEventListener('click', () => insertHtml('<div class="manual-page-break" contenteditable="false"></div><p><br></p>'));
  $('#findBtn').addEventListener('click', openFind); $('#closeFindBtn').addEventListener('click', () => { $('#findBar').hidden = true; }); $('#findNextBtn').addEventListener('click', findNext); $('#replaceBtn').addEventListener('click', replaceCurrent); $('#replaceAllBtn').addEventListener('click', replaceAll); $('#findText').addEventListener('keydown', event => { if (event.key === 'Enter') findNext(); });
  $('#printBtn').addEventListener('click', printDialog); $('#layoutBtn').addEventListener('click', pageSettingsDialog); $('#zoomOut').addEventListener('click', () => setZoom(state.zoom - 10)); $('#zoomIn').addEventListener('click', () => setZoom(state.zoom + 10)); $('#zoomFit').addEventListener('click', fitZoom);
  $$('.ribbon-tab').forEach(button => button.addEventListener('click', () => { $$('.ribbon-tab').forEach(tab => tab.classList.remove('active')); button.classList.add('active'); if (button.textContent === 'Inserir') { $('#tableBtn').scrollIntoView({ inline: 'center', block: 'nearest' }); } else if (button.textContent === 'Layout') pageSettingsDialog(); else if (button.textContent === 'Revisão') openFind(); }));
  document.addEventListener('click', () => { $$('.doc-menu').forEach(menu => menu.hidden = true); if (!$('#floatingMenu').hidden) $('#floatingMenu').hidden = true; });
  window.addEventListener('resize', () => { if (!editorView.hidden && state.zoomMode === 'fit') fitZoom(); });
  if ('ResizeObserver' in window) new ResizeObserver(() => { if (!editorView.hidden && state.zoomMode === 'fit') fitZoom(); }).observe($('#paperStage'));
  window.addEventListener('beforeunload', event => { if (state.dirty) { event.preventDefault(); event.returnValue = ''; } });
  document.addEventListener('keydown', event => {
    if (event.ctrlKey || event.metaKey) {
      const key = event.key.toLowerCase();
      if (key === 's') { event.preventDefault(); saveCurrent(true); }
      else if (key === 'p') { event.preventDefault(); printDialog(); }
      else if (key === 'b' || key === 'i' || key === 'u') { if (!editorView.hidden) { event.preventDefault(); execute({ b: 'bold', i: 'italic', u: 'underline' }[key]); } }
      else if (key === 'f' && !editorView.hidden) { event.preventDefault(); openFind(); }
    }
    if (event.key === 'Escape') $('#floatingMenu').hidden = true;
  });
}
async function init() {
  loadSettings();
  bindEvents();
  state.dbPromise = openDatabase();
  try { state.db = await state.dbPromise; }
  catch (error) { console.error('IndexedDB indisponível; usando modo temporário:', error); toast('Armazenamento permanente indisponível. Os documentos só ficam nesta sessão.'); }
  finally { state.dbPromise = null; }
  try { await restoreFonts(); } catch (error) { console.warn('Não foi possível restaurar fontes:', error); }
  try { await renderRecent(); } catch (error) { console.error('Não foi possível carregar documentos recentes:', error); toast('Não foi possível carregar a biblioteca de documentos.'); }
  if (window.WordSpLashAndroid?.onReady) window.WordSpLashAndroid.onReady();
}
init();
