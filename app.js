/* ═══════════════════════════════════════
   LISTA DE CHAMADA — PWA
   Lê Cad_Participante do Excel enviado pelo usuário
   Gera aba Presença para download
═══════════════════════════════════════ */

// ── STATE ────────────────────────────────
let allParticipants = [];   // [{id, nome, funcao, instrumento, congregacao, setor}]
let selected = new Set();   // IDs selecionados na chamada
let presentes = [];         // [{id, nome, funcao, instrumento, congregacao, entrada}]
let currentTab = 'chamada';
let uploadedFileName = '';
let originalWorkbookData = null;
let presencaSheetName = '';
let workbookFileHandle = null;

// ── INIT ─────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
  showScreen('upload');
  setupUpload();
  setupSearch();
  setupFilters();
  registerSW();
});

function registerSW() {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('/sw.js').catch(() => {});
  }
}

// ── SCREENS ──────────────────────────────
function showScreen(name) {
  document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
  document.getElementById(`screen-${name}`).classList.add('active');
}

// ── UPLOAD / EXCEL PARSING ────────────────
function setupUpload() {
  const btn = document.getElementById('btnUpload');

  btn.addEventListener('click', openWorkbook);

  if (!window.showOpenFilePicker) {
    btn.disabled = true;
    showUploadCapability(
      'Este navegador não suporta abertura com permissão de escrita. Use Chrome ou Edge para editar o arquivo original.'
    );
  }
}

async function openWorkbook() {
  if (!window.showOpenFilePicker) {
    showToast('Este navegador não suporta abertura com permissão de escrita.');
    return;
  }

  try {
    const [handle] = await window.showOpenFilePicker({
      multiple: false,
      types: [{
        description: 'Planilhas do Excel',
        accept: {
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
          'application/vnd.ms-excel': ['.xls']
        }
      }]
    });

    if (!handle) return;
    const file = await handle.getFile();
    await handleFile(file, handle);
  } catch (err) {
    if (err && err.name === 'AbortError') return;
    console.error(err);
    showToast('Não foi possível abrir a planilha com permissão de escrita.');
  }
}

async function handleFile(file, fileHandle = null) {
  if (!file.name.match(/\.(xlsx|xls)$/i)) {
    showToast('❌ Envie um arquivo .xlsx ou .xls');
    return;
  }

  uploadedFileName = file.name;
  const progress = document.getElementById('uploadProgress');
  const btn = document.getElementById('btnUpload');
  btn.disabled = true;
  progress.textContent = 'Lendo arquivo...';
  progress.classList.add('visible');

  try {
    // Ensure XLSX is loaded
    if (typeof XLSX === 'undefined') {
      progress.textContent = 'Carregando biblioteca...';
      await loadXLSX();
    }

    const buffer = await file.arrayBuffer();
    progress.textContent = 'Processando participantes...';

    // Parse workbook
    const wb = XLSX.read(buffer, { type: 'array', cellFormula: true, cellNF: true, cellStyles: true });

    // Find Cad_Participante sheet
    const sheetName = wb.SheetNames.find(n =>
      n.toLowerCase().replace(/\s/g, '').includes('cad_participante') ||
      n.toLowerCase().replace(/\s/g, '').includes('cadparticipante') ||
      n.toLowerCase().includes('participante')
    );

    if (!sheetName) {
      throw new Error('Aba "Cad_Participante" não encontrada no Excel.');
    }

    const sheet = wb.Sheets[sheetName];
    const presencaName = wb.SheetNames.find(n => n.toLowerCase().includes('presen'));

    if (!presencaName) {
      throw new Error('Aba "Presença" não encontrada no Excel.');
    }

    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

    if (rows.length === 0) {
      throw new Error('Nenhum participante encontrado na aba Cad_Participante.');
    }

    // Map columns flexibly
    const firstRow = rows[0];
    const keys = Object.keys(firstRow);

    const findCol = (...candidates) =>
      keys.find(k => candidates.some(c => k.toLowerCase().replace(/[^a-z]/g,'').includes(c)));

    const colId     = findCol('idparticipante', 'id');
    const colNome   = findCol('nomecompleto', 'nome');
    const colFuncao = findCol('funcaominist', 'funcao', 'ministerio');
    const colInstr  = findCol('instrumento');
    const colCong   = findCol('comumcong', 'congregacao', 'comum');
    const colSetor  = findCol('setor');

    allParticipants = rows.map(r => ({
      id:          String(r[colId]   || '').trim(),
      nome:        String(r[colNome] || '').trim(),
      funcao:      String(r[colFuncao] || '').trim(),
      instrumento: String(r[colInstr] || '').trim(),
      congregacao: String(r[colCong]  || '').trim(),
      setor:       String(r[colSetor] || '').trim(),
    })).filter(p => p.nome && p.nome !== 'undefined');

    if (allParticipants.length === 0) {
      throw new Error('Nenhum nome válido encontrado. Verifique o arquivo.');
    }

    originalWorkbookData = buffer.slice(0);
    presencaSheetName = presencaName;
    workbookFileHandle = fileHandle;

    // Populate filters
    populateFilters();

    // Reset state
    selected.clear();
    presentes = [];
    renderChamada();
    renderPresenca();

    progress.classList.remove('visible');
    btn.disabled = false;

    showScreen('app');
    if (typeof updateArquivoTab === 'function') updateArquivoTab(file.name);
    showToast(`✅ ${allParticipants.length} participantes carregados`);

  } catch (err) {
    progress.classList.remove('visible');
    btn.disabled = false;
    showToast(`❌ ${err.message}`);
    console.error(err);
  }
}

function loadXLSX() {
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
    s.onload = resolve;
    s.onerror = () => reject(new Error('Falha ao carregar biblioteca XLSX. Verifique sua conexão.'));
    document.head.appendChild(s);
  });
}

// ── FILTERS ──────────────────────────────
function populateFilters() {
  const setores  = [...new Set(allParticipants.map(p => p.setor))].filter(Boolean).sort();
  const funcoes  = [...new Set(allParticipants.map(p => p.funcao))].filter(Boolean).sort();

  const selSetor = document.getElementById('filterSetor');
  const selFuncao = document.getElementById('filterFuncao');

  selSetor.innerHTML  = '<option value="">Todos os setores</option>';
  selFuncao.innerHTML = '<option value="">Todas as funções</option>';

  setores.forEach(s => {
    const o = new Option(s, s);
    selSetor.add(o);
  });
  funcoes.forEach(f => {
    const o = new Option(f, f);
    selFuncao.add(o);
  });
}

function setupFilters() {
  document.getElementById('filterSetor').addEventListener('change', renderChamada);
  document.getElementById('filterFuncao').addEventListener('change', renderChamada);
}

function setupSearch() {
  document.getElementById('searchInput').addEventListener('input', renderChamada);
}

function getFiltered() {
  const q      = document.getElementById('searchInput').value.toLowerCase().trim();
  const setor  = document.getElementById('filterSetor').value;
  const funcao = document.getElementById('filterFuncao').value;

  return allParticipants.filter(p => {
    if (setor  && p.setor  !== setor)  return false;
    if (funcao && p.funcao !== funcao) return false;
    if (q && !p.nome.toLowerCase().includes(q)) return false;
    return true;
  });
}

// ── CHAMADA TAB ───────────────────────────
function renderChamada() {
  const filtered = getFiltered();
  const listEl   = document.getElementById('chamadaList');
  const emptyEl  = document.getElementById('chamadaEmpty');
  const statsEl  = document.getElementById('statsText');

  const addedIds = new Set(presentes.map(p => p.id));
  const selCount = filtered.filter(p => selected.has(p.id)).length;

  statsEl.innerHTML = `<strong>${filtered.length}</strong> participantes &nbsp;·&nbsp; <strong>${selCount}</strong> selecionados`;

  const visible = filtered.slice(0, 300);

  if (visible.length === 0) {
    listEl.innerHTML = '';
    emptyEl.style.display = 'flex';
    updateAddBtn();
    return;
  }
  emptyEl.style.display = 'none';

  listEl.innerHTML = visible.map(p => {
    const isSel    = selected.has(p.id);
    const isAdded  = addedIds.has(p.id);
    let cls = 'p-card';
    if (isSel)   cls += ' selected';
    if (isAdded) cls += ' already-added';
    const checkContent = isAdded ? '✓' : (isSel ? '✓' : '');

    return `<div class="${cls}" data-id="${escHtml(p.id)}" onclick="toggleSelect('${escId(p.id)}')">
      <div class="check-box">${checkContent}</div>
      <div class="p-info">
        <div class="p-name">${escHtml(p.nome)}</div>
        <div class="p-tags">
          <span class="p-tag instrumento">${escHtml(p.instrumento)}</span>
          <span class="p-tag funcao">${escHtml(p.funcao)}</span>
        </div>
      </div>
    </div>`;
  }).join('');

  if (filtered.length > 300) {
    listEl.innerHTML += `<div style="text-align:center;padding:14px 0;color:var(--text-muted);font-size:12px">
      Exibindo 300 de ${filtered.length} — use os filtros para refinar
    </div>`;
  }

  listEl.innerHTML += '<div class="list-end-pad"></div>';
  updateAddBtn();
}

function toggleSelect(id) {
  if (presentes.some(p => p.id === id)) return; // já adicionado
  if (selected.has(id)) selected.delete(id);
  else selected.add(id);
  renderChamada();
}

function toggleSelectAll() {
  const filtered = getFiltered().slice(0, 300);
  const addedIds = new Set(presentes.map(p => p.id));
  const eligible = filtered.filter(p => !addedIds.has(p.id));
  const allSel   = eligible.every(p => selected.has(p.id));

  if (allSel) eligible.forEach(p => selected.delete(p.id));
  else        eligible.forEach(p => selected.add(p.id));

  renderChamada();
}

function updateAddBtn() {
  const btn = document.getElementById('btnAddPresenca');
  if (!btn) return;
  const n = selected.size;
  btn.disabled = n === 0;
  btn.textContent = n > 0 ? `Adicionar ${n} à presença` : 'Selecione participantes';
}

function addToPresenca() {
  let count = 0;
  selected.forEach(id => {
    if (!presentes.some(p => p.id === id)) {
      const p = allParticipants.find(x => x.id === id);
      if (p) {
        presentes.push({ ...p, entrada: new Date() });
        count++;
      }
    }
  });
  selected.clear();
  renderChamada();
  renderPresenca();
  updateHeaderBadge();
  if (count > 0) showToast(`✅ ${count} adicionado(s) à presença`);
}

// ── PRESENÇA TAB ──────────────────────────
function renderPresenca() {
  const listEl  = document.getElementById('presencaList');
  const emptyEl = document.getElementById('presencaEmpty');
  const numEl   = document.getElementById('presencaNum');

  numEl.textContent = presentes.length;
  updateHeaderBadge();

  if (presentes.length === 0) {
    listEl.innerHTML = '';
    emptyEl.style.display = 'flex';
    return;
  }
  emptyEl.style.display = 'none';

  listEl.innerHTML = presentes.map((p, i) => `
    <div class="presenca-item">
      <div class="presenca-num-badge">${i + 1}</div>
      <div class="presenca-item-info">
        <div class="presenca-item-name">${escHtml(p.nome)}</div>
        <div class="presenca-item-sub">${escHtml(p.instrumento)} · ${escHtml(p.congregacao)}</div>
      </div>
      <button class="btn-remove" onclick="removePresente(${i})" aria-label="Remover">×</button>
    </div>
  `).join('') + '<div class="list-end-pad"></div>';
}

function removePresente(i) {
  presentes.splice(i, 1);
  renderPresenca();
  renderChamada(); // update "already-added" state
}

function clearPresenca() {
  if (presentes.length === 0) return;
  if (!confirm(`Limpar todos os ${presentes.length} presentes?`)) return;
  presentes = [];
  selected.clear();
  renderPresenca();
  renderChamada();
  showToast('Lista limpa');
}

function updateHeaderBadge() {
  document.getElementById('headerBadge').textContent = `${presentes.length} presentes`;
}

// ── EXPORT EXCEL ──────────────────────────
async function exportExcel() {
  if (presentes.length === 0) {
    showToast('Nenhuma presença para exportar');
    return;
  }

  if (!originalWorkbookData || !presencaSheetName) {
    showToast('Nenhuma planilha base carregada');
    return;
  }

  showLoading('Gerando Excel...');

  try {
    if (typeof XLSX === 'undefined') await loadXLSX();

    const wb = XLSX.read(originalWorkbookData.slice(0), {
      type: 'array',
      cellFormula: true,
      cellNF: true,
      cellStyles: true
    });
    const wsPresenca = wb.Sheets[presencaSheetName];

    if (!wsPresenca) {
      throw new Error('Aba de presença não encontrada na planilha base.');
    }

    writePresencaSheet(wsPresenca, presentes);

    const bookType = getBookType(uploadedFileName);
    const output = XLSX.write(wb, {
      type: 'array',
      bookType,
      cellStyles: true
    });

    if (workbookFileHandle) {
      await writeWorkbookToOriginalFile(output);
      originalWorkbookData = output.slice(0);
    } else {
      const date = new Date();
      const d = String(date.getDate()).padStart(2,'0');
      const m = String(date.getMonth()+1).padStart(2,'0');
      const y = date.getFullYear();
      const baseName = uploadedFileName.replace(/\.(xlsx|xls)$/i, '');
      XLSX.writeFile(wb, `${baseName}_preenchida_${d}-${m}-${y}.${bookType}`);
    }

    hideLoading();
    showToast(workbookFileHandle
      ? 'Arquivo original atualizado com sucesso!'
      : 'Excel exportado em novo arquivo. Abra pelo botão para permitir sobrescrever o original.');

  } catch (err) {
    hideLoading();
    showToast(`❌ Erro ao exportar: ${err.message}`);
  }
}

// ── TABS ─────────────────────────────────
function switchTab(tab) {
  currentTab = tab;
  document.querySelectorAll('.tab-content').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById(`tab-${tab}`).classList.add('active');
  document.getElementById(`btn-tab-${tab}`).classList.add('active');
}

// ── LOADING ───────────────────────────────
function showLoading(msg = 'Aguarde...') {
  document.getElementById('loadingText').textContent = msg;
  document.getElementById('loadingOverlay').classList.add('visible');
}
function hideLoading() {
  document.getElementById('loadingOverlay').classList.remove('visible');
}

// ── TOAST ─────────────────────────────────
let toastTimer;
function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), 2800);
}

// ── HELPERS ──────────────────────────────
function escHtml(str) {
  return String(str)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;');
}
function escId(str) {
  // Safe for inline onclick attribute
  return String(str).replace(/'/g,"\\'").replace(/"/g,'\\"');
}

function writePresencaSheet(sheet, lista) {
  const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1:E2');
  const lastRow = Math.max(range.e.r + 1, lista.length + 1, 2);

  for (let row = 2; row <= lastRow; row++) {
    setSheetText(sheet, `A${row}`, '');
  }

  lista.forEach((p, index) => {
    const row = index + 2;
    setSheetText(sheet, `A${row}`, p.nome || '');
  });

  sheet['!ref'] = XLSX.utils.encode_range({
    s: { c: range.s.c, r: range.s.r },
    e: { c: Math.max(range.e.c, 4), r: Math.max(range.e.r, lista.length + 1) }
  });
}

function setSheetText(sheet, address, value) {
  const existing = sheet[address] || {};
  const nextCell = {
    ...existing,
    t: 's',
    v: value == null ? '' : String(value)
  };

  delete nextCell.w;
  sheet[address] = nextCell;
}

function getBookType(fileName) {
  const match = String(fileName || '').toLowerCase().match(/\.([a-z0-9]+)$/);
  return match && match[1] === 'xls' ? 'xls' : 'xlsx';
}

function showUploadCapability(message) {
  const hint = document.getElementById('uploadCapabilityHint');
  if (!hint) return;
  hint.textContent = message;
  hint.style.display = 'block';
}

async function writeWorkbookToOriginalFile(data) {
  const permission = await workbookFileHandle.queryPermission({ mode: 'readwrite' });
  if (permission !== 'granted') {
    const requested = await workbookFileHandle.requestPermission({ mode: 'readwrite' });
    if (requested !== 'granted') {
      throw new Error('Permissão de escrita negada para o arquivo original.');
    }
  }

  const writable = await workbookFileHandle.createWritable();
  await writable.write(data);
  await writable.close();
}
