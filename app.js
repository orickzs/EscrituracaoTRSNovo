/* =========================================================
   CTe XML → Excel Converter  |  client-side, no server
   ========================================================= */

const MAX_XML  = 100;
const MAX_XLSX = 5;

const CNPJ_TO_SIGLA = {
  '02916265028170': 'TIJ',
  '02916265009116': 'TRP',
  '02916265026800': 'TMN',
  '02916265020357': 'TVG',
  '02916265037080': 'TCG',
  '02916265027955': 'TGY',
};

/* ---------- state ---------- */
const xmlFiles  = [];
const xlsxFiles = [];

/* ---------- DOM refs ---------- */
const dropXml    = document.getElementById('dropXml');
const dropXlsx   = document.getElementById('dropXlsx');
const inputXml   = document.getElementById('inputXml');
const inputXlsx  = document.getElementById('inputXlsx');
const listXml    = document.getElementById('listXml');
const listXlsx   = document.getElementById('listXlsx');
const badgeXml   = document.getElementById('badgeXml');
const badgeXlsx  = document.getElementById('badgeXlsx');
const btnProcess = document.getElementById('btnProcess');
const statusEl   = document.getElementById('status');
const progressWrap = document.getElementById('progressWrap');
const progressBar  = document.getElementById('progressBar');

/* =========================================================
   Drag & Drop wiring
   ========================================================= */
function wireDrop(zone, input, collection, max, renderFn) {
  // Prevent file-input from capturing all clicks so drag-over still works
  input.addEventListener('click', e => e.stopPropagation());
  zone.addEventListener('click', () => input.click());

  ['dragenter', 'dragover'].forEach(ev => {
    zone.addEventListener(ev, e => { e.preventDefault(); e.stopPropagation(); zone.classList.add('over'); });
  });
  ['dragleave', 'drop'].forEach(ev => {
    zone.addEventListener(ev, e => { e.preventDefault(); e.stopPropagation(); zone.classList.remove('over'); });
  });
  zone.addEventListener('drop', e => addFiles(e.dataTransfer.files, collection, max, renderFn));
  input.addEventListener('change', () => { addFiles(input.files, collection, max, renderFn); input.value = ''; });
}

function addFiles(fileList, collection, max, renderFn) {
  for (const f of fileList) {
    if (collection.length >= max) { log(`Limite de ${max} arquivos atingido.`, 'err'); break; }
    if (collection.some(x => x.name === f.name && x.size === f.size)) continue;
    collection.push(f);
  }
  renderFn();
  updateButton();
}

function removeFile(collection, index, renderFn) {
  collection.splice(index, 1);
  renderFn();
  updateButton();
}

function renderList(collection, container, badge, renderFn) {
  badge.textContent = collection.length;
  container.innerHTML = '';
  collection.forEach((f, i) => {
    const tag = document.createElement('div');
    tag.className = 'file-tag';
    const span = document.createElement('span');
    span.title = f.name;
    span.textContent = f.name;
    const btn = document.createElement('button');
    btn.textContent = '✕';
    btn.title = 'Remover';
    btn.addEventListener('click', e => { e.stopPropagation(); removeFile(collection, i, renderFn); });
    tag.appendChild(span);
    tag.appendChild(btn);
    container.appendChild(tag);
  });
}

const renderXml  = () => renderList(xmlFiles,  listXml,  badgeXml,  renderXml);
const renderXlsx = () => renderList(xlsxFiles, listXlsx, badgeXlsx, renderXlsx);

wireDrop(dropXml,  inputXml,  xmlFiles,  MAX_XML,  renderXml);
wireDrop(dropXlsx, inputXlsx, xlsxFiles, MAX_XLSX, renderXlsx);

function updateButton() {
  btnProcess.disabled = xmlFiles.length === 0 || xlsxFiles.length === 0;
}

/* =========================================================
   Status / progress helpers
   ========================================================= */
function log(msg, cls = '') {
  const line = document.createElement('div');
  if (cls) line.className = cls;
  line.textContent = msg;
  statusEl.appendChild(line);
  statusEl.classList.add('show');
  statusEl.scrollTop = statusEl.scrollHeight;
}

function clearLog() {
  statusEl.innerHTML = '';
  statusEl.classList.remove('show');
}

function setProgress(pct) {
  progressWrap.classList.add('show');
  progressBar.style.width = pct + '%';
}

function hideProgress() {
  progressWrap.classList.remove('show');
  progressBar.style.width = '0%';
}

/* =========================================================
   XML helpers
   ========================================================= */
function parseXml(text) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(text, 'application/xml');
  const parseError = doc.querySelector('parsererror');
  if (parseError) throw new Error('XML inválido: ' + parseError.textContent.slice(0, 120));
  return doc;
}

function getText(doc, ...selectors) {
  for (const sel of selectors) {
    const el = doc.querySelector(sel);
    if (el && el.textContent.trim()) return el.textContent.trim();
  }
  return '';
}

function formatDate(dhEmi) {
  // Accepts YYYY-MM-DDTHH:MM:SS[-03:00] or YYYY-MM-DD
  const m = dhEmi.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return dhEmi;
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function formatCurrency(val) {
  return val.replace('.', ',');
}

function formatCNPJ(cnpj) {
  const d = cnpj.replace(/\D/g, '').padStart(14, '0');
  return `${d.slice(0,2)}.${d.slice(2,5)}.${d.slice(5,8)}/${d.slice(8,12)}-${d.slice(12,14)}`;
}

function siglaFromCNPJ(raw) {
  const cnpj = raw.replace(/\D/g, '');
  return CNPJ_TO_SIGLA[cnpj] || 'Não JBS';
}

function extractNumCTeJBS(chave) {
  // Positions 26–34 (1-indexed) → JS slice(25, 34)
  const sub = chave.slice(25, 34);
  const num = parseInt(sub, 10);
  return isNaN(num) ? sub : num;
}

/* =========================================================
   Read a single XML file → row object
   ========================================================= */
function readXmlFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const doc = parseXml(e.target.result);

        const dhEmi    = getText(doc, 'dhEmi', 'dEmi');
        const vTPrest  = getText(doc, 'vTPrest');
        const vRec     = getText(doc, 'vRec');
        const chCTe    = getText(doc, 'protCTe chCTe', 'infProt chCTe', 'chCTe');
        const chNFe    = getText(doc, 'infDoc infNFe chave', 'infNFe chave');
        const chCTeJBS = getText(doc, 'idDocAnt chCTe');
        const cnpjRaw  = getText(doc, 'emiDocAnt CNPJ');

        const numCTeJBS = chCTeJBS ? extractNumCTeJBS(chCTeJBS) : '';
        const cnpjFmt   = cnpjRaw  ? formatCNPJ(cnpjRaw) : '';
        const sigla     = cnpjRaw  ? siglaFromCNPJ(cnpjRaw) : '';

        resolve({
          siglaJBS:    sigla,                          // Col A
          instrucao:   '',                             // Col B – filled by VLOOKUP
          dataEmissao: dhEmi  ? formatDate(dhEmi) : '',// Col C
          chaveCTe:    chCTe,                          // Col D – text
          vTPrest:     vTPrest ? formatCurrency(vTPrest) : '', // Col E
          vRec:        vRec    ? formatCurrency(vRec)    : '', // Col F
          chaveNFe:    chNFe,                          // Col G – text
          chaveJBS:    chCTeJBS,                       // Col H – text
          numJBS:      numCTeJBS,                      // Col I – number
          cnpjJBS:     cnpjFmt,                        // Col J
        });
      } catch (err) {
        reject(new Error(`${file.name}: ${err.message}`));
      }
    };
    reader.onerror = () => reject(new Error(`Falha ao ler ${file.name}`));
    reader.readAsText(file, 'UTF-8');
  });
}

/* =========================================================
   Read auxiliary .xlsx files → lookup map  { colD → colK }
   ========================================================= */
function readXlsxFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb   = XLSX.read(data, { type: 'array' });
        const ws   = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

        const map = new Map();
        for (let i = 1; i < rows.length; i++) { // skip header row
          const row = rows[i];
          const keyRaw = row[3]; // Column D (0-indexed = 3)
          const val    = row[10]; // Column K (0-indexed = 10)
          if (keyRaw === '' || keyRaw === undefined || keyRaw === null) continue;
          // Normalise key: trim, convert to number if numeric
          const key = normaliseKey(keyRaw);
          if (!map.has(key)) map.set(key, val ?? '');
        }
        resolve(map);
      } catch (err) {
        reject(new Error(`${file.name}: ${err.message}`));
      }
    };
    reader.onerror = () => reject(new Error(`Falha ao ler ${file.name}`));
    reader.readAsArrayBuffer(file);
  });
}

function normaliseKey(v) {
  if (typeof v === 'number') return v;
  const s = String(v).trim();
  const n = Number(s);
  return isNaN(n) ? s : n;
}

/* =========================================================
   Build and download the output .xlsx
   ========================================================= */
function buildXlsx(rows) {
  const headers = [
    'Sigla JBS', 'Instrução', 'Data Emissão', 'Chave CTe',
    'Valor Total CTe', 'Valor a Receber', 'Chave NFe',
    'Chave CTe JBS', 'Numero CTe JBS', 'CNPJ Emitente JBS',
  ];

  const aoaData = [headers];
  for (const r of rows) {
    aoaData.push([
      r.siglaJBS,
      r.instrucao,
      r.dataEmissao,
      r.chaveCTe,
      r.vTPrest,
      r.vRec,
      r.chaveNFe,
      r.chaveJBS,
      r.numJBS,
      r.cnpjJBS,
    ]);
  }

  const ws = XLSX.utils.aoa_to_sheet(aoaData);

  /* Force text format on columns D (3), G (6), H (7) to prevent scientific notation */
  const textCols = [3, 6, 7]; // 0-indexed: D=Chave CTe, G=Chave NFe, H=Chave CTe JBS
  for (let ri = 1; ri < aoaData.length; ri++) {
    for (const ci of textCols) {
      const addr = XLSX.utils.encode_cell({ r: ri, c: ci });
      if (!ws[addr]) continue;
      ws[addr].t = 's'; // force string type
      ws[addr].z = '@'; // text format
    }
    // Col I (index 8) – number format (Numero CTe JBS)
    const iAddr = XLSX.utils.encode_cell({ r: ri, c: 8 });
    if (ws[iAddr]) {
      ws[iAddr].t = 'n';
      ws[iAddr].z = '0';
    }
  }

  /* Column widths */
  ws['!cols'] = [
    { wch: 12 }, // A – Sigla JBS
    { wch: 20 }, // B – Instrução
    { wch: 14 }, // C – Data Emissão
    { wch: 46 }, // D – Chave CTe
    { wch: 16 }, // E – Valor Total CTe
    { wch: 16 }, // F – Valor a Receber
    { wch: 46 }, // G – Chave NFe
    { wch: 46 }, // H – Chave CTe JBS
    { wch: 16 }, // I – Numero CTe JBS
    { wch: 22 }, // J – CNPJ Emitente JBS
  ];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'CTe Consolidado');

  const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob  = new Blob([wbout], { type: 'application/octet-stream' });
  const url   = URL.createObjectURL(blob);
  const a     = document.createElement('a');
  a.href      = url;
  a.download  = `CTe_Consolidado_${timestamp()}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function timestamp() {
  const d = new Date();
  const pad = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}${pad(d.getMonth()+1)}${pad(d.getDate())}_${pad(d.getHours())}${pad(d.getMinutes())}`;
}

/* =========================================================
   Main processing pipeline
   ========================================================= */
btnProcess.addEventListener('click', async () => {
  clearLog();
  btnProcess.disabled = true;
  setProgress(0);

  try {
    /* ---- Step 1: read XMLs ---- */
    log(`Lendo ${xmlFiles.length} arquivo(s) XML...`, 'info');
    const rows = [];
    let errors = 0;

    for (let i = 0; i < xmlFiles.length; i++) {
      try {
        const row = await readXmlFile(xmlFiles[i]);
        rows.push(row);
      } catch (err) {
        log(`  ✗ ${err.message}`, 'err');
        errors++;
      }
      setProgress(Math.round(((i + 1) / xmlFiles.length) * 40));
    }
    log(`  ✓ ${rows.length} CTe(s) extraídos${errors ? ` · ${errors} erro(s)` : ''}.`, errors ? 'err' : 'ok');

    /* ---- Step 2: read XLSX aux files ---- */
    log(`Lendo ${xlsxFiles.length} planilha(s) auxiliar(es)...`, 'info');
    const lookupMaps = [];

    for (let i = 0; i < xlsxFiles.length; i++) {
      try {
        const map = await readXlsxFile(xlsxFiles[i]);
        lookupMaps.push(map);
        log(`  ✓ ${xlsxFiles[i].name}: ${map.size} linhas indexadas.`, 'ok');
      } catch (err) {
        log(`  ✗ ${err.message}`, 'err');
      }
      setProgress(40 + Math.round(((i + 1) / xlsxFiles.length) * 30));
    }

    /* ---- Step 3: VLOOKUP (Col H → Col D aux → Col K aux → Col A base) ---- */
    log('Realizando cruzamento (VLOOKUP)...', 'info');
    let matched = 0;

    for (const row of rows) {
      const key = normaliseKey(row.numJBS);
      for (const map of lookupMaps) {
        if (map.has(key)) {
          row.instrucao = map.get(key);
          matched++;
          break;
        }
      }
    }
    setProgress(80);
    log(`  ✓ ${matched} de ${rows.length} linhas preenchidas na Coluna B (Instrução).`, 'ok');

    /* ---- Step 4: generate XLSX ---- */
    log('Gerando arquivo Excel...', 'info');
    buildXlsx(rows);
    setProgress(100);
    log(`Arquivo gerado com ${rows.length} linha(s). Download iniciado!`, 'ok');
  } catch (err) {
    log(`Erro inesperado: ${err.message}`, 'err');
  } finally {
    btnProcess.disabled = false;
    setTimeout(hideProgress, 1200);
  }
});
