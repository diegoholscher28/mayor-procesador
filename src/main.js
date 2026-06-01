import * as XLSX from 'xlsx';

const SHEET_MAP = {
  'Santa Amelia Chile':    { agricola: 'Santa Amelia', moneda: 'CLP' },
  'Santa Amelia BCI':      { agricola: 'Santa Amelia', moneda: 'CLP' },
  'Santa Amelia Cta.2':    { agricola: 'Santa Amelia', moneda: 'CLP' },
  'Santa Amelia Chile USD':{ agricola: 'Santa Amelia', moneda: 'USD' },
  'Santa Amelia BCI USD':  { agricola: 'Santa Amelia', moneda: 'USD' },
  'El Ciruelo Chile':      { agricola: 'El Ciruelo',   moneda: 'CLP' },
  'El Ciruelo BCI':        { agricola: 'El Ciruelo',   moneda: 'CLP' },
  'El Ciruelo Chile USD':  { agricola: 'El Ciruelo',   moneda: 'USD' },
  'El Ciruelo BCI USD':    { agricola: 'El Ciruelo',   moneda: 'USD' },
  'Los Peumos Chile':      { agricola: 'Los Peumos',   moneda: 'CLP' },
  'Los Peumos BCI':        { agricola: 'Los Peumos',   moneda: 'CLP' },
  'Los Peumos BCI USD':    { agricola: 'Los Peumos',   moneda: 'USD' },
  'Vamjer Chile':          { agricola: 'Vamjer',       moneda: 'CLP' },
  'Vamjer BCI':            { agricola: 'Vamjer',       moneda: 'CLP' },
  'Vamjer BCI USD':        { agricola: 'Vamjer',       moneda: 'USD' },
};

const AGRICOLA_ORDER = ['Santa Amelia', 'El Ciruelo', 'Los Peumos', 'Vamjer'];

const GRUPOS = [
  { key: 'ingresos',    label: 'Ingresos',     tipo: 'ing', desglose: true,  match: c => c.startsWith('01-') },
  { key: 'sueldos',     label: 'Sueldos',      tipo: 'eg',  desglose: false, match: c => ['02-01-01','02-01-02','02-01-07'].includes(c) },
  { key: 'previred',    label: 'Previred',     tipo: 'eg',  desglose: false, match: c => c === '02-01-03' },
  { key: 'impuestos',   label: 'Impuestos',    tipo: 'eg',  desglose: false, match: c => c === '02-01-06' },
  { key: 'proveedores', label: 'Proveedores',  tipo: 'eg',  desglose: false, match: c => c === '02-02-99' },
  { key: 'inversiones', label: 'Inversiones',  tipo: 'eg',  desglose: false, match: c => c === '02-02-89' },
  { key: 'otros_eg',    label: 'Otros Egresos',tipo: 'eg',  desglose: true,  match: c => c.startsWith('02-') },
  { key: 'traspasos',   label: 'Traspasos',    tipo: 'tr',  desglose: true,  match: c => c.startsWith('03-') },
];

// ── Parse sheet — keeps fecha + descripcion for drill-down ──────────────────
function parseSheet(ws, sheetName) {
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  const txs = [];

  let dataStart = -1;
  for (let i = 0; i < rows.length; i++) {
    if (rows[i]?.some(c => typeof c === 'string' && c.includes('PRESUP'))) {
      dataStart = i + 1;
      break;
    }
  }
  if (dataStart === -1) return txs;

  for (let i = dataStart; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const cuenta = row[0];
    const fecha   = row[1];
    const presup  = row[5];
    const debe    = row[8];
    const haber   = row[9];
    const desc    = row[11];
    const nombre  = row[12];

    if (!presup || typeof presup !== 'string') continue;
    if (typeof cuenta === 'string' && cuenta.includes('SALDO')) continue;

    const code = presup.trim().match(/^(\d{2}-\d{2}-\d{2})/)?.[1];
    if (!code) continue;

    const d = parseFloat(debe) || 0;
    const h = parseFloat(haber) || 0;
    if (d === 0 && h === 0) continue;

    // Parse fecha: Excel serial or string like "20/03/2026"
    let fechaStr = '';
    if (fecha) {
      if (typeof fecha === 'number') {
        const d = XLSX.SSF.parse_date_code(fecha);
        fechaStr = `${String(d.d).padStart(2,'0')}/${String(d.m).padStart(2,'0')}/${d.y}`;
      } else {
        fechaStr = String(fecha);
      }
    }

    txs.push({
      codigo: code,
      debe: d,
      haber: h,
      nombrePresup: String(nombre || ''),
      descripcion: String(desc || ''),
      fecha: fechaStr,
      hoja: sheetName,
    });
  }
  return txs;
}

// ── Categorize — stores individual txs per entry for drill-down ─────────────
function categorizar(txs) {
  const data = {};
  for (const g of GRUPOS) data[g.key] = {};

  const nameMap = {};
  for (const tx of txs) {
    if (tx.nombrePresup && tx.nombrePresup !== 'undefined' && !nameMap[tx.codigo]) {
      nameMap[tx.codigo] = tx.nombrePresup;
    }
  }

  for (const tx of txs) {
    for (const g of GRUPOS) {
      if (g.match(tx.codigo)) {
        const key = g.desglose ? tx.codigo : g.key;
        if (!data[g.key][key]) {
          data[g.key][key] = { nombre: nameMap[tx.codigo] || tx.codigo, debe: 0, haber: 0, txs: [] };
        }
        data[g.key][key].debe  += tx.debe;
        data[g.key][key].haber += tx.haber;
        data[g.key][key].txs.push(tx);
        break;
      }
    }
  }
  return data;
}

// ── Number formatter ─────────────────────────────────────────────────────────
function fmt(n, moneda = 'CLP') {
  if (n === 0) return '—';
  const abs = Math.abs(n);
  const s = moneda === 'CLP'
    ? '$' + Math.round(abs).toLocaleString('es-CL')
    : 'US$' + abs.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
  return (n < 0 ? '-' : '') + s;
}

// ── Modal to show drill-down transactions ────────────────────────────────────
function showModal(title, txs, moneda) {
  document.getElementById('modal-overlay')?.remove();

  const overlay = document.createElement('div');
  overlay.id = 'modal-overlay';
  overlay.style.cssText = `position:fixed;inset:0;background:rgba(67,17,83,0.45);z-index:1000;display:flex;align-items:center;justify-content:center;padding:20px;`;

  const sorted = [...txs].sort((a, b) => a.fecha.localeCompare(b.fecha));

  const rows = sorted.map(tx => {
    const amt = tx.debe - tx.haber;
    const cls = amt >= 0 ? 'color:#2d8a00' : 'color:#cc2020';
    return `
      <tr>
        <td style="padding:7px 14px;border-bottom:1px solid #f0e8f8;font-size:12px;color:#7a5a8e;white-space:nowrap;">${tx.fecha}</td>
        <td style="padding:7px 14px;border-bottom:1px solid #f0e8f8;font-size:12px;color:#2d1045;max-width:280px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${tx.descripcion}</td>
        <td style="padding:7px 14px;border-bottom:1px solid #f0e8f8;font-size:12px;color:#9b7bb0;white-space:nowrap;">${tx.hoja}</td>
        <td style="padding:7px 14px;border-bottom:1px solid #f0e8f8;font-size:12px;font-weight:600;text-align:right;white-space:nowrap;${cls}">${fmt(amt, moneda)}</td>
      </tr>`;
  }).join('');

  overlay.innerHTML = `
    <div style="background:#fff;border-radius:16px;max-width:700px;width:100%;max-height:80vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(67,17,83,0.25);">
      <div style="padding:18px 24px;background:linear-gradient(135deg,#431153,#8707B2);border-radius:16px 16px 0 0;display:flex;align-items:center;justify-content:space-between;">
        <div>
          <div style="font-size:11px;font-weight:700;letter-spacing:0.2em;color:rgba(255,255,255,0.6);text-transform:uppercase;margin-bottom:3px;">Detalle</div>
          <div style="font-size:16px;font-weight:800;color:#fff;">${title}</div>
        </div>
        <button id="modal-close" style="background:rgba(255,255,255,0.15);border:none;color:#fff;width:32px;height:32px;border-radius:50%;cursor:pointer;font-size:18px;display:flex;align-items:center;justify-content:center;">×</button>
      </div>
      <div style="overflow-y:auto;flex:1;">
        <table style="width:100%;border-collapse:collapse;">
          <thead>
            <tr style="background:#f7f0fc;">
              <th style="padding:8px 14px;text-align:left;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Fecha</th>
              <th style="padding:8px 14px;text-align:left;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Descripción</th>
              <th style="padding:8px 14px;text-align:left;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Cuenta</th>
              <th style="padding:8px 14px;text-align:right;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Monto</th>
            </tr>
          </thead>
          <tbody>${rows}</tbody>
        </table>
      </div>
      <div style="padding:12px 24px;background:#f7f0fc;border-top:1px solid #e8d5f5;border-radius:0 0 16px 16px;display:flex;justify-content:space-between;align-items:center;">
        <span style="font-size:12px;color:#9b7bb0;">${txs.length} transacciones</span>
      </div>
    </div>
  `;

  overlay.addEventListener('click', e => { if (e.target === overlay) overlay.remove(); });
  overlay.querySelector('#modal-close').addEventListener('click', () => overlay.remove());
  document.body.appendChild(overlay);
}

// net amount for any entry: DEBE - HABER universally
function netAmt(v) { return v.debe - v.haber; }
function amtCls(n) { return n >= 0 ? 'amount-ing' : 'amount-neg'; }

// ── Render one agricola card ─────────────────────────────────────────────────
function renderCard(agricola, moneda, data) {
  const el = document.createElement('div');
  el.className = 'agricola-card';
  el.innerHTML = `
    <div class="agricola-card-header">
      <span class="agricola-name">${agricola}</span>
      <span class="agricola-badge ${moneda === 'CLP' ? 'badge-clp' : 'badge-usd'}">${moneda}</span>
    </div>
    <div class="agricola-card-body"></div>
  `;

  const body = el.querySelector('.agricola-card-body');
  let totalIngresos = 0, totalEgresos = 0, totalTraspasos = 0;

  for (const g of GRUPOS) {
    const entries = Object.entries(data[g.key]);
    if (entries.length === 0) continue;
    if (entries.every(([, v]) => netAmt(v) === 0)) continue;

    const lbl = document.createElement('div');
    lbl.className = 'section-label';
    lbl.textContent = g.label;
    body.appendChild(lbl);

    let groupTotal = 0;

    if (g.desglose) {
      for (const [, v] of entries) {
        const amt = netAmt(v);
        if (amt === 0) continue;
        groupTotal += amt;

        const row = document.createElement('div');
        row.className = 'row row-clickable';
        row.innerHTML = `<span class="row-name sub">${v.nombre}</span><span class="row-amount ${amtCls(amt)}">${fmt(amt, moneda)}</span><span class="row-drill">▸</span>`;
        row.addEventListener('click', () => showModal(`${v.nombre} · ${agricola}`, v.txs, moneda));
        body.appendChild(row);
      }

      if (entries.filter(([, v]) => netAmt(v) !== 0).length > 1) {
        const tot = document.createElement('div');
        tot.className = 'row row-total';
        tot.innerHTML = `<span class="row-name">Total ${g.label}</span><span class="row-amount ${amtCls(groupTotal)}">${fmt(groupTotal, moneda)}</span>`;
        body.appendChild(tot);
      }
    } else {
      const allTxs = entries.flatMap(([, v]) => v.txs);
      groupTotal = entries.reduce((s, [, v]) => s + netAmt(v), 0);
      const row = document.createElement('div');
      row.className = 'row row-clickable';
      row.innerHTML = `<span class="row-name">${g.label}</span><span class="row-amount ${amtCls(groupTotal)}">${fmt(groupTotal, moneda)}</span><span class="row-drill">▸</span>`;
      row.addEventListener('click', () => showModal(`${g.label} · ${agricola}`, allTxs, moneda));
      body.appendChild(row);
    }

    if (g.tipo === 'ing') totalIngresos += groupTotal;
    else if (g.tipo === 'eg') totalEgresos += groupTotal;
    else totalTraspasos += groupTotal;
  }

  // totalEgresos is negative (DEBE - HABER on 02- codes), so neto adds them directly
  const neto = totalIngresos + totalEgresos + totalTraspasos;
  const netRow = document.createElement('div');
  netRow.className = 'row row-net';
  const netCls = neto >= 0 ? 'amount-pos' : 'amount-neg';
  netRow.innerHTML = `<span class="row-name">Flujo Neto</span><span class="row-amount ${netCls}">${fmt(neto, moneda)}</span>`;
  body.appendChild(netRow);

  return el;
}

// ── Process file ─────────────────────────────────────────────────────────────
function processFile(file) {
  document.getElementById('app').innerHTML = `
    <div class="header"><span class="header-logo">Ayuda para Juanito</span></div>
    <div class="main"><div class="loading"><div class="spinner"></div>Procesando ${file.name}...</div></div>
  `;

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array' });
      const acum = {};
      for (const sheetName of wb.SheetNames) {
        const mapping = SHEET_MAP[sheetName];
        if (!mapping) continue;
        const key = `${mapping.agricola}_${mapping.moneda}`;
        if (!acum[key]) acum[key] = { agricola: mapping.agricola, moneda: mapping.moneda, txs: [] };
        acum[key].txs.push(...parseSheet(wb.Sheets[sheetName], sheetName));
      }
      renderResults(acum, file.name);
    } catch (err) {
      document.querySelector('.main').innerHTML = `<p style="color:#cc2020;padding:40px;">Error: ${err.message}</p>`;
    }
  };
  reader.readAsArrayBuffer(file);
}

// ── Render results ────────────────────────────────────────────────────────────
function renderResults(acum, fileName) {
  document.getElementById('app').innerHTML = `
    <div class="header"><span class="header-logo">Ayuda para Juanito</span></div>
    <div class="main">
      <div class="results-header">
        <div class="results-title">${fileName}</div>
        <button class="btn-reset" id="btnReset">↩ Cargar otro archivo</button>
      </div>
      <div class="agricola-grid" id="grid"></div>
    </div>
  `;
  document.getElementById('btnReset').addEventListener('click', renderUpload);

  const grid = document.getElementById('grid');
  Object.values(acum)
    .sort((a, b) => {
      const d = AGRICOLA_ORDER.indexOf(a.agricola) - AGRICOLA_ORDER.indexOf(b.agricola);
      return d !== 0 ? d : (a.moneda === 'CLP' ? -1 : 1);
    })
    .filter(({ txs }) => txs.length > 0)
    .forEach(({ agricola, moneda, txs }) => grid.appendChild(renderCard(agricola, moneda, categorizar(txs))));
}

// ── Upload screen ─────────────────────────────────────────────────────────────
function renderUpload() {
  document.getElementById('app').innerHTML = `
    <div class="header"><span class="header-logo">Ayuda para Juanito</span></div>
    <div class="main">
      <div class="empty-upload">
        <h2>Resumen por Agrícola</h2>
        <p>Sube el mayor Excel y obtén el desglose de Ingresos, Sueldos, Previred, Proveedores, Inversiones, Impuestos y Traspasos por empresa.</p>
        <div class="upload-zone" id="uploadZone">
          <input type="file" id="fileInput" accept=".xlsx,.xlsm,.xls" />
          <div class="upload-icon">📂</div>
          <div class="upload-title">Arrastra el archivo aquí</div>
          <div class="upload-sub">o haz clic para seleccionar</div>
          <div class="upload-hint">.XLSX · .XLSM · .XLS</div>
        </div>
      </div>
    </div>
  `;

  const zone = document.getElementById('uploadZone');
  const input = document.getElementById('fileInput');
  zone.addEventListener('click', () => input.click());
  input.addEventListener('change', e => { if (e.target.files[0]) processFile(e.target.files[0]); });
  zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
  zone.addEventListener('drop', e => {
    e.preventDefault();
    zone.classList.remove('drag-over');
    if (e.dataTransfer.files[0]) processFile(e.dataTransfer.files[0]);
  });
}

renderUpload();
