import * as XLSX from 'xlsx';
import XLSXStyle from 'xlsx-js-style';

// ── Config ───────────────────────────────────────────────────────────────────
const STORAGE_KEY = 'mayor_meses';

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
  { key: 'ingresos',    label: 'Ingresos',      tipo: 'ing', desglose: true,  match: c => c.startsWith('01-') },
  { key: 'sueldos',     label: 'Sueldos',        tipo: 'eg',  desglose: false, match: c => ['02-01-01','02-01-02','02-01-07'].includes(c) },
  { key: 'previred',    label: 'Previred',        tipo: 'eg',  desglose: false, match: c => c === '02-01-03' },
  { key: 'impuestos',   label: 'Impuestos',       tipo: 'eg',  desglose: false, match: c => c === '02-01-06' },
  { key: 'proveedores', label: 'Proveedores',     tipo: 'eg',  desglose: false, match: c => c === '02-02-99' },
  { key: 'inversiones', label: 'Inversiones',     tipo: 'eg',  desglose: false, match: c => c === '02-02-89' },
  { key: 'otros_eg',    label: 'Otros Egresos',   tipo: 'eg',  desglose: true,  match: c => c.startsWith('02-') },
  { key: 'traspasos',   label: 'Traspasos',       tipo: 'tr',  desglose: true,  match: c => c.startsWith('03-') },
];

// ── Storage ──────────────────────────────────────────────────────────────────
function getMeses() { return JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]'); }
function saveMes(label, fileName, acum) {
  const meses = getMeses();
  const id = Date.now().toString();
  meses.unshift({ id, label, fileName, savedAt: new Date().toISOString(), acum });
  localStorage.setItem(STORAGE_KEY, JSON.stringify(meses));
  return id;
}
function deleteMes(id) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(getMeses().filter(m => m.id !== id)));
}

// ── Excel parsing ─────────────────────────────────────────────────────────────
function parseSheet(ws, sheetName) {
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  const txs = [];
  let dataStart = -1;
  for (let i = 0; i < rows.length; i++) {
    if (rows[i]?.some(c => typeof c === 'string' && c.includes('PRESUP'))) { dataStart = i + 1; break; }
  }
  if (dataStart === -1) return txs;

  for (let i = dataStart; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const cuenta = row[0], fecha = row[1], presup = row[5], debe = row[8], haber = row[9], desc = row[11], nombre = row[12];
    if (!presup || typeof presup !== 'string') continue;
    if (typeof cuenta === 'string' && cuenta.includes('SALDO')) continue;
    const code = presup.trim().match(/^(\d{2}-\d{2}-\d{2})/)?.[1];
    if (!code) continue;
    const d = parseFloat(debe) || 0, h = parseFloat(haber) || 0;
    if (d === 0 && h === 0) continue;
    let fechaStr = '';
    if (fecha) {
      if (typeof fecha === 'number') { const fd = XLSX.SSF.parse_date_code(fecha); fechaStr = `${String(fd.d).padStart(2,'0')}/${String(fd.m).padStart(2,'0')}/${fd.y}`; }
      else fechaStr = String(fecha);
    }
    txs.push({ codigo: code, debe: d, haber: h, nombrePresup: String(nombre || ''), descripcion: String(desc || ''), fecha: fechaStr, hoja: sheetName });
  }
  return txs;
}

function parseWorkbook(wb) {
  const acum = {};
  for (const sheetName of wb.SheetNames) {
    const mapping = SHEET_MAP[sheetName];
    if (!mapping) continue;
    const key = `${mapping.agricola}_${mapping.moneda}`;
    if (!acum[key]) acum[key] = { agricola: mapping.agricola, moneda: mapping.moneda, txs: [] };
    acum[key].txs.push(...parseSheet(wb.Sheets[sheetName], sheetName));
  }
  return acum;
}

// ── Categorize ────────────────────────────────────────────────────────────────
function categorizar(txs) {
  const data = {};
  for (const g of GRUPOS) data[g.key] = {};
  const nameMap = {};
  for (const tx of txs) { if (tx.nombrePresup && tx.nombrePresup !== 'undefined' && !nameMap[tx.codigo]) nameMap[tx.codigo] = tx.nombrePresup; }
  for (const tx of txs) {
    for (const g of GRUPOS) {
      if (g.match(tx.codigo)) {
        const key = g.desglose ? tx.codigo : g.key;
        if (!data[g.key][key]) data[g.key][key] = { nombre: nameMap[tx.codigo] || tx.codigo, debe: 0, haber: 0, txs: [] };
        data[g.key][key].debe += tx.debe;
        data[g.key][key].haber += tx.haber;
        data[g.key][key].txs.push(tx);
        break;
      }
    }
  }
  return data;
}

// ── Helpers ───────────────────────────────────────────────────────────────────
const netAmt = v => v.debe - v.haber;
const amtCls = n => n > 0 ? 'amount-ing' : n < 0 ? 'amount-neg' : 'amount-zero';
const deltaCls = n => n > 0 ? 'amount-ing' : n < 0 ? 'amount-neg' : 'amount-zero';

function fmt(n, moneda = 'CLP') {
  if (n === 0) return '—';
  const abs = Math.abs(n);
  const s = moneda === 'CLP' ? '$' + Math.round(abs).toLocaleString('es-CL') : 'US$' + abs.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
  return (n < 0 ? '-' : '') + s;
}

function header(backFn, title, actions = '') {
  return `
    <div class="header">
      <div style="display:flex;align-items:center;gap:16px;flex:1;">
        ${backFn ? `<button class="btn-back" id="btnBack">←</button>` : ''}
        <span class="header-logo">Ayuda para Juanito</span>
        ${title ? `<div class="header-sep"></div><span class="header-sub">${title}</span>` : ''}
      </div>
      <div style="display:flex;gap:8px;">${actions}</div>
    </div>`;
}

// ── Modal ─────────────────────────────────────────────────────────────────────
function showModal(title, txs, moneda) {
  document.getElementById('modal-overlay')?.remove();
  const overlay = document.createElement('div');
  overlay.id = 'modal-overlay';
  overlay.style.cssText = `position:fixed;inset:0;background:rgba(67,17,83,0.45);z-index:1000;display:flex;align-items:center;justify-content:center;padding:20px;`;
  const sorted = [...txs].sort((a, b) => a.fecha.localeCompare(b.fecha));
  const rows = sorted.map(tx => {
    const amt = tx.debe - tx.haber;
    const cls = amt >= 0 ? 'color:#2d8a00' : 'color:#cc2020';
    return `<tr>
      <td style="padding:7px 14px;border-bottom:1px solid #f0e8f8;font-size:12px;color:#7a5a8e;white-space:nowrap;">${tx.fecha}</td>
      <td style="padding:7px 14px;border-bottom:1px solid #f0e8f8;font-size:12px;color:#2d1045;max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${tx.descripcion}</td>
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
          <thead><tr style="background:#f7f0fc;">
            <th style="padding:8px 14px;text-align:left;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Fecha</th>
            <th style="padding:8px 14px;text-align:left;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Descripción</th>
            <th style="padding:8px 14px;text-align:left;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Cuenta</th>
            <th style="padding:8px 14px;text-align:right;font-size:11px;font-weight:700;letter-spacing:0.1em;color:#7a5a8e;text-transform:uppercase;border-bottom:2px solid #e8d5f5;">Monto</th>
          </tr></thead>
          <tbody>${rows}</tbody>
        </table>
      </div>
      <div style="padding:12px 24px;background:#f7f0fc;border-top:1px solid #e8d5f5;border-radius:0 0 16px 16px;">
        <span style="font-size:12px;color:#9b7bb0;">${txs.length} transacciones</span>
      </div>
    </div>`;
  overlay.addEventListener('click', e => { if (e.target === overlay) overlay.remove(); });
  overlay.querySelector('#modal-close').addEventListener('click', () => overlay.remove());
  document.body.appendChild(overlay);
}

// ── Render single agricola card ───────────────────────────────────────────────
function renderCard(agricola, moneda, data) {
  const el = document.createElement('div');
  el.className = 'agricola-card';
  el.innerHTML = `
    <div class="agricola-card-header">
      <span class="agricola-name">${agricola}</span>
      <span class="agricola-badge ${moneda === 'CLP' ? 'badge-clp' : 'badge-usd'}">${moneda}</span>
    </div>
    <div class="agricola-card-body"></div>`;
  const body = el.querySelector('.agricola-card-body');
  let totalIng = 0, totalEg = 0, totalTr = 0;

  for (const g of GRUPOS) {
    const entries = Object.entries(data[g.key]);
    if (!entries.length || entries.every(([, v]) => netAmt(v) === 0)) continue;

    body.insertAdjacentHTML('beforeend', `<div class="section-label">${g.label}</div>`);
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
        body.insertAdjacentHTML('beforeend', `<div class="row row-total"><span class="row-name">Total ${g.label}</span><span class="row-amount ${amtCls(groupTotal)}">${fmt(groupTotal, moneda)}</span></div>`);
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

    if (g.tipo === 'ing') totalIng += groupTotal;
    else if (g.tipo === 'eg') totalEg += groupTotal;
    else totalTr += groupTotal;
  }

  const neto = totalIng + totalEg + totalTr;
  body.insertAdjacentHTML('beforeend', `<div class="row row-net"><span class="row-name">Flujo Neto</span><span class="row-amount ${amtCls(neto)}">${fmt(neto, moneda)}</span></div>`);
  return el;
}

// ── Render compare card ───────────────────────────────────────────────────────
function renderCompareCard(agricola, moneda, data1, data2, label1, label2) {
  const el = document.createElement('div');
  el.className = 'agricola-card';
  el.innerHTML = `
    <div class="agricola-card-header">
      <span class="agricola-name">${agricola}</span>
      <span class="agricola-badge ${moneda === 'CLP' ? 'badge-clp' : 'badge-usd'}">${moneda}</span>
    </div>
    <div class="agricola-card-body">
      <div class="compare-header-row">
        <span class="compare-col-label"></span>
        <span class="compare-col-label">${label1}</span>
        <span class="compare-col-label">${label2}</span>
        <span class="compare-col-label">Δ</span>
      </div>
    </div>`;
  const body = el.querySelector('.agricola-card-body');

  const d1 = data1 || {};
  const d2 = data2 || {};
  let totalIng1 = 0, totalIng2 = 0, totalEg1 = 0, totalEg2 = 0, totalTr1 = 0, totalTr2 = 0;

  for (const g of GRUPOS) {
    const e1 = Object.entries(d1[g.key] || {});
    const e2 = Object.entries(d2[g.key] || {});
    const allKeys = [...new Set([...e1.map(([k]) => k), ...e2.map(([k]) => k)])];
    if (!allKeys.length) continue;

    const v1map = Object.fromEntries(e1);
    const v2map = Object.fromEntries(e2);

    const hasAny = allKeys.some(k => {
      const a1 = netAmt(v1map[k] || { debe: 0, haber: 0 });
      const a2 = netAmt(v2map[k] || { debe: 0, haber: 0 });
      return a1 !== 0 || a2 !== 0;
    });
    if (!hasAny) continue;

    body.insertAdjacentHTML('beforeend', `<div class="section-label">${g.label}</div>`);

    if (g.desglose) {
      for (const k of allKeys) {
        const v1 = v1map[k] || { debe: 0, haber: 0, nombre: v2map[k]?.nombre || k };
        const v2 = v2map[k] || { debe: 0, haber: 0, nombre: v1map[k]?.nombre || k };
        const a1 = netAmt(v1), a2 = netAmt(v2), delta = a2 - a1;
        if (a1 === 0 && a2 === 0) continue;
        body.insertAdjacentHTML('beforeend', `
          <div class="row compare-row">
            <span class="row-name sub">${v1.nombre || v2.nombre}</span>
            <span class="row-amount ${amtCls(a1)}">${fmt(a1, moneda)}</span>
            <span class="row-amount ${amtCls(a2)}">${fmt(a2, moneda)}</span>
            <span class="row-amount delta ${deltaCls(delta)}">${delta === 0 ? '—' : (delta > 0 ? '+' : '') + fmt(delta, moneda)}</span>
          </div>`);
      }
    } else {
      const a1 = allKeys.reduce((s, k) => s + netAmt(v1map[k] || { debe: 0, haber: 0 }), 0);
      const a2 = allKeys.reduce((s, k) => s + netAmt(v2map[k] || { debe: 0, haber: 0 }), 0);
      const delta = a2 - a1;
      body.insertAdjacentHTML('beforeend', `
        <div class="row compare-row">
          <span class="row-name">${g.label}</span>
          <span class="row-amount ${amtCls(a1)}">${fmt(a1, moneda)}</span>
          <span class="row-amount ${amtCls(a2)}">${fmt(a2, moneda)}</span>
          <span class="row-amount delta ${deltaCls(delta)}">${delta === 0 ? '—' : (delta > 0 ? '+' : '') + fmt(delta, moneda)}</span>
        </div>`);
      if (g.tipo === 'ing') { totalIng1 += a1; totalIng2 += a2; }
      else if (g.tipo === 'eg') { totalEg1 += a1; totalEg2 += a2; }
      else { totalTr1 += a1; totalTr2 += a2; }
      continue;
    }

    const gt1 = allKeys.reduce((s, k) => s + netAmt(v1map[k] || { debe: 0, haber: 0 }), 0);
    const gt2 = allKeys.reduce((s, k) => s + netAmt(v2map[k] || { debe: 0, haber: 0 }), 0);
    if (g.tipo === 'ing') { totalIng1 += gt1; totalIng2 += gt2; }
    else if (g.tipo === 'eg') { totalEg1 += gt1; totalEg2 += gt2; }
    else { totalTr1 += gt1; totalTr2 += gt2; }
  }

  const n1 = totalIng1 + totalEg1 + totalTr1;
  const n2 = totalIng2 + totalEg2 + totalTr2;
  const nd = n2 - n1;
  body.insertAdjacentHTML('beforeend', `
    <div class="row row-net compare-row">
      <span class="row-name">Flujo Neto</span>
      <span class="row-amount ${amtCls(n1)}">${fmt(n1, moneda)}</span>
      <span class="row-amount ${amtCls(n2)}">${fmt(n2, moneda)}</span>
      <span class="row-amount delta ${deltaCls(nd)}">${nd === 0 ? '—' : (nd > 0 ? '+' : '') + fmt(nd, moneda)}</span>
    </div>`);
  return el;
}

// ── Excel generation ─────────────────────────────────────────────────────────
function generateExcel(mes) {
  const agricolas = Object.values(mes.acum)
    .filter(({ txs }) => txs.length > 0)
    .sort((a, b) => {
      const d = AGRICOLA_ORDER.indexOf(a.agricola) - AGRICOLA_ORDER.indexOf(b.agricola);
      return d !== 0 ? d : (a.moneda === 'CLP' ? -1 : 1);
    });

  const catData = {};
  for (const a of agricolas) catData[`${a.agricola}_${a.moneda}`] = categorizar(a.txs);
  const keys = agricolas.map(a => `${a.agricola}_${a.moneda}`);
  const colLabels = agricolas.map(a => `${a.agricola}${a.moneda === 'USD' ? ' (USD)' : ''}`);

  function allSubKeys(grupoKey) {
    const seen = new Set();
    for (const k of keys) for (const sk of Object.keys(catData[k][grupoKey] || {})) seen.add(sk);
    return [...seen];
  }
  function groupTotal(k, g) {
    return allSubKeys(g.key).reduce((s, sk) => s + netAmt(catData[k][g.key]?.[sk] || { debe: 0, haber: 0 }), 0);
  }

  // ── Style helpers ──
  const PURPLE_DARK  = '431153';
  const PURPLE_MID   = '6B1F8A';
  const PURPLE_LIGHT = 'F3E8FF';
  const PURPLE_XLIGHT= 'FAF5FF';
  const GRAY_LIGHT   = 'F7F4FA';
  const WHITE        = 'FFFFFF';
  const GREEN        = '1A6E00';
  const RED          = '9A1010';
  const PURPLE_TEXT  = '5A2080';

  const font = (bold, sz, rgb) => ({ bold, sz: sz || 10, color: rgb ? { rgb } : undefined, name: 'Calibri' });
  const fill = rgb => rgb ? { patternType: 'solid', fgColor: { rgb } } : { patternType: 'none' };
  const borderThin  = { style: 'thin',   color: { rgb: 'D8C8E8' } };
  const borderMedium= { style: 'medium', color: { rgb: PURPLE_MID } };
  const borderThick = { style: 'thick',  color: { rgb: PURPLE_DARK } };
  const allBorders  = (t, b, l, r) => ({ top: t, bottom: b, left: l, right: r });
  const numFmtCLP   = '#,##0;[RED]\\-#,##0;"-"';
  const numFmtUSD   = '#,##0.00;[RED]\\-#,##0.00;"-"';

  const cell = (v, styleDef) => ({ v, t: typeof v === 'number' ? 'n' : 's', s: styleDef });
  const emptyCell = bg => cell('', { fill: fill(bg || WHITE), font: font(false, 10), border: allBorders(borderThin, borderThin, borderThin, borderThin) });

  // ── Build rows ──
  const wsData = []; // array of cell arrays

  // Row 0: Title
  wsData.push([
    cell(`Mayor Agrícolas — ${mes.label}`, {
      font: { bold: true, sz: 14, color: { rgb: PURPLE_DARK }, name: 'Calibri' },
      fill: fill(WHITE),
      alignment: { horizontal: 'left', vertical: 'center' },
    }),
    ...keys.map(() => emptyCell(WHITE)),
  ]);

  // Row 1: empty spacer
  wsData.push(Array(keys.length + 1).fill(null).map(() => emptyCell(WHITE)));

  // Row 2: Column headers
  wsData.push([
    cell('', {
      font: font(true, 10, WHITE), fill: fill(PURPLE_DARK),
      border: allBorders(borderThick, borderMedium, borderThick, borderThin),
      alignment: { horizontal: 'left', vertical: 'center' },
    }),
    ...keys.map((k, i) => cell(colLabels[i], {
      font: font(true, 11, WHITE),
      fill: fill(PURPLE_DARK),
      alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
      border: allBorders(borderThick, borderMedium, borderThin, i === keys.length - 1 ? borderThick : borderThin),
    })),
  ]);

  for (const g of GRUPOS) {
    const subKeys = allSubKeys(g.key);
    const hasAny = subKeys.some(sk => keys.some(k => netAmt(catData[k][g.key]?.[sk] || { debe: 0, haber: 0 }) !== 0));
    if (!hasAny) continue;

    // Section header row
    wsData.push([
      cell(g.label.toUpperCase(), {
        font: { bold: true, sz: 9, color: { rgb: PURPLE_TEXT }, name: 'Calibri', italic: true },
        fill: fill(PURPLE_XLIGHT),
        alignment: { horizontal: 'left', vertical: 'center', indent: 1 },
        border: allBorders(borderMedium, borderThin, borderThick, borderThick),
      }),
      ...keys.map((_, i) => cell('', {
        fill: fill(PURPLE_XLIGHT),
        font: font(false, 9),
        border: allBorders(borderMedium, borderThin, borderThin, i === keys.length - 1 ? borderThick : borderThin),
      })),
    ]);

    if (g.desglose) {
      for (const sk of subKeys) {
        const vals = keys.map(k => { const v = catData[k][g.key]?.[sk]; return v ? netAmt(v) : 0; });
        if (vals.every(v => v === 0)) continue;
        const name = keys.map(k => catData[k][g.key]?.[sk]?.nombre).find(Boolean) || sk;
        wsData.push([
          cell(name, {
            font: font(false, 10, '2D1045'),
            fill: fill(WHITE),
            alignment: { horizontal: 'left', indent: 2 },
            border: allBorders(borderThin, borderThin, borderThick, borderThick),
          }),
          ...vals.map((v, i) => {
            const moneda = agricolas[i].moneda;
            return cell(v || 0, {
              font: { bold: false, sz: 10, color: { rgb: v > 0 ? GREEN : v < 0 ? RED : 'AAAAAA' }, name: 'Calibri' },
              fill: fill(WHITE),
              numFmt: moneda === 'USD' ? numFmtUSD : numFmtCLP,
              alignment: { horizontal: 'right' },
              border: allBorders(borderThin, borderThin, borderThin, i === keys.length - 1 ? borderThick : borderThin),
            });
          }),
        ]);
      }
      // Subtotal
      const nonZero = subKeys.filter(sk => keys.some(k => netAmt(catData[k][g.key]?.[sk] || { debe: 0, haber: 0 }) !== 0));
      if (nonZero.length > 1) {
        const totals = keys.map(k => nonZero.reduce((s, sk) => s + netAmt(catData[k][g.key]?.[sk] || { debe: 0, haber: 0 }), 0));
        wsData.push([
          cell(`Total ${g.label}`, {
            font: font(true, 10, PURPLE_DARK),
            fill: fill(PURPLE_LIGHT),
            alignment: { horizontal: 'left', indent: 1 },
            border: allBorders(borderMedium, borderMedium, borderThick, borderThick),
          }),
          ...totals.map((v, i) => {
            const moneda = agricolas[i].moneda;
            return cell(v || 0, {
              font: { bold: true, sz: 10, color: { rgb: v > 0 ? GREEN : v < 0 ? RED : 'AAAAAA' }, name: 'Calibri' },
              fill: fill(PURPLE_LIGHT),
              numFmt: moneda === 'USD' ? numFmtUSD : numFmtCLP,
              alignment: { horizontal: 'right' },
              border: allBorders(borderMedium, borderMedium, borderThin, i === keys.length - 1 ? borderThick : borderThin),
            });
          }),
        ]);
      }
    } else {
      const vals = keys.map(k => groupTotal(k, g));
      wsData.push([
        cell(g.label, {
          font: font(false, 10, '2D1045'),
          fill: fill(WHITE),
          alignment: { horizontal: 'left', indent: 2 },
          border: allBorders(borderThin, borderThin, borderThick, borderThick),
        }),
        ...vals.map((v, i) => {
          const moneda = agricolas[i].moneda;
          return cell(v || 0, {
            font: { bold: false, sz: 10, color: { rgb: v > 0 ? GREEN : v < 0 ? RED : 'AAAAAA' }, name: 'Calibri' },
            fill: fill(WHITE),
            numFmt: moneda === 'USD' ? numFmtUSD : numFmtCLP,
            alignment: { horizontal: 'right' },
            border: allBorders(borderThin, borderThin, borderThin, i === keys.length - 1 ? borderThick : borderThin),
          });
        }),
      ]);
    }

    // Spacer between sections
    wsData.push(Array(keys.length + 1).fill(null).map((_, i) => cell('', {
      fill: fill(GRAY_LIGHT),
      font: font(false, 4),
      border: allBorders(undefined, undefined, i === 0 ? borderThick : undefined, i === keys.length ? borderThick : undefined),
    })));
  }

  // Flujo Neto row
  const netoVals = keys.map(k => GRUPOS.reduce((s, g) => {
    const sks = Object.keys(catData[k][g.key] || {});
    return s + sks.reduce((ss, sk) => ss + netAmt(catData[k][g.key][sk]), 0);
  }, 0));

  wsData.push([
    cell('FLUJO NETO', {
      font: { bold: true, sz: 12, color: { rgb: WHITE }, name: 'Calibri' },
      fill: fill(PURPLE_DARK),
      alignment: { horizontal: 'left', vertical: 'center', indent: 1 },
      border: allBorders(borderThick, borderThick, borderThick, borderThick),
    }),
    ...netoVals.map((v, i) => {
      const moneda = agricolas[i].moneda;
      return cell(v || 0, {
        font: { bold: true, sz: 12, color: { rgb: v >= 0 ? 'A8F07A' : 'FFAAAA' }, name: 'Calibri' },
        fill: fill(PURPLE_DARK),
        numFmt: moneda === 'USD' ? numFmtUSD : numFmtCLP,
        alignment: { horizontal: 'right', vertical: 'center' },
        border: allBorders(borderThick, borderThick, borderThin, i === keys.length - 1 ? borderThick : borderThin),
      });
    }),
  ]);

  // ── Build worksheet ──
  const ws = {};
  const ref = { s: { r: 0, c: 0 }, e: { r: wsData.length - 1, c: keys.length } };
  ws['!ref'] = XLSXStyle.utils.encode_range(ref);

  for (let r = 0; r < wsData.length; r++) {
    for (let c = 0; c < wsData[r].length; c++) {
      const cellData = wsData[r][c];
      if (cellData) ws[XLSXStyle.utils.encode_cell({ r, c })] = cellData;
    }
  }

  ws['!cols'] = [{ wch: 32 }, ...keys.map(() => ({ wch: 20 }))];
  ws['!rows'] = wsData.map((_, r) => r === 0 ? { hpt: 22 } : r === 2 ? { hpt: 20 } : { hpt: 16 });
  ws['!freeze'] = { xSplit: 1, ySplit: 3 };

  const wb = XLSXStyle.utils.book_new();
  XLSXStyle.utils.book_append_sheet(wb, ws, mes.label.substring(0, 31));
  XLSXStyle.writeFile(wb, `Mayor_${mes.label.replace(/\s+/g, '_')}.xlsx`);
}

// ── PDF generation ───────────────────────────────────────────────────────────
function generatePDF(mes) {
  const sorted = Object.values(mes.acum)
    .filter(({ txs }) => txs.length > 0)
    .sort((a, b) => {
      const d = AGRICOLA_ORDER.indexOf(a.agricola) - AGRICOLA_ORDER.indexOf(b.agricola);
      return d !== 0 ? d : (a.moneda === 'CLP' ? -1 : 1);
    });

  function pdfFmt(n, moneda) {
    if (n === 0) return '—';
    const abs = Math.abs(n);
    const s = moneda === 'CLP' ? '$' + Math.round(abs).toLocaleString('es-CL') : 'US$' + abs.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
    return (n < 0 ? '-' : '') + s;
  }

  function buildAgricolaTable({ agricola, moneda, txs }) {
    const data = categorizar(txs);
    let rows = '';
    let totalIng = 0, totalEg = 0, totalTr = 0;

    for (const g of GRUPOS) {
      const entries = Object.entries(data[g.key]);
      if (!entries.length || entries.every(([, v]) => netAmt(v) === 0)) continue;

      rows += `<tr class="section-row"><td colspan="2">${g.label}</td></tr>`;
      let groupTotal = 0;

      if (g.desglose) {
        for (const [, v] of entries) {
          const amt = netAmt(v);
          if (amt === 0) continue;
          groupTotal += amt;
          const cls = amt >= 0 ? 'pos' : 'neg';
          rows += `<tr><td class="item-name indent">${v.nombre}</td><td class="amount ${cls}">${pdfFmt(amt, moneda)}</td></tr>`;
        }
        if (entries.filter(([, v]) => netAmt(v) !== 0).length > 1) {
          const cls = groupTotal >= 0 ? 'pos' : 'neg';
          rows += `<tr class="subtotal-row"><td>Total ${g.label}</td><td class="amount ${cls}">${pdfFmt(groupTotal, moneda)}</td></tr>`;
        }
      } else {
        groupTotal = entries.reduce((s, [, v]) => s + netAmt(v), 0);
        const cls = groupTotal >= 0 ? 'pos' : 'neg';
        rows += `<tr><td class="item-name">${g.label}</td><td class="amount ${cls}">${pdfFmt(groupTotal, moneda)}</td></tr>`;
      }

      if (g.tipo === 'ing') totalIng += groupTotal;
      else if (g.tipo === 'eg') totalEg += groupTotal;
      else totalTr += groupTotal;
    }

    const neto = totalIng + totalEg + totalTr;
    const netCls = neto >= 0 ? 'pos' : 'neg';
    rows += `<tr class="net-row"><td>Flujo Neto</td><td class="amount ${netCls}">${pdfFmt(neto, moneda)}</td></tr>`;

    return `
      <div class="ag-block">
        <div class="ag-header">
          <span class="ag-name">${agricola}</span>
          <span class="ag-badge">${moneda}</span>
        </div>
        <table>${rows}</table>
      </div>`;
  }

  const blocks = sorted.map(buildAgricolaTable).join('');
  const today = new Date().toLocaleDateString('es-CL', { day: 'numeric', month: 'long', year: 'numeric' });

  const html = `<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8">
  <title>${mes.label} — Ayuda para Juanito</title>
  <style>
    @page { size: A4; margin: 18mm 16mm; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #1a0a2e; background: #fff; font-size: 9pt; }

    .doc-header { display: flex; justify-content: space-between; align-items: flex-end; padding-bottom: 10px; border-bottom: 2px solid #431153; margin-bottom: 18px; }
    .doc-title { font-size: 18pt; font-weight: 900; color: #431153; letter-spacing: 0.06em; text-transform: uppercase; }
    .doc-sub { font-size: 14pt; font-weight: 700; color: #8707B2; margin-top: 2px; }
    .doc-meta { text-align: right; font-size: 8pt; color: #9b7bb0; line-height: 1.6; }

    .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }

    .ag-block { break-inside: avoid; border: 1px solid #e0d0ec; border-radius: 8px; overflow: hidden; }
    .ag-header { background: #431153; display: flex; justify-content: space-between; align-items: center; padding: 7px 12px; }
    .ag-name { font-size: 10pt; font-weight: 800; color: #fff; letter-spacing: 0.05em; text-transform: uppercase; }
    .ag-badge { font-size: 7pt; font-weight: 700; padding: 2px 7px; border-radius: 10px; background: rgba(255,255,255,0.2); color: #fff; letter-spacing: 0.1em; }

    table { width: 100%; border-collapse: collapse; }
    td { padding: 3.5px 12px; font-size: 8.5pt; border-bottom: 1px solid #f5f0fa; }
    .item-name { color: #3a1a50; }
    .item-name.indent { padding-left: 22px; color: #5a3a6e; }
    .amount { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; white-space: nowrap; }
    .pos { color: #1a6e00; }
    .neg { color: #9a1010; }

    .section-row td { font-size: 7.5pt; font-weight: 800; letter-spacing: 0.15em; text-transform: uppercase; color: #9b7bb0; padding-top: 7px; padding-bottom: 2px; background: #faf5ff; border-bottom: none; }
    .subtotal-row td { font-weight: 700; font-size: 8pt; background: #f5eeff; border-top: 1px solid #e8d5f5; }
    .net-row td { font-size: 9.5pt; font-weight: 900; background: #431153; color: #fff; padding: 6px 12px; border: none; }
    .net-row .pos { color: #7aee40; }
    .net-row .neg { color: #ffaaaa; }

    @media print { body { -webkit-print-color-adjust: exact; print-color-adjust: exact; } }
  </style>
  </head><body>
    <div class="doc-header">
      <div>
        <div class="doc-title">Ayuda para Juanito</div>
        <div class="doc-sub">${mes.label}</div>
      </div>
      <div class="doc-meta">
        Generado el ${today}<br>
        ${mes.fileName}
      </div>
    </div>
    <div class="grid">${blocks}</div>
  </body></html>`;

  const win = window.open('', '_blank');
  win.document.write(html);
  win.document.close();
  win.onload = () => win.print();
}

// ── Screens ───────────────────────────────────────────────────────────────────

function renderHome() {
  const meses = getMeses();
  const app = document.getElementById('app');
  app.innerHTML = `
    ${header(null, '')}
    <div class="main">
      <div class="home-toolbar">
        <h2 class="home-title">Meses guardados</h2>
        <div style="display:flex;gap:8px;">
          ${meses.length >= 2 ? `<button class="btn-compare" id="btnCompare">⇄ Comparar</button>` : ''}
          <button class="btn-primary-sm" id="btnUpload">+ Subir mes nuevo</button>
        </div>
      </div>
      ${meses.length === 0 ? `
        <div class="empty-state">
          <div style="font-size:40px;margin-bottom:12px;">📂</div>
          <p>No hay meses guardados aún.<br>Sube el primero para comenzar.</p>
        </div>` : `
        <div class="mes-grid" id="mesGrid">
          ${meses.map(m => `
            <div class="mes-card" data-id="${m.id}">
              <div class="mes-card-label">${m.label}</div>
              <div class="mes-card-file">${m.fileName}</div>
              <div class="mes-card-actions">
                <button class="btn-ver" data-id="${m.id}">Ver →</button>
                <button class="btn-del" data-id="${m.id}">🗑</button>
              </div>
            </div>`).join('')}
        </div>`}
      <div id="uploadArea"></div>
    </div>`;

  document.getElementById('btnUpload').addEventListener('click', () => showUploadZone());

  document.querySelectorAll('.btn-ver').forEach(btn => {
    btn.addEventListener('click', () => {
      const mes = getMeses().find(m => m.id === btn.dataset.id);
      if (mes) renderMonthView(mes);
    });
  });

  document.querySelectorAll('.btn-del').forEach(btn => {
    btn.addEventListener('click', () => {
      if (confirm('¿Eliminar este mes?')) { deleteMes(btn.dataset.id); renderHome(); }
    });
  });

  document.getElementById('btnCompare')?.addEventListener('click', renderCompareSelect);
}

function showUploadZone() {
  const area = document.getElementById('uploadArea');
  if (!area) return;
  area.innerHTML = `
    <div class="upload-zone" id="uploadZone" style="margin-top:24px;">
      <input type="file" id="fileInput" accept=".xlsx,.xlsm,.xls" />
      <div class="upload-icon">📂</div>
      <div class="upload-title">Arrastra el archivo aquí</div>
      <div class="upload-sub">o haz clic para seleccionar</div>
      <div class="upload-hint">.XLSX · .XLSM · .XLS</div>
    </div>`;
  const zone = document.getElementById('uploadZone');
  const input = document.getElementById('fileInput');
  zone.addEventListener('click', () => input.click());
  input.addEventListener('change', e => { if (e.target.files[0]) processFile(e.target.files[0]); });
  zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
  zone.addEventListener('drop', e => { e.preventDefault(); zone.classList.remove('drag-over'); if (e.dataTransfer.files[0]) processFile(e.dataTransfer.files[0]); });
}

function processFile(file) {
  document.getElementById('app').innerHTML = `${header(null, '')}<div class="main"><div class="loading"><div class="spinner"></div>Procesando ${file.name}...</div></div>`;
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array' });
      const acum = parseWorkbook(wb);
      renderMonthLabel(acum, file.name);
    } catch (err) {
      document.querySelector('.main').innerHTML = `<p style="color:#cc2020;padding:40px;">Error: ${err.message}</p>`;
    }
  };
  reader.readAsArrayBuffer(file);
}

function renderMonthLabel(acum, fileName) {
  const now = new Date();
  const defaultLabel = `${now.toLocaleString('es', { month: 'long' })} ${now.getFullYear()}`;
  document.getElementById('app').innerHTML = `
    ${header(renderHome, 'Nuevo mes')}
    <div class="main">
      <div class="month-label-card">
        <div class="month-label-title">¿A qué mes corresponde este archivo?</div>
        <div class="month-label-file">${fileName}</div>
        <input class="month-input" id="monthLabel" type="text" value="${defaultLabel}" placeholder="Ej: Marzo 2026" />
        <button class="btn-primary-lg" id="btnSave">Guardar y ver resultados →</button>
      </div>
    </div>`;
  document.getElementById('btnBack').addEventListener('click', renderHome);
  const input = document.getElementById('monthLabel');
  input.select();
  document.getElementById('btnSave').addEventListener('click', () => {
    const label = input.value.trim() || defaultLabel;
    saveMes(label, fileName, acum);
    const mes = getMeses()[0];
    renderMonthView(mes);
  });
}

function renderMonthView(mes) {
  const app = document.getElementById('app');
  app.innerHTML = `
    ${header(renderHome, mes.label, `<button class="btn-pdf" id="btnExcel">⬇ Excel</button>`)}
    <div class="main">
      <div class="agricola-grid" id="grid"></div>
    </div>`;
  document.getElementById('btnBack').addEventListener('click', renderHome);
  document.getElementById('btnExcel').addEventListener('click', () => generateExcel(mes));
  const grid = document.getElementById('grid');
  Object.values(mes.acum)
    .sort((a, b) => {
      const d = AGRICOLA_ORDER.indexOf(a.agricola) - AGRICOLA_ORDER.indexOf(b.agricola);
      return d !== 0 ? d : (a.moneda === 'CLP' ? -1 : 1);
    })
    .filter(({ txs }) => txs.length > 0)
    .forEach(({ agricola, moneda, txs }) => grid.appendChild(renderCard(agricola, moneda, categorizar(txs))));
}

function renderCompareSelect() {
  const meses = getMeses();
  const app = document.getElementById('app');
  app.innerHTML = `
    ${header(renderHome, 'Comparar meses')}
    <div class="main">
      <p style="color:#7a5a8e;font-size:14px;margin-bottom:20px;">Seleccioná dos meses para comparar.</p>
      <div class="mes-grid" id="mesGrid"></div>
      <div style="margin-top:24px;">
        <button class="btn-primary-lg" id="btnDoCompare" disabled>Comparar →</button>
      </div>
    </div>`;
  document.getElementById('btnBack').addEventListener('click', renderHome);

  const grid = document.getElementById('grid') || document.getElementById('mesGrid');
  const selected = [];

  meses.forEach(m => {
    const card = document.createElement('div');
    card.className = 'mes-card selectable';
    card.dataset.id = m.id;
    card.innerHTML = `<div class="mes-card-label">${m.label}</div><div class="mes-card-file">${m.fileName}</div>`;
    card.addEventListener('click', () => {
      const idx = selected.indexOf(m.id);
      if (idx === -1) {
        if (selected.length < 2) { selected.push(m.id); card.classList.add('selected'); }
      } else { selected.splice(idx, 1); card.classList.remove('selected'); }
      const btn = document.getElementById('btnDoCompare');
      btn.disabled = selected.length !== 2;
      if (!btn.disabled) btn.textContent = `Comparar ${meses.find(x=>x.id===selected[0]).label} vs ${meses.find(x=>x.id===selected[1]).label} →`;
    });
    document.getElementById('mesGrid').appendChild(card);
  });

  document.getElementById('btnDoCompare').addEventListener('click', () => {
    const [m1, m2] = selected.map(id => getMeses().find(m => m.id === id));
    renderCompareView(m1, m2);
  });
}

function renderCompareView(mes1, mes2) {
  const app = document.getElementById('app');
  app.innerHTML = `
    ${header(renderCompareSelect, `${mes1.label} vs ${mes2.label}`)}
    <div class="main">
      <div class="agricola-grid" id="grid"></div>
    </div>`;
  document.getElementById('btnBack').addEventListener('click', renderCompareSelect);

  const allKeys = new Set([...Object.keys(mes1.acum), ...Object.keys(mes2.acum)]);
  const sorted = [...allKeys].sort((a, b) => {
    const [ag1, m1] = a.split('_'), [ag2, m2] = b.split('_');
    const d = AGRICOLA_ORDER.indexOf(ag1) - AGRICOLA_ORDER.indexOf(ag2);
    return d !== 0 ? d : (m1 === 'CLP' ? -1 : 1);
  });

  const grid = document.getElementById('grid');
  for (const key of sorted) {
    const e1 = mes1.acum[key], e2 = mes2.acum[key];
    const agricola = (e1 || e2).agricola, moneda = (e1 || e2).moneda;
    const data1 = e1 ? categorizar(e1.txs) : null;
    const data2 = e2 ? categorizar(e2.txs) : null;
    grid.appendChild(renderCompareCard(agricola, moneda, data1, data2, mes1.label, mes2.label));
  }
}

// ── Init ──────────────────────────────────────────────────────────────────────
renderHome();
