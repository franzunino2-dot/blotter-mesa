// ─── WEB APP: doGet devuelve todos los datos sin límite de CSV ───────────────
function doGet(e) {
  const data = getBlotterData();
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function getBlotterData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const patternGuion = /^\d{1,2}-\d{2}$/;
  const patternBarra = /^\d{1,2}\/\d{2}$/;
  const now = new Date();
  const currentYear = now.getFullYear();
  const currentMonth = now.getMonth() + 1;
  const HB_DESDE = new Date(2026, 3, 17);

  const result = [];

  sheets.forEach(sheet => {
    const name = sheet.getName();
    const isGuion = patternGuion.test(name);
    const isBarra = patternBarra.test(name);
    if (!isGuion && !isBarra) return;

    const sep = isGuion ? '-' : '/';
    const parts = name.split(sep);
    const dia = parseInt(parts[0]);
    const mes = parseInt(parts[1]);
    const year = mes > currentMonth ? currentYear - 1 : currentYear;
    const fecha = pad2(dia) + '/' + pad2(mes) + '/' + year;
    const fechaDate = new Date(year, mes - 1, dia);

    const data = sheet.getDataRange().getValues();
    if (data.length < 5) return;

    // Leer comisión total bruta (col O fila 3)
    let comisionTotalBruta = 0;
    if (data.length >= 3) {
      for (let c = 0; c < data[2].length - 1; c++) {
        const label = normalizar(String(data[2][c]));
        if (label.includes('comision') || label.includes('comisión')) {
          const raw = data[2][c + 1];
          const val = parseFloat(String(raw).replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
          if (val > 0) { comisionTotalBruta = val; break; }
        }
      }
      if (comisionTotalBruta === 0 && data[2].length >= 15) {
        const raw = data[2][14];
        comisionTotalBruta = parseFloat(String(raw).replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
      }
    }

    // Buscar header
    let headerRow = -1;
    for (let i = 0; i < data.length; i++) {
      const row = data[i].map(h => normalizar(String(h)));
      if (row.includes('especie') && row.includes('vn') && row.includes('monto')) {
        headerRow = i; break;
      }
    }
    if (headerRow === -1) return;

    const headers = data[headerRow].map(h => normalizar(String(h)));
    const idx = {
      mercado:   headers.indexOf('mercado'),
      op:        headers.indexOf('operacion'),
      especie:   headers.indexOf('especie'),
      moneda:    headers.indexOf('moneda'),
      precio:    headers.indexOf('precio'),
      vn:        headers.indexOf('vn'),
      monto:     headers.indexOf('monto'),
      comitente: headers.indexOf('comitente'),
      cliente:   headers.indexOf('cliente'),
      productor: headers.indexOf('productor'),
      plazo:     headers.indexOf('plazo'),
      pyl:       headers.findIndex(h => h.includes('pyl')),
    };
    const idxComProductor = headers.findIndex(h =>
      h.includes('productor $') || h.includes('productor$') ||
      (h.includes('productor') && h !== headers[idx.productor])
    );

    // Total día
    let totalDia = 0;
    for (let c = 0; c < data[0].length - 1; c++) {
      if (normalizar(String(data[0][c])) === 'total') {
        const val = parseFloat(String(data[0][c + 1]).replace(',', '.'));
        if (!isNaN(val)) { totalDia = val; break; }
      }
    }

    // Leer HOMEBROKER
    const hbRows = [];
    if (fechaDate >= HB_DESDE) {
      let enHB = false;
      const OTRAS_SECCIONES = ['pase', 'contado inmediato', 't+1', 'contado inmed'];
      for (let i = 0; i < data.length; i++) {
        const row = data[i];
        const celdas = row.filter(c => c !== '').length;
        const rowJoined = normalizar(row.join(''));
        if (rowJoined.includes('homebroker') && celdas <= 3) {
          enHB = true; continue;
        }
        if (enHB) {
          const esOtraSeccion = OTRAS_SECCIONES.some(s => rowJoined.includes(s)) && celdas <= 3;
          if (esOtraSeccion) { enHB = false; continue; }
        }
        if (!enHB) continue;
        const productor = String(row[12] || '').trim();
        const comTotal = parseFloat(String(row[14] || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
        const pylMesa  = parseFloat(String(row[15] || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
        const comProd  = parseFloat(String(row[16] || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
        if (!comTotal && !pylMesa && !comProd) continue;
        hbRows.push([productor, comTotal, pylMesa, comProd]);
      }
    }

    // Posición de la cartera propia del día
    const posicion = leerPosicion(data);

    // Leer operaciones
    const SECCIONES = ['pase', 'contado inmediato', 't+1'];
    let seccionActual = 'pase';
    const rows = [];
    const finOps = posicion.inicio >= 0 ? posicion.inicio : data.length;

    for (let i = headerRow + 1; i < finOps; i++) {
      const row = data[i];
      for (const sec of SECCIONES) {
        if (normalizar(row.join('')).includes(sec) && row.filter(c => c !== '').length <= 3) {
          seccionActual = sec; break;
        }
      }
      const op = String(row[idx.op] || '').trim().toUpperCase();
      if (!op) continue;
      const especie = String(row[idx.especie] || '').trim();
      if (!especie) continue;
      const vnRaw = row[idx.vn];
      const montoRaw = row[idx.monto];
      const vn = parseFloat(String(vnRaw).replace(',', '.')) || 0;
      const monto = parseFloat(String(montoRaw).replace(',', '.')) || 0;
      if (vn === 0 && monto === 0) continue;
      if (String(vnRaw).includes('DIV') || String(montoRaw).includes('DIV')) continue;
      const precioRaw = row[idx.precio];
      const precio = typeof precioRaw === 'number'
        ? Math.round(precioRaw * 10000) / 10000
        : parseFloat(String(precioRaw || '0').replace(/[^0-9.,-]/g, '').replace(',', '.')) || 0;
      const pylMesa = idx.pyl >= 0
        ? (parseFloat(String(row[idx.pyl] || '0').replace(',', '.')) || 0) : 0;
      const comProductor = idxComProductor >= 0
        ? (parseFloat(String(row[idxComProductor] || '0').replace(',', '.')) || 0) : 0;

      rows.push([
        seccionActual,
        String(row[idx.mercado] || '').trim().toUpperCase(),
        String(row[idx.plazo] || '').trim() || (seccionActual === 't+1' ? '1' : '0'),
        op,
        especie.toUpperCase(),
        String(row[idx.moneda] || '').trim(),
        precio, vn, monto,
        String(row[idx.comitente] || '').trim(),
        String(row[idx.cliente] || '').trim(),
        idx.productor >= 0 ? String(row[idx.productor] || '').trim() : '',
        pylMesa, comProductor
      ]);
    }

    if (rows.length > 0 || hbRows.length > 0 || posicion.items.length > 0) {
      result.push({
        fecha,
        ops: rows,
        totalDia,
        hb: hbRows,
        comisionTotalBruta,
        posicion: { mep: posicion.mep, canje: posicion.canje, items: posicion.items }
      });
    }
  });

  // Ordenar por fecha ascendente
  result.sort((a, b) => {
    const [da, ma, ya] = a.fecha.split('/').map(Number);
    const [db, mb, yb] = b.fecha.split('/').map(Number);
    return new Date(ya, ma-1, da) - new Date(yb, mb-1, db);
  });

  return result;
}

// Mantener getBlotterJSON para compatibilidad (escribe en _blotter_json)
function getBlotterJSON() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getBlotterData();

  let outputSheet = ss.getSheetByName('_blotter_json');
  if (!outputSheet) outputSheet = ss.insertSheet('_blotter_json');
  outputSheet.clearContents();
  outputSheet.getRange('A1').setValue('fecha');
  outputSheet.getRange('B1').setValue('json');
  outputSheet.getRange('C1').setValue('totalDia');
  outputSheet.getRange('D1').setValue('actualizado');
  outputSheet.getRange('E1').setValue('homebroker');
  outputSheet.getRange('F1').setValue('comisionTotalBruta');

  data.forEach((d, i) => {
    const fila = i + 2;
    outputSheet.getRange(fila, 1).setValue(d.fecha);
    outputSheet.getRange(fila, 2).setValue(JSON.stringify(d.ops));
    outputSheet.getRange(fila, 3).setValue(d.totalDia);
    outputSheet.getRange(fila, 4).setValue(new Date().toLocaleString('es-AR'));
    outputSheet.getRange(fila, 5).setValue(JSON.stringify(d.hb));
    outputSheet.getRange(fila, 6).setValue(d.comisionTotalBruta);
  });
}

// Convierte un valor de celda a número (acepta números, "$492,097.35", "35.400%", "-$68,103.16")
function aNumero(v) {
  if (typeof v === 'number') return v;
  const sPct = String(v === null || v === undefined ? '' : v);
  if (sPct.indexOf('%') >= 0) return (parseFloat(sPct.replace(/[%,$\s]/g, '')) || 0) / 100;
  let c = sPct.replace(/[$\s"]/g, '').trim();
  if (!c) return 0;
  const hasComa = c.includes(','), hasPunto = c.includes('.');
  if (hasComa && hasPunto) {
    c = c.lastIndexOf('.') > c.lastIndexOf(',') ? c.replace(/,/g, '') : c.replace(/\./g, '').replace(',', '.');
  } else if (hasComa) {
    c = c.split(',').pop().length <= 2 ? c.replace(',', '.') : c.replace(/,/g, '');
  } else if (hasPunto) {
    if (c.split('.').pop().length > 2) c = c.replace(/\./g, '');
  }
  return parseFloat(c) || 0;
}

// Busca "POSICION CARTERA PROPIA" (con o sin "RESUMEN") y lee cada bloque: fila "Concepto" (encabezados) + fila siguiente (datos).
// MEP y canje del día: celdas sueltas "MEP" / "CANJE" con el valor al lado; si no están, se toman de "mep actual" y de la columna "canje".
function leerPosicion(data) {
  const res = { inicio: -1, mep: 0, canje: 0, items: [] };
  for (let i = 0; i < data.length; i++) {
    if (normalizar(data[i].join('')).includes('posicion cartera propia')) { res.inicio = i; break; }
  }
  if (res.inicio < 0) return res;
  let cab = null;
  let mepSuelto = 0, canjeSuelto = 0, mepBloque = 0, canjeBloque = 0;
  for (let i = res.inicio + 1; i < data.length; i++) {
    const row = data[i];
    const hdr = row.map(c => normalizar(String(c)).replace(/\s/g, ''));
    const cIdx = hdr.indexOf('concepto');
    if (cIdx >= 0) {
      cab = {
        c: cIdx,
        detalle: String(row[cIdx + 1] || '').trim(),
        monto: hdr.indexOf('montoactual'),
        resultado: hdr.indexOf('resultado'),
        mep: hdr.indexOf('mepactual'),
        canje: hdr.indexOf('canje')
      };
      continue;
    }
    for (let k = 0; k < hdr.length - 1; k++) {
      if (hdr[k] === 'mep' && !mepSuelto) mepSuelto = aNumero(row[k + 1]);
      if (hdr[k] === 'canje' && !canjeSuelto) canjeSuelto = aNumero(row[k + 1]);
    }
    if (!cab || cab.monto < 0) continue;
    const concepto = String(row[cab.c] || '').trim();
    if (!concepto) continue;
    if (cab.mep >= 0 && !mepBloque) mepBloque = aNumero(row[cab.mep]);
    if (cab.canje >= 0 && !canjeBloque) canjeBloque = aNumero(row[cab.canje]);
    const resRaw = cab.resultado >= 0 ? row[cab.resultado] : '';
    res.items.push({
      concepto: concepto,
      detalleLabel: cab.detalle,
      detalle: aNumero(row[cab.c + 1]),
      monto: aNumero(row[cab.monto]),
      resultado: (resRaw === '' || resRaw === null || resRaw === undefined) ? null : aNumero(resRaw)
    });
    cab = null;
  }
  res.mep = mepSuelto || mepBloque;
  res.canje = canjeSuelto || canjeBloque;
  return res;
}

function pad2(n) { return String(n).padStart(2, '0'); }

function normalizar(s) {
  return s.trim().toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '');
}

function onEdit(e) {
  const sheetName = e.source.getActiveSheet().getName();
  if (/^\d{1,2}[-\/]\d{2}$/.test(sheetName)) {
    getBlotterJSON();
  }
}
