// =============================================================
// HOUSEBRANDS ERP — Inventario.gs
// Foto diaria del stock publicado en Shopify (MemoKoala + Montana) y MercadoLibre.
// ABEE actualiza el stock de ambas plataformas por su cuenta; aquí solo se LEE
// y se compara. Si Shopify y ML no coinciden para un SKU, queda marcado "Revisar".
//
// Hoja: Inventario_Diario (historial; una fila por SKU por día).
//   Fecha | SKU | Producto | Marca | Stock Shopify | Stock ML | Diferencia | Estado |
//   Publicaciones ML | Stock externo | Stock total
//
// Stock fuera de ABEE (otra bodega, casa HigoKids, etc.) no aparece en las plataformas:
// se anota a mano en la hoja Stock_Externo (SKU | Ubicación | Unidades | Actualizado | Nota)
// y se suma en "Stock total". Stock total = stock ABEE (Shopify; si no hay, ML) + externo.
// =============================================================

const H_INVENTARIO = 'Inventario_Diario';
const H_STOCK_EXT  = 'Stock_Externo';
const ENC_INVENTARIO = ['Fecha', 'SKU', 'Producto', 'Marca', 'Stock Shopify', 'Stock ML', 'Diferencia', 'Estado',
  'Publicaciones ML', 'Stock externo', 'Stock total'];

// Corrida automática cada hora (activador). Reemplaza la foto del día: la última corrida
// del día (~23:xx) queda como historial y el ERP siempre muestra el stock de la última hora.
function snapshotInventario() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sh = _stockShopify_();
    let ml;
    try { ml = _stockML_(); } catch (e) { ml = { stock: {}, nombre: {}, publicaciones: {}, error: e.message }; }
    const ext = _stockExterno_();
    const skus = new Set(Object.keys(COSTOS_SKU).concat(Object.keys(sh.stock), Object.keys(ml.stock), Object.keys(ext)));
    const hoy = Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd');

    const filas = [];
    Array.from(skus).filter(Boolean).sort().forEach(sku => {
      const s = sh.stock[sku], m = ml.stock[sku];
      const e = ext[sku] || 0;
      if (s === undefined && m === undefined && !e) return;      // SKU sin publicación ni stock externo (p. ej. extinto)
      const abee = s !== undefined ? s : (m !== undefined ? m : 0);
      const dif = (s === undefined || m === undefined) ? '' : s - m;
      const estado = (s === undefined && m === undefined) ? 'Solo externo' : s === undefined ? 'Solo ML' : m === undefined ? (ml.error ? 'Sin dato ML' : 'Solo Shopify') : dif === 0 ? 'OK' : 'Revisar';
      filas.push([hoy, sku, NOMBRES_SKU[sku] || sh.nombre[sku] || ml.nombre[sku] || '', sh.marca[sku] || _marcaML(sku, ml.nombre[sku] || ''),
        s === undefined ? '' : s, m === undefined ? '' : m, dif, estado, ml.publicaciones[sku] || 0, e, abee + e]);
    });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hoja = ss.getSheetByName(H_INVENTARIO);
    if (!hoja) { hoja = ss.insertSheet(H_INVENTARIO); hoja.setFrozenRows(1); }
    hoja.getRange(1, 1, 1, ENC_INVENTARIO.length).setValues([ENC_INVENTARIO]);
    // Quita la foto previa del mismo día (si existe) para no duplicar.
    const datos = hoja.getDataRange().getDisplayValues();
    for (let i = datos.length - 1; i >= 1; i--) if (datos[i][0] === hoy) hoja.deleteRow(i + 1);
    if (filas.length) {
      hoja.getRange(hoja.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas);
      hoja.getRange(2, 1, hoja.getLastRow() - 1, 1).setNumberFormat('@');
    }

    const revisar = filas.filter(f => ['OK', 'Sin dato ML', 'Solo externo'].indexOf(f[7]) === -1).map(f => f[1] + ' (' + f[7] + ': SH ' + f[4] + ' / ML ' + f[5] + ')');
    const msg = hoy + ' — ' + filas.length + ' SKUs, ' + revisar.length + ' por revisar' + (revisar.length ? ': ' + revisar.join('; ') : '') +
      (sh.errores.length ? ' | errores: ' + sh.errores.join('; ') : '') + (ml.error ? ' | ML: ' + ml.error : '');
    PropertiesService.getScriptProperties().setProperty('INVENTARIO_ULTIMO', msg);
    try { _avisoStockSeguridad_(filas); } catch (e) { console.log('Aviso stock de seguridad: ' + e.message); }
    console.log(msg);
    return msg;
  } finally {
    lock.releaseLock();
  }
}

// Stock de seguridad (acordado con el dueño el 22-dic-2026, tras la sobreventa del Afilador Nogal del 1-dic).
// La integración de ABEE no permite publicar menos stock del real, así que cuando un SKU queda con
// INV_STOCK_SEGURIDAD unidades o menos en Shopify (o en ML si no está en Shopify) y todavía se puede vender,
// se avisa por correo UNA vez al dueño y se deja un borrador para que ABEE lo deje en 0 en su sistema. Se vuelve a avisar solo
// si el SKU sube sobre el umbral (reposición) y después vuelve a bajar.
const INV_STOCK_SEGURIDAD = 2;   // el correo de ABEE va en la propiedad del script ABEE_CORREO (no en el repo público)
function _avisoStockSeguridad_(filas) {
  const props = PropertiesService.getScriptProperties();
  const avisados = JSON.parse(props.getProperty('INV_AVISADOS') || '{}');
  const num = v => (v === '' || v === null || v === undefined) ? null : Number(v);
  const nuevos = [];
  filas.forEach(f => {
    const sku = f[1], s = num(f[4]), m = num(f[5]);
    // Manda el stock de Shopify: es el que ABEE actualiza al minuto (criterio del dueño, 22-dic-2026).
    // ML solo se usa si el SKU no está en Shopify.
    const ref = s !== null ? s : m;
    if (ref === null) return;
    const bajo = ref <= INV_STOCK_SEGURIDAD && (ref > 0 || (m || 0) > 0);
    if (bajo && !avisados[sku]) { avisados[sku] = f[0]; nuevos.push(f); }
    if (ref > INV_STOCK_SEGURIDAD) delete avisados[sku];
  });
  props.setProperty('INV_AVISADOS', JSON.stringify(avisados));
  if (!nuevos.length) return;
  const lineas = nuevos.map(f => '- ' + f[1] + ' ' + f[2] + ' (' + f[3] + '): Shopify ' + (f[4] === '' ? '–' : f[4]) + ' · MercadoLibre ' + (f[5] === '' ? '–' : f[5]));
  // Borrador para ABEE (no se envía): ellos dejan el SKU en 0 en su sistema y eso se replica a Shopify y ML.
  const lineasAbee = nuevos.map(f => '- ' + f[1] + ' (' + f[2] + ')');
  const asuntoAbee = 'Dejar en 0 el stock publicado: ' + nuevos.map(f => f[1]).join(', ');
  let borrador = '';
  try {
    const correoAbee = props.getProperty('ABEE_CORREO');
    if (!correoAbee) throw new Error('falta la propiedad ABEE_CORREO');
    GmailApp.createDraft(correoAbee, asuntoAbee, 'Hola Baltazar,\n\nEstos productos llegaron a nuestro stock de seguridad (' + INV_STOCK_SEGURIDAD +
      ' unidades o menos):\n\n' + lineasAbee.join('\n') + '\n\n¿Me los pueden dejar en 0 en su sistema, para que no se sigan vendiendo en Shopify ni en MercadoLibre? ' +
      'Las unidades que quedan las dejamos reservadas; les aviso cuando se puedan volver a publicar.\n\nGracias,\nCarlos');
    borrador = 'Te dejé en Gmail un BORRADOR para ABEE pidiendo dejarlos en 0 (asunto "' + asuntoAbee + '"). Revísalo y envíalo.';
  } catch (e) { borrador = 'No pude crear el borrador para ABEE (' + e.message + '): pídeles por correo que los dejen en 0.'; }
  const cuerpo = 'Estos productos llegaron al stock de seguridad (' + INV_STOCK_SEGURIDAD + ' unidades o menos):\n\n' + lineas.join('\n') +
    '\n\nQué hacer ahora: pedirle a ABEE que los deje en 0 en su sistema, y mientras tanto pausar o poner en 0 a mano la publicación de MercadoLibre (su stock puede venir atrasado respecto de Shopify).\n' + borrador + '\n\n' +
    'Aviso automático de HB Control (revisión horaria de inventario). Se repite solo si el producto se repone y vuelve a bajar.';
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'HB Control: stock de seguridad — ' + nuevos.map(f => f[1]).join(', '), cuerpo);
}

// Crea (una sola vez) el activador horario.
function activarInventarioDiario() {
  ScriptApp.getProjectTriggers()
    .filter(tr => tr.getHandlerFunction() === 'snapshotInventario')
    .forEach(tr => ScriptApp.deleteTrigger(tr));
  ScriptApp.newTrigger('snapshotInventario').timeBased().everyHours(1).create();
  console.log('Activador horario de snapshotInventario creado.');
}

// ── internos ────────────────────────────────────────────────

// Unidades fuera de ABEE por SKU (suma de todas las ubicaciones). Crea la hoja si no existe.
function _stockExterno_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = ss.getSheetByName(H_STOCK_EXT);
  if (!hoja) {
    hoja = ss.insertSheet(H_STOCK_EXT);
    hoja.appendRow(['SKU', 'Ubicación', 'Unidades', 'Actualizado', 'Nota']);
    hoja.setFrozenRows(1);
    return {};
  }
  const out = {};
  hoja.getDataRange().getValues().slice(1).forEach(r => {
    const sku = String(r[0] || '').trim();
    const u = Number(r[2]) || 0;
    if (sku && u) out[sku] = (out[sku] || 0) + u;
  });
  return out;
}

// Stock disponible por SKU en Shopify (suma de ubicaciones). Si un SKU aparece en
// más de una variante, se toma el mayor (misma existencia física).
function _stockShopify_() {
  const out = { stock: {}, nombre: {}, marca: {}, errores: [] };
  SHOPIFY_TIENDAS.forEach(t => {
    try {
      const token = _shopifyToken_(t);
      if (!token) return;
      const q = 'query($c:String){productVariants(first:100,after:$c){pageInfo{hasNextPage endCursor} ' +
        'nodes{sku inventoryQuantity product{title status vendor}}}}';
      let cursor = null;
      for (let page = 0; page < 20; page++) {
        const r = UrlFetchApp.fetch('https://' + t.shop + '.myshopify.com/admin/api/' + SHOPIFY_API_VERSION + '/graphql.json', {
          method: 'post', contentType: 'application/json',
          headers: { 'X-Shopify-Access-Token': token },
          payload: JSON.stringify({ query: q, variables: { c: cursor } }),
          muteHttpExceptions: true,
        });
        const j = JSON.parse(r.getContentText());
        if (r.getResponseCode() !== 200 || j.errors) throw new Error(JSON.stringify(j.errors || r.getContentText()).slice(0, 200));
        const pv = j.data.productVariants;
        pv.nodes.forEach(n => {
          const sku = String(n.sku || '').trim();
          if (!sku || !n.product || n.product.status === 'ARCHIVED') return;
          const q = Number(n.inventoryQuantity) || 0;
          out.stock[sku] = Math.max(out.stock[sku] === undefined ? -Infinity : out.stock[sku], q);
          out.nombre[sku] = n.product.title;
          out.marca[sku] = t.nombre === 'Montana' ? 'Montana Grills' : 'MemoKoala';
        });
        if (!pv.pageInfo.hasNextPage) break;
        cursor = pv.pageInfo.endCursor;
      }
    } catch (e) {
      out.errores.push(t.nombre + ': ' + e.message);
    }
  });
  return out;
}

// Stock disponible por SKU en MercadoLibre (publicaciones activas y pausadas).
// Varias publicaciones del mismo SKU comparten el stock de ABEE → se toma el mayor entre las
// ACTIVAS (una pausada puede tener stock desactualizado); si no hay activas, entre las pausadas.
function _stockML_() {
  const out = { stock: {}, nombre: {}, publicaciones: {} };
  const activo = {};
  const uid = PropertiesService.getScriptProperties().getProperty('ML_USER_ID');
  const ids = [];
  ['active', 'paused'].forEach(status => {
    for (let offset = 0; offset < 1000; offset += 50) {
      const j = _mlGet_('/users/' + uid + '/items/search?status=' + status + '&limit=50&offset=' + offset);
      (j.results || []).forEach(id => ids.push(id));
      if (!j.results || j.results.length < 50) break;
    }
  });
  const skuDe = x => {
    const a = (x.attributes || []).find(at => at.id === 'SELLER_SKU');
    return String((a && a.value_name) || x.seller_custom_field || '').trim();
  };
  for (let i = 0; i < ids.length; i += 20) {
    const grupo = ids.slice(i, i + 20), atr = '&attributes=id,title,status,available_quantity,seller_custom_field,attributes,variations';
    let lote;
    // La consulta múltiple a veces responde HTTP 410 (dic-2026: falló 15 de 21 días y dejó el inventario sin dato ML).
    // Si falla, se piden las publicaciones una por una y se saltan solo las que fallen.
    try { lote = _mlGet_('/items?ids=' + grupo.join(',') + atr); }
    catch (e) {
      lote = [];
      grupo.forEach(id => { try { lote.push({ code: 200, body: _mlGet_('/items/' + id + '?' + atr.slice(1)) }); } catch (x) { out.fallidas = (out.fallidas || 0) + 1; } });
      if (!lote.length) throw e;
    }
    lote.forEach(r => {
      const it = r.body || {};
      const filas = (it.variations && it.variations.length)
        ? it.variations.map(v => ({ sku: skuDe(v), q: v.available_quantity }))
        : [{ sku: skuDe(it), q: it.available_quantity }];
      filas.forEach(f => {
        if (!f.sku) return;
        const q = Number(f.q) || 0;
        const act = it.status === 'active';
        if (act && !activo[f.sku]) { activo[f.sku] = true; delete out.stock[f.sku]; }   // descarta lo leído de pausadas
        if (!act && activo[f.sku]) { out.publicaciones[f.sku] = (out.publicaciones[f.sku] || 0) + 1; return; }
        out.stock[f.sku] = Math.max(out.stock[f.sku] === undefined ? -Infinity : out.stock[f.sku], q);
        out.nombre[f.sku] = out.nombre[f.sku] || it.title;
        out.publicaciones[f.sku] = (out.publicaciones[f.sku] || 0) + 1;
      });
    });
  }
  return out;
}
