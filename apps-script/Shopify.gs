// =============================================================
// HOUSEBRANDS ERP — Shopify.gs
// Sincronización automática de pedidos Shopify → Libro_Ventas (Admin API).
// Reemplaza la importación manual de CSV de Shopify.
//
// Reutiliza las mismas reglas de procesarShopify(): COSTOS_SKU, NOMBRES_SKU,
// IVA, TASA_MP, _marcaSH, _claves (clave orden|Shopify|sku) y _formato.
// Una venta importada por API queda idéntica a una importada por CSV,
// salvo la columna Origen = 'Shopify_API'.
//
// Credenciales por tienda (Propiedades del script, nunca en el código):
//   SHOPIFY_MK_CLIENT_ID / SHOPIFY_MK_CLIENT_SECRET   → MemoKoala
//   SHOPIFY_MG_CLIENT_ID / SHOPIFY_MG_CLIENT_SECRET   → Montana
// Si faltan las de una tienda, esa tienda se omite.
// =============================================================

const SHOPIFY_API_VERSION = '2026-07';
const SHOPIFY_DIAS_SYNC   = 45;   // ventana que se revisa en cada corrida (la deduplicación evita repetidos)
const SHOPIFY_TIENDAS = [
  { key: 'MK', shop: 'fe487a-33',    nombre: 'MemoKoala' },
  { key: 'MG', shop: 'montana-9727', nombre: 'Montana'   },
];

// Corrida automática (la llama el activador horario). No muestra alertas.
function syncShopify() {
  const lock = LockService.getScriptLock();
  // Si otra corrida tiene el candado, se informa como error: antes volvía en silencio y Estado_Sync lo marcaba OK.
  if (!lock.tryLock(30000)) throw new Error('otra sincronización en curso, no se pudo correr');
  try {
    const res = SHOPIFY_TIENDAS.map(t => _syncTienda_(t));
    // Anuncios y mailing en el recorrido de cada pedido (últimos 60 días). Si falla, la venta ya quedó registrada.
    let rec;
    try { rec = completarRecorrido(Utilities.formatDate(new Date(Date.now() - 60 * 864e5), 'America/Santiago', 'yyyy-MM-dd')); }
    catch (e) { rec = 'recorrido sin completar (' + e.message + ')'; }
    const txt = res.map(r => r.tienda + ': ' + r.msg).join(' | ') + ' | ' + rec;
    PropertiesService.getScriptProperties().setProperty('SHOPIFY_ULTIMA_SYNC',
      Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd HH:mm') + ' — ' + txt);
    console.log(txt);
    // Un error en una tienda se propaga para que Estado_Sync lo registre (antes quedaba como OK).
    const malas = res.filter(r => /^ERROR/.test(r.msg));
    if (malas.length) throw new Error(malas.map(r => r.tienda + ': ' + r.msg).join(' | '));
    return res;
  } finally {
    lock.releaseLock();
  }
}

// Para ejecutar a mano desde el menú: muestra el resultado.
function syncShopifyManual() {
  let txt;
  try { txt = (syncShopify() || []).map(r => r.tienda + ': ' + r.msg).join('\n'); }
  catch (e) { txt = e.message; }
  SpreadsheetApp.getUi().alert('Sincronización Shopify', txt, SpreadsheetApp.getUi().ButtonSet.OK);
}

// Prueba de conexión: no escribe nada, solo cuenta pedidos recientes por tienda.
function probarShopify() {
  const out = SHOPIFY_TIENDAS.map(t => {
    try {
      const token = _shopifyToken_(t);
      if (!token) return t.nombre + ': sin credenciales';
      const pedidos = _shopifyPedidos_(t, token, 7);
      return t.nombre + ': OK, ' + pedidos.length + ' pedidos en 7 días' + (pedidos[0] ? ' (último ' + pedidos[pedidos.length - 1].name + ')' : '');
    } catch (e) {
      return t.nombre + ': ERROR ' + e.message;
    }
  });
  console.log(out.join('\n'));
  return out;
}

// Crea (una sola vez) el activador que corre syncShopify cada hora.
function activarSyncShopifyHorario() {
  ScriptApp.getProjectTriggers()
    .filter(tr => tr.getHandlerFunction() === 'syncShopify')
    .forEach(tr => ScriptApp.deleteTrigger(tr));
  ScriptApp.newTrigger('syncShopify').timeBased().everyHours(1).create();
  console.log('Activador horario de syncShopify creado.');
}

// ── internos ────────────────────────────────────────────────

function _syncTienda_(t) {
  try {
    const token = _shopifyToken_(t);
    if (!token) return { tienda: t.nombre, msg: 'omitida (sin credenciales)' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let hojaV = ss.getSheetByName(H_VENTAS);
    if (!hojaV) { hojaV = ss.insertSheet(H_VENTAS); _encabezados(hojaV); }
    const pedidos = _shopifyPedidos_(t, token, SHOPIFY_DIAS_SYNC);

    // Pedidos cancelados o reembolsados completos después de registrados → Ventas_Anuladas.
    const anulados = new Set();
    pedidos.forEach(o => {
      const fin = String(o.displayFinancialStatus || '').toLowerCase();
      if (o.cancelledAt || fin === 'refunded' || fin === 'voided') {
        (o.lineItems.nodes || []).forEach(li => anulados.add(o.name + '|Shopify|' + String(li.sku || '').trim()));
      }
    });
    const nAnul = _anularFilas_(hojaV, k => anulados.has(k), 'Cancelado/reembolsado en Shopify ' + t.nombre);
    const claves = _claves(hojaV);

    const rows = [];
    let dup = 0, omit = 0;

    pedidos.forEach(o => {
      const fin = String(o.displayFinancialStatus || '').toLowerCase();
      if (o.test || o.cancelledAt || fin === 'refunded' || fin === 'voided') { omit++; return; }

      const fecha = new Date(o.processedAt || o.createdAt);
      const mes = Number(Utilities.formatDate(fecha, 'America/Santiago', 'M'));
      const anio = Number(Utilities.formatDate(fecha, 'America/Santiago', 'yyyy'));
      // Envío realmente cobrado al cliente (después de descuentos de envío y devoluciones),
      // igual a "Cargos de envío" en los informes de Shopify. totalShippingPriceSet es el precio
      // de lista del envío y queda inflado cuando hay envío gratis por descuento.
      const envioTotal = _envioCobrado_(o);
      const dir = o.billingAddress || o.shippingAddress || {};
      const extra = _shopifyExtra_(o, fecha);

      (o.lineItems.nodes || []).forEach((li, idx) => {
        const sku = String(li.sku || '').trim();
        const itemNom = String(li.name || '').trim();
        const clave = o.name + '|Shopify|' + sku;
        if (claves.has(clave)) { dup++; return; }

        const qty = Number(li.quantity) || 1;
        const precioUnit = _monto_(li.originalUnitPriceSet);
        const precioTotal = precioUnit * qty;
        const descuento = _descuentoLinea_(li);   // incluye los códigos aplicados al pedido completo
        const precioBruto = precioTotal - descuento;
        const costoUnit = COSTOS_SKU[sku] || 0;
        const costoTotal = costoUnit * qty;
        const margenB = precioBruto - costoTotal * IVA;
        const margenPct = precioBruto > 0 ? Math.round((margenB / precioBruto) * 10000) / 100 : 0;
        const cargoMP = Math.round(precioBruto * TASA_MP);
        // Igual que el CSV: envío y código de descuento solo en la primera línea del pedido.
        const envio = idx === 0 ? envioTotal : 0;
        const discCode = idx === 0 ? String(o.discountCode || '') : '';
        const marca = _marcaSH(String(li.vendor || '').toLowerCase(), sku, itemNom);

        rows.push([
          Utilities.formatDate(fecha, 'America/Santiago', 'yyyy-MM-dd'),
          mes, MESES[mes - 1], anio,
          marca, 'Shopify', o.name, sku,
          NOMBRES_SKU[sku] || itemNom, qty,
          precioUnit, precioBruto,
          envio, cargoMP, discCode, descuento, precioBruto - cargoMP,
          costoUnit, costoTotal,
          margenB, margenPct,
          String(dir.city || ''), String(dir.province || ''), String(dir.countryCodeV2 || ''),
          new Date(), 'Shopify_API',
        ].concat(extra));
        claves.add(clave);
      });
    });

    if (rows.length > 0) {
      _avisarSinCosto_(rows, 'Shopify ' + t.nombre);
      _asegurarEncabezadosExtra_(hojaV);
      const ul = hojaV.getLastRow();
      hojaV.getRange(ul + 1, 1, rows.length, rows[0].length).setValues(rows);
      _formato(hojaV, ul + 1, rows.length);
    }
    // El origen se completa después: si algo falla aquí, las ventas ya quedaron registradas.
    let nOrigen;
    try { nOrigen = _completarOrigen_(hojaV, pedidos) + ' orígenes completados'; }
    catch (e) { nOrigen = 'origen sin completar (' + e.message + ')'; console.log(t.nombre + ': ' + nOrigen); }
    return { tienda: t.nombre, msg: rows.length + ' líneas nuevas, ' + dup + ' ya existían, ' + omit + ' pedidos omitidos, ' + nAnul + ' líneas anuladas, ' + nOrigen };
  } catch (e) {
    return { tienda: t.nombre, msg: 'ERROR ' + e.message };
  }
}

function _shopifyToken_(t) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHOPIFY_' + t.key + '_CLIENT_ID');
  const secret = props.getProperty('SHOPIFY_' + t.key + '_CLIENT_SECRET');
  if (!id || !secret) return null;

  // Los tokens duran 24 h: se guardan en caché 6 h (máximo de CacheService).
  const cache = CacheService.getScriptCache();
  const ck = 'shopify_token_' + t.key;
  const cached = cache.get(ck);
  if (cached) return cached;

  const r = UrlFetchApp.fetch('https://' + t.shop + '.myshopify.com/admin/oauth/access_token', {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: { grant_type: 'client_credentials', client_id: id, client_secret: secret },
    muteHttpExceptions: true,
  });
  if (r.getResponseCode() !== 200) throw new Error('token HTTP ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  const token = JSON.parse(r.getContentText()).access_token;
  cache.put(ck, token, 6 * 60 * 60); // máximo permitido por CacheService (6 h)
  return token;
}

function _shopifyPedidos_(t, token, dias) {
  const desde = Utilities.formatDate(new Date(Date.now() - dias * 864e5), 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");
  const query = 'query($c:String,$q:String){orders(first:100,after:$c,query:$q,sortKey:CREATED_AT){' +
    'pageInfo{hasNextPage endCursor} nodes{name createdAt processedAt cancelledAt test displayFinancialStatus discountCode ' +
    'totalShippingPriceSet{shopMoney{amount}} currentShippingPriceSet{shopMoney{amount}} billingAddress{city province countryCodeV2} shippingAddress{city province provinceCode countryCodeV2} ' +
    'email sourceName paymentGatewayNames shippingLine{title} ' +
    'customerJourneySummary{ready customerOrderIndex firstVisit{source utmParameters{source medium campaign}} lastVisit{source utmParameters{source medium campaign}}} ' +
    'lineItems(first:50){nodes{sku name vendor quantity originalUnitPriceSet{shopMoney{amount}} totalDiscountSet{shopMoney{amount}} discountAllocations{allocatedAmountSet{shopMoney{amount}}}}}}}}';
  const out = [];
  let cursor = null;
  for (let page = 0; page < 50; page++) {
    const r = UrlFetchApp.fetch('https://' + t.shop + '.myshopify.com/admin/api/' + SHOPIFY_API_VERSION + '/graphql.json', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'X-Shopify-Access-Token': token },
      payload: JSON.stringify({ query: query, variables: { c: cursor, q: 'created_at:>=' + desde } }),
      muteHttpExceptions: true,
    });
    if (r.getResponseCode() !== 200) throw new Error('GraphQL HTTP ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
    const j = JSON.parse(r.getContentText());
    if (j.errors) throw new Error(JSON.stringify(j.errors).slice(0, 300));
    const ord = j.data.orders;
    ord.nodes.forEach(n => out.push(n));
    if (!ord.pageInfo.hasNextPage) break;
    cursor = ord.pageInfo.endCursor;
  }
  return out;
}

// Columnas de análisis: Hora, Cliente, Fuente, Campaña, N° compra cliente, Medio de pago, Despacho, Región código.
function _shopifyExtra_(o, fecha) {
  const origen = _origenShopify_(o);
  return [
    Utilities.formatDate(fecha, 'America/Santiago', 'HH:mm'),
    _clienteId_('SH-', o.email),
    origen[0], origen[1], origen[2],
    (o.paymentGatewayNames || []).join(', '),
    String((o.shippingLine || {}).title || ''),
    _regionCod_((o.shippingAddress || {}).provinceCode),
  ];
}

// [Fuente, Campaña, N° compra cliente]. Shopify calcula el recorrido del cliente unos minutos
// después del pedido (customerJourneySummary.ready). Mientras no esté listo, un pedido web queda
// con Fuente vacía, NO como "Directo": _completarOrigen_ la llena en una corrida posterior.
// (Hasta el 16-dic-2026 se grababa "Directo" en la primera corrida y quedaba así: ~90% de los
// pedidos Shopify aparecían como Directo aunque Shopify los atribuía a Instagram.)
function _origenShopify_(o) {
  const cj = o.customerJourneySummary || {};
  const web = o.sourceName === 'web';
  if (!cj.ready) return [web ? '' : String(o.sourceName || ''), '', ''];
  const visita = cj.firstVisit || cj.lastVisit || {};
  const utm = ((cj.lastVisit || {}).utmParameters) || ((cj.firstVisit || {}).utmParameters) || {};
  return [
    String(visita.source || (web ? 'Directo' : o.sourceName || '')),
    [utm.source, utm.medium, utm.campaign].filter(Boolean).join(' / '),
    cj.customerOrderIndex || '',
  ];
}

// Completa Fuente, Campaña y N° compra cliente (columnas 29 a 31) en las ventas Shopify que se
// guardaron antes de que el recorrido estuviera listo. Corre en cada sincronización sobre los
// últimos SHOPIFY_DIAS_SYNC días. Solo toca filas con N° compra cliente vacío; no toca nada más.
function _completarOrigen_(hojaV, pedidos) {
  const listo = {};
  pedidos.forEach(o => { if ((o.customerJourneySummary || {}).ready) listo[o.name] = _origenShopify_(o); });
  const n = hojaV.getLastRow() - 1;
  if (n < 1) return 0;
  const datos = hojaV.getRange(2, 6, n, 26).getValues();   // columnas 6 (Canal) a 31 (N° compra cliente)
  let filas = 0;
  datos.forEach((r, i) => {
    const nuevo = listo[String(r[1])];
    if (r[0] !== 'Shopify' || !nuevo || (r[25] !== '' && r[25] !== null)) return;
    if (String(r[23]) === nuevo[0] && String(r[24]) === nuevo[1] && nuevo[2] === '') return;   // sin cambios
    hojaV.getRange(i + 2, 29, 1, 3).setValues([nuevo]);
    filas++;
  });
  return filas;
}

// Ejecutar a mano: corrige el origen de las ventas Shopify de los últimos `dias` (sin argumento,
// desde el 1-jul-2026, todo el segundo semestre) que quedaron como "Directo" sin serlo.
// La sincronización automática solo revisa los últimos SHOPIFY_DIAS_SYNC días.
function corregirOrigenShopify(dias) {
  dias = Number(dias) || Math.ceil((Date.now() - new Date('2026-07-01T00:00:00-04:00').getTime()) / 864e5) + 1;
  const hojaV = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(H_VENTAS);
  const res = SHOPIFY_TIENDAS.map(t => {
    const token = _shopifyToken_(t);
    return token ? t.nombre + ': ' + _completarOrigen_(hojaV, _shopifyPedidos_(t, token, dias)) : t.nombre + ': sin credenciales';
  });
  const msg = 'Origen Shopify corregido (' + dias + ' días) — ' + res.join(' | ');
  console.log(msg);
  return msg;
}

// Ejecutar a mano: completa Fuente y Campaña de las ventas Shopify antiguas (cargadas por CSV,
// sin origen) con la atribución de último clic de los informes de Shopify (ShopifyQL, permiso
// read_reports). La API de pedidos solo entrega los últimos 60 días; los informes, todo el historial.
// Solo llena filas con Fuente vacía; no toca nada más. Sin argumento: desde el 1-ene-2026.
function completarOrigenHistorico(desde) {
  desde = desde || '2026-01-01';
  const hasta = Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd');
  const origen = {};
  SHOPIFY_TIENDAS.forEach(t => {
    const token = _shopifyToken_(t);
    if (!token) return;
    const q = 'FROM sales SHOW orders GROUP BY order_name, referrer_url, utm_source, utm_medium, utm_campaign ' +
      'WITH LAST_CLICK_ATTRIBUTION SINCE ' + desde + ' UNTIL ' + hasta + ' LIMIT 5000';
    const body = { query: 'query($q:String!){shopifyqlQuery(query:$q){tableData{columns{name} rows} parseErrors}}', variables: { q: q } };
    const r = UrlFetchApp.fetch('https://' + t.shop + '.myshopify.com/admin/api/' + SHOPIFY_API_VERSION + '/graphql.json', {
      method: 'post', contentType: 'application/json', headers: { 'X-Shopify-Access-Token': token },
      payload: JSON.stringify(body), muteHttpExceptions: true,
    });
    if (r.getResponseCode() !== 200) throw new Error(t.nombre + ' ShopifyQL HTTP ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 160));
    const j = JSON.parse(r.getContentText());
    if (j.errors) throw new Error(t.nombre + ': ' + JSON.stringify(j.errors).slice(0, 200));
    const res = j.data && j.data.shopifyqlQuery;
    if (!res) throw new Error(t.nombre + ': sin respuesta de ShopifyQL');
    if (res.parseErrors && res.parseErrors.length) throw new Error(t.nombre + ' ShopifyQL: ' + JSON.stringify(res.parseErrors).slice(0, 200));
    const cols = (res.tableData.columns || []).map(c => c.name);
    const rows = res.tableData.rows || [];
    const cPed = cols.find(c => /^orders/.test(c)) || 'orders';   // con atribución el nombre puede llevar sufijo
    console.log(t.nombre + ': ' + rows.length + ' filas; columnas ' + cols.join(', ') + (rows[0] ? '; ej. ' + JSON.stringify(rows[0]).slice(0, 200) : ''));
    rows.forEach(f => {
      const v = n => { const i = cols.indexOf(n); const x = Array.isArray(f) ? f[i] : f[n]; return (x === null || x === undefined || x === 'Ninguno') ? '' : String(x).trim(); };
      if (!(Number(v(cPed)) > 0) || !v('order_name')) return;   // la fila con el pedido acreditado (último clic)
      origen[v('order_name')] = _origenInforme_(v('referrer_url'), v('utm_source'), v('utm_medium'), v('utm_campaign'));
    });
  });
  const hojaV = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(H_VENTAS);
  const n = hojaV.getLastRow() - 1;
  const datos = hojaV.getRange(2, 6, n, 25).getValues();   // F (Canal) … AD (Campaña)
  let filas = 0;
  datos.forEach(r => {
    const o = origen[String(r[1])];
    if (r[0] !== 'Shopify' || !o || String(r[23] || '') !== '') return;
    r[23] = o[0]; r[24] = o[1]; filas++;
  });
  if (filas) hojaV.getRange(2, 29, n, 2).setValues(datos.map(r => [r[23], r[24]]));
  const msg = 'Origen histórico Shopify: ' + filas + ' líneas completadas (' + Object.keys(origen).length + ' pedidos en los informes desde ' + desde + ')';
  console.log(msg);
  return msg;
}

// [Fuente, Campaña] con los mismos nombres que usa la sincronización (Instagram, Facebook, Google, Directo…).
function _origenInforme_(ref, src, med, camp) {
  const host = String(ref || '').replace(/^https?:\/\//, '').replace(/^www\./, '').split('/')[0].toLowerCase();
  let f;
  if (/instagram/.test(host)) f = 'Instagram';
  else if (/facebook|fb\.com/.test(host)) f = 'Facebook';
  else if (/google/.test(host)) f = 'Google';
  else if (/yahoo/.test(host)) f = 'Yahoo';
  else if (/bing/.test(host)) f = 'Bing';
  else if (host && !/memokoala\.com|montanagrills\.cl/.test(host)) f = host;
  else if (/^(facebook|fb)$/i.test(src)) f = 'Facebook';
  else if (/^(ig|instagram)$/i.test(src)) f = 'Instagram';
  else if (/email/i.test(src)) f = 'Email';
  else f = 'Directo';
  return [f, [src, med, camp].filter(Boolean).join(' / ')];
}

// ── Recorrido del cliente: qué anuncios o correos tocó antes de comprar ──
// Columna AI (35) de Libro_Ventas, "Anuncio en el recorrido": canales pagados o de mailing que aparecen en
// CUALQUIER clic del recorrido del pedido (modelo "cualquier clic" de Shopify), aunque la compra haya sido
// días después y el último clic fuera orgánico o directo. Valores: "Meta Ads", "Google Ads", "Email", o
// varios separados por " + ". Vacío = ningún clic etiquetado como anuncio o correo.
const COL_RECORRIDO = 35;
const ENC_RECORRIDO = 'Anuncio en el recorrido';

function _etiquetaPaga_(src, med) {
  const s = String(src || '').toLowerCase().trim(), m = String(med || '').toLowerCase().trim();
  if (/^(facebook|fb|instagram|ig|meta|an)$/.test(s) && /^(paid|cpc|ads?|paidsocial|paid_social)\b/.test(m)) return 'Meta Ads';
  if (s === 'google' && /^(cpc|paid|ppc)\b/.test(m)) return 'Google Ads';
  if (/klaviyo|email|mailchimp|shopify_email/.test(s) || m === 'email') return 'Email';
  return '';
}

function _shopifyQL_(t, token, q) {
  const body = { query: 'query($q:String!){shopifyqlQuery(query:$q){tableData{columns{name} rows} parseErrors}}', variables: { q: q } };
  const r = UrlFetchApp.fetch('https://' + t.shop + '.myshopify.com/admin/api/' + SHOPIFY_API_VERSION + '/graphql.json', {
    method: 'post', contentType: 'application/json', headers: { 'X-Shopify-Access-Token': token },
    payload: JSON.stringify(body), muteHttpExceptions: true,
  });
  if (r.getResponseCode() !== 200) throw new Error(t.nombre + ' ShopifyQL HTTP ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 160));
  const j = JSON.parse(r.getContentText());
  if (j.errors) throw new Error(t.nombre + ': ' + JSON.stringify(j.errors).slice(0, 200));
  const res = j.data && j.data.shopifyqlQuery;
  if (!res) throw new Error(t.nombre + ': sin respuesta de ShopifyQL');
  if (res.parseErrors && res.parseErrors.length) throw new Error(t.nombre + ' ShopifyQL: ' + JSON.stringify(res.parseErrors).slice(0, 200));
  const cols = (res.tableData.columns || []).map(c => c.name);
  return { cols: cols, rows: res.tableData.rows || [] };
}

// Ejecutar a mano para el historial (sin argumento: desde el 1-ene-2026). La sincronización horaria
// lo corre sola para los últimos 60 días. Reescribe la columna AI solo en los pedidos que Shopify informa.
function completarRecorrido(desde) {
  desde = desde || '2026-01-01';
  const hasta = Utilities.formatDate(new Date(), 'America/Santiago', 'yyyy-MM-dd');
  const rec = {};
  SHOPIFY_TIENDAS.forEach(t => {
    const token = _shopifyToken_(t);
    if (!token) return;
    const q = 'FROM sales SHOW orders GROUP BY order_name, utm_source, utm_medium, utm_campaign ' +
      'WITH ANY_CLICK_ATTRIBUTION SINCE ' + desde + ' UNTIL ' + hasta + ' LIMIT 10000';
    const d = _shopifyQL_(t, token, q);
    const cPed = d.cols.find(c => /^orders/.test(c)) || 'orders';
    console.log(t.nombre + ' recorrido: ' + d.rows.length + ' filas; columnas ' + d.cols.join(', ') + (d.rows[0] ? '; ej. ' + JSON.stringify(d.rows[0]).slice(0, 200) : ''));
    d.rows.forEach(f => {
      const v = n => { const i = d.cols.indexOf(n); const x = Array.isArray(f) ? f[i] : f[n]; return (x === null || x === undefined || x === 'Ninguno') ? '' : String(x).trim(); };
      const ped = v('order_name');
      if (!ped || !(Number(v(cPed)) > 0)) return;
      if (!rec[ped]) rec[ped] = {};
      const e = _etiquetaPaga_(v('utm_source'), v('utm_medium'));
      if (e) rec[ped][e] = 1;
    });
  });
  const hojaV = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(H_VENTAS);
  if (hojaV.getMaxColumns() < COL_RECORRIDO) hojaV.insertColumnsAfter(hojaV.getMaxColumns(), COL_RECORRIDO - hojaV.getMaxColumns());
  const enc = hojaV.getRange(1, COL_RECORRIDO);
  if (String(enc.getValue()) !== ENC_RECORRIDO) enc.setValue(ENC_RECORRIDO).setFontWeight('bold');
  const n = hojaV.getLastRow() - 1;
  if (n < 1) return 'sin filas';
  const clave = hojaV.getRange(2, 6, n, 2).getValues();   // F (Canal), G (N° orden)
  const col = hojaV.getRange(2, COL_RECORRIDO, n, 1).getValues();
  let filas = 0, conMeta = 0;
  clave.forEach((r, i) => {
    const o = rec[String(r[1])];
    if (r[0] !== 'Shopify' || !o) return;
    const val = ['Meta Ads', 'Google Ads', 'Email'].filter(k => o[k]).join(' + ');
    if (String(col[i][0] || '') !== val) { col[i][0] = val; filas++; }
    if (o['Meta Ads']) conMeta++;
  });
  if (filas) hojaV.getRange(2, COL_RECORRIDO, n, 1).setValues(col);
  const msg = 'Recorrido: ' + Object.keys(rec).length + ' pedidos desde ' + desde + ', ' + filas + ' líneas actualizadas, ' + conMeta + ' líneas con Meta Ads en el recorrido';
  console.log(msg);
  return msg;
}

function _envioCobrado_(o) {
  return o.currentShippingPriceSet ? _monto_(o.currentShippingPriceSet) : _monto_(o.totalShippingPriceSet);
}

// Ejecutar a mano UNA vez después de actualizar este archivo: corrige la columna Envío de las
// ventas Shopify ya registradas (las que se cargaron con el precio de lista del envío).
// Solo toca la columna Envío; no cambia ventas, márgenes ni comisiones. Devuelve el resumen.
function corregirEnviosShopify(dias) {
  dias = Number(dias) || 90;
  const real = {};
  SHOPIFY_TIENDAS.forEach(t => {
    const token = _shopifyToken_(t);
    if (!token) return;
    _shopifyPedidos_(t, token, dias).forEach(o => { real[o.name] = _envioCobrado_(o); });
  });
  const hojaV = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(H_VENTAS);
  const n = hojaV.getLastRow() - 1;
  if (n < 1) return 'sin filas';
  const datos = hojaV.getRange(2, 1, n, 13).getValues();   // hasta la columna Envío (13)
  const visto = {};
  let filas = 0, antes = 0, despues = 0;
  datos.forEach((r, i) => {
    const orden = String(r[6]);
    if (r[5] !== 'Shopify' || !(orden in real)) return;
    const nuevo = visto[orden] ? 0 : real[orden];   // el envío va solo en la primera línea del pedido
    visto[orden] = true;
    const viejo = Number(r[12]) || 0;
    if (viejo !== nuevo) {
      hojaV.getRange(i + 2, 13).setValue(nuevo);
      filas++; antes += viejo; despues += nuevo;
    }
  });
  const msg = 'Envío Shopify corregido en ' + filas + ' filas: $' + antes + ' → $' + despues + ' (últimos ' + dias + ' días)';
  console.log(msg);
  return msg;
}

// Descuento real de una línea. totalDiscountSet no trae los descuentos del pedido completo
// (PRIMERACOMPRA, CARRITO10…); discountAllocations sí, ya repartidos por producto (31-dic-2026).
function _descuentoLinea_(li) {
  const asignado = (li.discountAllocations || []).reduce((s, d) => s + _monto_(d.allocatedAmountSet), 0);
  return Math.max(asignado, _monto_(li.totalDiscountSet));
}

// Diciembre 2026: revisar (no escribe) y aplicar (escribe). Pedido por Charly el 31-dic-2026, solo diciembre.
function revisarDescuentosDic26() { return corregirDescuentosShopify('2026-12-01', false); }
function aplicarDescuentosDic26() { return corregirDescuentosShopify('2026-12-01', true); }
// Noviembre 2026: pedido por Charly el 31-dic-2026.
function revisarDescuentosNov26() { return corregirDescuentosShopify('2026-11-01', false, '2026-11-30', ['#1440']); }   // #1440: descuento sin código, espera OK aparte
function aplicarDescuentosNov26() { return corregirDescuentosShopify('2026-11-01', true, '2026-11-30', ['#1440']); }

// Corrige las ventas Shopify ya registradas desde una fecha que entraron sin el descuento del código.
// Toca Precio Total, Cargo MP, Descuento $, Ingreso Neto, Margen $ y Margen %. No cambia envío ni costos.
function corregirDescuentosShopify(desde, aplicar, hasta, excluir) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('hay una sincronización en curso');
  try {
    const dias = Math.ceil((Date.now() - new Date(desde + 'T00:00:00-03:00').getTime()) / 864e5) + 2;
    const real = {};
    SHOPIFY_TIENDAS.forEach(t => {
      const token = _shopifyToken_(t);
      if (!token) throw new Error(t.nombre + ': sin credenciales');
      _shopifyPedidos_(t, token, dias).forEach(o => (o.lineItems.nodes || []).forEach(li => {
        const k = o.name + '|' + String(li.sku || '').trim();
        if (!(k in real)) real[k] = { d: _descuentoLinea_(li), bruto: _monto_(li.originalUnitPriceSet) * (Number(li.quantity) || 1) };
      }));
    });
    const hojaV = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(H_VENTAS);
    const n = hojaV.getLastRow() - 1;
    const datos = hojaV.getRange(2, 1, n, 26).getValues();
    const num = v => typeof v === 'number' ? v : Number(String(v).replace(/[^\d-]/g, '')) || 0;
    const lineas = [], pedidos = {};
    let total = 0;
    datos.forEach((r, i) => {
      if (r[5] !== 'Shopify' || r[25] !== 'Shopify_API') return;
      const f = r[0] instanceof Date ? Utilities.formatDate(r[0], 'America/Santiago', 'yyyy-MM-dd') : String(r[0]).slice(0, 10);
      if (f < desde || (hasta && f > hasta) || (excluir || []).indexOf(String(r[6])) >= 0) return;
      const x = real[r[6] + '|' + String(r[7]).trim()];
      if (!x) { lineas.push('SIN DATO fila ' + (i + 2) + ' ' + r[6] + ' ' + r[7] + ' cód ' + r[14]); return; }
      if (!(x.d > 0) || num(r[15]) === x.d) return;
      if (num(r[11]) !== x.bruto) { lineas.push('OMITIDA fila ' + (i + 2) + ' ' + r[6] + ': precio ' + num(r[11]) + ' distinto de ' + x.bruto); return; }
      const bruto = x.bruto - x.d, cargo = Math.round(bruto * TASA_MP), margen = bruto - num(r[18]) * IVA;
      if (aplicar) {
        hojaV.getRange(i + 2, 12).setValue(bruto);
        hojaV.getRange(i + 2, 14).setValue(cargo);
        hojaV.getRange(i + 2, 16, 1, 2).setValues([[x.d, bruto - cargo]]);
        hojaV.getRange(i + 2, 20, 1, 2).setValues([[margen, bruto > 0 ? Math.round(margen / bruto * 10000) / 100 : 0]]);
      }
      total += x.d; pedidos[r[6]] = true;
      lineas.push('fila ' + (i + 2) + ' ' + r[6] + ' ' + r[7] + ': ' + x.bruto + ' - ' + x.d + ' = ' + bruto);
    });
    const msg = (aplicar ? 'APLICADO' : 'SOLO REVISIÓN') + ': ' + Object.keys(pedidos).length + ' pedidos, descuento total $' + total;
    console.log(lineas.join('\n') + '\n' + msg);
    return msg;
  } finally {
    lock.releaseLock();
  }
}

function _monto_(set) {
  return set && set.shopMoney ? Math.round(Number(set.shopMoney.amount) || 0) : 0;
}
