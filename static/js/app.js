const $ = (selector, root = document) => root.querySelector(selector);
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];
const state = { orders: [], currentOrder: null, alerts: [], page: 'dashboard', aiAction: 'report', mode: 'Sin datos' };

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
}
function formatDate(value) {
  if (!value) return 'No disponible';
  const raw = String(value);
  // Las fechas del Excel son fechas sin hora. Se construyen en hora local para
  // evitar que el navegador las muestre como el día anterior por zona horaria.
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) {
    const [y, m, d] = raw.split('-').map(Number);
    const localDate = new Date(y, m - 1, d);
    return new Intl.DateTimeFormat('es-CO', {dateStyle:'medium'}).format(localDate);
  }
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return escapeHtml(value);
  return new Intl.DateTimeFormat('es-CO', {dateStyle:'short', timeStyle:'short'}).format(date);
}
function formatNumber(value) {
  if (value === null || value === undefined || value === '') return '—';
  return new Intl.NumberFormat('es-CO', {maximumFractionDigits: 3}).format(Number(value));
}
function minutesSince(value) {
  if (!value) return null;
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return null;
  return Math.max(0, Math.floor((Date.now() - date.getTime()) / 60000));
}
function formatMinutes(value) {
  if (value === null || value === undefined || Number.isNaN(Number(value))) return 'No disponible';
  const mins = Math.max(0, Number(value));
  const hours = Math.floor(mins / 60);
  const rest = mins % 60;
  return hours ? `${hours} h ${String(rest).padStart(2,'0')} min` : `${rest} min`;
}
function stageMinutes(order) {
  return order.elapsed_minutes ?? minutesSince(order.stage_started_at);
}
function statusClass(status) {
  const text = String(status || '').toLowerCase();
  if (text.includes('demora') || text.includes('retras') || text.includes('faltante') || text.includes('error')) return 'danger';
  if (text.includes('sin novedad') || text.includes('completado') || ((text.includes('salida') && text.includes('registrada')) || text.includes('despachado') || text.includes('confirm'))) return 'success';
  if (text.includes('iniciado')) return 'info';
  if (text.includes('parcial') || text.includes('proceso') || text.includes('empaque') || text.includes('picking') || text.includes('cargue') || text.includes('pendiente') || text.includes('incidencia') || text.includes('revisión')) return 'warning';
  return 'neutral';
}
function statusBadge(status) {
  return `<span class="status-badge ${statusClass(status)}">${escapeHtml(status || 'No informado')}</span>`;
}
async function api(url, options = {}) {
  const response = await fetch(url, options);
  let data;
  try { data = await response.json(); } catch { throw new Error(`Respuesta no válida del servidor (${response.status}).`); }
  if (!response.ok) throw new Error(data.error || data.message || `Error ${response.status}`);
  return data;
}
function toast(message) {
  const el = $('#toast');
  el.textContent = message;
  el.classList.add('show');
  window.clearTimeout(toast.timer);
  toast.timer = window.setTimeout(() => el.classList.remove('show'), 3500);
}
function navigate(page) {
  state.page = page;
  $$('.page').forEach(el => el.classList.toggle('active', el.id === `page-${page}`));
  $$('.nav-item').forEach(el => el.classList.toggle('active', el.dataset.page === page));
  const active = $(`.nav-item[data-page="${page}"]`);
  $('#breadcrumbCurrent').textContent = active ? active.textContent.trim() : 'Detalle del pedido';
  $('#sidebar').classList.remove('open');
  window.scrollTo({top:0, behavior:'smooth'});
}
function applyConnectionMethod(method) {
  // SAP y Excel se muestran juntos dentro de Conexión SAP EWM.
  // El panel de carga no debe convertirse en una opción independiente del menú.
  const selector = $('#connectionMethod');
  if (selector) selector.value = 'sap';
  $('#sapConnectionPanel')?.classList.remove('hidden');
  $('#excelConnectionPanel')?.classList.remove('hidden');
  const hint = $('#connectionMethodHint');
  if (hint) hint.textContent = 'La conexión SAP y la carga del extracto Excel están disponibles en esta sección.';
}

function removeLegacyExcelNavigation() {
  // El menú lateral nunca debe incluir una entrada de carga/importación Excel.
  document.querySelectorAll('.sidebar .nav-item, .sidebar a, .sidebar button').forEach(item => {
    const label = (item.textContent || '').replace(/\\s+/g, ' ').trim().toLowerCase();
    if (/cargar archivo excel|cargar excel|importar excel|carga de excel/.test(label)) item.remove();
  });

  // La importación Excel vive exclusivamente dentro de "Conexión SAP EWM".
  // Limpia accesos heredados de versiones anteriores en cualquier zona lateral.
  document.querySelectorAll(
    '.sidebar a, .sidebar button, .sidebar [role="button"], ' +
    '.side-panel a, .side-panel button, [data-sidebar] a, [data-sidebar] button'
  ).forEach(item => {
    const label = (item.textContent || '').toLowerCase().replace(/\s+/g, ' ').trim();
    const page = String(item.dataset.page || '').toLowerCase();
    const href = String(item.getAttribute('href') || '').toLowerCase();
    const legacyExcel =
      /cargar archivo excel|cargar excel|carga de excel|importar excel|archivo excel/.test(label) ||
      ['excel', 'upload', 'import'].includes(page) ||
      /excel|upload|import/.test(href);
    if (legacyExcel && !item.closest('#page-connection')) item.remove();
  });

  // Evita que una tarjeta antigua de carga quede visible fuera de Conexión SAP EWM.
  document.querySelectorAll(
    '#excelUploadForm, #excelFile, #uploadExcelButton'
  ).forEach(control => {
    const connectionPage = control.closest('#page-connection');
    if (!connectionPage) {
      const oldPanel = control.closest('.panel, article, section, aside') || control;
      oldPanel.remove();
    }
  });
}
function setMode(mode, warning) {
  state.mode = mode || 'Sin datos';
  const isLive = state.mode === 'SAP EWM';
  const isExcel = state.mode === 'Archivo Excel';
  const label = isLive ? 'Usando datos de SAP EWM' : (isExcel ? 'Usando datos de Excel' : 'Sin datos');
  const sourceLabel = isLive ? 'Fuente: SAP EWM' : (isExcel ? 'Fuente: archivo Excel' : 'Fuente: sin datos');
  $('#modePill').innerHTML = `<span class="status-dot ${isLive || isExcel ? 'live' : ''}"></span><span>${escapeHtml(label)}</span>`;
  $('#sidebarDot').classList.toggle('live', isLive || isExcel);
  $('#sidebarMode').textContent = sourceLabel;
  $('#footerDataMode').textContent = isLive ? 'Datos de SAP EWM' : (isExcel ? 'Datos de archivo Excel · carga manual' : 'No hay datos disponibles');
  $('#demoBanner').classList.remove('hidden');
  if (isLive) {
    $('#demoBanner').innerHTML = `<span>✓</span><div><strong>Usando datos de SAP EWM</strong><p>${escapeHtml(warning || 'La información procede del servicio conectado. Consulta la fecha de la última actualización.')}</p></div>`;
  } else if (isExcel) {
    $('#demoBanner').innerHTML = `<span>▤</span><div><strong>Usando datos de archivo Excel</strong><p>${escapeHtml(warning || 'La información procede del último archivo Excel importado; no es una conexión en tiempo real con SAP.')}</p></div>`;
  } else {
    $('#demoBanner').innerHTML = `<span>ⓘ</span><div><strong>No hay datos disponibles</strong><p>${escapeHtml(warning || 'Conecta SAP EWM o importa un extracto Excel desde la sección Conexión SAP EWM para consultar pedidos.')}</p></div>`;
  }
}

function setDashboardMetricLabels(summary) {
  if (summary.data_mode === 'Sin datos') {
    const labels = [
      ['Pedidos activos', 'Sin información para mostrar'],
      ['Pedidos despachados', 'Sin información para mostrar'],
      ['Pedidos con demora', 'No se calculan sin datos'],
      ['En puerta o cargue', 'Sin información para mostrar']
    ];
    [['metricActiveLabel','metricActiveHint','metricActive'],['metricShippedLabel','metricShippedHint','metricShipped'],['metricDelayedLabel','metricDelayedHint','metricDelayed'],['metricLoadingLabel','metricLoadingHint','metricLoading']].forEach((ids, i) => {
      $(`#${ids[0]}`).textContent = labels[i][0];
      $(`#${ids[1]}`).textContent = labels[i][1];
      $(`#${ids[2]}`).textContent = '—';
    });
    $('#attentionList').innerHTML = '<div class="empty-state">No hay datos para identificar pedidos que requieran atención.</div>';
    return;
  }
  if (summary.data_mode === 'Archivo Excel') {
    const m = summary.data_metrics || {};
    $('#metricActiveLabel').textContent = 'Pedidos identificados';
    $('#metricActiveHint').textContent = 'Grupos de pedidos del archivo';
    $('#metricShippedLabel').textContent = 'Documentos distintos';
    $('#metricShippedHint').textContent = 'Documentos relacionados';
    $('#metricDelayedLabel').textContent = 'UMp identificadas';
    $('#metricDelayedHint').textContent = 'Unidades de manipulación';
    $('#metricLoadingLabel').textContent = 'Ubicaciones registradas';
    $('#metricLoadingHint').textContent = 'Ubicaciones ficticias de prueba';
    $('#metricActive').textContent = summary.total_orders ?? m.unique_customer_orders ?? '—';
    $('#metricShipped').textContent = summary.total_documents ?? m.unique_documents ?? '—';
    $('#metricDelayed').textContent = summary.total_ump ?? m.unique_ump_ids ?? '—';
    $('#metricLoading').textContent = summary.total_locations ?? m.unique_locations ?? '—';
    $('#attentionList').innerHTML = '<div class="empty-state">Las ubicaciones, UMp y pasos añadidos para pruebas son datos simulados. No se calculan demoras reales sin tiempos por etapa y límites operativos aprobados.</div>';
  } else {
    $('#metricActiveLabel').textContent = 'Pedidos activos';
    $('#metricActiveHint').textContent = 'En proceso dentro del almacén';
    $('#metricShippedLabel').textContent = 'Pedidos despachados';
    $('#metricShippedHint').textContent = 'Con salida registrada';
    $('#metricDelayedLabel').textContent = 'Pedidos con demora';
    $('#metricDelayedHint').textContent = 'Superan el tiempo configurado';
    $('#metricLoadingLabel').textContent = 'En puerta o cargue';
    $('#metricLoadingHint').textContent = 'En fase de despacho';
    $('#metricActive').textContent = summary.active_orders ?? '—';
    $('#metricShipped').textContent = summary.shipped_orders ?? '—';
    $('#metricDelayed').textContent = summary.alerts_configured ? (summary.delayed_orders ?? 0) : '—';
    $('#metricLoading').textContent = summary.loading_orders ?? '—';
  }
}
function renderStageBreakdown(counts, total) {
  const entries = Object.entries(counts || {}).filter(([, count]) => Number(count) > 0);
  if (!entries.length) {
    $('#stageBreakdown').innerHTML = `<div class="empty-state">${state.mode === 'Sin datos' ? 'No hay datos disponibles para mostrar las etapas.' : 'No hay registros para mostrar.'}</div>`;
    return;
  }
  $('#stageBreakdown').innerHTML = entries.map(([name, count]) => {
    const pct = total ? Math.round((count / total) * 100) : 0;
    return `<div class="stage-row"><span class="stage-label">${escapeHtml(name)}</span><div class="bar-track"><div class="bar-fill" style="width:${pct}%"></div></div><span class="stage-value">${formatNumber(count)}</span></div>`;
  }).join('');
}
function updateOrderTableHeaders() {
  if (state.mode === 'Archivo Excel') {
    $('#ordersTableHead').innerHTML = '<tr><th>Pedido / documento</th><th>Documentos</th><th>Posiciones</th><th>Productos</th><th>Fecha de salida más reciente</th><th>Estado de fecha</th><th>Acción</th></tr>';
    $('#recentOrdersHead').innerHTML = '<tr><th>Pedido / documento</th><th>Documentos</th><th>Posiciones</th><th>Fecha de salida</th><th>Estado</th><th></th></tr>';
  } else {
    $('#ordersTableHead').innerHTML = '<tr><th>Pedido</th><th>Entrega</th><th>Etapa actual</th><th>Ubicación registrada</th><th>Tiempo en etapa</th><th>Estado</th><th>Acción</th></tr>';
    $('#recentOrdersHead').innerHTML = '<tr><th>Pedido</th><th>Etapa actual</th><th>Ubicación registrada</th><th>Tiempo en etapa</th><th>Estado</th><th></th></tr>';
  }
}
function renderOrdersTable(orders, targetId, withDelivery = true) {
  const target = $(`#${targetId}`);
  if (!orders.length) {
    target.innerHTML = `<tr><td colspan="${withDelivery ? 7 : 6}" class="table-empty">${state.mode === 'Sin datos' ? 'No hay datos disponibles. Conecta una fuente de información.' : 'No se encontraron registros con esos criterios.'}</td></tr>`;
    return;
  }
  if (state.mode === 'Archivo Excel') {
    target.innerHTML = orders.map(order => {
      const base = `<td><strong>${escapeHtml(order.order_id)}</strong><small class="cell-subtext">${escapeHtml(order.order_id_type || '')}</small></td>`;
      const doc = `<td>${escapeHtml(order.delivery_id || 'No disponible')}</td>`;
      const positions = `<td>${formatNumber(order.position_count || 0)}</td>`;
      const products = `<td>${formatNumber(order.unique_product_count || 0)}</td>`;
      const date = `<td>${formatDate(order.last_goods_issue_date)}</td>`;
      const status = `<td>${statusBadge(order.status)}</td>`;
      const action = `<td><button class="table-action view-order" data-order="${escapeHtml(order.order_id)}">Ver detalle →</button></td>`;
      return `<tr>${withDelivery ? `${base}${doc}${positions}${products}${date}${status}${action}` : `${base}${doc}${positions}${date}${status}${action}`}</tr>`;
    }).join('');
    return;
  }
  target.innerHTML = orders.map(order => {
    const elapsed = stageMinutes(order);
    const alert = state.alerts.find(a => a.order_id === order.order_id);
    const currentStatus = alert ? 'Con demora' : order.status;
    return `<tr>
      <td><strong>${escapeHtml(order.order_id)}</strong></td>
      ${withDelivery ? `<td>${escapeHtml(order.delivery_id || 'No disponible')}</td>` : ''}
      <td>${escapeHtml(order.stage || 'Sin etapa confirmada')}</td>
      <td>${escapeHtml(order.location || 'Sin ubicación informada')}</td>
      <td>${formatMinutes(elapsed)}</td>
      <td>${statusBadge(currentStatus)}</td>
      <td><button class="table-action view-order" data-order="${escapeHtml(order.order_id)}">Ver detalle →</button></td>
    </tr>`;
  }).join('');
}
function renderAttention() {
  const target = $('#attentionList');
  if (!state.alerts.length) {
    target.innerHTML = '<div class="empty-state">No hay pedidos que superen los límites configurados.</div>';
    return;
  }
  target.innerHTML = state.alerts.slice(0, 4).map(alert => `<div class="attention-item"><div><strong>${escapeHtml(alert.order_id)} · ${escapeHtml(alert.stage)}</strong><small>${escapeHtml(alert.location)}</small></div><span class="time-pill">+ ${formatMinutes(alert.overdue_minutes)}</span></div>`).join('');
}
function renderMonthName(month) {
  const [year, number] = month.split('-').map(Number);
  const date = new Date(year, number - 1, 1);
  return new Intl.DateTimeFormat('es-CO', {month:'long', year:'numeric'}).format(date);
}
async function loadOrderFilters() {
  try {
    const data = await api('/api/filters');
    const stageSelect = $('#stageFilter');
    const selectedStage = stageSelect.value;
    stageSelect.innerHTML = '<option value="">Todas las etapas / estados</option>' + (data.stages || []).map(stage => `<option value="${escapeHtml(stage)}">${escapeHtml(stage)}</option>`).join('');
    if ((data.stages || []).includes(selectedStage)) stageSelect.value = selectedStage;
    const monthSelect = $('#monthFilter');
    const selectedMonth = monthSelect.value;
    monthSelect.innerHTML = '<option value="">Todos los meses</option>' + (data.months || []).map(month => `<option value="${escapeHtml(month)}">${escapeHtml(renderMonthName(month))}</option>`).join('');
    if ((data.months || []).includes(selectedMonth)) monthSelect.value = selectedMonth;
  } catch (error) {
    console.warn('No se pudieron cargar los filtros:', error);
  }
}
async function loadDashboard() {
  try {
    const [summary, alertsData] = await Promise.all([api('/api/summary'), api('/api/alerts')]);
    const novemberAvailable = summary.data_mode === 'Archivo Excel' && (summary.data_metrics?.month_counts || {})['2026-11'];
    const recentQuery = novemberAvailable ? '?month=2026-11&limit=6' : '?limit=6';
    const ordersData = await api(`/api/orders${recentQuery}`);
    state.orders = ordersData.orders || [];
    state.alerts = alertsData.alerts || [];
    setMode(summary.data_mode, summary.warning);
    setDashboardMetricLabels(summary);
    renderStageBreakdown(summary.stage_counts, summary.total_orders);
    if (summary.data_mode === 'Sin datos') { $('#attentionList').innerHTML = '<div class="empty-state">No hay datos disponibles para generar alertas.</div>'; } else if (summary.data_mode !== 'Archivo Excel') renderAttention();
    renderOrdersTable(state.orders.slice(0, 6), 'recentOrders', false);
    updateOrderTableHeaders();
    $('#navAlertCount').textContent = alertsData.configured ? state.alerts.length : '—';
    await loadOrderFilters();
    await loadConnectionStatus();
    await loadAIStatus();
  } catch (error) {
    toast(`No se pudo cargar el resumen: ${error.message}`);
  }
}
async function loadOrders() {
  const query = $('#orderSearch').value.trim();
  const stage = $('#stageFilter').value;
  const month = $('#monthFilter').value;
  const params = new URLSearchParams();
  if (query) params.set('q', query);
  if (stage) params.set('stage', stage);
  if (month) params.set('month', month);
  try {
    const data = await api(`/api/orders?${params.toString()}`);
    state.orders = data.orders || [];
    const shownNote = data.shown < data.total ? ` · Mostrando ${formatNumber(data.shown)}; afina la búsqueda o los filtros para reducir resultados` : ''; 
    $('#ordersCount').textContent = `${formatNumber(data.total)} registro(s) agrupado(s) · Fuente: ${data.mode}${shownNote}`;
    updateOrderTableHeaders();
    renderOrdersTable(state.orders, 'ordersTable', true);
  } catch (error) {
    $('#ordersTable').innerHTML = `<tr><td colspan="7" class="table-empty">${escapeHtml(error.message)}</td></tr>`;
  }
}
function progressIndex(stage) {
  const normalized = String(stage || '').toLowerCase();
  if (normalized.includes('despachado') || normalized.includes('salida')) return 6;
  if (normalized.includes('cargue')) return 5;
  if (normalized.includes('puerta')) return 4;
  if (normalized.includes('despacho')) return 3;
  if (normalized.includes('empaque')) return 2;
  if (normalized.includes('picking')) return 1;
  return 0;
}
function renderExcelDetail(order) {
  const docs = order.documents || [];
  const items = order.items || [];
  const simulation = order.simulation || null;
  const stepRows = (simulation?.steps || order.phase_steps || []).map(step => {
    const stateClass = step.status === 'COMPLETADO' ? 'success' : (step.status === 'EN PROCESO' ? 'warning' : (step.status === 'INICIADO' ? 'info' : 'neutral'));
    return `<div class="info-line"><span>Paso ${step.number} · ${escapeHtml(step.name)}</span><strong><span class="status-badge ${stateClass}">${escapeHtml(step.status)}</span></strong></div>`;
  }).join('');
  const simulationPanel = simulation ? `
    <article class="panel detail-wide-panel">
      <h2 class="subsection-title">Escenario de prueba añadido a TRAZA+</h2>
      <p class="panel-description"><strong>Solo simulación:</strong> estas etiquetas no son estados reportados por SAP. Los documentos, materiales, cantidades, fechas y datos de transporte mostrados arriba permanecen como aparecen en el extracto original.</p>
      <div class="info-list">
        <div class="info-line"><span>Estatus simulado</span><strong>${escapeHtml(simulation.status || '—')}</strong></div>
        <div class="info-line"><span>Etapa simulada</span><strong>${escapeHtml(simulation.stage || '—')}</strong></div>
        <div class="info-line"><span>Incidencia simulada</span><strong>${escapeHtml(simulation.incident || '—')}</strong></div>
        <div class="info-line"><span>Prioridad de prueba</span><strong>${escapeHtml(simulation.priority || '—')}</strong></div>
        <div class="info-line"><span>Estado derivado del extracto original</span><strong>${escapeHtml(simulation.source_status || order.source_status || '—')}</strong></div>
        <div class="info-line"><span>Nota</span><strong>${escapeHtml(simulation.note || 'Escenario de prueba añadido.')}</strong></div>
      </div>
      ${stepRows ? `<h3 class="subsection-title">Avance de los tres pasos</h3><div class="info-list">${stepRows}</div>` : ''}
    </article>` : '';
  const transports = order.dt_units || order.transport_units || [];
  const umps = order.ump_units || [];
  const productCount = new Set(items.map(item => item.reference).filter(Boolean)).size;
  const itemRows = items.slice(0, 100).map(item => `<tr>
    <td>${escapeHtml(item.document_id)}</td><td>${escapeHtml(item.document_position || '—')}</td>
    <td><strong>${escapeHtml(item.reference || '—')}</strong></td><td>${formatNumber(item.quantity)}</td>
    <td>${escapeHtml(item.unit || '—')}</td><td>${formatNumber(item.requested_quantity)}</td>
    <td>${escapeHtml(item.requested_unit || '—')}</td><td>${escapeHtml([item.phase_id, item.phase_position].filter(Boolean).join(' / ') || '—')}</td>
  </tr>`).join('') || '<tr><td colspan="8" class="table-empty">No hay posiciones de producto disponibles.</td></tr>';
  const docRows = docs.map(doc => `<tr><td><strong>${escapeHtml(doc.document_id)}</strong></td><td>${doc.goods_issue_dates.map(formatDate).join(', ') || 'Sin fecha en el archivo'}</td><td>${(doc.transport_units || []).map(escapeHtml).join(', ') || 'No informada'}</td></tr>`).join('') || '<tr><td colspan="3" class="table-empty">No hay documentos relacionados.</td></tr>';
  const transportRows = transports.map(unit => `<tr><td><strong>${escapeHtml(unit.dt_id || unit.transport_unit_id || '—')}</strong></td><td>${escapeHtml(unit.carrier || '—')}</td><td>${escapeHtml(unit.itinerary || '—')}</td><td>${escapeHtml(unit.recipient_code || '—')}</td></tr>`).join('') || '<tr><td colspan="4" class="table-empty">No hay DT / unidad de transporte informada en el archivo.</td></tr>';
  const umpRows = umps.map(unit => `<tr><td><strong>${escapeHtml(unit.ump_id)}</strong></td><td>${escapeHtml(unit.contents || 'Contenido no informado')}</td><td>${escapeHtml((unit.documents || []).join(', ') || '—')}</td><td><span class="status-badge ${unit.status === 'Dato simulado' ? 'neutral' : 'success'}">${escapeHtml(unit.status || 'No informado')}</span></td><td>${escapeHtml(unit.origin || 'Origen no informado')}</td></tr>`).join('') || '<tr><td colspan="5" class="table-empty">El archivo no trae UMp. Agrega una columna UMp o UMp simulada TRAZA+ para probar esta sección.</td></tr>';
  const technicalRows = items.slice(0, 100).map(item => `<tr>
    <td>${escapeHtml(item.document_id)}</td><td>${escapeHtml(item.document_position || '—')}</td>
    <td>${escapeHtml(item.batch || '—')}</td><td>${escapeHtml(item.owner || '—')}</td>
    <td>${escapeHtml(item.authorized_disposer || '—')}</td><td>${escapeHtml(item.warehouse_partition || '—')}</td>
    <td>${formatNumber(item.weight)} ${escapeHtml(item.weight_unit || '')}</td>
    <td>${formatNumber(item.volume)} ${escapeHtml(item.volume_unit || '')}</td>
    <td>${escapeHtml(item.document_type || '—')}</td><td>${escapeHtml(item.warehouse_process_class || '—')}</td>
    <td>${escapeHtml(item.wt_creation_code || '—')}</td><td>${escapeHtml(item.error_status_code || '—')}</td>
  </tr>`).join('') || '<tr><td colspan="12" class="table-empty">No hay datos complementarios.</td></tr>';
  const eventRows = (order.events || []).map(event => `<div class="event-row"><div class="event-time">${formatDate(event.event_time)}</div><div class="event-body"><strong>${escapeHtml(event.event)}</strong><small>Documento ${escapeHtml(event.document_id)} · Fuente: extracto Excel · No se aporta ubicación.</small></div></div>`).join('') || '<div class="table-empty">No hay fechas de salida registradas en los documentos relacionados.</div>';
  $('#detailTitle').textContent = order.order_id_type === 'Pedido cliente' ? `Pedido ${order.order_id}` : `Documento ${order.order_id.replace(/^DOC-/, '')}`;
  $('#detailSubtitle').textContent = `${docs.length} documento(s) · ${items.length} posición(es) · Carga manual de Excel`;
  $('#detailStatus').className = `status-badge ${statusClass(order.status)}`;
  $('#detailStatus').textContent = order.status || 'Sin estado';
  $('#detailContent').innerHTML = `
    <div class="detail-grid">
      <div class="detail-stat"><span>Documentos relacionados</span><strong>${formatNumber(docs.length)}</strong></div>
      <div class="detail-stat"><span>Posiciones importadas</span><strong>${formatNumber(items.length)}</strong></div>
      <div class="detail-stat"><span>DT / unidades de transporte</span><strong>${formatNumber(transports.length)}</strong></div>
      <div class="detail-stat"><span>UMp relacionadas</span><strong>${formatNumber(umps.length)}</strong></div>
    </div>
    <div class="detail-top-grid">
      <article class="panel"><h2 class="subsection-title">Identificación y datos disponibles</h2><div class="info-list">
        <div class="info-line"><span>Tipo de identificador</span><strong>${escapeHtml(order.order_id_type || 'No informado')}</strong></div>
        <div class="info-line"><span>Pedido cliente</span><strong>${escapeHtml(order.customer_order || 'No informado; agrupado por documento')}</strong></div>
        <div class="info-line"><span>Estado derivado del extracto original</span><strong>${escapeHtml(order.source_status || order.status || 'No informado')}</strong></div>
        <div class="info-line"><span>Fases relacionadas</span><strong>${escapeHtml((order.phases || []).join(', ') || 'No informado')}</strong></div>
        <div class="info-line"><span>Destinatario (código)</span><strong>${escapeHtml((order.recipient_codes || []).join(', ') || 'No informado')}</strong></div>
        <div class="info-line"><span>Transportista (código)</span><strong>${escapeHtml((order.carriers || []).join(', ') || 'No informado')}</strong></div>
        <div class="info-line"><span>Itinerario</span><strong>${escapeHtml((order.itineraries || []).join(', ') || 'No informado')}</strong></div>
        <div class="info-line"><span>Fuente</span><strong>${escapeHtml(order.data_origin || 'Archivo Excel')}</strong></div>
      </div></article>
      <article class="panel"><h2 class="subsection-title">Documentos y fechas de salida</h2><div class="table-wrap"><table><thead><tr><th>Documento</th><th>Fecha registrada</th><th>Unidad de transporte</th></tr></thead><tbody>${docRows}</tbody></table></div><div class="location-box"><span>Ubicación de almacén (dato ficticio)</span><strong>${escapeHtml((order.locations || []).join(' · ') || order.location || 'No incluida en el archivo')}</strong><small>Ubicación simulada agregada únicamente para pruebas; no corresponde a una posición real de SAP.</small></div></article>
    </div>
    ${simulationPanel}
    <article class="panel detail-wide-panel"><h2 class="subsection-title">Posiciones y productos</h2><p class="panel-description">Se muestran hasta 100 posiciones de este grupo. Las cantidades de posición y solicitadas se mantienen como columnas independientes.</p><div class="table-wrap"><table><thead><tr><th>Documento</th><th>Posición</th><th>Material</th><th>Cantidad</th><th>UM</th><th>Ctd. total solicitada</th><th>UM solicitada</th><th>Fase / posición ficticia</th></tr></thead><tbody>${itemRows}</tbody></table></div><p class="panel-description">${formatNumber(productCount)} referencia(s) distintas en el grupo.</p></article>
    <div class="detail-lower-grid">
      <article class="panel"><h2 class="subsection-title">DT / unidades de transporte</h2><div class="table-wrap"><table><thead><tr><th>Identificador</th><th>Transportista</th><th>Itinerario</th><th>Destinatario</th></tr></thead><tbody>${transportRows}</tbody></table></div></article>
      <article class="panel"><h2 class="subsection-title">UMp / unidades de manipulación</h2><div class="table-wrap"><table><thead><tr><th>UMp</th><th>Contenido</th><th>Documentos</th><th>Origen del dato</th><th>Procedencia</th></tr></thead><tbody>${umpRows}</tbody></table></div></article>
    </div>
    <article class="panel detail-wide-panel"><h2 class="subsection-title">Datos complementarios del extracto</h2><div class="table-wrap"><table><thead><tr><th>Documento</th><th>Posición</th><th>Lote</th><th>Propietario</th><th>Disponente</th><th>Partición</th><th>Peso</th><th>Volumen</th><th>Tipo doc.</th><th>Clase proceso</th><th>Código WT</th><th>Código error</th></tr></thead><tbody>${technicalRows}</tbody></table></div></article>
    <article class="panel detail-wide-panel"><h2 class="subsection-title">Fechas de salida registradas</h2><div class="event-list">${eventRows}</div></article>
  `;
  navigate('detail');
}function renderSapDetail(order) {
  const alert = order.alert;
  const stages = ['Pedido registrado', 'Picking', 'Empaque', 'Zona de despacho', 'Puerta de embarque', 'Cargue', 'Salida'];
  const currentIndex = progressIndex(order.stage);
  const steps = stages.map((stage, index) => {
    const stateClass = index < currentIndex ? 'done' : index === currentIndex ? 'current' : '';
    const event = (order.events || []).find(e => String(e.stage || '').toLowerCase().includes(stage.toLowerCase().split(' ')[0]));
    return `<div class="progress-step ${stateClass}"><div class="progress-dot"></div><strong>${escapeHtml(stage)}</strong><small>${event ? formatDate(event.event_time) : (index === currentIndex ? 'Etapa actual' : 'Pendiente / sin evento')}</small></div>`;
  }).join('');
  const items = (order.items || []).map(item => `<tr><td><strong>${escapeHtml(item.reference)}</strong></td><td>${escapeHtml(item.description || 'Sin descripción')}</td><td>${escapeHtml(item.quantity ?? '—')} ${escapeHtml(item.unit || '')}</td></tr>`).join('') || '<tr><td colspan="3" class="table-empty">No hay detalle de productos disponible.</td></tr>';
  const dts = (order.handling_units || []).map(unit => `<tr><td><strong>${escapeHtml(unit.hu_id || unit.dt_id || 'No informado')}</strong></td><td>${escapeHtml(unit.contents || 'Contenido no informado')}</td><td>${escapeHtml(unit.location || 'Sin ubicación')}</td><td>${statusBadge(unit.status || 'No informado')}</td></tr>`).join('') || '<tr><td colspan="4" class="table-empty">No hay DT asociadas disponibles.</td></tr>';
  const events = [...(order.events || [])].sort((a,b) => new Date(b.event_time || 0) - new Date(a.event_time || 0));
  const eventRows = events.map(event => `<div class="event-row"><div class="event-time">${formatDate(event.event_time)}</div><div class="event-body"><strong>${escapeHtml(event.event || 'Evento sin descripción')}</strong><small>${escapeHtml(event.stage || 'Etapa no informada')} · ${escapeHtml(event.location || 'Ubicación no informada')} · ${escapeHtml(event.status || 'Estado no informado')}</small></div></div>`).join('') || '<div class="table-empty">No hay eventos disponibles.</div>';
  $('#detailTitle').textContent = `Pedido ${order.order_id}`;
  $('#detailSubtitle').textContent = `Documento de entrega: ${order.delivery_id || 'No informado'} · Creación: ${formatDate(order.created_at)}`;
  $('#detailStatus').className = `status-badge ${alert ? 'danger' : statusClass(order.status)}`;
  $('#detailStatus').textContent = alert ? 'Con demora' : (order.status || 'Estado no informado');
  $('#detailContent').innerHTML = `
    <div class="detail-grid">
      <div class="detail-stat"><span>Fecha de creación</span><strong>${formatDate(order.created_at)}</strong></div>
      <div class="detail-stat"><span>Productos / referencias</span><strong>${(order.items || []).length}</strong></div>
      <div class="detail-stat"><span>DT asociadas</span><strong>${(order.handling_units || []).length} DT</strong></div>
      <div class="detail-stat"><span>Tiempo en etapa</span><strong>${formatMinutes(order.elapsed_minutes ?? stageMinutes(order))}</strong></div>
    </div>
    <div class="detail-top-grid">
      <article class="panel"><h2 class="subsection-title">Información general</h2><div class="info-list">
        <div class="info-line"><span>Pedido</span><strong>${escapeHtml(order.order_id)}</strong></div>
        <div class="info-line"><span>Entrega</span><strong>${escapeHtml(order.delivery_id || 'No informado')}</strong></div>
        <div class="info-line"><span>Estado</span><strong>${escapeHtml(order.status || 'No informado')}</strong></div>
        <div class="info-line"><span>Etapa actual</span><strong>${escapeHtml(order.stage || 'Sin confirmar')}</strong></div>
        <div class="info-line"><span>Prioridad</span><strong>${escapeHtml(order.priority || 'No informada')}</strong></div>
      </div></article>
      <article class="panel"><h2 class="subsection-title">Avance del pedido</h2><div class="progress-timeline">${steps}</div><div class="location-box"><span>Última ubicación registrada</span><strong>${escapeHtml(order.location || 'Sin ubicación informada')}</strong><small>La ubicación corresponde al último registro disponible, no a una confirmación física en tiempo real.</small></div></article>
    </div>
    <div class="detail-lower-grid">
      <article class="panel"><h2 class="subsection-title">Productos del pedido</h2><div class="table-wrap"><table><thead><tr><th>Referencia</th><th>Descripción</th><th>Cantidad</th></tr></thead><tbody>${items}</tbody></table></div></article>
      <article class="panel"><h2 class="subsection-title">DT asociadas al pedido</h2><div class="table-wrap"><table><thead><tr><th>DT</th><th>Contenido</th><th>Ubicación</th><th>Estado</th></tr></thead><tbody>${dts}</tbody></table></div></article>
    </div>
    <article class="panel"><h2 class="subsection-title">Historial de movimientos</h2><div class="event-list">${eventRows}</div></article>
    ${alert ? `<div class="notice-banner" style="margin-top:15px">Atención: el tiempo de permanencia supera el límite configurado por ${formatMinutes(alert.overdue_minutes)}. Esta alerta requiere revisión operativa.</div>` : ''}
  `;
  navigate('detail');
}
function renderDetail(order) {
  state.currentOrder = order;
  if (order.source_mode === 'excel') renderExcelDetail(order);
  else renderSapDetail(order);
}
async function openOrder(orderId) {
  $('#detailContent').innerHTML = '<div class="loading-state">Consultando detalle del registro…</div>';
  navigate('detail');
  try {
    const order = await api(`/api/orders/${encodeURIComponent(orderId)}`);
    renderDetail(order);
  } catch (error) {
    $('#detailContent').innerHTML = `<div class="empty-state"><h3>No fue posible abrir el registro</h3><p>${escapeHtml(error.message)}</p></div>`;
  }
}
async function loadAlerts() {
  try {
    const data = await api('/api/alerts');
    state.alerts = data.alerts || [];
    if (!state.mode || state.mode === 'Sin datos') {
      try { const summary = await api('/api/summary'); state.mode = summary.data_mode || state.mode; } catch {}
    }
    $('#alertsNotice').textContent = data.message;
    if (state.mode === 'Archivo Excel' || (Array.isArray(data.progress) && data.progress.length)) {
      const rows = data.progress || [];
      const counts = rows.reduce((acc, row) => {
        const key = String(row.status || 'NO INFORMADO').toUpperCase();
        acc[key] = (acc[key] || 0) + 1;
        return acc;
      }, {});
      $('#page-alerts .page-heading p').textContent = 'Consulta el avance de los pasos simulados. Las ubicaciones y UMp de prueba no representan estados reales de SAP.';
      const metricLabels = $$('#page-alerts .metric-card .metric-top span');
      if (metricLabels[0]) metricLabels[0].textContent = 'Pedidos en proceso';
      if (metricLabels[1]) metricLabels[1].textContent = 'Pedidos completados';
      if (metricLabels[2]) metricLabels[2].textContent = 'Pedidos iniciados';
      const metricHints = $$('#page-alerts .metric-card small');
      if (metricHints[0]) metricHints[0].textContent = 'Con avance pendiente';
      if (metricHints[1]) metricHints[1].textContent = 'Tres pasos completados';
      if (metricHints[2]) metricHints[2].textContent = 'Primer paso iniciado';
      $('#alertCount').textContent = counts['EN PROCESO'] || 0;
      $('#alertStages').textContent = counts['COMPLETADO'] || 0;
      $('#thresholdState').textContent = counts['INICIADO'] || 0;
      const table = $('#alertsTable').closest('table');
      table.querySelector('thead').innerHTML = '<tr><th>Pedido</th><th>Estado</th><th>Ubicaciones</th><th>Avance de pasos</th><th>UMp</th><th>Etapa</th><th></th></tr>';
      $('#alertsTable').innerHTML = rows.map(row => {
        const steps = (row.steps || []).map(step => `${step.number}. ${step.name}: ${step.status}`).join(' · ') || 'Sin pasos';
        const locations = (row.locations || (row.location ? [row.location] : [])).join(', ') || 'No informada';
        const umpCount = (row.ump_ids || []).length;
        return `<tr><td><strong>${escapeHtml(row.order_id)}</strong></td><td>${statusBadge(row.status)}</td><td>${escapeHtml(locations)}</td><td>${escapeHtml(steps)}</td><td>${formatNumber(umpCount)}</td><td>${escapeHtml(row.stage || '—')}</td><td><button class="table-action view-order" data-order="${escapeHtml(row.order_id)}">Ver detalle →</button></td></tr>`;
      }).join('') || '<tr><td colspan="7" class="table-empty">No hay pasos simulados para mostrar. Verifica que el Excel incluya las columnas de prueba.</td></tr>';
      $('#alertsNotice').textContent = data.message || 'Avance de pruebas; no representa alertas operativas reales.';
      return;
    }
    $('#alertCount').textContent = data.configured ? state.alerts.length : '—';
    $('#alertStages').textContent = data.configured ? new Set(state.alerts.map(a => a.stage)).size : '—';
    $('#thresholdState').textContent = data.configured ? 'Activo' : 'Pendiente';
    if (!data.configured) {
      $('#alertsTable').innerHTML = `<tr><td colspan="7" class="table-empty">${escapeHtml(data.message)}</td></tr>`;
      return;
    }
    if (!state.alerts.length) {
      $('#alertsTable').innerHTML = '<tr><td colspan="7" class="table-empty">No se identificaron pedidos por encima de los límites configurados.</td></tr>';
      return;
    }
    $('#alertsTable').innerHTML = state.alerts.map(a => `<tr><td><strong>${escapeHtml(a.order_id)}</strong></td><td>${escapeHtml(a.stage)}</td><td>${escapeHtml(a.location)}</td><td>${formatMinutes(a.elapsed_minutes)}</td><td>${formatMinutes(a.limit_minutes)}</td><td><span class="time-pill">+ ${formatMinutes(a.overdue_minutes)}</span></td><td><button class="table-action view-order" data-order="${escapeHtml(a.order_id)}">Ver detalle →</button></td></tr>`).join('');
  } catch (error) {
    $('#alertsTable').innerHTML = `<tr><td colspan="7" class="table-empty">${escapeHtml(error.message)}</td></tr>`;
  }
}
async function loadConnectionStatus() {
  try {
    const [data, summaryData] = await Promise.all([api('/api/integration/status'), api('/api/summary')]);
    const badge = $('#ewmStatusBadge');
    if (summaryData.data_mode === 'SAP EWM') {
      badge.className = 'status-badge success';
      badge.textContent = 'Datos recibidos';
      $('#ewmMessage').textContent = `SAP EWM es la fuente activa de TRAZA+. Última consulta: ${formatDate(summaryData.last_sync)}.`;
    } else {
      badge.className = `status-badge ${data.connected ? 'success' : 'neutral'}`;
      if (data.connected) badge.textContent = 'Servicio disponible';
      else if (data.status === 'incomplete') badge.textContent = 'Configuración incompleta';
      else if (data.status === 'configured_not_tested') badge.textContent = 'Configurado · pendiente de prueba';
      else badge.textContent = 'Sin configurar';
      $('#ewmMessage').textContent = data.message;
    }
    await loadImportStatus();
    setMode(summaryData.data_mode, summaryData.warning);
    if (summaryData.data_mode === 'Archivo Excel') applyConnectionMethod('excel');
    else if (summaryData.data_mode === 'SAP EWM') applyConnectionMethod('sap');
  } catch (error) {
    $('#ewmMessage').textContent = error.message;
  }
}

async function connectionAction(endpoint, buttonId) {
  const button = $(buttonId);
  const initial = button.textContent;
  button.disabled = true;
  button.textContent = 'Consultando…';
  $('#ewmFeedback').className = 'feedback';
  $('#ewmFeedback').textContent = '';
  try {
    const data = await api(endpoint, {method:'POST'});
    $('#ewmFeedback').className = 'feedback success';
    $('#ewmFeedback').textContent = data.message || 'Operación completada.';
    if (endpoint.endsWith('/check') && data.connected) {
      $('#ewmStatusBadge').className = 'status-badge success';
      $('#ewmStatusBadge').textContent = 'Servicio disponible';
      $('#ewmMessage').textContent = data.message;
    }
    if (endpoint.endsWith('/refresh')) {
      toast(`Pedidos recibidos: ${data.orders_received}`);
      await loadDashboard();
      await loadOrders();
    }
    if (endpoint.endsWith('/refresh')) await loadConnectionStatus();
    else if (endpoint.endsWith('/check')) { const current = await api('/api/summary'); setMode(current.data_mode, current.warning); }
  } catch (error) {
    $('#ewmFeedback').className = 'feedback error';
    $('#ewmFeedback').textContent = error.message;
    await loadConnectionStatus();
  } finally {
    button.disabled = false;
    button.textContent = initial;
  }
}function renderImportSummary(metadata) {
  if (!metadata) {
    $('#importStatusBadge').className = 'status-badge neutral';
    $('#importStatusBadge').textContent = 'Sin datos';
    $('#excelConnectionBadge').className = 'status-badge neutral';
    $('#excelConnectionBadge').textContent = 'Sin datos';
    $('#importSummaryText').textContent = 'No hay datos cargados desde Excel. Puedes seleccionar un archivo .xlsx para usarlo como fuente de información.';
    $('#importMetrics').innerHTML = '<div><span>Filas importadas</span><strong>—</strong></div><div><span>Documentos distintos</span><strong>—</strong></div><div><span>Pedidos de cliente</span><strong>—</strong></div><div><span>Productos distintos</span><strong>—</strong></div>';
    $('#importNotes').textContent = 'Cuando importes un Excel, aquí aparecerá el resumen de las filas, documentos, pedidos y materiales identificados.';
    return;
  }
  $('#importStatusBadge').className = 'status-badge success';
  $('#importStatusBadge').textContent = 'Excel activo';
  $('#excelConnectionBadge').className = 'status-badge success';
  $('#excelConnectionBadge').textContent = 'Fuente disponible';
  const simulationLabel = metadata.simulation_orders ? ` · ${formatNumber(metadata.simulation_orders)} pedido(s) con escenario(s) de prueba` : '';
  $('#importSummaryText').textContent = `${metadata.file_name} · Hoja: ${metadata.sheet_name} · Cargado: ${formatDate(metadata.loaded_at)}${simulationLabel}`;
  $('#importMetrics').innerHTML = `
    <div><span>Filas importadas</span><strong>${formatNumber(metadata.rows_imported)}</strong></div>
    <div><span>Documentos distintos</span><strong>${formatNumber(metadata.unique_documents)}</strong></div>
    <div><span>Pedidos de cliente</span><strong>${formatNumber(metadata.unique_customer_orders)}</strong></div>
    <div><span>Productos distintos</span><strong>${formatNumber(metadata.unique_products)}</strong></div>
  `;
  const months = Object.entries(metadata.month_counts || {}).map(([month, count]) => `${renderMonthName(month)}: ${formatNumber(count)} filas`).join(' · ');
  const notes = (metadata.notes || []).map(note => `<li>${escapeHtml(note)}</li>`).join('');
  const dtCount = Number(metadata.unique_transport_units || 0);
  const umpCount = Number(metadata.unique_ump_ids || 0);
  const simulatedUmpCount = Number(metadata.simulated_ump_ids || 0);
  $('#importNotes').innerHTML = `
    <strong>DT / unidades de transporte:</strong> ${formatNumber(dtCount)} identificadores del campo original ·
    <strong>UMp:</strong> ${formatNumber(umpCount)} identificadores (${formatNumber(simulatedUmpCount)} simulados para pruebas).<br>
    <strong>Fechas por mes:</strong> ${escapeHtml(months || 'No hay fechas registradas.')}<ul>${notes}</ul>`;
}
async function loadImportStatus() {
  try {
    const data = await api('/api/import/status');
    renderImportSummary(data.loaded ? data.metadata : null);
  } catch (error) {
    $('#uploadFeedback').className = 'feedback error';
    $('#uploadFeedback').textContent = error.message;
  }
}
async function uploadExcel(event) {
  event.preventDefault();
  const file = $('#excelFile').files[0];
  if (!file) {
    $('#uploadFeedback').className = 'feedback error';
    $('#uploadFeedback').textContent = 'Selecciona primero un archivo .xlsx.';
    return;
  }
  const button = $('#uploadExcelButton');
  button.disabled = true;
  button.textContent = 'Validando e importando…';
  $('#uploadFeedback').className = 'feedback';
  $('#uploadFeedback').textContent = 'Procesando las filas del archivo. No cierres esta pantalla.';
  const formData = new FormData();
  formData.append('excel_file', file);
  try {
    const data = await api('/api/import/excel', {method:'POST', body:formData});
    $('#uploadFeedback').className = 'feedback success';
    $('#uploadFeedback').textContent = `${data.message} Se agruparon ${formatNumber(data.total_orders)} registros de pedido/documento.`;
    renderImportSummary(data.metadata);
    applyConnectionMethod('excel');
    await loadDashboard();
    await loadOrderFilters();
    const monthOptions = [...$('#monthFilter').options].map(option => option.value);
    if (monthOptions.includes('2026-11')) $('#monthFilter').value = '2026-11';
    await loadOrders();
    toast('Datos de Excel activos en TRAZA+.');
  } catch (error) {
    $('#uploadFeedback').className = 'feedback error';
    $('#uploadFeedback').textContent = error.message;
  } finally {
    button.disabled = false;
    button.textContent = 'Validar e importar datos';
  }
}
async function clearExcel() {
  try {
    const data = await api('/api/import/clear', {method:'POST'});
    $('#uploadFeedback').className = 'feedback success';
    $('#uploadFeedback').textContent = data.message;
    $('#excelUploadForm').reset();
    $('#selectedFileName').textContent = 'Selecciona el extracto EWM (.xlsx)';
    renderImportSummary(null);
    applyConnectionMethod('excel');
    await loadDashboard();
    await loadOrders();
    await loadConnectionStatus();
  } catch (error) {
    $('#uploadFeedback').className = 'feedback error';
    $('#uploadFeedback').textContent = error.message;
  }
}
async function loadAIStatus() {
  try {
    const data = await api('/api/ai/status');
    $('#aiNotice').textContent = data.message;
    if (data.ready) $('#aiNotice').textContent = 'Servicio de IA configurado. Antes de utilizar datos empresariales, confirma la autorización de su tratamiento.';
  } catch (error) {
    $('#aiNotice').textContent = error.message;
  }
}
function setAIAction(action) {
  state.aiAction = action;
  $$('.ai-action').forEach(btn => btn.classList.toggle('active', btn.dataset.aiAction === action));
  $('#aiReportControls').classList.toggle('hidden', action !== 'report');
  $('#aiAskControls').classList.toggle('hidden', action !== 'ask');
  $('#aiDelayControls').classList.toggle('hidden', action !== 'delays');
  const titles = {report:['Generar informe','Prepara un resumen con los registros de la fuente seleccionada.'],ask:['Consultar la operación','Realiza una pregunta sobre pedidos y datos logísticos disponibles.'],delays:['Analizar demoras','Revisa alertas solo cuando existan tiempos y límites válidos.']};
  $('#aiWorkspaceTitle').textContent = titles[action][0];
  $('#aiWorkspaceSubtitle').textContent = titles[action][1];
  $('#aiResult').innerHTML = '<div class="empty-state"><span class="empty-symbol">✧</span><h3>Tu análisis aparecerá aquí</h3><p>El servicio de IA requiere configuración y autorización. Los resultados deben revisarse antes de utilizarlos.</p></div>';
}
async function runAI(endpoint, body = null) {
  const result = $('#aiResult');
  result.innerHTML = '<div class="loading-state">Preparando el análisis…</div>';
  const options = {method:'POST', headers:{}};
  if (body) { options.headers['Content-Type'] = 'application/json'; options.body = JSON.stringify(body); }
  try {
    const data = await api(endpoint, options);
    result.innerHTML = `<div class="ai-result-content">${escapeHtml(data.text)}</div><div class="ai-result-meta">Origen: ${escapeHtml(data.source)} · Generado: ${formatDate(data.generated_at)} · Revisa el contenido antes de utilizarlo como informe.</div>`;
  } catch (error) {
    result.innerHTML = `<div class="empty-state"><span class="empty-symbol">ⓘ</span><h3>No se pudo generar el análisis</h3><p>${escapeHtml(error.message)}</p></div>`;
  }
}

// Navegación y eventos
removeLegacyExcelNavigation();
applyConnectionMethod('sap');
$('#connectionMethod').addEventListener('change', event => {
  const method = event.target.value;
  applyConnectionMethod(method);
  if (method === 'excel') loadImportStatus();
});
$$('.nav-item').forEach(button => button.addEventListener('click', () => {
  navigate(button.dataset.page);
  if (button.dataset.page === 'orders') { loadOrderFilters(); loadOrders(); }
  if (button.dataset.page === 'alerts') loadAlerts();
  if (button.dataset.page === 'connection') loadConnectionStatus();
  if (button.dataset.page === 'ai') loadAIStatus();
}));
$$('[data-goto]').forEach(button => button.addEventListener('click', () => {
  navigate(button.dataset.goto);
  if (button.dataset.goto === 'orders') { loadOrderFilters(); loadOrders(); }
  if (button.dataset.goto === 'alerts') loadAlerts();
  if (button.dataset.goto === 'connection') loadConnectionStatus();
}));
$('#mobileMenu').addEventListener('click', () => $('#sidebar').classList.toggle('open'));
$('#orderSearchForm').addEventListener('submit', event => { event.preventDefault(); loadOrders(); });
$('#stageFilter').addEventListener('change', loadOrders);
$('#monthFilter').addEventListener('change', loadOrders);
$('#clearFilters').addEventListener('click', () => { $('#orderSearch').value = ''; $('#stageFilter').value = ''; $('#monthFilter').value = ''; loadOrders(); });
$('#backToOrders').addEventListener('click', () => { navigate('orders'); loadOrderFilters(); loadOrders(); });
document.addEventListener('click', event => {
  const button = event.target.closest('.view-order');
  if (button) openOrder(button.dataset.order);
});
$('#checkEwm').addEventListener('click', () => connectionAction('/api/integration/check', '#checkEwm'));
$('#refreshEwm').addEventListener('click', () => connectionAction('/api/integration/refresh', '#refreshEwm'));
$$('.ai-action').forEach(button => button.addEventListener('click', () => setAIAction(button.dataset.aiAction)));
$('#generateReport').addEventListener('click', () => runAI('/api/ai/report', {report_type:$('#reportType').value}));
$('#askAI').addEventListener('click', () => runAI('/api/ai/ask', {question:$('#aiQuestion').value.trim()}));
$('#aiQuestion').addEventListener('keydown', event => { if (event.key === 'Enter') $('#askAI').click(); });
$('#analyzeDelays').addEventListener('click', () => runAI('/api/ai/delays'));
$('#excelUploadForm').addEventListener('submit', uploadExcel);
$('#clearExcelButton').addEventListener('click', clearExcel);
$('#excelFile').addEventListener('change', () => {
  const file = $('#excelFile').files[0];
  $('#selectedFileName').textContent = file ? `${file.name} · ${(file.size / 1024 / 1024).toFixed(2)} MB` : 'Selecciona el extracto EWM (.xlsx)';
});

// Inicio
loadDashboard();