"""Reporte HTML de cumplimiento de glosas (dashboard autocontenido, sin internet).

Se genera desde los datos del libro y se abre en el navegador. Dentro del archivo van las entregas; el propio reporte
calcula el cumplimiento para la fecha de corte que elija el usuario, comparando esa fecha con la fecha del oficio de
cada entrega dentro del período elegido:
- Cumplida a tiempo: oficio con fecha igual o anterior al corte y al vencimiento.
- Cumplida fuera de plazo: oficio con fecha igual o anterior al corte, pero posterior al vencimiento. Cuenta como cumplimiento.
- Vencida: sin oficio al corte y con vencimiento anterior al corte.
- Pendiente: sin oficio al corte y con vencimiento igual o posterior al corte.
- Sin fecha: sin oficio al corte y sin vencimiento fijado.
Las entregas "Por evento" no son exigibles y no entran al porcentaje.
"""
import datetime, json, os
import control_glosas_datos as CG
import control_glosas_libro as LIB


def _iso(v):
    if v is None: return None
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    return str(v)


def _datos_reporte(datos, ahora):
    entregas = []
    for e in datos['entregas']:
        entregas.append({
            'id': e['id'], 'tipo': e['tipo_reporte'], 'responsable': e['responsable'], 'servicio': e['servicio'],
            'programa': e['programa'], 'glosa': e['id_glosa'], 'parte': e['parte'], 'periodo': e['periodo'],
            'vence': _iso(e['vence']), 'fecha': _iso(e['fecha_oficio']), 'oficio': e['oficio'] or e['uproge'],
            'materia': (e['materia'] or '')[:220],
        })
    periodos = sorted({e['periodo'] for e in entregas if e['periodo']},
                      key=lambda p: (LIB.PERIODOS_ORDEN.index(p) if p in LIB.PERIODOS_ORDEN else 99, p))
    return {
        'version': CG.VERSION_AGENTE,
        'libro': os.path.basename(datos['ruta']),
        'generado': ahora.strftime('%d-%m-%Y %H:%M'),
        'usuario': CG.usuario(),
        'hoy': datetime.date.today().isoformat(),
        'tipos': CG.TIPOS_REPORTE,
        'servicios': sorted({e['servicio'] for e in entregas if e['servicio']}),
        'programas': sorted({e['programa'] for e in entregas if e['programa']}),
        'periodos': periodos,
        'futuras': [e['id'] for e in entregas if e['fecha'] and e['fecha'] > datetime.date.today().isoformat()],
        'entregas': entregas,
    }


def generar(datos, carpeta, ahora=None):
    """Escribe el reporte en 'carpeta' y devuelve la ruta. Cada generación es un archivo nuevo, con fecha y hora."""
    ahora = ahora or datetime.datetime.now()
    payload = json.dumps(_datos_reporte(datos, ahora), ensure_ascii=False, separators=(',', ':'))
    payload = payload.replace('</', '<\\/')          # que ningún texto cierre el bloque <script>
    html = PLANTILLA.replace('__DATOS__', payload)
    os.makedirs(carpeta, exist_ok=True)
    ruta = os.path.join(carpeta, f'Reporte cumplimiento glosas {ahora:%Y%m%d-%H%M%S}.html')
    with open(ruta, 'w', encoding='utf-8') as f:
        f.write(html)
    return ruta


PLANTILLA = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Reporte de cumplimiento de glosas — Partida 13</title>
<style>
:root { --azul:#006fb3; --azul-osc:#0a132d; --gris:#4a4a4a; --suave:#6c757d; --borde:#dee2e6; --fondo:#f8f9fa;
        --verde:#1e7b34; --ambar:#b7791f; --rojo:#b02a37; --azul-claro:#a8d4ef; }
* { box-sizing:border-box; }
body { margin:0; font-family:Arial, Helvetica, sans-serif; color:var(--gris); background:#fff; font-size:14px; }
header { background:var(--azul-osc); color:#fff; padding:18px 28px; }
header h1 { margin:0; font-size:20px; }
header p { margin:4px 0 0; font-size:12px; opacity:.85; }
main { padding:20px 28px 40px; max-width:1280px; margin:0 auto; }
.filtros { display:flex; flex-wrap:wrap; gap:12px 16px; align-items:flex-end; background:var(--fondo);
           border:1px solid var(--borde); border-radius:6px; padding:14px 16px; margin-bottom:18px; }
.filtros label { display:flex; flex-direction:column; font-size:12px; color:var(--suave); gap:4px; min-width:160px; }
.filtros select, .filtros input { font:inherit; font-size:13px; padding:6px 8px; border:1px solid #adb5bd; border-radius:4px; color:var(--gris); background:#fff; }
.filtros button { font:inherit; font-size:13px; padding:7px 12px; border:1px solid var(--azul); background:#fff; color:var(--azul); border-radius:4px; cursor:pointer; }
.filtros button:hover { background:var(--azul-claro); }
.nota { font-size:12px; color:var(--suave); margin:-8px 0 16px; }
.kpis { display:grid; grid-template-columns:repeat(auto-fit, minmax(150px,1fr)); gap:12px; margin-bottom:22px; }
.kpi { border:1px solid var(--borde); border-radius:6px; padding:12px 14px; border-top:4px solid var(--azul); }
.kpi .v { font-size:24px; font-weight:bold; color:var(--azul-osc); }
.kpi .t { font-size:12px; color:var(--suave); margin-top:2px; }
.kpi.ok { border-top-color:var(--verde); } .kpi.ok .v { color:var(--verde); }
.kpi.alerta { border-top-color:var(--rojo); } .kpi.alerta .v { color:var(--rojo); }
h2 { font-size:15px; color:var(--azul); margin:24px 0 8px; border-bottom:1px solid var(--borde); padding-bottom:4px; }
table { width:100%; border-collapse:collapse; font-size:12.5px; }
th { background:var(--azul-osc); color:#fff; font-weight:normal; text-align:center; padding:6px 6px; vertical-align:bottom; }
td { border-bottom:1px solid var(--borde); padding:6px 6px; text-align:center; }
td:first-child, th:first-child { text-align:left; }
tr.cero td { color:#adb5bd; }
.barra { width:140px; height:10px; background:#e9ecef; border-radius:5px; overflow:hidden; display:inline-block; vertical-align:middle; }
.barra > span { display:block; height:100%; background:var(--verde); }
.pct { font-weight:bold; }
.vencida { color:var(--rojo); font-weight:bold; }
.pendiente { color:var(--ambar); }
.buscar { width:280px; }
.aviso-tipo { font-size:11.5px; color:var(--ambar); margin-top:4px; }
footer { margin-top:28px; font-size:11px; color:var(--suave); border-top:1px solid var(--borde); padding-top:10px; line-height:1.5; }
@media print { .filtros, .buscar, .nota { display:none; } main { padding:0; } header { -webkit-print-color-adjust:exact; print-color-adjust:exact; } }
</style>
</head>
<body>
<header>
  <h1>Reporte de cumplimiento de glosas — Partida 13</h1>
  <p id="sub"></p>
</header>
<main>
  <section class="filtros" aria-label="Filtros">
    <label>Fecha de corte
      <span style="display:flex; gap:6px"><input type="date" id="f-corte"><button type="button" id="b-hoy">Hoy</button></span>
    </label>
    <label>Período de entrega<select id="f-periodo"></select></label>
    <label>Tipo de reporte<select id="f-tipo"></select></label>
    <label>Servicio (capítulo)<select id="f-servicio"></select></label>
    <label>Programa<select id="f-programa"></select></label>
  </section>
  <p class="nota">Cada cifra se calcula con la fecha de corte: un oficio cuenta como cumplido si tiene fecha igual o anterior al corte.
     Cumplido fuera de plazo cuenta como cumplimiento y se muestra aparte. Las entregas "Por evento" no son exigibles.</p>

  <section class="kpis" id="kpis"></section>

  <h2 id="t-tipo"></h2>
  <div id="tabla-tipo"></div>
  <h2 id="t-servicio"></h2>
  <div id="tabla-servicio"></div>
  <h2 id="t-programa"></h2>
  <div id="tabla-programa"></div>
  <h2 id="t-periodo"></h2>
  <div id="tabla-periodo"></div>

  <h2>Entregas vencidas o pendientes al corte (según los filtros)</h2>
  <p class="nota"><input type="search" class="buscar" id="buscar" placeholder="Buscar por glosa, responsable, oficio, materia…"> <span id="conteo-detalle"></span></p>
  <div id="detalle"></div>

  <footer id="pie"></footer>
</main>
<script>
const D = __DATOS__;
const S = { corte: D.hoy, periodo: 'Todos', tipo: 'Todos', servicio: 'Todos', programa: 'Todos', buscar: '' };
const $ = (id) => document.getElementById(id);
const LIMITE_DETALLE = 400;

function h(tag, props, ...hijos) {
  const n = document.createElement(tag);
  if (props) for (const k of Object.keys(props)) {
    if (k === 'cls') n.className = props[k];
    else if (k === 'txt') n.textContent = props[k];
    else n.setAttribute(k, props[k]);
  }
  for (const c of hijos) if (c !== null && c !== undefined) n.append(c instanceof Node ? c : document.createTextNode(String(c)));
  return n;
}
function fechaES(s) { if (!s) return '—'; const [y, m, d] = s.split('-'); return `${d}-${m}-${y}`; }
function aFecha(s) { return s ? new Date(s + 'T00:00:00') : null; }
function pct(x) { return x === null ? '—' : (100 * x).toFixed(1).replace('.', ',') + ' %'; }

// Estado de una entrega a la fecha de corte C. null = no exigible ("Por evento").
function estadoAl(e, C) {
  if (e.periodo === 'Por evento') return null;
  const fo = aFecha(e.fecha), v = aFecha(e.vence);
  if (fo && fo <= C) return { cumple: true, atiempo: !v || fo <= v };
  if (!v) return { est: 'Sin fecha' };
  return v < C ? { est: 'Vencida' } : { est: 'Pendiente' };
}

function resumen(lista, C) {
  const r = { exig: 0, atiempo: 0, fuera: 0, pend: 0, venc: 0, sinf: 0 };
  for (const e of lista) {
    const s = estadoAl(e, C);
    if (!s) continue;
    r.exig++;
    if (s.cumple) { if (s.atiempo) r.atiempo++; else r.fuera++; }
    else if (s.est === 'Vencida') r.venc++;
    else if (s.est === 'Pendiente') r.pend++;
    else r.sinf++;
  }
  r.pct = r.exig ? (r.atiempo + r.fuera) / r.exig : null;
  r.cuadra = r.exig === r.atiempo + r.fuera + r.pend + r.venc + r.sinf;
  return r;
}

// Filtra por todos los criterios, salvo el indicado (para que cada tabla compare sus propias categorías).
function filtrar(ignorar) {
  const C = aFecha(S.corte);
  return D.entregas.filter(e =>
    (ignorar === 'tipo' || S.tipo === 'Todos' || e.tipo === S.tipo) &&
    (ignorar === 'servicio' || S.servicio === 'Todos' || e.servicio === S.servicio) &&
    (ignorar === 'programa' || S.programa === 'Todos' || e.programa === S.programa) &&
    (ignorar === 'periodo' || S.periodo === 'Todos' || e.periodo === S.periodo));
}

// Programas que tienen entregas del servicio elegido (o de todos, si no hay servicio elegido).
function programasDe(servicio) {
  const set = new Set(D.entregas.filter(e => servicio === 'Todos' || e.servicio === servicio).map(e => e.programa));
  return [...set].sort();
}

function llenarProgramas() {
  llenarSelect('f-programa', programasDe(S.servicio), S.programa, 'Todos los programas');
  S.programa = $('f-programa').value;
}

function llenarSelect(id, valores, actual, etiquetaTodos) {
  const sel = $(id); sel.replaceChildren();
  sel.append(h('option', { value: 'Todos', txt: etiquetaTodos }));
  for (const v of valores) sel.append(h('option', { value: v, txt: v }));
  sel.value = valores.includes(actual) ? actual : 'Todos';
}

function kpi(valor, texto, cls) {
  return h('div', { cls: 'kpi ' + (cls || '') }, h('div', { cls: 'v', txt: valor }), h('div', { cls: 't', txt: texto }));
}

function pintarKpis() {
  const C = aFecha(S.corte), r = resumen(filtrar(null), C);
  const k = $('kpis'); k.replaceChildren(
    kpi(r.exig, 'Entregas exigibles'),
    kpi(r.atiempo, 'Cumplidas a tiempo', 'ok'),
    kpi(r.fuera, 'Cumplidas fuera de plazo', 'ok'),
    kpi(pct(r.pct), 'Cumplimiento (a tiempo + fuera de plazo)', 'ok'),
    kpi(r.pend, 'Pendientes al corte'),
    kpi(r.venc, 'Vencidas sin cumplir al corte', r.venc ? 'alerta' : ''),
    kpi(r.sinf, 'Sin fecha de vencimiento'));
  if (D.futuras.length) k.append(h('div', { cls: 'kpi alerta', style: 'grid-column:1/-1' },
    h('div', { cls: 't', txt: `Revisar: ${D.futuras.length} entrega(s) con fecha de oficio posterior a hoy (${D.futuras.slice(0, 8).join(', ')}). Se cuentan según la fecha registrada.` })));
  if (!r.cuadra) k.append(h('div', { cls: 'kpi alerta', style: 'grid-column:1/-1' }, h('div', { cls: 't', txt: 'Atención: la suma de estados no coincide con las entregas exigibles. Revise el libro.' })));
}

// Tabla comparativa: filas = categorías; se filtra por todo, salvo la dimensión de la tabla.
function tablaComparativa(nombreCol, categorias, dimension, campo) {
  const C = aFecha(S.corte);
  const cab = h('tr', null, h('th', { txt: nombreCol }), h('th', { txt: 'Exigibles' }), h('th', { txt: 'A tiempo' }),
    h('th', { txt: 'Fuera de plazo' }), h('th', { txt: 'Pendientes' }), h('th', { txt: 'Vencidas' }),
    h('th', { txt: 'Sin fecha' }), h('th', { txt: '% cumplimiento' }), h('th', { txt: 'Avance' }));
  const cuerpo = h('tbody');
  const base = filtrar(dimension);
  for (const cat of categorias) {
    const r = resumen(base.filter(e => e[campo] === cat.valor), C);
    const fila = h('tr', { cls: r.exig ? '' : 'cero' },
      h('td', { txt: cat.texto }), h('td', { txt: r.exig }), h('td', { txt: r.atiempo }), h('td', { txt: r.fuera }),
      h('td', { txt: r.pend }), h('td', { cls: r.venc ? 'vencida' : '', txt: r.venc }), h('td', { txt: r.sinf }),
      h('td', { cls: 'pct', txt: pct(r.pct) }));
    const ancho = r.pct === null ? 0 : Math.round(r.pct * 100);
    fila.append(h('td', null, h('span', { cls: 'barra', title: pct(r.pct) }, h('span', { style: `width:${ancho}%` }))));
    cuerpo.append(fila);
  }
  return h('table', null, h('thead', null, cab), cuerpo);
}

function pintarTablas() {
  const tipos = D.tipos.map(t => ({ valor: t, texto: t }));
  $('t-tipo').textContent = '1. Avance por tipo de reporte';
  $('tabla-tipo').replaceChildren(tablaComparativa('Tipo de reporte', tipos, 'tipo', 'tipo'));
  $('t-servicio').textContent = '2. Avance por servicio (capítulo)';
  $('tabla-servicio').replaceChildren(tablaComparativa('Servicio', D.servicios.map(s => ({ valor: s, texto: s })), 'servicio', 'servicio'));
  const sufijo = S.servicio === 'Todos' ? '' : ` de ${S.servicio}`;
  $('t-programa').textContent = '3. Avance por programa' + sufijo;
  $('tabla-programa').replaceChildren(tablaComparativa('Programa', programasDe(S.servicio).map(p => ({ valor: p, texto: p })), 'programa', 'programa'));
  $('t-periodo').textContent = '4. Avance por período de entrega';
  $('tabla-periodo').replaceChildren(tablaComparativa('Período', D.periodos.map(p => ({ valor: p, texto: p })), 'periodo', 'periodo'));
  const aviso = h('p', { cls: 'aviso-tipo', txt: 'El articulado 2027 aún no está cargado en el libro: la fila de articulado aparecerá con cifras cuando se incorpore.' });
  if (!D.entregas.some(e => e.tipo === D.tipos[0])) $('tabla-tipo').append(aviso);
}

function pintarDetalle() {
  const C = aFecha(S.corte), q = S.buscar.trim().toLowerCase();
  const filas = [];
  for (const e of filtrar(null)) {
    const s = estadoAl(e, C);
    if (!s || s.cumple) continue;
    const texto = [e.id, e.responsable, e.servicio, e.programa, e.glosa, e.parte, e.oficio, e.materia].join(' ').toLowerCase();
    if (q && !texto.includes(q)) continue;
    filas.push({ e, est: s.est, orden: s.est === 'Vencida' ? 0 : s.est === 'Pendiente' ? 1 : 2, vence: e.vence || '9999' });
  }
  filas.sort((a, b) => a.orden - b.orden || a.vence.localeCompare(b.vence));
  const cab = h('tr', null, ...['ID', 'Tipo', 'Responsable', 'Servicio', 'Programa', 'Glosa', 'Período', 'Vence', 'Estado al corte', 'Días de atraso']
    .map(t => h('th', { txt: t })));
  const cuerpo = h('tbody');
  for (const f of filas.slice(0, LIMITE_DETALLE)) {
    const e = f.e;
    const dias = f.est === 'Vencida' ? Math.round((C - aFecha(e.vence)) / 86400000) : '';
    cuerpo.append(h('tr', null,
      h('td', { txt: e.id }), h('td', { txt: e.tipo }), h('td', { txt: e.responsable }), h('td', { txt: e.servicio }),
      h('td', { txt: e.programa }), h('td', { txt: `${e.glosa}${e.parte && e.parte !== '—' ? ' · ' + e.parte : ''}` }),
      h('td', { txt: e.periodo }), h('td', { txt: fechaES(e.vence) }),
      h('td', { cls: f.est === 'Vencida' ? 'vencida' : 'pendiente', txt: f.est === 'Vencida' ? 'Vencida' : f.est }),
      h('td', { txt: dias })));
  }
  $('detalle').replaceChildren(h('table', null, h('thead', null, cab), cuerpo));
  const extra = filas.length > LIMITE_DETALLE ? ` Se muestran las primeras ${LIMITE_DETALLE}; afine los filtros.` : '';
  $('conteo-detalle').textContent = `${filas.length} entrega(s) con vencimiento o sin cumplir al corte.${extra}`;
}

function pintarTodo() {
  pintarKpis(); pintarTablas(); pintarDetalle();
}

function iniciar() {
  $('sub').textContent = `Libro ${D.libro} · Agente versión ${D.version} · Generado el ${D.generado} por ${D.usuario}`;
  $('pie').textContent = `Cifras calculadas al corte indicado con los datos del libro al ${D.generado}. ` +
    `Un oficio cuenta como cumplido según la fecha registrada en el libro. Total de entregas en el libro: ${D.entregas.length}. ` +
    'Este reporte no reemplaza los oficios ni el libro: si algo no coincide, revise SEGUIMIENTO_2027.';
  llenarSelect('f-periodo', D.periodos, S.periodo, 'Todos los períodos');
  llenarSelect('f-tipo', D.tipos, S.tipo, 'Todos los tipos');
  llenarSelect('f-servicio', D.servicios, S.servicio, 'Todos los servicios');
  llenarProgramas();
  $('f-corte').value = S.corte;
  $('f-periodo').onchange = e => { S.periodo = e.target.value; pintarTodo(); };
  $('f-tipo').onchange = e => { S.tipo = e.target.value; pintarTodo(); };
  $('f-servicio').onchange = e => { S.servicio = e.target.value; llenarProgramas(); pintarTodo(); };
  $('f-programa').onchange = e => { S.programa = e.target.value; pintarTodo(); };
  $('f-corte').onchange = e => { if (e.target.value) { S.corte = e.target.value; pintarTodo(); } };
  $('b-hoy').onclick = () => { S.corte = D.hoy; $('f-corte').value = D.hoy; pintarTodo(); };
  $('buscar').oninput = e => { S.buscar = e.target.value; pintarDetalle(); };
  pintarTodo();
}
iniciar();
</script>
</body>
</html>
"""
