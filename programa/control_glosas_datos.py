"""Control y Seguimiento de Glosas (Partida 13): lógica de datos, sin ventanas.

Lee el libro "Sistema Control Glosas MINAGRI 2027.xlsx" (hojas COMPROMISOS, SEGUIMIENTO_2027, CATALOGO_GLOSAS y
PARAMETROS) y permite registrar el cumplimiento de una entrega. El libro no se incluye en este repositorio: lo
mantiene UPROGE y su ruta va en config.ini (archivo_control_glosas).

Reglas:
- Insumos de servicios (solo compromisos ministeriales): el plazo interno para pedirlos son los días de PARAMETROS C6
  antes del vencimiento legal. Se mantienen los plazos de 2026.
- Glosas sin plazo explícito: las de periodicidad trimestral o semestral vencen 30 días tras el cierre del período
  (ya vienen calculadas en el libro). Las de entrega única o anual sin fecha quedan "Sin fecha" hasta que el
  articulado o la revisión de UPROGE la fije.
- SUBSE recibe sus respuestas por correo: se registra solo la fecha del correo, sin N° de oficio.
"""
import os, re, shutil, datetime, configparser

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG = os.path.join(RAIZ, 'config.ini')
RESPALDOS = os.path.join(RAIZ, 'respaldos')
HOY_DIAS_VISTA = 60
SERVICIOS_INSUMO = ['SUBSE', 'ODEPA', 'INDAP', 'SAG', 'CONAF', 'CNR']
ESTADOS_CUMPLIDO = ['Cumplido sin observación', 'Cumplido con observación', 'Cumplido fuera de plazo']
TIPOS = ['Ministerial', 'Institucional']


class ErrorControlGlosas(Exception):
    pass


def ruta_libro():
    c = configparser.ConfigParser()
    try:
        c.read(CONFIG, encoding='utf-8')
        v = c.get('RUTAS', 'archivo_control_glosas', fallback='').strip().strip('"')
    except Exception:
        v = ''
    return v


CLAVE_RUTA = 'archivo_control_glosas'


def guardar_ruta(ruta):
    """Guarda la ruta del libro en config.ini (clave archivo_control_glosas) sin tocar el resto del archivo."""
    lineas = open(CONFIG, encoding='utf-8').read().splitlines() if os.path.exists(CONFIG) else ['[RUTAS]']
    out, puesto = [], False
    for l in lineas:
        if not puesto and '=' in l and not l.lstrip().startswith(';') and l.split('=', 1)[0].strip() == CLAVE_RUTA:
            out.append(f'{CLAVE_RUTA} = {ruta}'); puesto = True
        else:
            out.append(l)
    if not puesto:
        out.append(f'{CLAVE_RUTA} = {ruta}')
    open(CONFIG, 'w', encoding='utf-8').write('\n'.join(out) + '\n')


def _fecha(v):
    if v is None or v == '': return None
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    try: return datetime.date.fromisoformat(str(v)[:10])
    except ValueError: return None


def _txt(v):
    return '' if v is None else str(v).strip()


def cargar(ruta):
    """Devuelve el libro como listas de diccionarios. Lanza ErrorControlGlosas si falta algo."""
    import openpyxl
    if not ruta or not os.path.exists(ruta):
        raise ErrorControlGlosas('No se encontró el libro de control de glosas.\n\n'
                                 'Use el botón "Configurar libro" para elegir el archivo '
                                 '"Sistema Control Glosas MINAGRI 2027.xlsx".')
    try:
        wb = openpyxl.load_workbook(ruta, data_only=False)
    except PermissionError:
        raise ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')
    for hoja in ('SEGUIMIENTO_2027', 'COMPROMISOS', 'CATALOGO_GLOSAS', 'PARAMETROS'):
        if hoja not in wb.sheetnames:
            raise ErrorControlGlosas(f'Al libro le falta la hoja {hoja}.')
    entregas = []
    for r in wb['SEGUIMIENTO_2027'].iter_rows(min_row=6, values_only=True):
        if not r[0]: continue
        entregas.append({
            'id': _txt(r[0]), 'id_comp': _txt(r[1]), 'responsable': _txt(r[2]), 'servicio': _txt(r[3]),
            'id_glosa': _txt(r[4]), 'parte': _txt(r[5]), 'nivel': _txt(r[6]), 'periodicidad': _txt(r[7]),
            'periodo': _txt(r[8]), 'paquete': _txt(r[9]), 'vence': _fecha(r[10]), 'estado': _txt(r[11]),
            'oficio': _txt(r[12]), 'fecha_oficio': _fecha(r[13]),
            'insumos': {s: _txt(r[17 + i]) for i, s in enumerate(SERVICIOS_INSUMO)},
            'uproge': _txt(r[23]), 'materia': _txt(r[26]),
        })
    compromisos = {}
    for r in wb['COMPROMISOS'].iter_rows(min_row=6, values_only=True):
        if not r[0]: continue
        compromisos[_txt(r[0])] = {'id_glosa': _txt(r[1]), 'nivel': _txt(r[7]), 'responsable': _txt(r[8]),
                                   'materia': _txt(r[13])}
    catalogo = []
    for r in wb['CATALOGO_GLOSAS'].iter_rows(min_row=6, values_only=True):
        if not r[0]: continue
        catalogo.append({'id_glosa': _txt(r[0]), 'nivel_ley': _txt(r[1]), 'servicio': _txt(r[2]), 'programa': _txt(r[3]),
                         'numero': _txt(r[4]), 'tipo': _txt(r[5]), 'genera': _txt(r[6]) == 'Sí',
                         'texto': _txt(r[10])})
    dias = {}
    p = wb['PARAMETROS']
    dias['insumo'] = int(p['C6'].value or 15); dias['recordatorio'] = int(p['C7'].value or 10)
    return {'entregas': entregas, 'compromisos': compromisos, 'catalogo': catalogo, 'dias': dias, 'ruta': ruta}


def es_ministerial(entrega):
    return entrega['nivel'].startswith('Ministerial')


def plazo_insumo(entrega, dias):
    if not entrega['vence'] or not es_ministerial(entrega): return None
    return entrega['vence'] - datetime.timedelta(days=dias['insumo'])


def _pendiente(e):
    return not e['estado'].startswith('Cumplido') and not e['estado'].startswith('No aplica')


def vista_60_dias(datos, hoy=None):
    """Tres listas para el visor: plazos, insumos por entregar y pendientes, dentro de los próximos 60 días
    (las vencidas sin cumplir aparecen siempre, porque siguen pendientes)."""
    hoy = hoy or datetime.date.today()
    hasta = hoy + datetime.timedelta(days=HOY_DIAS_VISTA)
    en_ventana = lambda f: f is not None and f <= hasta
    plazos, insumos, pendientes = [], [], []
    for e in datos['entregas']:
        if e['periodicidad'] == 'Publicación web (permanente)' or e['periodo'] == 'Por evento':
            continue
        if en_ventana(e['vence']) and e['vence'] >= hoy:
            plazos.append(e)
        if _pendiente(e) and e['vence'] is not None and e['vence'] <= hasta:
            pendientes.append(e)
        if es_ministerial(e) and e['vence'] is not None:
            pi = plazo_insumo(e, datos['dias'])
            if pi is not None and pi <= hasta and e['vence'] >= hoy:
                faltan = [s for s in SERVICIOS_INSUMO if e['insumos'].get(s) == 'Pendiente']
                if faltan:
                    insumos.append({'entrega': e, 'plazo': pi, 'faltan': faltan})
    plazos.sort(key=lambda e: e['vence']); pendientes.sort(key=lambda e: e['vence'])
    insumos.sort(key=lambda x: x['plazo'])
    sin_fecha = sum(1 for e in datos['entregas'] if _pendiente(e) and e['vence'] is None and e['periodo'] != 'Por evento')
    vencidas = [e for e in datos['entregas'] if _pendiente(e) and e['vence'] and e['vence'] < hoy]
    return {'plazos': plazos, 'insumos': insumos, 'pendientes': pendientes, 'sin_fecha': sin_fecha,
            'vencidas': vencidas, 'hoy': hoy, 'hasta': hasta}


def _nivel_de(datos, id_glosa):
    """Tipo de una glosa (Ministerial o Institucional), tomado de sus compromisos."""
    niveles = {c['nivel'] for c in datos['compromisos'].values() if c['id_glosa'] == id_glosa}
    if any(n.startswith('Ministerial') for n in niveles): return 'Ministerial'
    if any(n.startswith('Institucional') for n in niveles): return 'Institucional'
    return None


def _capitulo_de(id_glosa):
    """'13.03.01 G18' -> '03 Instituto de Desarrollo Agropecuario'; '13 Partida G01' -> 'Partida'."""
    m = re.match(r'13\.(\d{2})\.\d{2} G', id_glosa) or re.match(r'13\.(\d{2}) Capítulo G', id_glosa)
    return m.group(1) if m else 'Partida'


def glosas_informacion(datos, tipo, capitulo=None, programa=None):
    """Glosas que generan reporte, filtradas por tipo (Ministerial / Institucional) y capítulo / programa."""
    res = []
    for g in datos['catalogo']:
        if not g['genera']: continue
        if _nivel_de(datos, g['id_glosa']) != tipo: continue
        cap = _capitulo_de(g['id_glosa'])
        if capitulo and cap != capitulo: continue
        if programa and g['programa'] != programa: continue
        res.append(g)
    return res


def capitulos(datos, tipo):
    out = {}
    for g in glosas_informacion(datos, tipo):
        out.setdefault(_capitulo_de(g['id_glosa']), g['servicio'])
    return sorted(out.items())


def programas(datos, tipo, capitulo):
    return sorted({g['programa'] for g in glosas_informacion(datos, tipo, capitulo)})


def entregas_de(datos, id_glosa):
    """Entregas de una glosa, con las pendientes primero."""
    es = [e for e in datos['entregas'] if e['id_glosa'] == id_glosa]
    es.sort(key=lambda e: (not _pendiente(e), e['vence'] or datetime.date.max))
    return es


def registrar(datos, id_entrega, resultado, fecha_oficio, oficio_servicio='', oficio_uproge='', hoy=None):
    """Guarda el cumplimiento de una entrega en el libro. Antes respalda el libro en respaldos/.
    resultado: 'Cumplido sin observación' o 'Cumplido con observación'. Si la fecha es posterior al vencimiento,
    el estado pasa a 'Cumplido fuera de plazo'. Para SUBSE solo se guarda la fecha del correo."""
    import openpyxl
    e = next((x for x in datos['entregas'] if x['id'] == id_entrega), None)
    if e is None: raise ErrorControlGlosas('No se encontró la entrega en el libro.')
    if resultado not in ESTADOS_CUMPLIDO[:2]: raise ErrorControlGlosas('Resultado no válido.')
    if fecha_oficio is None: raise ErrorControlGlosas('Falta la fecha del oficio.')
    estado = resultado
    if e['vence'] and fecha_oficio > e['vence']: estado = 'Cumplido fuera de plazo'
    es_subse = e['responsable'] == 'SUBSE'   # SUBSE responde por correo: solo fecha
    if es_subse:
        oficio_servicio = 'Correo SUBSE'; oficio_uproge = ''
    os.makedirs(RESPALDOS, exist_ok=True)
    copia = os.path.join(RESPALDOS, f'Sistema Control Glosas antes {datetime.datetime.now():%Y%m%d-%H%M%S}.xlsx')
    shutil.copy2(datos['ruta'], copia)
    try:
        wb = openpyxl.load_workbook(datos['ruta'])
        ws = wb['SEGUIMIENTO_2027']
        fila = next((c.row for c in ws['A'] if c.value == id_entrega), None)
        if fila is None: raise ErrorControlGlosas('La entrega no está en el libro.')
        ws.cell(row=fila, column=12, value=estado)
        ws.cell(row=fila, column=13, value=oficio_servicio or None)
        ws.cell(row=fila, column=14, value=datetime.datetime.combine(fecha_oficio, datetime.time()))
        ws.cell(row=fila, column=14).number_format = 'dd-mm-yyyy'
        if oficio_uproge and not es_subse: ws.cell(row=fila, column=24, value=oficio_uproge)
        wb.calculation.fullCalcOnLoad = True
        wb.save(datos['ruta'])
    except PermissionError:
        raise ErrorControlGlosas('No se pudo guardar: el libro está abierto en Excel. Ciérrelo y vuelva a intentar. '
                                 f'Se guardó una copia de respaldo en {copia}.')
    return {'estado': estado, 'respaldo': copia}


def marcar_insumo(datos, id_entrega, servicio):
    """Marca como recibido el insumo de un servicio para una entrega ministerial."""
    import openpyxl
    if servicio not in SERVICIOS_INSUMO: raise ErrorControlGlosas('Servicio no válido.')
    os.makedirs(RESPALDOS, exist_ok=True)
    shutil.copy2(datos['ruta'], os.path.join(RESPALDOS, f'Sistema Control Glosas antes {datetime.datetime.now():%Y%m%d-%H%M%S}.xlsx'))
    try:
        wb = openpyxl.load_workbook(datos['ruta'])
        ws = wb['SEGUIMIENTO_2027']
        fila = next((c.row for c in ws['A'] if c.value == id_entrega), None)
        if fila is None: raise ErrorControlGlosas('La entrega no está en el libro.')
        ws.cell(row=fila, column=18 + SERVICIOS_INSUMO.index(servicio), value='Recibido')
        wb.calculation.fullCalcOnLoad = True
        wb.save(datos['ruta'])
    except PermissionError:
        raise ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')
