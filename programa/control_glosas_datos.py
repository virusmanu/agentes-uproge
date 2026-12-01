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
import os, re, shutil, datetime, configparser, contextlib, getpass, hashlib, json
from openpyxl.styles import Font

VERSION_AGENTE = '3.0'
MOD_HDR, QUIEN_HDR = 'Última modificación', 'Modificado por'
COL_MOD, COL_QUIEN = 30, 31                    # SEGUIMIENTO_2027, columnas AD y AE
TIPOS_REPORTE = ['Articulado (pendiente de carga)', 'Glosa ministerial', 'Glosa institucional', 'Externo (Hacienda/DIPRES)']
BLOQUEO = '.bloqueo_control_glosas.json'
MINUTOS_BLOQUEO = 30

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG = os.path.join(RAIZ, 'config.ini')
RESPALDOS = os.path.join(RAIZ, 'respaldos')
HOY_DIAS_VISTA = 60
SERVICIOS_INSUMO = ['SUBSE', 'ODEPA', 'INDAP', 'SAG', 'CONAF', 'CNR']
ESTADOS_CUMPLIDO = ['Cumplido sin observación', 'Cumplido con observación', 'Cumplido fuera de plazo']
TIPOS = ['Ministerial', 'Institucional']
COL_SUPLENTE = 34                              # SEGUIMIENTO_2027, columna AH (2.9)
BITACORA = 'BITACORA'
CAMPOS_BITACORA = {13: 'N° oficio del servicio', 14: 'Fecha del oficio', 24: 'N° oficio UPROGE', 29: 'Resultado de la revisión'}
CAMPOS_BITACORA.update({18 + i: f'Insumo {s}' for i, s in enumerate(SERVICIOS_INSUMO)})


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
CLAVE_REPO = 'carpeta_repositorio'
UPROGE = 'UPROGE'


class ArchivoExiste(ErrorControlGlosas):
    """Ya hay un archivo con ese nombre en el repositorio: la ventana pregunta si se reemplaza."""
    pass


class OficioRepetido(ErrorControlGlosas):
    """El N° de oficio ya está en otra entrega: la ventana pregunta si es el mismo oficio para varias glosas."""
    pass


def _guardar_clave(clave, valor):
    """Escribe una clave de [RUTAS] en config.ini sin tocar comentarios ni el resto del archivo."""
    lineas = open(CONFIG, encoding='utf-8').read().splitlines() if os.path.exists(CONFIG) else ['[RUTAS]']
    out, puesto = [], False
    for l in lineas:
        if not puesto and '=' in l and not l.lstrip().startswith(';') and l.split('=', 1)[0].strip() == clave:
            out.append(f'{clave} = {valor}'); puesto = True
        else:
            out.append(l)
    if not puesto:
        out.append(f'{clave} = {valor}')
    open(CONFIG, 'w', encoding='utf-8').write('\n'.join(out) + '\n')


def _leer_clave(clave):
    c = configparser.ConfigParser()
    try:
        c.read(CONFIG, encoding='utf-8')
        return c.get('RUTAS', clave, fallback='').strip().strip('"')
    except Exception:
        return ''


def guardar_ruta(ruta):
    _guardar_clave(CLAVE_RUTA, ruta)


def guardar_repositorio(carpeta):
    _guardar_clave(CLAVE_REPO, carpeta)


def ruta_repositorio(datos):
    """Carpeta 'Repositorio'. Si config.ini no la indica, queda junto al libro."""
    return _leer_clave(CLAVE_REPO) or os.path.join(os.path.dirname(datos['ruta']), 'Repositorio')


def _fecha(v):
    if v is None or v == '': return None
    if isinstance(v, datetime.datetime): return v.date()
    if isinstance(v, datetime.date): return v
    try: return datetime.date.fromisoformat(str(v)[:10])
    except ValueError: return None


def _txt(v):
    return '' if v is None else str(v).strip()


def es_version_2(wb):
    """Libro con la estructura de diciembre 2026 (columna AC de resultado y hojas BD_GLOSAS, INFORME, CORTES)."""
    return ('BD_GLOSAS' in wb.sheetnames and 'CORTES' in wb.sheetnames
            and wb['SEGUIMIENTO_2027'].cell(5, 29).value == 'Resultado de la revisión')


def tipo_reporte(nivel):
    """Categoría de reporte para el dashboard: articulado, glosa ministerial, institucional o externo."""
    n = _txt(nivel)
    if n.startswith('Articulado'): return TIPOS_REPORTE[0]
    if n.startswith('Ministerial'): return TIPOS_REPORTE[1]
    if n.startswith('Institucional'): return TIPOS_REPORTE[2]
    if n.startswith('Externo'): return TIPOS_REPORTE[3]
    return 'Sin clasificar'


def usuario():
    try:
        return getpass.getuser()
    except Exception:
        return os.environ.get('USERNAME') or os.environ.get('USER') or 'desconocido'


@contextlib.contextmanager
def bloqueo_libro(ruta):
    """Aviso de uso compartido (SharePoint): impide que dos personas escriban a la vez desde el agente.
    Es un bloqueo de aviso: no reemplaza el control de versiones de SharePoint."""
    carpeta, nombre = os.path.split(ruta)
    if os.path.exists(os.path.join(carpeta, '~$' + nombre)):
        raise ErrorControlGlosas('El libro está abierto en Excel por alguien. Pida que lo cierre y vuelva a intentar.')
    lock = os.path.join(carpeta, BLOQUEO)
    yo, ahora = usuario(), datetime.datetime.now()
    if os.path.exists(lock):
        try:
            with open(lock, encoding='utf-8') as f: d = json.load(f)
            desde = datetime.datetime.fromisoformat(d.get('desde', '2000-01-01T00:00:00'))
        except (OSError, ValueError):
            d, desde = {}, datetime.datetime(2000, 1, 1)
        if d.get('usuario') != yo and ahora - desde < datetime.timedelta(minutes=MINUTOS_BLOQUEO):
            raise ErrorControlGlosas(f'El libro lo está usando {d.get("usuario")} desde las {desde:%H:%M}.\n\n'
                                     'Espere a que termine o coordínelo con el equipo y vuelva a intentar.')
    with open(lock, 'w', encoding='utf-8') as f:
        json.dump({'usuario': yo, 'desde': ahora.isoformat(timespec='seconds')}, f)
    try:
        yield
    finally:
        try: os.remove(lock)
        except OSError: pass


def huella(filas):
    """SHA-256 de (ID, estado, vencimiento) de un corte: permite verificar después que no se alteró."""
    datos = [[f[0], f[1], f[2]] for f in filas]
    return hashlib.sha256(json.dumps(datos, ensure_ascii=False, separators=(',', ':')).encode('utf-8')).hexdigest()


def estado_de(e, hoy):
    """Mismo cálculo que la columna L del libro (fórmula): el agente lo replica para leer sin depender de Excel."""
    if e['periodo'] == 'Por evento':
        return 'No aplica (evento no ocurrido)'
    if e['fecha_oficio']:
        if e['vence'] and e['fecha_oficio'] > e['vence']:
            return 'Cumplido fuera de plazo'
        return 'Cumplido con observación' if e['resultado'] == 'Con observación' else 'Cumplido sin observación'
    if not e['vence']:
        return 'Sin fecha'
    return 'Vencido sin cumplir' if e['vence'] < hoy else 'Pendiente'


def insumo_pendiente(valor):
    """Vacío o 'Pendiente' = no recibido. 'No aplica' no cuenta como pendiente."""
    return valor is None or _txt(valor) in ('', 'Pendiente')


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
    if not es_version_2(wb):
        raise ErrorControlGlosas('El libro es de una versión anterior del control de glosas.\n\n'
                                 'Pulse "Actualizar estructura del libro" (se guarda una copia antes).')
    hoy = datetime.date.today()
    entregas = []
    for r in wb['SEGUIMIENTO_2027'].iter_rows(min_row=6, values_only=True):
        if not r[0]: continue
        e = {
            'id': _txt(r[0]), 'id_comp': _txt(r[1]), 'responsable': _txt(r[2]), 'servicio': _txt(r[3]),
            'id_glosa': _txt(r[4]), 'parte': _txt(r[5]), 'nivel': _txt(r[6]), 'periodicidad': _txt(r[7]),
            'periodo': _txt(r[8]), 'paquete': _txt(r[9]), 'vence': _fecha(r[10]),
            'oficio': _txt(r[12]), 'fecha_oficio': _fecha(r[13]), 'resultado': _txt(r[28]),
            'insumos': {s: r[17 + i] for i, s in enumerate(SERVICIOS_INSUMO)},
            'uproge': _txt(r[23]), 'materia': _txt(r[26]), 'suplente': _txt(r[COL_SUPLENTE - 1]) if len(r) >= COL_SUPLENTE else '',
        }
        e['estado'] = estado_de(e, hoy)
        entregas.append(e)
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
    prog = {c['id_glosa']: c['programa'] for c in catalogo}
    for e in entregas:
        e['programa'] = prog.get(e['id_glosa'], '') or 'Sin programa'
        e['tipo_reporte'] = tipo_reporte(e['nivel'])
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
                faltan = [s for s in SERVICIOS_INSUMO if insumo_pendiente(e['insumos'].get(s))
                          and _txt(e['insumos'].get(s)) != '—']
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


def _limpio(t):
    """Nombre seguro para carpetas y archivos de Windows."""
    return re.sub(r'[\\/:*?"<>|]+', '-', str(t)).strip().rstrip('.')


def servicios_que_reportan(entrega):
    """Servicio(s) que pueden reportar una entrega institucional. Una sola opción, o varias en 'Cada servicio'."""
    r = entrega['responsable']
    if r == UPROGE: return [UPROGE]
    if r in SERVICIOS_INSUMO: return [r]
    dentro = [x for x in SERVICIOS_INSUMO if x in r]
    return dentro or list(SERVICIOS_INSUMO)


def carpeta_entrega(base, entrega, servicio):
    """Repositorio / Periodo de reporte / Servicio / Glosa (ID completo)."""
    return os.path.join(base, _limpio(entrega['periodo']), _limpio(servicio), _limpio(entrega['id_glosa']))


def _entrega(datos, id_entrega):
    e = next((x for x in datos['entregas'] if x['id'] == id_entrega), None)
    if e is None: raise ErrorControlGlosas('No se encontró la entrega en el libro.')
    return e


def _revisar_conflictos(destinos, sobrescribir):
    existen = [d for d in destinos if os.path.exists(d)]
    if existen and not sobrescribir:
        raise ArchivoExiste('Ya existe en el repositorio:\n\n' + '\n'.join(os.path.basename(x) for x in existen)
                            + '\n\n¿Reemplazar?')


PREFIJO_RESPALDO = 'Sistema Control Glosas antes '
MAX_RESPALDOS = 60


def _rotar_respaldos(maximo=MAX_RESPALDOS):
    """Conserva los últimos 'maximo' respaldos y, de los más antiguos, el primero de cada mes.
    Solo borra copias que genera el propio programa (nunca el libro ni los oficios del Repositorio)."""
    if not os.path.isdir(RESPALDOS): return 0
    archivos = sorted(f for f in os.listdir(RESPALDOS) if f.startswith(PREFIJO_RESPALDO) and f.endswith('.xlsx'))
    if len(archivos) <= maximo: return 0
    borrados, meses = 0, set()
    for f in archivos[:-maximo]:
        mes = f[len(PREFIJO_RESPALDO):][:6]
        if mes not in meses:
            meses.add(mes); continue
        try:
            os.remove(os.path.join(RESPALDOS, f)); borrados += 1
        except OSError:
            pass
    return borrados


def _respaldar_libro(ruta):
    os.makedirs(RESPALDOS, exist_ok=True)
    copia = os.path.join(RESPALDOS, f'{PREFIJO_RESPALDO}{datetime.datetime.now():%Y%m%d-%H%M%S}.xlsx')
    shutil.copy2(ruta, copia)
    _rotar_respaldos()
    return copia


def _actualizar_fila(ruta, id_entrega, cambios):
    """cambios: {columna: valor}. Guarda el libro; lanza ErrorControlGlosas si está abierto en Excel."""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(ruta)
        ws = wb['SEGUIMIENTO_2027']
        fila = next((c.row for c in ws['A'] if c.value == id_entrega), None)
        if fila is None: raise ErrorControlGlosas('La entrega no está en el libro.')
        anteriores = {}
        for col, val in cambios.items():
            anteriores[col] = ws.cell(row=fila, column=col).value
            celda = ws.cell(row=fila, column=col, value=val)
            if isinstance(val, datetime.datetime): celda.number_format = 'dd-mm-yyyy'
        if ws.cell(5, COL_MOD).value == MOD_HDR:      # quién y cuándo cambió la fila (libro 2.8 o posterior)
            ahora = ws.cell(row=fila, column=COL_MOD, value=datetime.datetime.now().replace(second=0, microsecond=0))
            ahora.number_format = 'dd-mm-yyyy hh:mm'
            ws.cell(row=fila, column=COL_QUIEN, value=usuario())
        return wb, fila, anteriores
    except PermissionError:
        raise ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')


def _guardar_libro(wb, ruta):
    """Guardado atómico: se escribe un temporal y luego reemplaza al libro. Si se corta en medio, el libro original queda intacto."""
    tmp = ruta + '.tmp'
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.save(tmp)
        os.replace(tmp, ruta)
    except PermissionError:
        raise ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')
    finally:
        try:
            if os.path.exists(tmp): os.remove(tmp)
        except OSError:
            pass


def _registrar(datos, id_entrega, resultado, fecha_oficio, oficio_servicio='', oficio_uproge='',
               servicio=None, conductor=None, anexos=(), sobrescribir=False, aceptar_repetido=False):
    """Registra el cumplimiento de una entrega y guarda sus archivos en el repositorio.
    - Institucional: N° y fecha del oficio del servicio; el oficio conductor (PDF) va en
      Repositorio/Periodo/Servicio/Glosa, con el nombre 'ORD N - Servicio - Glosa.pdf'.
    - Ministerial: N° y fecha del oficio UPROGE; los archivos quedan a nombre de UPROGE.
    - SUBSE: solo la fecha del correo, sin archivos.
    Si ya existe un archivo con ese nombre, lanza ArchivoExiste (la ventana pregunta y vuelve a llamar)."""
    e = _entrega(datos, id_entrega)
    if resultado not in ESTADOS_CUMPLIDO[:2]: raise ErrorControlGlosas('Resultado no válido.')
    if fecha_oficio is None: raise ErrorControlGlosas('Falta la fecha del oficio.')
    if fecha_oficio > datetime.date.today():
        raise ErrorControlGlosas(f'La fecha del oficio ({fecha_oficio:%d-%m-%Y}) es posterior a hoy. Revise la fecha.')
    obs = 'Con observación' if 'con observación' in resultado else 'Sin observación'
    estado = estado_de(dict(e, fecha_oficio=fecha_oficio, resultado=obs), datetime.date.today())
    base = ruta_repositorio(datos)
    if e['responsable'] == 'SUBSE':
        copia = _respaldar_libro(datos['ruta'])
        nuevos = {29: obs, 13: 'Correo SUBSE', 14: datetime.datetime.combine(fecha_oficio, datetime.time())}
        wb, _, antes = _actualizar_fila(datos['ruta'], id_entrega, nuevos)
        _bitacora(wb, e, 'Registrar cumplimiento (correo SUBSE)', antes, nuevos, nota=f'Estado: {estado}')
        _guardar_libro(wb, datos['ruta'])
        return {'estado': estado, 'respaldo': copia, 'carpeta': None, 'archivos': []}
    ministerial = es_ministerial(e)
    if ministerial:
        numero = oficio_uproge.strip()
        if not numero: raise ErrorControlGlosas('Falta el N° de oficio UPROGE.')
        servicio_carpeta = UPROGE
    else:
        numero = oficio_servicio.strip()
        if not numero: raise ErrorControlGlosas('Falta el N° de oficio del servicio.')
        servicio_carpeta = servicio or servicios_que_reportan(e)[0]
        if servicio_carpeta not in servicios_que_reportan(e):
            raise ErrorControlGlosas('El servicio elegido no reporta esta entrega.')
    if not conductor: raise ErrorControlGlosas('Falta el oficio conductor (PDF).')
    usados = [x['id'] for x in datos['entregas'] if x['id'] != id_entrega and numero in (x['oficio'], x['uproge'])]
    if usados and not aceptar_repetido:
        raise OficioRepetido(f'El N° de oficio {numero} ya está registrado en: {", ".join(usados[:8])}'
                             + (' …' if len(usados) > 8 else '') + '.\n\nSi es el mismo oficio para otras glosas, puede guardarlo igual.')
    if not os.path.exists(conductor) or os.path.splitext(conductor)[1].lower() != '.pdf':
        raise ErrorControlGlosas('El oficio conductor debe ser un archivo PDF existente.')
    for a in anexos:
        if not os.path.exists(a): raise ErrorControlGlosas(f'No se encuentra el anexo {os.path.basename(a)}.')
    carpeta = carpeta_entrega(base, e, servicio_carpeta)
    idg = _limpio(e['id_glosa'])
    ord_ = _limpio(numero) if numero.upper().startswith('ORD') else f'ORD {_limpio(numero)}'   # no repetir "ORD"
    destinos = [(conductor, os.path.join(carpeta, f'{ord_} - {servicio_carpeta} - {idg}.pdf'))]
    for n, a in enumerate(anexos, 1):
        destinos.append((a, os.path.join(carpeta, f'{ord_} - {servicio_carpeta} - {idg} - Anexo {n}'
                                                   f'{os.path.splitext(a)[1].lower()}')))
    _revisar_conflictos([d for _, d in destinos], sobrescribir)
    cambios = {29: obs, 13: None if ministerial else numero,
               14: datetime.datetime.combine(fecha_oficio, datetime.time())}
    if ministerial: cambios[24] = numero
    copia = _respaldar_libro(datos['ruta'])
    for origen, destino in destinos:
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        shutil.copy2(origen, destino)
    wb, _, antes = _actualizar_fila(datos['ruta'], id_entrega, cambios)
    _bitacora(wb, e, 'Registrar cumplimiento', antes, cambios, nota=f'Estado: {estado}. Archivos: '
              + ', '.join(os.path.basename(d) for _, d in destinos))
    _guardar_libro(wb, datos['ruta'])
    return {'estado': estado, 'respaldo': copia, 'carpeta': carpeta, 'archivos': [d for _, d in destinos]}


def _registrar_insumo(datos, id_entrega, servicio, fecha, archivo=None, sobrescribir=False):
    """Marca como recibido el insumo de un servicio (con la fecha del correo) y, si se adjunta,
    guarda el archivo en Repositorio/Periodo/Servicio/Glosa como 'Insumo - Servicio - Glosa - fecha'."""
    if servicio not in SERVICIOS_INSUMO: raise ErrorControlGlosas('Servicio no válido.')
    if fecha is None: raise ErrorControlGlosas('Falta la fecha del correo.')
    if fecha > datetime.date.today():
        raise ErrorControlGlosas(f'La fecha del correo ({fecha:%d-%m-%Y}) es posterior a hoy. Revise la fecha.')
    e = _entrega(datos, id_entrega)
    destino = None
    if archivo:
        if not os.path.exists(archivo): raise ErrorControlGlosas('No se encuentra el archivo del insumo.')
        destino = os.path.join(carpeta_entrega(ruta_repositorio(datos), e, servicio),
                               f'Insumo - {_limpio(servicio)} - {_limpio(e["id_glosa"])} - {fecha:%d-%m-%Y}'
                               f'{os.path.splitext(archivo)[1].lower()}')
        _revisar_conflictos([destino], sobrescribir)
    copia = _respaldar_libro(datos['ruta'])
    if destino:
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        shutil.copy2(archivo, destino)
    nuevos = {18 + SERVICIOS_INSUMO.index(servicio): datetime.datetime.combine(fecha, datetime.time())}
    wb, _, antes = _actualizar_fila(datos['ruta'], id_entrega, nuevos)
    _bitacora(wb, e, f'Registrar insumo {servicio}', antes, nuevos, nota=f'Archivo: {os.path.basename(destino)}' if destino else '')
    _guardar_libro(wb, datos['ruta'])
    return {'respaldo': copia, 'archivo': destino}


def marcar_insumo(datos, id_entrega, servicio):
    """Marca el insumo como recibido hoy, sin archivo (doble clic en el visor)."""
    return registrar_insumo(datos, id_entrega, servicio, datetime.date.today())


def _guardar_corte(datos, hoy=None):
    """Guarda una foto del estado de todas las entregas en HISTORIAL y un resumen en CORTES (valores fijos)."""
    import openpyxl
    hoy = hoy or datetime.date.today()
    try:
        wb = openpyxl.load_workbook(datos['ruta'])
    except PermissionError:
        raise ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')
    if 'HISTORIAL' not in wb.sheetnames or 'CORTES' not in wb.sheetnames:
        raise ErrorControlGlosas('El libro no tiene las hojas HISTORIAL y CORTES.\n\n'
                                 'Pulse "Actualizar estructura del libro".')
    ws_h, ws_c = wb['HISTORIAL'], wb['CORTES']
    if any(isinstance(c.value, datetime.datetime) and c.value.date() == hoy for c in ws_c['A'][5:]):
        raise ErrorControlGlosas(f'Ya hay un corte guardado con fecha {hoy:%d-%m-%Y}.\n\n'
                                 'Para reemplazarlo, borre sus filas en CORTES y en HISTORIAL.')
    filas = []
    for e in datos['entregas']:
        est = estado_de(e, hoy)
        dias = ''
        if e['vence'] and e['fecha_oficio']:
            dias = (e['fecha_oficio'] - e['vence']).days if e['fecha_oficio'] > e['vence'] else ''
        elif e['vence'] and e['vence'] < hoy:
            dias = (hoy - e['vence']).days
        filas.append((e, est, dias))
    copia = _respaldar_libro(datos['ruta'])
    f0 = ws_h.max_row + 1
    fecha_dt = datetime.datetime.combine(hoy, datetime.time())
    for i, (e, est, dias) in enumerate(filas):
        valores = [fecha_dt, e['id'], e['responsable'], e['servicio'], e['id_glosa'], e['periodo'],
                   datetime.datetime.combine(e['vence'], datetime.time()) if e['vence'] else None,
                   est, dias if dias != '' else None, e['resultado'] or None]
        for j, v in enumerate(valores, 1):
            c = ws_h.cell(row=f0 + i, column=j, value=v)
            if isinstance(v, datetime.datetime): c.number_format = 'dd-mm-yyyy'
    aplicables = [x for x in filas if x[1] != 'No aplica (evento no ocurrido)']
    cumplidas = sum(1 for _, est, _ in filas if est.startswith('Cumplido'))
    vencidas = sum(1 for _, est, _ in filas if est == 'Vencido sin cumplir')
    pendientes = sum(1 for _, est, _ in filas if est in ('Pendiente', 'Sin fecha'))
    pct = round(cumplidas / len(aplicables), 4) if aplicables else None
    fc = ws_c.max_row + 1
    huella_corte = huella([(e['id'], est, e['vence'].isoformat() if e['vence'] else None) for e, est, _ in filas])
    for j, v in enumerate([fecha_dt, len(aplicables), cumplidas, pendientes, vencidas, pct,
                           datetime.datetime.now().replace(microsecond=0), VERSION_AGENTE, usuario(), huella_corte], 1):
        c = ws_c.cell(row=fc, column=j, value=v)
        if j in (1, 7): c.number_format = 'dd-mm-yyyy hh:mm' if j == 7 else 'dd-mm-yyyy'
        if j == 6: c.number_format = '0.0%'
    _bitacora(wb, None, 'Guardar corte mensual', {}, {}, nota=f'Corte al {hoy:%d-%m-%Y}: {len(aplicables)} entregas aplicables')
    _guardar_libro(wb, datos['ruta'])
    return {'respaldo': copia, 'fecha': hoy, 'entregas': len(aplicables), 'cumplidas': cumplidas,
            'pendientes': pendientes, 'vencidas': vencidas, 'pct': pct}


def _formato_bitacora(v):
    if isinstance(v, datetime.datetime): return v.strftime('%d-%m-%Y')
    if isinstance(v, datetime.date): return v.strftime('%d-%m-%Y')
    return '' if v is None else str(v)


def _bitacora(wb, e, accion, antes, nuevos, nota=''):
    """BITÁCORA: registro solo de agregado. Una fila por campo cambiado: quién, cuándo, valor anterior y nuevo.
    El agente nunca borra ni reescribe filas; la hoja queda protegida en el libro."""
    if BITACORA not in wb.sheetnames:
        ws = wb.create_sheet(BITACORA)
        ws['A1'] = 'Bitácora de cambios (solo agregado)'
        ws['A1'].font = Font(name='Arial', bold=True, size=14, color='1F3864')
        ws['A2'] = 'Cada cambio que hace el agente queda registrado aquí. No se borra ni se edita.'
        for i, h in enumerate(['Fecha', 'Hora', 'Usuario', 'Acción', 'ID entrega', 'Campo', 'Valor anterior',
                               'Valor nuevo', 'Nota'], 1):
            ws.cell(5, i, h).font = Font(name='Arial', bold=True)
        for col, ancho in zip('ABCDEFGHI', [12, 8, 16, 32, 12, 28, 26, 26, 60]):
            ws.column_dimensions[col].width = ancho
        ws.freeze_panes = 'A6'
    ws = wb[BITACORA]
    fila = max(ws.max_row + 1, 6)
    ahora = datetime.datetime.now().replace(second=0, microsecond=0)
    registros = [(CAMPOS_BITACORA.get(col, f'Columna {col}'), antes.get(col), nuevos.get(col)) for col in antes]
    if not registros: registros = [('—', None, None)]
    for campo, anterior, nuevo in registros:
        valores = [ahora.date(), f'{ahora:%H:%M}', usuario(), accion, e['id'] if e else '', campo,
                   _formato_bitacora(anterior), _formato_bitacora(nuevo), nota]
        for j, v in enumerate(valores, 1):
            c = ws.cell(row=fila, column=j, value=v)
            if j == 1: c.number_format = 'dd-mm-yyyy'
        fila += 1


def registrar(datos, *args, **kwargs):
    with bloqueo_libro(datos['ruta']):
        return _registrar(datos, *args, **kwargs)


def registrar_insumo(datos, id_entrega, servicio, fecha, archivo=None, sobrescribir=False):
    with bloqueo_libro(datos['ruta']):
        return _registrar_insumo(datos, id_entrega, servicio, fecha, archivo=archivo, sobrescribir=sobrescribir)


def guardar_corte(datos, hoy=None):
    with bloqueo_libro(datos['ruta']):
        return _guardar_corte(datos, hoy=hoy)


def verificar_cortes(ruta):
    """Recalcula la huella de cada corte desde HISTORIAL y la compara con la guardada en CORTES.
    Devuelve una lista de {fecha, ok, entregas, motivo}. Un corte sin huella es anterior a la versión 2.8."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, data_only=True)
    if 'CORTES' not in wb.sheetnames or 'HISTORIAL' not in wb.sheetnames:
        raise ErrorControlGlosas('El libro no tiene las hojas CORTES y HISTORIAL.')
    por_fecha = {}
    for r in wb['HISTORIAL'].iter_rows(min_row=6, values_only=True):
        if not r[0] or not isinstance(r[0], datetime.datetime): continue
        vence = r[6].date().isoformat() if isinstance(r[6], datetime.datetime) else None
        por_fecha.setdefault(r[0].date(), []).append((_txt(r[1]), _txt(r[7]), vence))
    resultados = []
    for r in wb['CORTES'].iter_rows(min_row=6, values_only=True):
        if not r[0] or not isinstance(r[0], datetime.datetime): continue
        fecha = r[0].date()
        filas = por_fecha.get(fecha, [])
        if not r[9] or str(r[9]).startswith('sin huella'):
            resultados.append({'fecha': fecha, 'ok': None, 'entregas': len(filas), 'motivo': 'Sin huella (corte anterior a la versión 2.8)'})
            continue
        ok = huella(filas) == _txt(r[9])
        resultados.append({'fecha': fecha, 'ok': ok, 'entregas': len(filas),
                           'motivo': 'Íntegro: coincide con la huella guardada' if ok else 'ALTERADO: no coincide con la huella guardada'})
    return resultados


# ---------------------------------------------------------------- versión 2.9
def oficios_de(datos, e):
    """Oficios conductores (PDF 'ORD ...') guardados en el Repositorio para una entrega. SUBSE responde por correo: no tiene."""
    if e['responsable'] == 'SUBSE': return []
    base = ruta_repositorio(datos)
    servicios = [UPROGE] if es_ministerial(e) else servicios_que_reportan(e)
    out = []
    for s in servicios:
        carpeta = carpeta_entrega(base, e, s)
        if os.path.isdir(carpeta):
            out += [os.path.join(carpeta, f) for f in sorted(os.listdir(carpeta))
                    if f.startswith('ORD ') and f.lower().endswith('.pdf')]
    return out


def cumplidas_sin_archivo(datos):
    """Entregas cumplidas (no SUBSE) sin oficio conductor guardado en el Repositorio."""
    return [e for e in datos['entregas'] if e['estado'].startswith('Cumplido') and e['responsable'] != 'SUBSE'
            and not oficios_de(datos, e)]


def resumen_responsables(datos):
    """Semáforo por responsable. Mismas reglas que el INFORME: % = (a tiempo + fuera de plazo) / (total - por evento)."""
    grupos = {}
    for e in datos['entregas']:
        g = grupos.setdefault(e['responsable'] or 'Sin responsable', {
            'responsable': e['responsable'] or 'Sin responsable', 'suplentes': set(), 'total': 0, 'atiempo': 0,
            'fuera': 0, 'pend': 0, 'venc': 0, 'sinf': 0, 'evento': 0})
        if e['suplente']: g['suplentes'].add(e['suplente'])
        g['total'] += 1
        est = e['estado']
        if est.startswith('Cumplido sin') or est.startswith('Cumplido con'): g['atiempo'] += 1
        elif est == 'Cumplido fuera de plazo': g['fuera'] += 1
        elif est == 'Vencido sin cumplir': g['venc'] += 1
        elif est == 'Pendiente': g['pend'] += 1
        elif est == 'Sin fecha': g['sinf'] += 1
        elif est.startswith('No aplica'): g['evento'] += 1
    for g in grupos.values():
        exigibles = g['total'] - g['evento']
        g['pct'] = (g['atiempo'] + g['fuera']) / exigibles if exigibles else None
        g['suplente'] = ', '.join(sorted(g.pop('suplentes')))
    return sorted(grupos.values(), key=lambda g: g['responsable'])


def controles_cierre(datos, hoy=None):
    """Controles del cierre mensual, calculados igual que los del INFORME. Cada uno debe dar 0 casos."""
    hoy = hoy or datetime.date.today()
    ent = datos['entregas']
    cumplidas = [e for e in ent if e['estado'].startswith('Cumplido')]
    controles = [
        ('Oficios con fecha posterior a hoy', [e for e in ent if e['fecha_oficio'] and e['fecha_oficio'] > hoy]),
        ('Entregas sin programa asignado', [e for e in ent if e['programa'] == 'Sin programa']),
        ('Cumplidas sin N° de oficio (ni UPROGE ni servicio)', [e for e in cumplidas if not e['oficio'] and not e['uproge']]),
        ('Cumplidas sin oficio conductor guardado en el Repositorio', cumplidas_sin_archivo(datos)),
    ]
    return [{'control': nombre, 'casos': len(lista), 'ok': not lista, 'ids': [e['id'] for e in lista]}
            for nombre, lista in controles]


def texto_recordatorio(vista, servicio, hoy=None):
    """Borrador de recordatorio de insumos pendientes que debe entregar un servicio a UPROGE."""
    hoy = hoy or datetime.date.today()
    filas = [x for x in vista['insumos'] if servicio in x['faltan']]
    lineas = [f'Estimado/a {servicio}:', '',
              f'Le recordamos los insumos pendientes para los compromisos de la Partida 13, al {hoy:%d-%m-%Y}:', '']
    for x in filas:
        e = x['entrega']
        lineas.append(f'- {e["id_glosa"]} · {e["periodo"]} · entregar antes del {x["plazo"]:%d-%m-%Y}')
    if not filas: lineas.append('(No hay insumos pendientes de este servicio en los próximos 60 días.)')
    lineas += ['', 'Quedo atento/a a cualquier consulta.', '', 'Saludos cordiales,', 'UPROGE – MINAGRI']
    return f'Recordatorio insumos glosas – {servicio}', '\n'.join(lineas)


def enlace_mailto(asunto, cuerpo):
    """Enlace mailto: abre el correo predeterminado (Outlook en Windows) con el borrador listo."""
    from urllib.parse import quote
    return f'mailto:?subject={quote(asunto)}&body={quote(cuerpo)}'


def estado_libro(ruta):
    """Estado para la barra superior de la ventana: versión de estructura, último corte y último cambio registrado."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta, data_only=True)
    marca = None
    if 'PARAMETROS' in wb.sheetnames:
        for r in wb['PARAMETROS'].iter_rows(values_only=True):
            if r and r[0] == 'Versión de la estructura del libro':
                marca = _txt(r[2]) or None
    fechas = []
    if 'CORTES' in wb.sheetnames:
        fechas = [_fecha(r[0]) for r in wb['CORTES'].iter_rows(min_row=6, values_only=True) if _fecha(r[0])]
    ultimo = None
    if BITACORA in wb.sheetnames:
        for r in wb[BITACORA].iter_rows(min_row=6, values_only=True):
            if r[0] and r[2]: ultimo = {'fecha': _fecha(r[0]), 'hora': _txt(r[1]), 'usuario': _txt(r[2]), 'accion': _txt(r[3])}
    return {'marca': marca, 'corte': max(fechas) if fechas else None, 'ultimo': ultimo}


# ---------------------------------------------------------------- revertir un registro (2.9.1)
FECHAS_BITACORA = {'Fecha del oficio'} | {f'Insumo {s}' for s in SERVICIOS_INSUMO}
_CAMPO_COL = {v: k for k, v in CAMPOS_BITACORA.items()}


def _celda_desde_bitacora(campo, texto):
    if texto in (None, ''): return None
    if campo in FECHAS_BITACORA:
        try:
            return datetime.datetime.strptime(texto, '%d-%m-%Y')
        except ValueError:
            return texto                      # p. ej. 'Pendiente' o 'No aplica' en los insumos
    return texto


def _grupos_bitacora(ws):
    """Agrupa las filas de la bitácora por registro (misma fecha, hora, usuario, acción y entrega)."""
    grupos, orden = {}, []
    for i, r in enumerate(ws.iter_rows(min_row=6, values_only=True), start=6):
        if not r[0] or not r[3]: continue
        fecha = _fecha(r[0])
        clave = f'{fecha.isoformat()}|{r[1]}|{r[2]}|{r[3]}|{r[4] or ""}'
        g = grupos.get(clave)
        if g is None:
            g = {'clave': clave, 'fecha': fecha, 'hora': _txt(r[1]), 'usuario': _txt(r[2]), 'accion': _txt(r[3]),
                 'id': _txt(r[4]), 'nota': _txt(r[8]), 'campos': []}
            grupos[clave] = g; orden.append(clave)
        g['campos'].append((_txt(r[5]), r[6], r[7]))
    return [grupos[k] for k in orden]


def _nota_revierte(g):
    return f'Revierte {g["fecha"]:%d-%m-%Y} {g["hora"]} {g["usuario"]}'


def ultimos_registros(ruta, n=15):
    """Últimos registros hechos por el agente que se pueden revertir (más recientes primero)."""
    import openpyxl
    wb = openpyxl.load_workbook(ruta)
    if BITACORA not in wb.sheetnames: return []
    grupos = _grupos_bitacora(wb[BITACORA])
    revertidos = {g['nota'] for g in grupos if g['accion'].startswith('Revertir')}
    utiles = [g for g in grupos if g['id'] and not g['accion'].startswith(('Revertir', 'Guardar corte'))]
    for g in utiles:
        g['revertido'] = _nota_revierte(g) in revertidos
    return list(reversed(utiles))[:n]


def revertir(ruta, clave, carpeta_repositorio):
    """Restaura los valores anteriores de un registro de la bitácora. Solo si el valor actual sigue siendo el
    que dejó ese registro. Los PDF guardados por ese registro se mueven a '_revertidos' (no se borran)."""
    import openpyxl
    with bloqueo_libro(ruta):
        try:
            wb = openpyxl.load_workbook(ruta)
        except PermissionError:
            raise ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')
        if BITACORA not in wb.sheetnames: raise ErrorControlGlosas('El libro no tiene bitácora.')
        grupos = _grupos_bitacora(wb[BITACORA])
        g = next((x for x in grupos if x['clave'] == clave), None)
        if g is None: raise ErrorControlGlosas('No se encontró el registro en la bitácora.')
        if any(x['accion'].startswith('Revertir') and x['nota'] == _nota_revierte(g) for x in grupos):
            raise ErrorControlGlosas('Ese registro ya fue revertido.')
        posteriores = [x for x in grupos if x['id'] == g['id'] and x['fecha'] >= g['fecha'] and x is not g
                       and not x['accion'].startswith('Revertir')]
        ws = wb['SEGUIMIENTO_2027']
        fila = next((c.row for c in ws['A'] if c.value == g['id']), None)
        if fila is None: raise ErrorControlGlosas('La entrega del registro ya no está en el libro.')
        actuales, restaurar = {}, {}
        for campo, anterior, nuevo in g['campos']:
            col = _CAMPO_COL.get(campo)
            if col is None: raise ErrorControlGlosas(f'No se puede revertir el campo "{campo}".')
            actual = ws.cell(fila, col).value
            if _formato_bitacora(actual) != _formato_bitacora(_celda_desde_bitacora(campo, nuevo)):
                raise ErrorControlGlosas(f'El campo "{campo}" cambió después de este registro (ahora dice '
                                         f'"{_formato_bitacora(actual)}"). Revise la entrega a mano.')
            actuales[col] = actual
            restaurar[col] = _celda_desde_bitacora(campo, anterior)
        copia = _respaldar_libro(ruta)
        for col, val in restaurar.items():
            c = ws.cell(fila, col)
            c.value = val                     # (ws.cell(..., value=None) no borraría el valor)
            if isinstance(val, datetime.datetime): c.number_format = 'dd-mm-yyyy'
        _bitacora(wb, {'id': g['id']}, f'Revertir: {g["accion"]}', actuales, restaurar, nota=_nota_revierte(g))
        _guardar_libro(wb, ruta)
    movidos = _mover_pdf_revertidos(carpeta_repositorio, g['nota'])
    return {'respaldo': copia, 'campos': len(restaurar), 'movidos': movidos,
            'advertencia': 'Hay cambios posteriores en esta entrega: revise si siguen siendo correctos.' if posteriores else ''}


def _mover_pdf_revertidos(base, nota):
    """Mueve (no borra) los archivos que el registro guardó, a una carpeta '_revertidos' junto a cada uno."""
    if not nota or 'Archivos: ' not in nota or not os.path.isdir(base): return []
    nombres = {n.strip() for n in nota.split('Archivos: ', 1)[1].split(',') if n.strip()}
    movidos = []
    for raiz, _dirs, archivos in os.walk(base):
        if '_revertidos' in raiz: continue
        for a in archivos:
            if a in nombres:
                destino_dir = os.path.join(raiz, '_revertidos')
                os.makedirs(destino_dir, exist_ok=True)
                os.replace(os.path.join(raiz, a), os.path.join(destino_dir, a))
                movidos.append(a)
    return movidos


# ---------------------------------------------------------------- versión 3.0: búsqueda, ficha e informe
def _norm(t):
    import unicodedata
    return unicodedata.normalize('NFKD', str(t or '')).encode('ascii', 'ignore').decode().lower()


def buscar(datos, texto, limite=300):
    """Búsqueda global: cada palabra debe aparecer en ID, glosa, oficio, materia, programa, responsable, período o estado.
    No distingue mayúsculas ni tildes."""
    palabras = _norm(texto).split()
    if not palabras: return []
    out = []
    for e in datos['entregas']:
        texto_e = _norm(' '.join(str(x or '') for x in (e['id'], e['id_glosa'], e['oficio'], e['uproge'], e['materia'],
                                                       e['programa'], e['responsable'], e['periodo'], e['estado'])))
        if all(p in texto_e for p in palabras):
            out.append(e)
            if len(out) >= limite: break
    return out


def ficha_glosa(datos, id_glosa):
    """Todo lo que se sabe de una glosa: texto, compromisos, entregas, oficios guardados y catálogo."""
    cat = next((g for g in datos['catalogo'] if g['id_glosa'] == id_glosa), None)
    ents = sorted([e for e in datos['entregas'] if e['id_glosa'] == id_glosa],
                  key=lambda e: (e['vence'] or datetime.date.max, e['periodo']))
    return {'id_glosa': id_glosa, 'catalogo': cat, 'nivel': _nivel_de(datos, id_glosa),
            'compromisos': [c for c in datos['compromisos'].values() if c['id_glosa'] == id_glosa],
            'entregas': ents, 'oficios': {e['id']: oficios_de(datos, e) for e in ents}}


def historial_glosa(ruta, ids_entregas):
    """Cambios de la bitácora de las entregas dadas (más recientes primero)."""
    import openpyxl
    if not ids_entregas: return []
    wb = openpyxl.load_workbook(ruta)
    if BITACORA not in wb.sheetnames: return []
    ids = set(ids_entregas)
    out = []
    for r in wb[BITACORA].iter_rows(min_row=6, values_only=True):
        if r[0] and _txt(r[4]) in ids:
            out.append({'fecha': _fecha(r[0]), 'hora': _txt(r[1]), 'usuario': _txt(r[2]), 'accion': _txt(r[3]),
                        'id': _txt(r[4]), 'campo': _txt(r[5]), 'anterior': _txt(r[6]), 'nuevo': _txt(r[7])})
    return list(reversed(out))


def datos_informe(datos, hoy=None):
    """Cifras del informe para la OPS y el gabinete. Usa las mismas reglas que el INFORME y el reporte HTML."""
    hoy = hoy or datetime.date.today()
    vista = vista_60_dias(datos, hoy)
    resumen = resumen_responsables(datos)
    total = {k: sum(g[k] for g in resumen) for k in ('total', 'atiempo', 'fuera', 'pend', 'venc', 'sinf', 'evento')}
    exigibles = total['total'] - total['evento']
    total['pct'] = (total['atiempo'] + total['fuera']) / exigibles if exigibles else None
    return {'hoy': hoy, 'total': total, 'resumen': resumen,
            'vencidas': vista['vencidas'],
            'fuera': [e for e in datos['entregas'] if e['estado'] == 'Cumplido fuera de plazo'],
            'insumos': vista['insumos'], 'controles': controles_cierre(datos, hoy),
            'sin_archivo': cumplidas_sin_archivo(datos)}
