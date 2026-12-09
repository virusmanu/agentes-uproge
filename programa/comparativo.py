"""Comparativo 2026 vs 2025 (versión 3.1): ejecución acumulada y mensual del año en curso frente al año anterior.

Usa los mismos consolidados que el Reporte Mensualizado (el archivo que lee Power BI), sin volver a leer los informes
de los servicios:
  - año en curso: los consolidados de enero al mes del reporte (el que se acaba de generar en el mes seleccionado);
  - año anterior: los consolidados de la carpeta "informes del año anterior" (la serie comienza en octubre 2025).
Devengo acumulado = el devengo acumulado del consolidado del mes. % cumplimiento = devengo acumulado / presupuesto vigente.
Devengo mensual = acumulado del mes − acumulado del mes anterior. Como la serie del año anterior empieza en octubre,
el devengo mensual de octubre de ese año no es comparable (no hay consolidado de septiembre en la serie) y queda sin dato.
Nunca modifica los consolidados: solo los lee.
"""
import os, json, base64, datetime
import mensualizado as M

PLANT = M.PLANT
MESES = M.MESES
TIPOS = ['Gastos', 'Ingresos']
MED2 = ['Presupuesto Vigente', 'Monto Devengo']


class ErrorComparativo(Exception):
    pass


def _del_anio(carpeta_anio, anio, meses, actual=None, mes_actual=None):
    """[(mes, ruta o None, fuente)] de los meses pedidos de un año, leyendo cada carpeta 'MM Mes AAAA' de la carpeta del año."""
    out = []
    for m in meses:
        if m == mes_actual and actual and os.path.exists(actual):
            out.append((m, actual, 'este corte')); continue
        cm = M._carpeta_del_mes(carpeta_anio, anio, m) if carpeta_anio else None
        d = os.path.join(cm, 'MINAGRI') if cm else None
        of = M._buscar(d, f'MINAGRI Consolidado a {MESES[m - 1]} {anio}.xlsx')
        ag = M._buscar(d, f'MINAGRI Consolidado a {MESES[m - 1]} {anio} - AGENTE.xlsx')
        if of: out.append((m, of, 'oficial'))
        elif ag: out.append((m, ag, 'agente'))
        else: out.append((m, None, 'falta'))
    return out


def _por_servicio(ruta):
    """{(servicio, tipo): (presupuesto vigente, devengo acumulado)} en miles de pesos, sin el saldo final de caja."""
    g, _ = M._leer(ruta)
    h = g.groupby(['Servicio', 'Tipo'])[MED2].sum()
    return {(s, t): (float(r[MED2[0]]), float(r[MED2[1]])) for (s, t), r in h.iterrows() if t in TIPOS}


def datos(cortes26, cortes25, anio, anio_ant, mes, version='', log=lambda s: None):
    """Diccionario que lee la plantilla. cortes26/cortes25: [(mes, ruta, fuente)]."""
    cargas = {}
    for anio_, cortes in ((anio, cortes26), (anio_ant, cortes25)):
        for m, ruta, fuente in cortes:
            if not ruta: continue
            log(f'  {anio_} · {MESES[m - 1]}: {fuente} ({os.path.basename(ruta)})')
            cargas[(anio_, m)] = _por_servicio(ruta)
    if not any(k[0] == anio and k[1] == mes for k in cargas):
        raise ErrorComparativo(f'No está el consolidado de {MESES[mes - 1]} {anio}.')
    servicios = sorted({s for v in cargas.values() for (s, _t) in v}, key=lambda s: s[:2])
    si = {s: i for i, s in enumerate(servicios)}
    ti = {t: i for i, t in enumerate(TIPOS)}
    claves = sorted({(s, t) for v in cargas.values() for (s, t) in v}, key=lambda x: (si[x[0]], ti[x[1]]))
    filas = []
    for s, t in claves:
        fila = [si[s], ti[t]]
        for anio_ in (anio, anio_ant):
            vig, acu = [], []
            for m in range(1, 13):
                c = cargas.get((anio_, m))
                if c is not None and (s, t) in c:
                    vig.append(round(c[(s, t)][0], 3)); acu.append(round(c[(s, t)][1], 3))
                else:
                    vig.append(None); acu.append(None)
            fila += [vig, acu]
        filas.append(fila)
    disp = [(anio, m) in cargas for m in range(1, 13)]
    disp_ant = [(anio_ant, m) in cargas for m in range(1, 13)]
    corto = lambda s: s.split(' ', 1)[1] if ' ' in s else s
    return {'anio': anio, 'anio_ant': anio_ant, 'mes': mes, 'meses': MESES, 'disp': disp, 'disp_ant': disp_ant,
            'serv': [M.NOMBRE_SERV.get(corto(s), corto(s)) for s in servicios], 'tipo': TIPOS, 'filas': filas,
            'fuentes': [{'anio': anio, 'mes': MESES[m - 1], 'fuente': f, 'archivo': os.path.basename(r) if r else ''} for m, r, f in cortes26]
                       + [{'anio': anio_ant, 'mes': MESES[m - 1], 'fuente': f, 'archivo': os.path.basename(r) if r else ''} for m, r, f in cortes25 if r],
            'pie': f'Generado por el Agente de Ejecución Presupuestaria (versión {version}) el {datetime.datetime.now():%d-%m-%Y %H:%M}'}


def html(d, titulo):
    t = open(os.path.join(PLANT, 'comparativo.html'), encoding='utf-8').read()
    js = json.dumps(d, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
    t = t.replace('__TITULO__', titulo).replace('__LOGO_B__', M._b64('logo_b.png'))
    return t.replace('__DATA__', js)


def ruta_reporte(carpeta_mes, anio, anio_ant, mes):
    return os.path.join(carpeta_mes, 'MINAGRI', f'{mes:02d} {MESES[mes - 1]} {anio} - Comparativo {anio} vs {anio_ant} MINAGRI.html')


def generar(consolidado, anio, mes, carpeta_mes, carpeta_anio_ant, anio_ant, version='', log=lambda s: None):
    """Escribe el comparativo del mes. Devuelve (ruta, cortes del año en curso, cortes del año anterior)."""
    cortes26 = M.consolidados(carpeta_mes, anio, mes, actual=consolidado)
    if not carpeta_anio_ant or not os.path.isdir(carpeta_anio_ant):
        raise ErrorComparativo('Falta la carpeta de informes del año anterior (configuración: carpeta_informes_anio_anterior).')
    cortes25 = _del_anio(carpeta_anio_ant, anio_ant, range(1, 13))
    d = datos(cortes26, cortes25, anio, anio_ant, mes, version, log)
    ruta = ruta_reporte(carpeta_mes, anio, anio_ant, mes)
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    with open(ruta, 'w', encoding='utf-8') as f:
        f.write(html(d, f'Comparativo {anio} vs {anio_ant} · {MESES[mes - 1]} {anio}'))
    return ruta, cortes26, cortes25
