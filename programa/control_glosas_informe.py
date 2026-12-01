"""Informe de cumplimiento de glosas para la OPS del Senado y el gabinete (Word, sin dependencias externas).

Las cifras vienen de control_glosas_datos.datos_informe, con las mismas reglas que el INFORME del libro y el reporte HTML.
"""
import datetime, os
import control_glosas_datos as CG
import word as W

NOTA = ('Cumplimiento = entregas cumplidas a tiempo más cumplidas fuera de plazo, sobre las entregas exigibles '
        '(se excluyen las "Por evento"). Ambas cumplidas cuentan como cumplimiento; las fuera de plazo se muestran aparte. '
        'Las cifras se calculan con la fecha de corte indicada.')


def _pct(x):
    return f'{x:.1%}' if x is not None else '—'


def generar(datos, carpeta, ahora=None):
    ahora = ahora or datetime.datetime.now()
    d = CG.datos_informe(datos, ahora.date())
    t = d['total']
    doc = W.Documento('Informe de cumplimiento de glosas 2027', fecha=ahora.date())
    doc.parrafo(f'Partida 13 · Ministerio de Agricultura · Cifras al {d["hoy"]:%d-%m-%Y} · Libro: {os.path.basename(datos["ruta"])} · '
                f'Agente versión {CG.VERSION_AGENTE}', tam=9.5, color='595959', al='left')
    doc.seccion('1. Resumen')
    doc.tabla(['Indicador', 'Valor'], [
        ['Entregas exigibles', str(t['total'] - t['evento'])],
        ['Cumplidas a tiempo', str(t['atiempo'])],
        ['Cumplidas fuera de plazo', str(t['fuera'])],
        ['Cumplimiento', _pct(t['pct'])],
        ['Pendientes (vigentes)', str(t['pend'])],
        ['Vencidas sin cumplir', str(t['venc'])],
        ['Sin fecha de vencimiento', str(t['sinf'])],
    ], anchos=[6360, 3000])
    doc.parrafo(NOTA, tam=9, i=True, color='595959')
    doc.seccion('2. Cumplimiento por responsable')
    doc.tabla(['Responsable', 'Suplente', 'Entregas', 'A tiempo', 'Fuera', 'Pendientes', 'Vencidas', '%'],
              [[g['responsable'], g['suplente'] or '—', str(g['total']), str(g['atiempo']), str(g['fuera']),
                str(g['pend']), str(g['venc']), _pct(g['pct'])] for g in d['resumen']],
              anchos=[1800, 1250, 1250, 1000, 900, 1200, 1000, 960],
              alinear=['left', 'left'] + ['center'] * 6)
    _lista(doc, '3. Entregas vencidas sin cumplir', d['vencidas'], 'Vence')
    _lista(doc, '4. Cumplidas fuera de plazo', d['fuera'], 'Oficio')
    doc.seccion('5. Insumos pendientes para pedir (próximos 60 días)')
    if d['insumos']:
        doc.tabla(['Pedir antes del', 'Glosa', 'Responsable', 'Insumos pendientes'],
                  [[f'{x["plazo"]:%d-%m-%Y}', x['entrega']['id_glosa'], x['entrega']['responsable'], ', '.join(x['faltan'])]
                   for x in d['insumos']], anchos=[1700, 2600, 2000, 3060], alinear=['left'] * 4)
    else:
        doc.parrafo('No hay insumos pendientes para pedir en los próximos 60 días.')
    doc.seccion('6. Controles de integridad (deben dar 0 casos)')
    doc.tabla(['Control', 'Casos', 'Estado'],
              [[c['control'], str(c['casos']), 'OK' if c['ok'] else 'REVISAR'] for c in d['controles']],
              anchos=[6360, 1200, 1800], alinear=['left', 'center', 'center'])
    doc.seccion('7. Nota metodológica')
    doc.parrafo('Los oficios cuentan según la fecha registrada en el libro. El detalle por glosa, con su historial de cambios, '
                'está en el libro (hojas SEGUIMIENTO_2027, BITACORA y HISTORIAL).', tam=9.5)
    os.makedirs(carpeta, exist_ok=True)
    ruta = os.path.join(carpeta, f'Informe cumplimiento glosas {ahora:%Y%m%d-%H%M%S}.docx')
    doc.guardar(ruta)
    return ruta


def _lista(doc, titulo, entregas, col):
    doc.seccion(titulo)
    if not entregas:
        doc.parrafo('Ninguna.'); return
    doc.tabla(['Vence', 'Glosa', 'Responsable', 'Período', 'Materia'],
              [[f'{e["vence"]:%d-%m-%Y}' if e['vence'] else 'Sin fecha', e['id_glosa'], e['responsable'], e['periodo'],
                (e['materia'] or '')[:160]] for e in entregas],
              anchos=[1200, 1700, 1500, 1400, 3560], alinear=['left'] * 5)
