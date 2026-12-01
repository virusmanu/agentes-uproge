"""Estructura del libro de control de glosas, versión 2 (diciembre 2026).

Lleva un libro de la versión 1 a la versión 2 sin borrar datos, y es la única fuente de esa estructura: el libro
nuevo de plantilla se genera con el mismo código. Cambios:

- SEGUIMIENTO_2027, columna L (Estado): pasa a fórmula. Se calcula con el N° y la fecha del oficio, el vencimiento y
  el Resultado de la revisión (nueva columna AC: "Sin observación" / "Con observación"). Ya no se digita.
- Insumos de servicios (R a W): al recibirse se guarda la fecha del correo como fecha real, no como texto. "Pendiente"
  = no recibido; "No aplica" = el servicio no reporta esa entrega.
- BD_GLOSAS: tabla plana, una fila por entrega, con encabezados en la fila 5, para conectar Power BI.
- INFORME: cumplimiento por responsable, insumos por servicio, por tipo de gestión y por período. Selector de período.
- HISTORIAL y CORTES: fotos del estado de cada entrega (botón "Guardar corte mensual" del agente).
- Rangos de fórmulas ampliados hasta la fila FIN.
"""
import datetime, os, re
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter
import control_glosas_datos as CG

FIN = 2000
COL_K, COL_L, COL_M, COL_N, COL_I, COL_AB, COL_AC = 11, 12, 13, 14, 9, 28, 29
COL_INSUMOS = list(range(18, 24))            # R..W
SERVICIOS = CG.SERVICIOS_INSUMO
RESULTADO_HDR = 'Resultado de la revisión'
RESPONSABLES = ['UPROGE', 'SUBSE', 'ODEPA', 'INDAP', 'SAG', 'CONAF', 'CNR', 'SAG / INDAP', 'Cada servicio', 'Hacienda / DIPRES']
PERIODOS_ORDEN = ['T1-2027', 'T2-2027', 'T3-2027', 'T4-2027', 'Corte 31-mar', 'S1-2027', 'Corte 30-sep', 'S2-2027',
                  'Verif. S1-2027', 'Verif. S2-2027', 'Única', 'Año 2027', 'Por evento']
TIPOS = ['Ministerial', 'Institucional', 'Externo']

AZUL = '1F3864'
HDR = PatternFill('solid', fgColor=AZUL)
GRIS = PatternFill('solid', fgColor='F2F2F2')
INP = PatternFill('solid', fgColor='FFF2CC')
BORDE = Border(*(Side(style='thin', color='BFBFBF'),) * 4)


def _f(**k):
    size = k.pop('size', 10)
    return Font(name='Arial', size=size, **k)


HFONT = _f(bold=True, color='FFFFFF')


def es_v2(wb):
    return ('BD_GLOSAS' in wb.sheetnames and 'SEGUIMIENTO_2027' in wb.sheetnames
            and wb['SEGUIMIENTO_2027'].cell(5, COL_AC).value == RESULTADO_HDR)


def _ultima_fila(ws):
    ultima = 5
    for r in range(6, ws.max_row + 1):
        if ws.cell(r, 1).value not in (None, ''): ultima = r
    return ultima


def _titulo(ws, titulo, sub=None):
    ws['A1'] = 'MINISTERIO DE AGRICULTURA — UPROGE'; ws['A1'].font = _f(bold=True, size=9, color='595959')
    ws['A2'] = titulo; ws['A2'].font = _f(bold=True, size=14, color=AZUL)
    if sub: ws['A3'] = sub; ws['A3'].font = _f(italic=True, size=9, color='595959')


def _encabezado(ws, fila, cols, anchos):
    for i, (c, w) in enumerate(zip(cols, anchos), 1):
        celda = ws.cell(row=fila, column=i, value=c)
        celda.fill = HDR; celda.font = HFONT; celda.border = BORDE
        celda.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[fila].height = 32


def _formula_estado(r):
    return (f'=IF(I{r}="Por evento","No aplica (evento no ocurrido)",'
            f'IF(N{r}<>"",IF(AND(K{r}<>"",N{r}>K{r}),"Cumplido fuera de plazo",'
            f'IF(AC{r}="Con observación","Cumplido con observación","Cumplido sin observación")),'
            f'IF(K{r}="","Sin fecha",IF(K{r}<TODAY(),"Vencido sin cumplir","Pendiente"))))')


def _ampliar_rangos(wb, ultima):
    """Las fórmulas que apuntan a SEGUIMIENTO_2027 hasta la última fila pasan a FIN, para admitir filas nuevas."""
    patron = re.compile(r'\$(\d+)')
    for ws in wb.worksheets:
        for fila in ws.iter_rows():
            for c in fila:
                v = c.value
                if isinstance(v, str) and v.startswith('=') and 'SEGUIMIENTO_2027!' in v:
                    c.value = patron.sub(lambda m: f'${FIN}' if int(m.group(1)) == ultima else m.group(0), v)


def _periodos_de(ws, ultima):
    vistos = []
    for r in range(6, ultima + 1):
        p = ws.cell(r, COL_I).value
        if p and p not in vistos: vistos.append(p)
    orden = {p: i for i, p in enumerate(PERIODOS_ORDEN)}
    return sorted(vistos, key=lambda p: (orden.get(p, 99), vistos.index(p)))


def _parametros_periodos(wb, periodos):
    ws = wb['PARAMETROS']
    c = ws.cell(row=5, column=5, value='Períodos (selector de INFORME)')
    c.fill = HDR; c.font = HFONT; c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.column_dimensions['E'].width = 26
    ws.cell(row=6, column=5, value='Todos').font = _f(bold=True)
    for i, p in enumerate(periodos):
        ws.cell(row=7 + i, column=5, value=p).font = _f()


def _crear_bd(wb, ultima):
    ws = wb.create_sheet('BD_GLOSAS')
    _titulo(ws, 'Base de datos de glosas (una fila por entrega)',
            'Tabla plana para Power BI. Todo se calcula desde SEGUIMIENTO_2027: no se digita aquí.')
    cols = ['ID entrega', 'Tipo de gestión', 'Responsable', 'Servicio (capítulo)', 'ID glosa', 'Periodicidad', 'Período',
            'Vencimiento', 'Estado', 'N° oficio', 'Fecha del oficio', 'Días de atraso', 'Resultado de la revisión',
            'Insumos recibidos', 'Insumos pendientes', 'Materia (resumen)']
    _encabezado(ws, 5, cols, [11, 14, 16, 12, 22, 14, 14, 12, 26, 20, 13, 11, 18, 11, 11, 60])
    for r in range(6, ultima + 1):
        s = lambda col: f'SEGUIMIENTO_2027!{col}{r}'
        vals = [f'={s("A")}', f'=IF({s("G")}="","",LEFT({s("G")},FIND(" ",{s("G")})-1))', f'={s("C")}',
                f'={s("D")}', f'={s("E")}', f'={s("H")}', f'={s("I")}', f'=IF({s("K")}="","",{s("K")})',
                f'={s("L")}', f'=IF({s("M")}="","",{s("M")})', f'=IF({s("N")}="","",{s("N")})',
                f'=IF(OR(H{r}="",K{r}=""),"",MAX(0,K{r}-H{r}))', f'=IF({s("AC")}="","",{s("AC")})',
                f'=COUNT(SEGUIMIENTO_2027!R{r}:W{r})+COUNTIF(SEGUIMIENTO_2027!R{r}:W{r},"Recibido*")',
                f'=COUNTIF(SEGUIMIENTO_2027!R{r}:W{r},"Pendiente")', f'={s("AA")}']
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v); c.font = _f(); c.border = BORDE
        for j in (8, 11): ws.cell(row=r, column=j).number_format = 'dd-mm-yyyy'
    ws.freeze_panes = 'B6'
    ws.auto_filter.ref = f'A5:{get_column_letter(len(cols))}{ultima}'
    return ws


def _crear_informe(wb, periodos):
    if 'INFORME' in wb.sheetnames: del wb['INFORME']
    ws = wb.create_sheet('INFORME')
    _titulo(ws, 'Informe de cumplimiento de glosas 2027 — Partida 13',
            'Elija el período en la celda amarilla. Todas las cifras se recalculan desde SEGUIMIENTO_2027.')
    for col, ancho in zip('ABCDEFGHIJ', [36, 15, 15, 15, 17, 17, 15, 15, 3, 14]):
        ws.column_dimensions[col].width = ancho
    ws['A5'] = 'Período a consultar:'; ws['A5'].font = _f(bold=True)
    ws['B5'] = 'Todos'; ws['B5'].fill = INP; ws['B5'].font = _f(bold=True, color='0000FF'); ws['B5'].border = BORDE
    dv = DataValidation(type='list', formula1=f'=PARAMETROS!$E$6:$E${6 + len(periodos)}', allow_blank=False)
    ws.add_data_validation(dv); dv.add('B5')
    ws['I5'] = 'criterio'; ws['I5'].font = _f(size=8, color='808080')
    ws['J5'] = '=IF(B5="Todos","*",B5)'; ws['J5'].font = _f(size=8, color='808080')

    R = lambda col: f'SEGUIMIENTO_2027!${col}$6:${col}${FIN}'
    filtro_periodo = f'{R("I")},$J$5'

    def titulo_bloque(fila, texto):
        ws.cell(row=fila, column=1, value=texto).font = _f(bold=True, size=11, color=AZUL)

    def cabecera(fila, cols):
        _encabezado_sin_ancho(ws, fila, cols)

    # 1. Por responsable
    titulo_bloque(7, '1. Cumplimiento por responsable')
    cabecera(8, ['Responsable', 'Entregas', 'Cumplidas', 'Pendientes', 'Vencidas sin cumplir', 'Urgentes / próximas', 'Por evento', '% cumplimiento'])
    for i, resp in enumerate(RESPONSABLES):
        r = 9 + i
        crit = f'{R("C")},$A{r},{filtro_periodo}'
        ws.cell(row=r, column=1, value=resp)
        fx = [f'=COUNTIFS({crit})',
              f'=COUNTIFS({crit},{R("L")},"Cumplido*")',
              f'=COUNTIFS({crit},{R("L")},"Pendiente")',
              f'=COUNTIFS({crit},{R("L")},"Vencido sin cumplir")',
              f'=COUNTIFS({crit},{R("Q")},"URGENTE")+COUNTIFS({crit},{R("Q")},"PRÓXIMO")',
              f'=COUNTIFS({crit},{R("L")},"No aplica*")',
              f'=IFERROR(C{r}/(B{r}-G{r}),"-")']
        _escribir(ws, r, fx, pct=True)
    rt = 9 + len(RESPONSABLES)
    _escribir(ws, rt, [f'=SUM({L}9:{L}{rt - 1})' for L in 'BCDEFG'] + [f'=IFERROR(C{rt}/(B{rt}-G{rt}),"-")'], total=True, etiqueta='Total', pct=True)

    # 2. Insumos por servicio
    r0 = rt + 3
    titulo_bloque(r0, '2. Insumos que los servicios entregan a UPROGE (compromisos ministeriales)')
    cabecera(r0 + 1, ['Servicio', 'Insumos requeridos', 'Recibidos', 'Pendientes', '% recibido'])
    for i, (serv, col) in enumerate(zip(SERVICIOS, [get_column_letter(c) for c in COL_INSUMOS])):
        r = r0 + 2 + i
        crit = f'{R("C")},"UPROGE",{filtro_periodo},{R(col)},"<>No aplica",{R(col)},"<>—"'
        _escribir(ws, r, [f'=COUNTIFS({crit})',
                          f'=COUNTIFS({R("C")},"UPROGE",{filtro_periodo},{R(col)},">0")+COUNTIFS({R("C")},"UPROGE",{filtro_periodo},{R(col)},"Recibido*")',
                          f'=COUNTIFS({R("C")},"UPROGE",{filtro_periodo},{R(col)},"Pendiente")',
                          f'=IFERROR(C{r}/B{r},"-")'], etiqueta=serv, col_inicio=2, pct=True)
    # 3. Por tipo de gestión
    r1 = r0 + 2 + len(SERVICIOS) + 2
    titulo_bloque(r1, '3. Por tipo de gestión')
    cabecera(r1 + 1, ['Tipo de gestión', 'Entregas', 'Cumplidas', 'Pendientes', 'Vencidas sin cumplir'])
    for i, tipo in enumerate(TIPOS):
        r = r1 + 2 + i
        crit = f'{R("G")},"{tipo}*",{filtro_periodo}'
        _escribir(ws, r, [f'=COUNTIFS({crit})',
                          f'=COUNTIFS({crit},{R("L")},"Cumplido*")',
                          f'=COUNTIFS({crit},{R("L")},"Pendiente")',
                          f'=COUNTIFS({crit},{R("L")},"Vencido sin cumplir")'], etiqueta=tipo)
    # 4. Por período (sin filtro)
    r2 = r1 + 2 + len(TIPOS) + 2
    titulo_bloque(r2, '4. Por período (todas las entregas, sin filtro)')
    cabecera(r2 + 1, ['Período', 'Entregas', 'Cumplidas', 'Pendientes', 'Vencidas sin cumplir', '% cumplimiento'])
    for i, p in enumerate(periodos):
        r = r2 + 2 + i
        crit = f'{R("I")},$A{r}'
        _escribir(ws, r, [f'=COUNTIFS({crit})',
                          f'=COUNTIFS({crit},{R("L")},"Cumplido*")',
                          f'=COUNTIFS({crit},{R("L")},"Pendiente")',
                          f'=COUNTIFS({crit},{R("L")},"Vencido sin cumplir")',
                          f'=IFERROR(C{r}/(B{r}-COUNTIFS({crit},{R("L")},"No aplica*")),"-")'], etiqueta=p, pct=True)
    ws.sheet_view.showGridLines = False
    return ws


def _encabezado_sin_ancho(ws, fila, cols):
    for i, c in enumerate(cols, 1):
        celda = ws.cell(row=fila, column=i, value=c)
        celda.fill = HDR; celda.font = HFONT; celda.border = BORDE
        celda.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
    ws.row_dimensions[fila].height = 30


def _escribir(ws, fila, formulas, etiqueta=None, total=False, col_inicio=2, pct=False):
    """Escribe fórmulas desde col_inicio. Si pct, la última es un porcentaje."""
    if etiqueta is not None:
        c = ws.cell(row=fila, column=1, value=etiqueta)
        c.font = _f(bold=total); c.border = BORDE
    for j, f in enumerate(formulas, col_inicio):
        c = ws.cell(row=fila, column=j, value=f)
        c.font = _f(bold=total); c.border = BORDE; c.alignment = Alignment(horizontal='center')
        if pct and j == col_inicio + len(formulas) - 1:
            c.number_format = '0.0%'


def _crear_historial(wb):
    ws = wb.create_sheet('HISTORIAL')
    _titulo(ws, 'Historial de estados por corte',
            'Cada corte guarda el estado de todas las entregas en la fecha indicada. Lo escribe el agente (Guardar corte mensual).')
    cols = ['Fecha de corte', 'ID entrega', 'Responsable', 'Servicio (capítulo)', 'ID glosa', 'Período', 'Vencimiento',
            'Estado al corte', 'Días sobre el vencimiento', 'Resultado de la revisión']
    _encabezado(ws, 5, cols, [14, 11, 14, 12, 22, 14, 13, 26, 16, 18])
    ws.freeze_panes = 'B6'
    ws.auto_filter.ref = 'A5:J5'
    return ws


def _crear_cortes(wb):
    ws = wb.create_sheet('CORTES')
    _titulo(ws, 'Cortes guardados: evolución del cumplimiento',
            'Un renglón por corte, con las cifras al momento de guardarlo (valores fijos, no se recalculan).')
    cols = ['Fecha de corte', 'Entregas', 'Cumplidas', 'Pendientes', 'Vencidas sin cumplir', '% cumplimiento', 'Registrado el']
    _encabezado(ws, 5, cols, [14, 11, 11, 12, 16, 14, 18])
    ws.freeze_panes = 'A6'
    return ws


def _leeme(wb):
    ws = wb['LEEME']
    for fila in ws.iter_rows(min_col=1, max_col=1):
        for c in fila:
            if isinstance(c.value, str) and 'cambiar Estado' in c.value:
                c.value = c.value.replace('y cambiar Estado.', 'y registrar el oficio, la fecha y el resultado. El Estado se calcula solo.')
    r = ws.max_row + 2
    lineas = [
        ('H', 'Versión 2 (diciembre 2026): cambios de estructura'),
        ('', '• Estado (columna L) ya no se digita: se calcula con el N° y la fecha del oficio, el vencimiento y el Resultado (columna AC: Sin observación / Con observación).'),
        ('', '• Insumos (columnas R a W): al recibirse se escribe la fecha del correo como fecha real. "Pendiente" = no recibido; "No aplica" = el servicio no reporta esa entrega.'),
        ('', '• BD_GLOSAS: tabla plana, una fila por entrega, con encabezados en la fila 5. Es la fuente para conectar Power BI.'),
        ('', '• INFORME: cumplimiento por responsable, insumos por servicio, por tipo de gestión y por período. Elija el período en la celda amarilla.'),
        ('', '• HISTORIAL y CORTES: el agente guarda una foto del estado de todas las entregas (botón "Guardar corte mensual"), para ver la evolución mes a mes.'),
        ('', '• Rangos de fórmulas ampliados hasta la fila 2000. Si agrega una entrega nueva, copie hacia abajo las fórmulas de las columnas L, P, Q y la fila correspondiente de BD_GLOSAS.'),
    ]
    for tipo, texto in lineas:
        r += 1
        c = ws.cell(row=r, column=1, value=texto)
        c.alignment = Alignment(wrap_text=True, vertical='top')
        c.font = _f(bold=True, size=11, color=AZUL) if tipo == 'H' else _f()


def aplicar_estructura(wb):
    """Lleva el libro v1 a la v2 en memoria. Devuelve cuántos datos se convirtieron."""
    ws = wb['SEGUIMIENTO_2027']
    ultima = _ultima_fila(ws)
    stats = {'estados': 0, 'notas': 0, 'insumos': 0, 'filas': ultima - 5}
    # 1. Columna AC: resultado de la revisión, con los estados manuales de v1 convertidos
    h = ws.cell(5, COL_AC, RESULTADO_HDR)
    h.fill, h.font, h.alignment, h.border = copy(ws.cell(5, COL_AB).fill), copy(ws.cell(5, COL_AB).font), \
        copy(ws.cell(5, COL_AB).alignment), copy(ws.cell(5, COL_AB).border)
    ws.column_dimensions['AC'].width = 20
    for r in range(6, ultima + 1):
        viejo = ws.cell(r, COL_L).value
        if isinstance(viejo, str) and not viejo.startswith('='):
            if viejo.startswith('Cumplido con'):
                ws.cell(r, COL_AC, 'Con observación'); stats['estados'] += 1
            elif viejo.startswith('Cumplido'):
                ws.cell(r, COL_AC, 'Sin observación'); stats['estados'] += 1
            elif viejo in ('No recibido / Vencido', 'Sin información') and not ws.cell(r, COL_N).value:
                previo = ws.cell(r, COL_AB).value
                nota = f'Estado anterior: {viejo}'
                ws.cell(r, COL_AB, f'{previo} | {nota}' if previo else nota); stats['notas'] += 1
        for col in COL_INSUMOS:
            v = ws.cell(r, col).value
            if isinstance(v, str):
                m = re.match(r'Recibido (\d{2})-(\d{2})-(\d{4})$', v.strip())
                if m:
                    c = ws.cell(r, col, datetime.datetime(int(m[3]), int(m[2]), int(m[1])))
                    c.number_format = 'dd-mm-yyyy'; stats['insumos'] += 1
    for r in range(6, ultima + 1):
        c = ws.cell(r, COL_AC); c.fill = INP; c.font = _f(); c.border = BORDE
        # 2. Estado calculado
        e = ws.cell(r, COL_L, _formula_estado(r))
        e.fill = GRIS; e.font = _f(); e.border = BORDE
        for col in COL_INSUMOS:
            ws.cell(r, col).number_format = 'dd-mm-yyyy'
    ws['A3'] = ('Una fila por entrega. Celdas amarillas = se completan a mano. El Estado (L) se calcula solo. '
                'Insumos (R a W): fecha de recepción, "Pendiente" o "No aplica". Días restantes y Alerta se calculan solos.')
    # 3. Validaciones: se quitan las de v1 y se ponen las de v2
    ws.data_validations.dataValidation = []
    dv_res = DataValidation(type='list', formula1='"Sin observación,Con observación"', allow_blank=True)
    dv_res.add(f'AC6:AC{ultima}')
    dv_ins = DataValidation(type='custom', formula1='OR(ISNUMBER(R6),R6="Pendiente",R6="No aplica",LEFT(R6,8)="Recibido")',
                            allow_blank=True)
    dv_ins.add(f'R6:W{ultima}')
    ws.add_data_validation(dv_res); ws.add_data_validation(dv_ins)
    ws.conditional_formatting.add(f'L6:L{ultima}', CellIsRule(
        operator='equal', formula=['"Vencido sin cumplir"'], fill=PatternFill('solid', fgColor='F8CBAD'),
        font=Font(name='Arial', bold=True, color='9C0006')))
    # 4. Rangos y hojas nuevas
    _ampliar_rangos(wb, ultima)
    periodos = _periodos_de(ws, ultima)
    _parametros_periodos(wb, periodos)
    _crear_bd(wb, ultima)
    _crear_informe(wb, periodos)
    _crear_historial(wb)
    _crear_cortes(wb)
    _leeme(wb)
    orden = ['LEEME', 'RESUMEN', 'INFORME', 'COMPROMISOS', 'SEGUIMIENTO_2027', 'BD_GLOSAS', 'CORTES', 'HISTORIAL',
             'CALENDARIO', 'HITOS_CONTROL', 'CATALOGO_GLOSAS', 'PARAMETROS']
    wb._sheets = [wb[n] for n in orden if n in wb.sheetnames] + [s for s in wb.worksheets if s.title not in orden]
    wb.calculation.fullCalcOnLoad = True
    return stats


def actualizar_libro(ruta):
    """Copia de respaldo y paso a la versión 2. Devuelve None si el libro ya estaba actualizado."""
    if not ruta or not os.path.exists(ruta):
        raise CG.ErrorControlGlosas('No se encontró el libro de control de glosas. Use "Configurar libro".')
    try:
        wb = openpyxl.load_workbook(ruta)
    except PermissionError:
        raise CG.ErrorControlGlosas('El libro está abierto en Excel. Ciérrelo y vuelva a intentar.')
    if es_v2(wb):
        return None
    for hoja in ('SEGUIMIENTO_2027', 'COMPROMISOS', 'CATALOGO_GLOSAS', 'PARAMETROS'):
        if hoja not in wb.sheetnames:
            raise CG.ErrorControlGlosas(f'Al libro le falta la hoja {hoja}; no se puede actualizar.')
    copia = CG._respaldar_libro(ruta)
    stats = aplicar_estructura(wb)
    CG._guardar_libro(wb, ruta)
    return dict(stats, respaldo=copia)
