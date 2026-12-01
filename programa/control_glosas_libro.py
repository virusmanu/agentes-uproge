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


ESTRUCTURA = '2.9'
MARCA_ESTRUCTURA = 'Versión de la estructura del libro'


def marca_estructura(wb):
    """Versión de la estructura escrita en PARAMETROS (None si el libro es anterior a la marca)."""
    ws = wb['PARAMETROS']
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 1).value == MARCA_ESTRUCTURA:
            return str(ws.cell(r, 3).value or '')
    return None


def _escribir_marca(wb):
    ws = wb['PARAMETROS']
    fila = next((r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == MARCA_ESTRUCTURA), ws.max_row + 2)
    ws.cell(fila, 1, MARCA_ESTRUCTURA).font = _f(size=8, color='808080')
    ws.cell(fila, 3, ESTRUCTURA).font = _f(size=8, color='808080')


def es_actual(wb):
    """Libro con la estructura vigente (2.9): bitácora, responsable suplente y hojas protegidas."""
    return ('DETALLE_ALERTAS' in wb.sheetnames and 'SEGUIMIENTO_2027' in wb.sheetnames
            and marca_estructura(wb) == ESTRUCTURA)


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
    if 'BD_GLOSAS' in wb.sheetnames: del wb['BD_GLOSAS']
    ws = wb.create_sheet('BD_GLOSAS')
    _titulo(ws, 'Base de datos de glosas (una fila por entrega)',
            'Tabla plana para Power BI. Todo se calcula desde SEGUIMIENTO_2027: no se digita aquí.')
    cols = ['ID entrega', 'Tipo de gestión', 'Responsable', 'Servicio (capítulo)', 'ID glosa', 'Periodicidad', 'Período',
            'Vencimiento', 'Estado', 'N° oficio', 'Fecha del oficio', 'Días de atraso', 'Resultado de la revisión',
            'Insumos recibidos', 'Insumos pendientes', 'Materia (resumen)', 'Programa', 'Última modificación',
            'Modificado por']
    _encabezado(ws, 5, cols, [11, 14, 16, 12, 22, 14, 14, 12, 26, 20, 13, 11, 18, 11, 11, 60, 34, 16, 16])
    for r in range(6, ultima + 1):
        s = lambda col: f'SEGUIMIENTO_2027!{col}{r}'
        vals = [f'={s("A")}', f'=IF({s("G")}="","",LEFT({s("G")},FIND(" ",{s("G")})-1))', f'={s("C")}',
                f'={s("D")}', f'={s("E")}', f'={s("H")}', f'={s("I")}', f'=IF({s("K")}="","",{s("K")})',
                f'={s("L")}', f'=IF({s("M")}="","",{s("M")})', f'=IF({s("N")}="","",{s("N")})',
                f'=IF(OR(H{r}="",K{r}=""),"",MAX(0,K{r}-H{r}))', f'=IF({s("AC")}="","",{s("AC")})',
                f'=COUNT(SEGUIMIENTO_2027!R{r}:W{r})+COUNTIF(SEGUIMIENTO_2027!R{r}:W{r},"Recibido*")',
                f'=COUNTIF(SEGUIMIENTO_2027!R{r}:W{r},"Pendiente")', f'={s("AA")}',
                f'={s("AF")}', f'=IF({s("AD")}="","",{s("AD")})', f'=IF({s("AE")}="","",{s("AE")})']
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=v); c.font = _f(); c.border = BORDE
        for j in (8, 11): ws.cell(row=r, column=j).number_format = 'dd-mm-yyyy'
        ws.cell(row=r, column=18).number_format = 'dd-mm-yyyy hh:mm'
    ws.freeze_panes = 'B6'
    ws.auto_filter.ref = f'A5:{get_column_letter(len(cols))}{ultima}'
    return ws


# Criterio de cada tabla del INFORME: (etiqueta, expresión del criterio). Si la expresión es $A{fila}, se compara con la
# etiqueta; si es un texto entre comillas con *, se usa como patrón (p. ej. "Ministerial*").
SERVICIOS_CAP = ['MINAGRI', 'SUBSE', 'ODEPA', 'INDAP', 'SAG', 'CONAF', 'CNR']
COL_PROG_SEG = 'AF'        # Programa (fórmula desde CATALOGO_GLOSAS)
COL_AUX_SEG = 'AG'         # Orden en alertas (auxiliar)


def _programas_de(wb, ultima):
    """Programas que tienen entregas en el libro (según CATALOGO_GLOSAS). Se fijan al armar el informe."""
    catalogo = {}
    for r in wb['CATALOGO_GLOSAS'].iter_rows(min_row=6, values_only=True):
        if r[0]: catalogo[str(r[0]).strip()] = str(r[3] or '').strip()
    usados = set()
    ws = wb['SEGUIMIENTO_2027']
    for r in range(6, ultima + 1):
        idg = ws.cell(r, 5).value
        if idg: usados.add(catalogo.get(str(idg).strip(), '') or 'Sin programa')
    return sorted(usados)


def _bloque_cumplimiento(ws, fila, titulo, etiqueta, filas, col_criterio, filtro, total_base):
    """Tabla de cumplimiento con columnas que cuadran entre sí (control en la columna K).
    filas: lista de (texto a mostrar, expresión de criterio). total_base: criterio que cuenta todas las entregas."""
    R = lambda col: f'SEGUIMIENTO_2027!${col}$6:${col}${FIN}'
    ws.cell(row=fila, column=1, value=titulo).font = _f(bold=True, size=11, color=AZUL)
    cols = [etiqueta, 'Entregas', 'Cumplidas a tiempo', 'Cumplidas fuera de plazo', 'Pendientes', 'Vencidas sin cumplir',
            'Sin fecha', 'Por evento', '% cumplimiento', 'Urgentes / próximas (30 días)', 'Cuadratura']
    _encabezado_sin_ancho(ws, fila + 1, cols)
    primera = fila + 2
    for i, (texto, crit_expr) in enumerate(filas):
        r = primera + i
        crit = f'{R(col_criterio)},{crit_expr.format(r=r)},{filtro}'
        ws.cell(row=r, column=1, value=texto).font = _f()
        fx = [f'=COUNTIFS({crit})',
              f'=COUNTIFS({crit},{R("L")},"Cumplido sin observación")+COUNTIFS({crit},{R("L")},"Cumplido con observación")',
              f'=COUNTIFS({crit},{R("L")},"Cumplido fuera de plazo")',
              f'=COUNTIFS({crit},{R("L")},"Pendiente")',
              f'=COUNTIFS({crit},{R("L")},"Vencido sin cumplir")',
              f'=COUNTIFS({crit},{R("L")},"Sin fecha")',
              f'=COUNTIFS({crit},{R("L")},"No aplica*")']
        _escribir(ws, r, fx, col_inicio=2)
        ws.cell(row=r, column=9, value=f'=IFERROR((C{r}+D{r})/(B{r}-H{r}),"-")')
        ws.cell(row=r, column=10, value=f'=COUNTIFS({crit},{R("Q")},"URGENTE")+COUNTIFS({crit},{R("Q")},"PRÓXIMO")')
        ws.cell(row=r, column=11, value=f'=IF(B{r}=C{r}+D{r}+E{r}+F{r}+G{r}+H{r},"OK","REVISAR")')
        for j in range(2, 12):
            c = ws.cell(row=r, column=j); c.font = _f(); c.border = BORDE; c.alignment = Alignment(horizontal='center')
        ws.cell(row=r, column=9).number_format = '0.0%'
    ult = primera + len(filas) - 1
    t = ult + 1
    ws.cell(row=t, column=1, value='Total').font = _f(bold=True)
    for j, L in zip(range(2, 9), 'BCDEFGH'):
        ws.cell(row=t, column=j, value=f'=SUM({L}{primera}:{L}{ult})')
    ws.cell(row=t, column=9, value=f'=IFERROR((C{t}+D{t})/(B{t}-H{t}),"-")').number_format = '0.0%'
    ws.cell(row=t, column=10, value=f'=SUM(J{primera}:J{ult})')
    ws.cell(row=t, column=11, value=f'=IF(B{t}=C{t}+D{t}+E{t}+F{t}+G{t}+H{t},"OK","REVISAR")')
    for j in range(1, 12):
        c = ws.cell(row=t, column=j); c.font = _f(bold=True); c.border = BORDE
        if j > 1: c.alignment = Alignment(horizontal='center')
    ws.cell(row=t, column=9).number_format = '0.0%'
    c = ws.cell(row=t + 1, column=1, value='Control: entregas del filtro que no caen en ninguna fila de la tabla (debe ser 0)')
    c.font = _f(italic=True, size=9, color='595959')
    ws.cell(row=t + 1, column=2, value=f'=COUNTIFS({total_base})-B{t}').font = _f(italic=True, size=9)
    ws.cell(row=t + 1, column=11, value=f'=IF(B{t + 1}=0,"OK","REVISAR")').font = _f(italic=True, size=9)
    ws.cell(row=t + 1, column=11).alignment = Alignment(horizontal='center')
    return t + 3          # siguiente fila libre


def _crear_informe(wb, periodos, programas):
    if 'INFORME' in wb.sheetnames: del wb['INFORME']
    ws = wb.create_sheet('INFORME')
    _titulo(ws, 'Informe de cumplimiento de glosas 2027 — Partida 13',
            'Elija el período en la celda amarilla. Todas las cifras se recalculan desde SEGUIMIENTO_2027.')
    for col, ancho in zip('ABCDEFGHIJK', [44, 12, 13, 14, 12, 14, 12, 11, 14, 17, 13]):
        ws.column_dimensions[col].width = ancho
    ws['A4'] = 'Cifras calculadas al:'; ws['A4'].font = _f(bold=True)
    ws['B4'] = '=TODAY()'; ws['B4'].number_format = 'dd-mm-yyyy'; ws['B4'].font = _f(bold=True)
    ws['C4'] = ('Cumplimiento = cumplidas a tiempo + fuera de plazo, sobre entregas exigibles (sin "Por evento"). '
                'La columna Cuadratura debe decir OK en todas las tablas y el bloque 7 debe dar OK.')
    ws['C4'].font = _f(italic=True, size=8, color='595959')
    ws['A5'] = 'Período a consultar:'; ws['A5'].font = _f(bold=True)
    ws['B5'] = 'Todos'; ws['B5'].fill = INP; ws['B5'].font = _f(bold=True, color='0000FF'); ws['B5'].border = BORDE
    dv = DataValidation(type='list', formula1=f'=PARAMETROS!$E$6:$E${6 + len(periodos)}', allow_blank=False)
    ws.add_data_validation(dv); dv.add('B5')
    ws['I5'] = 'criterio'; ws['I5'].font = _f(size=8, color='808080')
    ws['J5'] = '=IF(B5="Todos","*",B5)'; ws['J5'].font = _f(size=8, color='808080')

    R = lambda col: f'SEGUIMIENTO_2027!${col}$6:${col}${FIN}'
    filtro = f'{R("I")},$J$5'
    base = f'{R("A")},"<>"'
    fila = 7

    # 1. Por responsable
    fila = _bloque_cumplimiento(ws, fila, '1. Cumplimiento por responsable', 'Responsable',
                                [(r, '$A{r}') for r in RESPONSABLES], 'C', filtro, f'{base},{filtro}')
    # 2. Insumos que los servicios entregan a UPROGE (sin cambios respecto de la versión 2)
    r0 = fila
    ws.cell(row=r0, column=1, value='2. Insumos que los servicios entregan a UPROGE (compromisos ministeriales)').font = _f(bold=True, size=11, color=AZUL)
    _encabezado_sin_ancho(ws, r0 + 1, ['Servicio', 'Insumos requeridos', 'Recibidos', 'Pendientes', '% recibido'])
    for i, (serv, col) in enumerate(zip(SERVICIOS, [get_column_letter(c) for c in COL_INSUMOS])):
        r = r0 + 2 + i
        crit = f'{R("C")},"UPROGE",{filtro},{R(col)},"<>No aplica",{R(col)},"<>—"'
        _escribir(ws, r, [f'=COUNTIFS({crit})',
                          f'=COUNTIFS({R("C")},"UPROGE",{filtro},{R(col)},">0")+COUNTIFS({R("C")},"UPROGE",{filtro},{R(col)},"Recibido*")',
                          f'=COUNTIFS({R("C")},"UPROGE",{filtro},{R(col)},"Pendiente")',
                          f'=IFERROR(C{r}/B{r},"-")'], etiqueta=serv, col_inicio=2, pct=True)
    fila = r0 + 2 + len(SERVICIOS) + 2
    # 3. Por tipo de reporte (incluye el articulado, que aún no está cargado)
    tipos = [(t, '"' + p + '"') for t, p in zip(CG.TIPOS_REPORTE, ['Articulado*', 'Ministerial*', 'Institucional*', 'Externo*'])]
    fila = _bloque_cumplimiento(ws, fila, '3. Por tipo de reporte (articulado, glosa ministerial, glosa institucional)',
                                'Tipo de reporte', tipos, 'G', filtro, f'{base},{filtro}')
    # 4. Por servicio (capítulo)
    fila = _bloque_cumplimiento(ws, fila, '4. Por servicio (capítulo)', 'Servicio (capítulo)',
                                [(s, '$A{r}') for s in SERVICIOS_CAP], 'D', filtro, f'{base},{filtro}')
    # 5. Por programa
    fila = _bloque_cumplimiento(ws, fila, '5. Por programa', 'Programa',
                                [(p, '$A{r}') for p in programas], COL_PROG_SEG, filtro, f'{base},{filtro}')
    # 6. Por período (sin filtro: muestra todos los períodos)
    fila = _bloque_cumplimiento(ws, fila, '6. Por período (todas las entregas, sin filtro)', 'Período',
                                [(p, '$A{r}') for p in periodos], 'I', base, base)
    # 7. Controles de integridad: deben dar 0 (OK). Si no, hay un dato que corregir en SEGUIMIENTO_2027.
    ws.cell(row=fila, column=1, value='7. Controles de integridad del libro (deben dar OK)').font = _f(bold=True, size=11, color=AZUL)
    _encabezado_sin_ancho(ws, fila + 1, ['Control', 'Casos', 'Resultado'])
    controles = [
        ('Oficios con fecha posterior a hoy (se cuentan con la fecha registrada; revisar)',
         f'=COUNTIF({R("N")},">"&TODAY())'),
        ('Entregas sin programa asignado (ID glosa que no está en CATALOGO_GLOSAS)',
         f'=COUNTIFS({R("E")},"<>",{R(COL_PROG_SEG)},"")'),
        ('Cumplidas sin N° de oficio (M), sin N° UPROGE (X) y sin correo registrado',
         f'=COUNTIFS({R("L")},"Cumplido*",{R("M")},"",{R("X")},"")'),
    ]
    for i, (texto, formula) in enumerate(controles):
        r = fila + 2 + i
        ws.cell(row=r, column=1, value=texto).font = _f(size=9)
        ws.cell(row=r, column=2, value=formula).alignment = Alignment(horizontal='center')
        ws.cell(row=r, column=3, value=f'=IF(B{r}=0,"OK","REVISAR")').alignment = Alignment(horizontal='center')
        for j in (2, 3): ws.cell(row=r, column=j).font = _f(); ws.cell(row=r, column=j).border = BORDE
    ws.conditional_formatting.add(f'C{fila + 2}:C{fila + 1 + len(controles)}', CellIsRule(
        operator='equal', formula=['"REVISAR"'], fill=PatternFill('solid', fgColor='F8CBAD'),
        font=Font(name='Arial', bold=True, color='9C0006')))
    ws.conditional_formatting.add('K1:K400', CellIsRule(operator='equal', formula=['"REVISAR"'],
                                  fill=PatternFill('solid', fgColor='F8CBAD'), font=Font(name='Arial', bold=True, color='9C0006')))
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


def _crear_alertas(wb):
    """DETALLE_ALERTAS: lista automática de las entregas vencidas, urgentes o próximas (sin digitación)."""
    if 'DETALLE_ALERTAS' in wb.sheetnames: del wb['DETALLE_ALERTAS']
    ws = wb.create_sheet('DETALLE_ALERTAS')
    _titulo(ws, 'Entregas con alerta: vencidas, urgentes y próximas (30 días)',
            'Lista automática desde SEGUIMIENTO_2027 (columna Alerta). No se digita: para cambiar algo, cambie la fila de origen.')
    ws['A4'] = 'Entregas con alerta:'; ws['A4'].font = _f(bold=True)
    ws['C4'] = f'=MAX(SEGUIMIENTO_2027!${COL_AUX_SEG}$6:${COL_AUX_SEG}${FIN})'; ws['C4'].font = _f(bold=True)
    ws['D4'] = (f'=IF(C4>{N_ALERTAS},"Hay más de {N_ALERTAS} alertas: filtre SEGUIMIENTO_2027 por la columna Alerta",'
                f'"")')
    ws['D4'].font = _f(bold=True, color='9C0006')
    cols = ['#', 'Pos. (auxiliar)', 'ID entrega', 'Responsable', 'Servicio (capítulo)', 'ID glosa', 'Programa',
            'Período', 'Vencimiento', 'Días restantes', 'Alerta', 'Estado', 'N° oficio']
    _encabezado(ws, 5, cols, [6, 8, 11, 14, 14, 22, 34, 14, 13, 12, 13, 26, 18])
    ws.column_dimensions['B'].hidden = True
    origen = [('C', 'A'), ('D', 'C'), ('E', 'D'), ('F', 'E'), ('G', COL_PROG_SEG), ('H', 'I'), ('I', 'K'),
              ('J', 'P'), ('K', 'Q'), ('L', 'L'), ('M', 'M')]
    for k in range(N_ALERTAS):
        r = 6 + k
        ws[f'B{r}'] = f'=IFERROR(MATCH(ROWS($B$6:B{r}),SEGUIMIENTO_2027!${COL_AUX_SEG}$6:${COL_AUX_SEG}${FIN},0),"")'
        ws[f'A{r}'] = f'=IF(B{r}="","",ROWS($A$6:A{r}))'
        for dest, src in origen:
            # Texto: se concatena "" para que una celda vacía no aparezca como 0. Fechas y números no se tocan.
            sufijo = '' if dest in ('I', 'J') else '&""'
            ws[f'{dest}{r}'] = f'=IF($B{r}="","",INDEX(SEGUIMIENTO_2027!${src}$6:${src}${FIN},$B{r}){sufijo})'
        ws[f'I{r}'].number_format = 'dd-mm-yyyy'
        for col in 'ACDEFGHIJKLM':
            ws[f'{col}{r}'].font = _f(size=9); ws[f'{col}{r}'].border = BORDE
    ws.conditional_formatting.add(f'K6:K{5 + N_ALERTAS}', CellIsRule(
        operator='equal', formula=['"VENCIDO"'], fill=PatternFill('solid', fgColor='F8CBAD'),
        font=Font(name='Arial', bold=True, color='9C0006')))
    ws.freeze_panes = 'C6'
    return ws


N_ALERTAS = 500


def _aplicar_seguimiento_v28(wb, ultima):
    """Columnas AD (última modificación), AE (quién), AF (programa) y AG (orden de alerta) en SEGUIMIENTO_2027."""
    ws = wb['SEGUIMIENTO_2027']
    estilo = ws.cell(5, COL_AB)
    for col, texto, ancho in [(CG.COL_MOD, CG.MOD_HDR, 18), (CG.COL_QUIEN, CG.QUIEN_HDR, 16),
                              (32, 'Programa', 34), (33, 'Orden en alertas (auxiliar)', 14)]:
        h = ws.cell(5, col, texto)
        h.fill, h.font, h.alignment, h.border = copy(estilo.fill), copy(estilo.font), copy(estilo.alignment), copy(estilo.border)
        ws.column_dimensions[get_column_letter(col)].width = ancho
    for r in range(6, FIN + 1):
        ws.cell(r, 32, f'=IFERROR(INDEX(CATALOGO_GLOSAS!$D$6:$D${FIN},MATCH(E{r},CATALOGO_GLOSAS!$A$6:$A${FIN},0)),"")')
        ws.cell(r, 33, f'=IF(OR(Q{r}="VENCIDO",Q{r}="URGENTE",Q{r}="PRÓXIMO"),MAX(AG$5:AG{r - 1})+1,"")')
    for r in range(6, ultima + 1):
        for col in (CG.COL_MOD, CG.COL_QUIEN):
            ws.cell(r, col).font = _f(); ws.cell(r, col).border = BORDE
        ws.cell(r, CG.COL_MOD).number_format = 'dd-mm-yyyy hh:mm'


def _aplicar_cortes_v28(wb):
    """CORTES: versión del agente, usuario y huella SHA-256. Los cortes anteriores quedan marcados como tales."""
    ws = wb['CORTES']
    estilo = ws.cell(5, 7)
    for col, texto, ancho in [(8, 'Versión del agente', 16), (9, 'Usuario que guardó', 18),
                              (10, 'Huella del corte (SHA-256 de ID, estado y vencimiento)', 70)]:
        h = ws.cell(5, col, texto)
        h.fill, h.font, h.alignment, h.border = copy(estilo.fill), copy(estilo.font), copy(estilo.alignment), copy(estilo.border)
        ws.column_dimensions[get_column_letter(col)].width = ancho
    for r in range(6, ws.max_row + 1):
        if isinstance(ws.cell(r, 1).value, datetime.datetime) and ws.cell(r, 10).value is None:
            ws.cell(r, 8, '2.7 o anterior'); ws.cell(r, 9, '—'); ws.cell(r, 10, 'sin huella (anterior a 2.8)')


def _crear_historial(wb):
    if 'HISTORIAL' in wb.sheetnames: return wb['HISTORIAL']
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
    if 'CORTES' in wb.sheetnames: return wb['CORTES']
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
    if any(isinstance(c.value, str) and 'Versión 2.9' in c.value for c in ws['A']):
        return
    r = ws.max_row + 2
    lineas = [
        ('H', 'Versión 2.9: cambios de estructura'),
        ('', '• BITACORA: registro de todos los cambios que hace el agente (quién, cuándo, valor anterior y nuevo). Solo agrega filas; no se borra.'),
        ('', '• Protección de hojas SIN contraseña: SEGUIMIENTO_2027 solo deja editar las celdas de dato; las fórmulas quedan bloqueadas. INFORME, BD_GLOSAS, DETALLE_ALERTAS, HISTORIAL, CORTES y BITACORA están protegidas.'),
        ('', '• Para agregar una entrega nueva: Revisar > Desproteger hoja (SEGUIMIENTO_2027), copie las fórmulas de L, P, Q, AF y AG de la fila anterior, y vuelva a proteger.'),
        ('', '• SEGUIMIENTO_2027, columna AH: responsable suplente (texto libre). El reporte por responsable lo muestra.'),
        ('', '• Columna AG (orden de alertas) oculta: es auxiliar de DETALLE_ALERTAS.'),
        ('', '• El agente calcula el cumplimiento como antes; la protección evita borrar fórmulas por error, no impide el acceso.'),
    ]
    if not any(isinstance(c.value, str) and 'Versión 2.8' in c.value for c in ws['A']):
        lineas += [
        ('H', 'Versión 2.8: cambios de estructura'),
        ('', '• INFORME: tablas por responsable, tipo de reporte (articulado, glosa ministerial, glosa institucional), servicio, programa y período. Cada tabla tiene columna Cuadratura: debe decir OK.'),
        ('', '• Cumplidas se separan en "a tiempo" y "fuera de plazo"; ambas cuentan como cumplimiento. % = (a tiempo + fuera de plazo) / entregas exigibles (sin "Por evento").'),
        ('', '• DETALLE_ALERTAS: lista automática de entregas vencidas, urgentes y próximas, con responsable, oficio y programa.'),
        ('', '• SEGUIMIENTO_2027: columnas AD (última modificación) y AE (quién la modificó), escritas por el agente. AF (programa) se calcula desde CATALOGO_GLOSAS.'),
        ('', '• CORTES: versión del agente, usuario y huella SHA-256 del corte. "Verificar cortes" recalcula la huella desde HISTORIAL y avisa si algo fue alterado.'),
        ('', '• Agregar el articulado 2027: sus obligaciones van en SEGUIMIENTO_2027 con Nivel de gestión que empiece por "Articulado"; aparecen solas en la tabla de tipo de reporte.'),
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


def _crear_bitacora(wb):
    if CG.BITACORA in wb.sheetnames: return wb[CG.BITACORA]
    ws = wb.create_sheet(CG.BITACORA)
    _titulo(ws, 'Bitácora de cambios (solo agregado)',
            'Cada cambio que hace el agente queda aquí: quién, cuándo, valor anterior y valor nuevo. No se borra ni se edita.')
    cols = ['Fecha', 'Hora', 'Usuario', 'Acción', 'ID entrega', 'Campo', 'Valor anterior', 'Valor nuevo', 'Nota']
    _encabezado(ws, 5, cols, [12, 8, 16, 32, 12, 28, 26, 26, 60])
    ws.freeze_panes = 'A6'
    return ws


def _suplente_v29(wb, ultima):
    """Columna AH 'Responsable suplente' (texto libre, lo digita UPROGE)."""
    ws = wb['SEGUIMIENTO_2027']
    estilo = ws.cell(5, COL_AB)
    h = ws.cell(5, CG.COL_SUPLENTE, 'Responsable suplente')
    h.fill, h.font, h.alignment, h.border = copy(estilo.fill), copy(estilo.font), copy(estilo.alignment), copy(estilo.border)
    ws.column_dimensions[get_column_letter(CG.COL_SUPLENTE)].width = 22
    for r in range(6, max(ultima, 6) + 1):
        c = ws.cell(r, CG.COL_SUPLENTE); c.fill = INP; c.font = _f(); c.border = BORDE


def _proteger(wb, ultima):
    """Protección de hojas SIN contraseña: protege contra errores al escribir sobre fórmulas, no contra usuarios
    decididos. Quedan editables las celdas de dato de SEGUIMIENTO_2027 (no las fórmulas), la celda del período
    en INFORME, y las hojas de COMPROMISOS, CATALOGO_GLOSAS y PARAMETROS (que mantiene UPROGE)."""
    from openpyxl.styles import Protection
    ws = wb['SEGUIMIENTO_2027']
    for r in range(1, FIN + 1):
        for c in range(1, CG.COL_SUPLENTE + 1):
            cel = ws.cell(r, c)
            es_formula = isinstance(cel.value, str) and cel.value.startswith('=')
            cel.protection = Protection(locked=(r < 6 or es_formula))
    _proteger_hoja(ws, filtro=True)
    _proteger_hoja(wb['INFORME'])
    wb['INFORME']['B5'].protection = Protection(locked=False)
    for nombre in ('BD_GLOSAS', 'DETALLE_ALERTAS', 'HISTORIAL', 'CORTES', CG.BITACORA):
        if nombre in wb.sheetnames:
            _proteger_hoja(wb[nombre], filtro=nombre == 'BD_GLOSAS')


def _proteger_hoja(ws, filtro=False):
    ws.protection.sheet = True
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.autoFilter = not filtro        # filtrar sí; con filtro activo se permite a propósito
    ws.protection.sort = True


def aplicar_estructura(wb):
    """Lleva el libro v1 a la v2 en memoria. Devuelve cuántos datos se convirtieron."""
    ws = wb['SEGUIMIENTO_2027']
    ultima = _ultima_fila(ws)
    stats = {'estados': 0, 'notas': 0, 'insumos': 0, 'filas': ultima - 5}
    # Pasos de la versión 2 (idempotentes: se pueden aplicar a un libro que ya es v2)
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
    # Versión 2.8: trazabilidad, alertas, cortes con huella e informe con cuadratura
    _aplicar_seguimiento_v28(wb, ultima)
    _crear_historial(wb)
    _crear_cortes(wb)
    _aplicar_cortes_v28(wb)
    _crear_bd(wb, ultima)
    _crear_alertas(wb)
    _crear_informe(wb, periodos, _programas_de(wb, ultima))
    # Versión 2.9: bitácora, responsable suplente, auxiliares ocultos y hojas protegidas
    _crear_bitacora(wb)
    _suplente_v29(wb, ultima)
    wb['SEGUIMIENTO_2027'].column_dimensions[COL_AUX_SEG].hidden = True
    _escribir_marca(wb)
    _leeme(wb)
    _proteger(wb, ultima)
    orden = ['LEEME', 'RESUMEN', 'INFORME', 'DETALLE_ALERTAS', 'COMPROMISOS', 'SEGUIMIENTO_2027', 'BD_GLOSAS', 'CORTES',
             'HISTORIAL', 'BITACORA', 'CALENDARIO', 'HITOS_CONTROL', 'CATALOGO_GLOSAS', 'PARAMETROS']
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
    if es_actual(wb):
        return None
    for hoja in ('SEGUIMIENTO_2027', 'COMPROMISOS', 'CATALOGO_GLOSAS', 'PARAMETROS'):
        if hoja not in wb.sheetnames:
            raise CG.ErrorControlGlosas(f'Al libro le falta la hoja {hoja}; no se puede actualizar.')
    with CG.bloqueo_libro(ruta):
        copia = CG._respaldar_libro(ruta)
        stats = aplicar_estructura(wb)
        CG._guardar_libro(wb, ruta)
    return dict(stats, respaldo=copia)
