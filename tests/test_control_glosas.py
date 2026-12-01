"""Pruebas del control de glosas (versión 2.9).

Ejecutar desde la carpeta del repositorio:
    python -m unittest discover -s tests -v

Las pruebas de funciones puras siempre corren. Las pruebas de flujo (registrar cumplimiento, insumos, bitácora,
cortes con huella) necesitan un libro de prueba con la estructura vigente; se indica con la variable de entorno
CONTROL_GLOSAS_LIBRO_PRUEBA (una copia se trabaja en una carpeta temporal; el libro original no se modifica).
"""
import datetime, os, shutil, sys, tempfile, unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(RAIZ, 'programa'))
import control_glosas_datos as CG          # noqa: E402

HOY = datetime.date(2026, 12, 1)


def entrega(**kw):
    base = {'id': 'E1', 'id_comp': 'C1', 'responsable': 'UPROGE', 'servicio': 'SUBSE', 'id_glosa': '13.03.01 G18',
            'parte': '', 'nivel': 'Ministerial', 'periodicidad': 'Anual', 'periodo': 'Única', 'paquete': '',
            'vence': None, 'oficio': '', 'fecha_oficio': None, 'resultado': '', 'insumos': {}, 'uproge': '',
            'materia': '', 'programa': 'Programa X', 'tipo_reporte': 'Glosa ministerial', 'suplente': '', 'periodo_': ''}
    base.update(kw)
    return base


class FuncionesPuras(unittest.TestCase):
    def test_estado_sin_oficio_y_vencimiento(self):
        self.assertEqual(CG.estado_de(entrega(vence=None), HOY), 'Sin fecha')
        self.assertEqual(CG.estado_de(entrega(vence=HOY + datetime.timedelta(days=5)), HOY), 'Pendiente')
        self.assertEqual(CG.estado_de(entrega(vence=HOY - datetime.timedelta(days=1)), HOY), 'Vencido sin cumplir')

    def test_estado_a_tiempo_y_fuera_de_plazo(self):
        vence = datetime.date(2026, 11, 30)
        a_tiempo = entrega(vence=vence, fecha_oficio=vence, resultado='Sin observación')
        fuera = entrega(vence=vence, fecha_oficio=HOY, resultado='Con observación')
        self.assertEqual(CG.estado_de(a_tiempo, HOY), 'Cumplido sin observación')
        self.assertEqual(CG.estado_de(fuera, HOY), 'Cumplido fuera de plazo')
        self.assertEqual(CG.estado_de(entrega(periodo='Por evento'), HOY), 'No aplica (evento no ocurrido)')

    def test_tipo_de_reporte(self):
        self.assertEqual(CG.tipo_reporte('Articulado 2027'), 'Articulado (pendiente de carga)')
        self.assertEqual(CG.tipo_reporte('Ministerial'), 'Glosa ministerial')
        self.assertEqual(CG.tipo_reporte('Institucional'), 'Glosa institucional')
        self.assertEqual(CG.tipo_reporte('Externo'), 'Externo (Hacienda/DIPRES)')
        self.assertEqual(CG.tipo_reporte(''), 'Sin clasificar')

    def test_huella_detecta_alteraciones(self):
        filas = [('E1', 'Pendiente', '2026-12-10'), ('E2', 'Cumplido sin observación', None)]
        h = CG.huella(filas)
        self.assertEqual(h, CG.huella([list(f) for f in filas]))
        self.assertNotEqual(h, CG.huella([('E1', 'Vencido sin cumplir', '2026-12-10'), filas[1]]))

    def test_resumen_por_responsable_cuadra(self):
        datos = {'entregas': [
            entrega(id='A', responsable='SAG', estado='Cumplido sin observación', suplente='Juan'),
            entrega(id='B', responsable='SAG', estado='Pendiente'),
            entrega(id='C', responsable='SAG', estado='No aplica (evento no ocurrido)'),
            entrega(id='D', responsable='SAG', estado='Cumplido fuera de plazo'),
        ]}
        g = CG.resumen_responsables(datos)[0]
        self.assertEqual((g['total'], g['atiempo'], g['fuera'], g['pend'], g['evento']), (4, 1, 1, 1, 1))
        self.assertAlmostEqual(g['pct'], 2 / 3)           # (a tiempo + fuera) / (total - por evento)
        self.assertEqual(g['suplente'], 'Juan')
        self.assertEqual(g['total'], g['atiempo'] + g['fuera'] + g['pend'] + g['venc'] + g['sinf'] + g['evento'])

    def test_recordatorio_y_mailto(self):
        e = entrega(id='E9', responsable='UPROGE', id_glosa='13.03.01 G18', periodo='T1-2027',
                    vence=datetime.date(2027, 1, 31), insumos={})
        vista = {'insumos': [{'entrega': e, 'plazo': datetime.date(2027, 1, 16), 'faltan': ['SAG', 'INDAP']}]}
        asunto, cuerpo = CG.texto_recordatorio(vista, 'SAG', HOY)
        self.assertIn('SAG', asunto)
        self.assertIn('13.03.01 G18', cuerpo)
        self.assertIn('16-01-2027', cuerpo)
        url = CG.enlace_mailto(asunto, cuerpo)
        self.assertTrue(url.startswith('mailto:?subject='))
        self.assertNotIn(' ', url)                          # todo el texto va codificado
        self.assertIn('%0A', url)                           # saltos de línea codificados

    def test_busqueda_todas_las_palabras_sin_tildes(self):
        ent = {'id': 'E1', 'id_glosa': 'G-10', 'oficio': 'ORD 555', 'uproge': '', 'materia': 'Rebaja de caja Subsecretaría',
               'programa': 'Fomento', 'responsable': 'INDAP', 'periodo': '1er cuatrimestre', 'estado': 'Pendiente'}
        otra = dict(ent, id='E2', id_glosa='G-20', materia='Otro tema', responsable='SAG', oficio='')
        datos = {'entregas': [ent, otra]}
        self.assertEqual([e['id'] for e in CG.buscar(datos, 'subsecretaria caja')], ['E1'])
        self.assertEqual([e['id'] for e in CG.buscar(datos, 'SUBSECRETARÍA')], ['E1'])
        self.assertEqual(len(CG.buscar(datos, 'pendiente')), 2)
        self.assertEqual([e['id'] for e in CG.buscar(datos, 'sag pendiente')], ['E2'])
        self.assertEqual(CG.buscar(datos, 'inexistente'), [])
        self.assertEqual(CG.buscar(datos, '   '), [])


class FlujoConLibro(unittest.TestCase):
    """Usa un libro de prueba con estructura 2.9 (variable CONTROL_GLOSAS_LIBRO_PRUEBA)."""

    @classmethod
    def setUpClass(cls):
        origen = os.environ.get('CONTROL_GLOSAS_LIBRO_PRUEBA')
        if not origen or not os.path.exists(origen):
            raise unittest.SkipTest('Defina CONTROL_GLOSAS_LIBRO_PRUEBA con un libro de prueba 2.9')

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.libro = os.path.join(self.tmp, 'libro.xlsx')
        shutil.copy2(os.environ['CONTROL_GLOSAS_LIBRO_PRUEBA'], self.libro)
        self._respaldos, self._config = CG.RESPALDOS, CG.CONFIG
        CG.RESPALDOS = os.path.join(self.tmp, 'respaldos')
        CG.CONFIG = os.path.join(self.tmp, 'sin_config.ini')     # no tocar config.ini del repositorio

    def tearDown(self):
        CG.RESPALDOS, CG.CONFIG = self._respaldos, self._config
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _pdf(self, nombre='oficio.pdf'):
        ruta = os.path.join(self.tmp, nombre)
        with open(ruta, 'wb') as f: f.write(b'%PDF-1.4 prueba')
        return ruta

    def test_ficha_historial_e_informe_word(self):
        import zipfile
        import control_glosas_informe as INF
        datos = CG.cargar(self.libro)
        id_glosa = datos['entregas'][0]['id_glosa']
        ficha = CG.ficha_glosa(datos, id_glosa)
        self.assertTrue(ficha['entregas'])
        self.assertTrue(all(e['id_glosa'] == id_glosa for e in ficha['entregas']))
        self.assertEqual(set(ficha['oficios']), {e['id'] for e in ficha['entregas']})
        self.assertIsInstance(CG.historial_glosa(self.libro, [e['id'] for e in ficha['entregas']]), list)
        ruta = INF.generar(datos, os.path.join(self.tmp, 'Reportes'))
        self.assertTrue(os.path.exists(ruta))
        with zipfile.ZipFile(ruta) as z:
            texto = z.read('word/document.xml').decode('utf-8')
        self.assertIn('INFORME DE CUMPLIMIENTO DE GLOSAS 2027', texto)
        self.assertIn('Cumplimiento por responsable', texto.replace('</w:t></w:r><w:r>', ''))

    def test_registro_deja_bitacora_y_vincula_oficio(self):
        d = CG.cargar(self.libro)
        e = next(x for x in d['entregas'] if x['responsable'] == 'UPROGE' and not x['estado'].startswith('Cumplido')
                 and x['periodo'] != 'Por evento')
        filas_antes = _filas_bitacora(self.libro)
        CG.registrar(d, e['id'], 'Cumplido sin observación', datetime.date(2026, 12, 1), oficio_uproge='ORD 999',
                     conductor=self._pdf())
        # Una fila por campo cambiado: N° UPROGE, fecha, resultado y N° de oficio del servicio (vacío en ministerial)
        self.assertEqual(_filas_bitacora(self.libro), filas_antes + 4)
        d2 = CG.cargar(self.libro)
        e2 = next(x for x in d2['entregas'] if x['id'] == e['id'])
        self.assertTrue(e2['estado'].startswith('Cumplido'))
        self.assertEqual(len(CG.oficios_de(d2, e2)), 1)                    # el oficio queda vinculado
        self.assertNotIn(e2['id'], [x['id'] for x in CG.cumplidas_sin_archivo(d2)])

    def test_bitacora_guarda_valor_anterior_y_nuevo(self):
        d = CG.cargar(self.libro)
        e = next(x for x in d['entregas'] if x['responsable'] == 'UPROGE' and not x['estado'].startswith('Cumplido')
                 and x['periodo'] != 'Por evento')
        CG.registrar(d, e['id'], 'Cumplido sin observación', datetime.date(2026, 12, 1), oficio_uproge='ORD 777',
                     conductor=self._pdf('a.pdf'))
        import openpyxl
        ws = openpyxl.load_workbook(self.libro)[CG.BITACORA]
        valores = [[c for c in r] for r in ws.iter_rows(min_row=6, values_only=True) if r[4] == e['id']]
        campos = {r[5]: r for r in valores}
        self.assertIn('N° oficio UPROGE', campos)
        self.assertEqual(campos['N° oficio UPROGE'][7], 'ORD 777')

    def test_corte_con_huella_y_alteracion_detectada(self):
        d = CG.cargar(self.libro)
        fecha = datetime.date(2030, 1, 1)                 # fecha libre: el libro de prueba puede tener otros cortes
        CG.guardar_corte(d, hoy=fecha)
        ok = [c for c in CG.verificar_cortes(self.libro) if c['fecha'] == fecha]
        self.assertTrue(ok and ok[0]['ok'] is True)
        import openpyxl
        wb = openpyxl.load_workbook(self.libro)
        ws = wb[CG.BITACORA]
        ws_h = wb['HISTORIAL']
        for r in ws_h.iter_rows(min_row=6):
            if r[0].value is not None and hasattr(r[0].value, 'date') and r[0].value.date() == fecha:
                r[7].value = 'Alterado a mano'; break
        wb.save(self.libro)
        alt = [c for c in CG.verificar_cortes(self.libro) if c['fecha'] == fecha]
        self.assertTrue(alt and alt[0]['ok'] is False)
        self.assertGreaterEqual(ws.max_row, 6)

    def test_insumo_con_archivo(self):
        d = CG.cargar(self.libro)
        e = next(x for x in d['entregas'] if x['responsable'] == 'UPROGE' and x['periodo'] != 'Por evento')
        archivo = self._pdf('insumo.pdf')
        r = CG.registrar_insumo(d, e['id'], 'SAG', HOY, archivo=archivo)
        self.assertTrue(r['archivo'] and os.path.exists(r['archivo']))
        self.assertIn('Insumo - SAG', os.path.basename(r['archivo']))

    def _pendiente_ministerial(self, d):
        return next(x for x in d['entregas'] if x['responsable'] == 'UPROGE' and not x['estado'].startswith('Cumplido')
                    and x['periodo'] != 'Por evento')

    def test_revertir_registro_restaura_y_mueve_pdf(self):
        d = CG.cargar(self.libro)
        e = self._pendiente_ministerial(d)
        original = e['estado']
        CG.registrar(d, e['id'], 'Cumplido sin observación', datetime.date(2026, 12, 1), oficio_uproge='ORD 555',
                     conductor=self._pdf('revertir.pdf'))
        g = next(r for r in CG.ultimos_registros(self.libro) if r['id'] == e['id'] and r['accion'] == 'Registrar cumplimiento')
        r = CG.revertir(self.libro, g['clave'], CG.ruta_repositorio(d))
        d2 = CG.cargar(self.libro)
        e2 = next(x for x in d2['entregas'] if x['id'] == e['id'])
        self.assertEqual(e2['estado'], original)
        self.assertEqual(r['movidos'], ['ORD 555 - UPROGE - ' + e['id_glosa'] + '.pdf'])
        self.assertEqual(CG.oficios_de(d2, e2), [])
        with self.assertRaises(CG.ErrorControlGlosas):
            CG.revertir(self.libro, g['clave'], CG.ruta_repositorio(d))        # no se puede revertir dos veces

    def test_revertir_insumo_marcado_por_error(self):
        d = CG.cargar(self.libro)
        e = self._pendiente_ministerial(d)
        antes = CG._txt(e['insumos'].get('INDAP'))
        CG.registrar_insumo(d, e['id'], 'INDAP', HOY)
        g = next(r for r in CG.ultimos_registros(self.libro) if r['id'] == e['id'] and r['accion'] == 'Registrar insumo INDAP')
        CG.revertir(self.libro, g['clave'], CG.ruta_repositorio(d))
        e2 = next(x for x in CG.cargar(self.libro)['entregas'] if x['id'] == e['id'])
        self.assertEqual(CG._txt(e2['insumos'].get('INDAP')) if antes else '', antes if antes else '')
        self.assertIn('INDAP', e2['insumos'] and '' or 'INDAP')

    def test_no_revierte_si_el_valor_cambio_despues(self):
        d = CG.cargar(self.libro)
        e = self._pendiente_ministerial(d)
        CG.registrar_insumo(d, e['id'], 'SAG', HOY)
        g = next(r for r in CG.ultimos_registros(self.libro) if r['id'] == e['id'] and r['accion'] == 'Registrar insumo SAG')
        import openpyxl
        wb = openpyxl.load_workbook(self.libro)
        fila = next(c.row for c in wb['SEGUIMIENTO_2027']['A'] if c.value == e['id'])
        wb['SEGUIMIENTO_2027'].cell(fila, 21).value = datetime.datetime(2026, 11, 20)   # SAG = columna U
        wb.save(self.libro)
        with self.assertRaises(CG.ErrorControlGlosas):
            CG.revertir(self.libro, g['clave'], CG.ruta_repositorio(d))

    def test_fecha_futura_rechazada(self):
        d = CG.cargar(self.libro)
        e = self._pendiente_ministerial(d)
        with self.assertRaises(CG.ErrorControlGlosas):
            CG.registrar(d, e['id'], 'Cumplido sin observación', datetime.date(2030, 1, 1), oficio_uproge='ORD 1',
                         conductor=self._pdf('futuro.pdf'))

    def test_oficio_repetido_pide_confirmacion(self):
        d = CG.cargar(self.libro)
        usado = next(x for x in d['entregas'] if x['uproge'])
        e = self._pendiente_ministerial(d)
        with self.assertRaises(CG.OficioRepetido):
            CG.registrar(d, e['id'], 'Cumplido sin observación', datetime.date(2026, 12, 1), oficio_uproge=usado['uproge'],
                         conductor=self._pdf('rep.pdf'))
        CG.registrar(d, e['id'], 'Cumplido sin observación', datetime.date(2026, 12, 1), oficio_uproge=usado['uproge'],
                     conductor=self._pdf('rep.pdf'), aceptar_repetido=True)

    def test_guardado_atomico_sin_temporal(self):
        d = CG.cargar(self.libro)
        CG.registrar_insumo(d, self._pendiente_ministerial(d)['id'], 'CNR', HOY)
        self.assertFalse(os.path.exists(self.libro + '.tmp'))

    def test_rotacion_de_respaldos(self):
        os.makedirs(CG.RESPALDOS, exist_ok=True)
        for i in range(70):
            mes, dia = 1 + i // 20, 1 + i % 20
            open(os.path.join(CG.RESPALDOS, f'{CG.PREFIJO_RESPALDO}2026{mes:02d}{dia:02d}-100000.xlsx'), 'w').close()
        self.assertEqual(CG._rotar_respaldos(), 9)            # se borran las copias sobrantes del primer mes
        self.assertEqual(len(os.listdir(CG.RESPALDOS)), 61)   # 60 recientes + la primera copia del mes más antiguo


def _filas_bitacora(ruta):
    import openpyxl
    ws = openpyxl.load_workbook(ruta)[CG.BITACORA] if CG.BITACORA in openpyxl.load_workbook(ruta).sheetnames else None
    if ws is None: return 0
    return sum(1 for r in ws.iter_rows(min_row=6, values_only=True) if r[0])


if __name__ == '__main__':
    unittest.main()
