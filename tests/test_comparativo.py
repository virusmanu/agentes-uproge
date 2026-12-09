"""Pruebas del Comparativo 2026 vs 2025 (versión 3.1), con consolidados sintéticos. Ejecutar: python tests/test_comparativo.py"""
import os, sys, shutil, tempfile, unittest

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(RAIZ, 'programa'))
import pandas as pd            # noqa: E402
import comparativo as C        # noqa: E402
import mensualizado as M       # noqa: E402


def consolidado(ruta, filas):
    """filas: (servicio, tipo, subtítulo, presupuesto vigente, monto devengo). Sin la columna 'Presupuesto Ley' (como en 2025)."""
    df = pd.DataFrame([{'Servicio': s, 'Programa': 'P01 - Programa', 'Tipo': t, 'Subtítulo': st, 'Nombre Subtítulo': f'{st:02d} Nombre',
                        'Ítem': 1, 'Nombre Ítem': 'Item 1', 'Asignación': 0, 'Nombre Asignación': 'Asig 0',
                        'Presupuesto Vigente': v, 'Monto Devengo': d} for s, t, st, v, d in filas])
    os.makedirs(os.path.dirname(ruta), exist_ok=True)
    with pd.ExcelWriter(ruta) as w:
        df.to_excel(w, sheet_name='Base Consolidada', index=False)
    return ruta


class ComparativoSintetico(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix='comparativo_')
        cls.anio26 = os.path.join(cls.tmp, 'EJEC2026')
        cls.anio25 = os.path.join(cls.tmp, 'EJEC2025')
        # 2026: enero y febrero (acumulados); febrero incluye un saldo final de caja (subtítulo 35) que debe quedar fuera
        cls.c26_1 = consolidado(os.path.join(cls.anio26, '01 Enero 2026', 'MINAGRI', 'MINAGRI Consolidado a enero 2026.xlsx'),
                                [('01 SUBSE', 'Gastos', 21, 100.0, 10.0), ('02 ODEPA', 'Gastos', 21, 50.0, 5.0)])
        cls.c26_2 = consolidado(os.path.join(cls.anio26, '02 Febrero 2026', 'MINAGRI', 'MINAGRI Consolidado a febrero 2026.xlsx'),
                                [('01 SUBSE', 'Gastos', 21, 100.0, 30.0), ('02 ODEPA', 'Gastos', 21, 50.0, 12.0),
                                 ('01 SUBSE', 'Gastos', 35, 999.0, 999.0)])
        # 2025: solo desde octubre (consolidados sin 'Presupuesto Ley')
        cls.c25_10 = consolidado(os.path.join(cls.anio25, '10 Octubre 2025', 'MINAGRI', 'MINAGRI Consolidado a octubre 2025.xlsx'),
                                 [('01 SUBSE', 'Gastos', 21, 90.0, 40.0), ('01 SUBSE', 'Ingresos', 5, 7.0, 3.0)])
        cls.c25_11 = consolidado(os.path.join(cls.anio25, '11 Noviembre 2025', 'MINAGRI', 'MINAGRI Consolidado a noviembre 2025 - AGENTE.xlsx'),
                                 [('01 SUBSE', 'Gastos', 21, 90.0, 60.0), ('01 SUBSE', 'Ingresos', 5, 7.0, 4.0)])

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_serie_del_anio_anterior_empieza_en_octubre(self):
        cortes25 = C._del_anio(self.anio25, 2025, range(1, 13))
        disp = [m for m, r, f in cortes25 if r]
        self.assertEqual(disp, [10, 11])
        self.assertEqual([f for m, r, f in cortes25 if r], ['oficial', 'agente'])   # el de noviembre es el del agente

    def test_datos_acumulados_y_exclusion_de_subtitulo_35(self):
        cortes26 = [(1, self.c26_1, 'oficial'), (2, self.c26_2, 'oficial')]
        cortes25 = C._del_anio(self.anio25, 2025, range(1, 13))
        d = C.datos(cortes26, cortes25, 2026, 2025, 2)
        self.assertEqual(d['disp'][:3], [True, True, False])
        self.assertEqual(d['disp_ant'][9:11], [True, True])
        filas = {(d['serv'][f[0]], d['tipo'][f[1]]): f for f in d['filas']}
        subse_g = filas[('SUBSECRETARÍA', 'Gastos')]
        # valores en miles de pesos, tal como vienen del consolidado: vigente 100 y devengo acumulado de febrero 30 (el subtítulo 35 no suma)
        self.assertEqual(subse_g[2][1], 100.0)
        self.assertEqual(subse_g[3][1], 30.0)
        self.assertEqual(subse_g[4][9], 90.0)             # vigente 2025 octubre
        self.assertEqual(subse_g[5][9], 40.0)             # devengo acumulado 2025 octubre
        self.assertIsNone(subse_g[4][8])                  # septiembre 2025 no existe en la serie

    def test_ruta_del_reporte(self):
        r = C.ruta_reporte('/x/2026/10 Octubre 2026', 2026, 2025, 10)
        self.assertEqual(os.path.basename(r), '10 Octubre 2026 - Comparativo 2026 vs 2025 MINAGRI.html')
        self.assertEqual(os.path.basename(os.path.dirname(r)), 'MINAGRI')

    def test_consolidado_sin_presupuesto_ley_se_lee(self):
        g, _ = M._leer(self.c25_10)
        self.assertIn('Presupuesto Ley', g.columns)
        self.assertTrue((g['Presupuesto Ley'] == 0).all())


if __name__ == '__main__':
    unittest.main()
