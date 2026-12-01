"""Control y Seguimiento Glosas – Partida 13 (ventana).
Se abre desde la ventana de bienvenida (inicio.py), igual que el agente de Ejecución Power BI.
La lógica (lectura y registro en el libro) está en control_glosas_datos.py."""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, font as tkfont
import control_glosas_datos as CG
import control_glosas_libro as LIB
import control_glosas_html as HT
import webbrowser, pathlib
import pantalla as PNT
import control_glosas_informe as INF

AZUL = '#006fb3'; AZUL_OSC = '#0a132d'; AZUL_CLARO = '#a8b7c7'; ROJO = '#fe6565'; AMARILLO = '#f2c728'
GRIS_FONDO = '#f8f9fa'; GRIS_BORDE = '#dee2e6'; GRIS_TEXTO = '#4a4a4a'; GRIS_SUAVE = '#6c757d'; BLANCO = '#ffffff'
RAIZ_AGENTE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RECURSOS = os.path.join(RAIZ_AGENTE, 'recursos')
VERSION_GLOSAS = CG.VERSION_AGENTE
COLS_BUSQUEDA = ['Glosa', 'Responsable', 'Período', 'Vence', 'Estado', 'Oficio', 'Materia']
FMT = '%d-%m-%Y'


def _f(d):
    return d.strftime(FMT) if d else 'Sin fecha'


def _dias(d, hoy):
    if d is None: return ''
    n = (d - hoy).days
    return f'vencida hace {-n} d' if n < 0 else ('hoy' if n == 0 else f'{n} d')


def _corta(t, n=90):
    t = ' '.join(str(t or '').split())
    return t if len(t) <= n else t[:n - 1] + '…'


class ControlGlosas(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Control y Seguimiento Glosas – Partida 13')
        self.configure(bg=GRIS_FONDO)
        k = PNT.escala(self); self._ideal = (round(1120 * k), round(760 * k))
        PNT.tamano(self, self._ideal[0], self._ideal[1], round(900 * k), round(600 * k))
        self.volver_al_inicio = False
        self.datos = None; self.vista = None; self.resumen = []
        self._insumos_idx = {}; self._hoy_idx = {}; self._cump_idx = {}
        self._tab = {}; self._titulo_tab = {}
        self._fuentes(); self._estilos(); self._icono()
        self._cabecera(); self._cuerpo(); self._pie()
        self.bind('<Configure>', self._al_cambiar_tamano)
        self.after_idle(self._ajustar_ancho)
        self.after(100, self.recargar)

    # ------------------------------------------------------------ apariencia
    def _fuentes(self):
        fam = set(tkfont.families())
        base = next((f for f in ('Roboto', 'Segoe UI', 'Arial', 'Helvetica') if f in fam), 'TkDefaultFont')
        tit = next((f for f in ('Roboto Slab', base) if f in fam), base)
        k = PNT.escala(self); T = lambda n: PNT.tam(n, k)
        # Ningún texto de la ventana baja de 10 pt (salvo los números de las tarjetas, que son más grandes)
        self.f = {'normal': (base, T(10)), 'chica': (base, T(10)), 'neg': (base, T(10), 'bold'), 'titulo': (tit, T(17), 'bold'),
                  'sub': (base, T(11)), 'boton': (base, T(11), 'bold'), 'num': (base, T(18), 'bold'), 'numlbl': (base, T(10))}

    def _estilos(self):
        s = ttk.Style(self)
        try: s.theme_use('clam')
        except tk.TclError: pass
        s.configure('.', font=self.f['normal'], background=BLANCO, foreground=GRIS_TEXTO)
        s.configure('Primario.TButton', font=self.f['boton'], foreground=BLANCO, background=AZUL, borderwidth=0, padding=(18, 10))
        s.map('Primario.TButton', background=[('disabled', AZUL_CLARO), ('active', '#005a92')])
        s.configure('Secundario.TButton', font=self.f['normal'], foreground=AZUL, background=BLANCO, bordercolor=AZUL, borderwidth=1, padding=(12, 6))
        s.map('Secundario.TButton', background=[('active', '#e6f1f8')])
        s.configure('TCombobox', padding=5); s.configure('TEntry', padding=5)
        s.configure('Treeview', rowheight=PNT.tam(28, PNT.escala(self)), font=self.f['normal'], background=BLANCO, fieldbackground=BLANCO, bordercolor=GRIS_BORDE)
        s.configure('Treeview.Heading', font=self.f['neg'], background=AZUL_OSC, foreground=BLANCO, relief='flat', padding=6)
        s.map('Treeview.Heading', background=[('active', AZUL_OSC)])
        s.configure('TNotebook', background=BLANCO, borderwidth=0)
        s.configure('TNotebook.Tab', padding=(14, 6), font=self.f['neg'])
        s.map('TNotebook.Tab', background=[('selected', BLANCO), ('!selected', '#e9ecef')], foreground=[('selected', AZUL)])

    def _icono(self):
        p = os.path.join(RECURSOS, 'agente.png')
        if os.path.exists(p):
            try: self._ico = tk.PhotoImage(file=p); self.iconphoto(True, self._ico)
            except tk.TclError: pass

    # ------------------------------------------------------------ pantalla principal
    def _cabecera(self):
        franja = tk.Frame(self, height=6, bg=AZUL); franja.pack(fill='x')
        tk.Frame(franja, height=6, width=260, bg=ROJO).pack(side='left')
        cab = tk.Frame(self, bg=BLANCO, padx=24, pady=12); cab.pack(fill='x')
        izq = tk.Frame(cab, bg=BLANCO); izq.pack(side='left')
        tk.Label(izq, text='Control y Seguimiento Glosas', font=self.f['titulo'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
        self.lbl_sub = tk.Label(izq, text='Partida 13 · Ley de Presupuestos 2027', font=self.f['sub'], bg=BLANCO, fg=GRIS_SUAVE)
        self.lbl_sub.pack(anchor='w')
        der = tk.Frame(cab, bg=BLANCO); der.pack(side='right')
        ttk.Button(der, text='Volver al inicio', style='Secundario.TButton', command=self.ir_al_inicio).pack(side='right', padx=(8, 0))
        self.btn_ingreso = ttk.Button(der, text='Ingreso de cumplimiento de Glosas', style='Primario.TButton', command=self.abrir_ingreso)
        self.btn_ingreso.pack(side='right')
        self._q = tk.StringVar()
        ent = ttk.Entry(der, textvariable=self._q, width=26); ent.pack(side='right', padx=(0, 8))
        ent.bind('<Return>', lambda _e: self.buscar())
        ttk.Button(der, text='Buscar', style='Secundario.TButton', command=self.buscar).pack(side='right', padx=(0, 4))
        tk.Frame(self, height=1, bg=GRIS_BORDE).pack(fill='x')

    def _cuerpo(self):
        cuerpo = tk.Frame(self, bg=GRIS_FONDO, padx=24, pady=12); cuerpo.pack(fill='both', expand=True)
        self.aviso = tk.Label(cuerpo, text='', font=self.f['sub'], bg=GRIS_FONDO, fg=AZUL_OSC, justify='left', anchor='w')
        self.aviso.pack(fill='x', pady=(0, 8))
        tarjetas = tk.Frame(cuerpo, bg=GRIS_FONDO); tarjetas.pack(fill='x', pady=(0, 12))
        self.kpi = {}
        self._tarjeta(tarjetas, 'vencidas', 'Vencidas sin cumplir', lambda: self._ir('hoy'))
        self._tarjeta(tarjetas, 'plazos', 'Plazos en 60 días', lambda: self._ir('plazos'))
        self._tarjeta(tarjetas, 'insumos', 'Insumos por pedir', lambda: self._ir('insumos'))
        self._tarjeta(tarjetas, 'sin_archivo', 'Cumplidas sin oficio guardado', lambda: self._ir('cumplidas'))
        self._tarjeta(tarjetas, 'pct', '% de cumplimiento', lambda: self._ir('responsables'))
        self.nb = ttk.Notebook(cuerpo); self.nb.pack(fill='both', expand=True)
        self.arb_hoy = self._tabla('hoy', 'Qué hacer hoy', ['Acción', 'Vence', 'Días', 'Glosa', 'Responsable', 'Período', 'Estado'],
                                   [290, 90, 110, 120, 110, 100, 190])
        self.arb_hoy.bind('<Double-1>', self._doble_hoy)
        self.arb_plazos = self._tabla('plazos', 'Plazos (60 días)', ['Vence', 'Días', 'Glosa', 'Responsable', 'Entrega', 'Estado', 'Materia'],
                                      [90, 110, 120, 110, 90, 190, 380])
        self.arb_insumos = self._tabla('insumos', 'Insumos por entregar', ['Pedir antes del', 'Vence', 'Glosa', 'Responsable', 'Entrega', 'Insumos pendientes', 'Materia'],
                                       [110, 90, 120, 110, 90, 200, 360])
        self.arb_insumos.bind('<Double-1>', self.marcar_insumo_doble)
        self.arb_pend = self._tabla('pendientes', 'Pendientes', ['Vence', 'Días', 'Glosa', 'Responsable', 'Entrega', 'Estado', 'Materia'],
                                    [90, 110, 120, 110, 90, 190, 380])
        self.arb_cump = self._tabla('cumplidas', 'Cumplidas', ['Oficio', 'Fecha', 'Responsable', 'Glosa', 'Período', 'Estado', 'Oficio guardado'],
                                    [130, 90, 110, 120, 100, 210, 150])
        self.arb_cump.bind('<Double-1>', self._abrir_oficio)
        self.arb_resp = self._tabla('responsables', 'Por responsable', ['Responsable', 'Suplente', 'Entregas', 'A tiempo', 'Fuera de plazo',
                                                                        'Pendientes', 'Vencidas', 'Sin fecha', '% cumplimiento'],
                                    [130, 150, 90, 90, 120, 110, 100, 100, 130])

    def _tarjeta(self, parent, clave, titulo, comando):
        t = tk.Frame(parent, bg=BLANCO, highlightbackground=GRIS_BORDE, highlightthickness=1, padx=14, pady=8, cursor='hand2')
        t.pack(side='left', fill='x', expand=True, padx=(0, 8))
        num = tk.Label(t, text='—', font=self.f['num'], bg=BLANCO, fg=AZUL_OSC, cursor='hand2'); num.pack(anchor='w')
        lbl = tk.Label(t, text=titulo, font=self.f['numlbl'], bg=BLANCO, fg=GRIS_SUAVE, cursor='hand2'); lbl.pack(anchor='w')
        for w in (t, num, lbl): w.bind('<Button-1>', lambda _e: comando())
        self.kpi[clave] = num

    def _tabla(self, clave, titulo, cols, anchos):
        pag = tk.Frame(self.nb, bg=BLANCO, padx=8, pady=8)
        self.nb.add(pag, text=titulo)
        self._tab[clave] = self.nb.index('end') - 1; self._titulo_tab[clave] = titulo
        marco = tk.Frame(pag, bg=BLANCO); marco.pack(fill='both', expand=True)
        arb = ttk.Treeview(marco, columns=cols, show='headings', selectmode='browse')
        sb = ttk.Scrollbar(marco, orient='vertical', command=arb.yview); arb.configure(yscrollcommand=sb.set)
        k = PNT.escala(self)
        for c, w in zip(cols, anchos):
            arb.heading(c, text=c); arb.column(c, width=max(60, round(w * k)), minwidth=60, anchor='w', stretch=True)
        arb.pack(side='left', fill='both', expand=True); sb.pack(side='right', fill='y')
        arb.tag_configure('vencida', background='#f8d7da'); arb.tag_configure('proxima', background='#fff3cd')
        arb.tag_configure('ok', background='#d1e7dd')
        return arb

    def _pie(self):
        pie = tk.Frame(self, bg=GRIS_FONDO, padx=24, pady=8); pie.pack(fill='x', side='bottom')
        self.lbl_pie = tk.Label(pie, text='', font=self.f['chica'], bg=GRIS_FONDO, fg=GRIS_SUAVE)
        self.lbl_pie.pack(side='top', anchor='w', fill='x', pady=(0, 6))
        fila1 = tk.Frame(pie, bg=GRIS_FONDO); fila1.pack(side='top', fill='x', pady=(0, 6))
        fila2 = tk.Frame(pie, bg=GRIS_FONDO); fila2.pack(side='top', fill='x')
        tk.Label(fila1, text='Cierre mensual', font=self.f['neg'], bg=GRIS_FONDO, fg=AZUL_OSC, width=16, anchor='w').pack(side='left')
        ttk.Button(fila1, text='Cierre mensual guiado', style='Primario.TButton', command=self.cierre_mensual).pack(side='left')
        ttk.Button(fila1, text='Guardar corte de hoy', style='Secundario.TButton', command=self.guardar_corte_mensual).pack(side='left', padx=(8, 0))
        tk.Label(fila2, text='Reportes', font=self.f['neg'], bg=GRIS_FONDO, fg=AZUL_OSC, width=16, anchor='w').pack(side='left')
        ttk.Button(fila2, text='Reporte de cumplimiento (HTML)', style='Secundario.TButton', command=self.generar_reporte).pack(side='left')
        ttk.Button(fila2, text='Recordatorio de insumos…', style='Secundario.TButton', command=self.recordatorio).pack(side='left', padx=(8, 0))
        ttk.Button(fila2, text='Verificar cortes', style='Secundario.TButton', command=self.verificar_cortes).pack(side='left', padx=(8, 0))
        ttk.Button(fila2, text='Informe para la OPS (Word)', style='Secundario.TButton', command=self.informe_ops).pack(side='left', padx=(8, 0))
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label='Actualizar', command=self.recargar)
        menu.add_command(label='Configurar repositorio…', command=self.configurar_repositorio)
        menu.add_command(label='Configurar libro…', command=self.configurar_libro)
        menu.add_command(label='Revertir un registro…', command=self.revertir_registro)
        menu.add_separator()
        menu.add_command(label='Actualizar estructura del libro', command=self.actualizar_estructura)
        cfg = ttk.Button(fila2, text='Configuración ▾', style='Secundario.TButton')
        cfg.pack(side='right')
        def desplegar():
            menu.tk_popup(cfg.winfo_rootx(), cfg.winfo_rooty() + cfg.winfo_height())
        cfg.configure(command=desplegar)

    def _ajustar_ancho(self):
        """Si el contenido pide más ancho que la ventana (pantallas chicas), la ventana se ensancha hasta donde quepa."""
        self.update_idletasks()
        maxw = int(self.winfo_screenwidth() * PNT.MARGEN); maxh = int(self.winfo_screenheight() * PNT.MARGEN)
        w = min(max(self._ideal[0], self.winfo_reqwidth()), maxw)
        h = min(max(self._ideal[1], self.winfo_reqheight()), maxh)
        self.geometry(f'{w}x{h}')

    def _al_cambiar_tamano(self, e):
        if e.widget is not self: return
        ancho = max(320, self.winfo_width() - 90)
        self.lbl_pie.configure(wraplength=ancho); self.aviso.configure(wraplength=ancho)

    def _ir(self, clave):
        self.nb.select(self._tab[clave])

    # ------------------------------------------------------------ acciones de mantenimiento
    def actualizar_estructura(self):
        ruta = CG.ruta_libro()
        if not ruta or not os.path.exists(ruta):
            messagebox.showinfo('Libro no configurado', 'Primero use "Configurar libro…".', parent=self); return
        if not messagebox.askyesno('Actualizar estructura del libro',
                                   'Se guardará una copia de seguridad del libro en la carpeta respaldos y luego se '
                                   f'actualizará su estructura a la versión {LIB.ESTRUCTURA}. No se borra ningún dato.\n\n¿Continuar?', parent=self):
            return
        try:
            r = LIB.actualizar_libro(ruta)
        except Exception as e:
            messagebox.showerror('No se pudo actualizar', str(e) if isinstance(e, CG.ErrorControlGlosas) else f'{type(e).__name__}: {e}', parent=self)
            return
        if r is None:
            messagebox.showinfo('Libro al día', f'El libro ya tiene la estructura de la versión {LIB.ESTRUCTURA}.', parent=self)
        else:
            messagebox.showinfo('Libro actualizado',
                                f'Estructura actualizada a la versión {LIB.ESTRUCTURA}.\n\nEstados convertidos: {r["estados"]}\n'
                                f'Notas de estado anterior: {r["notas"]}\nFechas de insumos convertidas: {r["insumos"]}\n\n'
                                f'Copia de seguridad: {os.path.basename(r["respaldo"])}', parent=self)
        self.recargar()

    def generar_reporte(self):
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure y actualice el libro antes de generar el reporte.', parent=self); return
        try:
            carpeta = os.path.join(CG.ruta_repositorio(self.datos), 'Reportes')
            ruta = HT.generar(self.datos, carpeta)
        except Exception as e:
            messagebox.showerror('No se pudo generar el reporte', str(e) if isinstance(e, CG.ErrorControlGlosas) else f'{type(e).__name__}: {e}', parent=self)
            return
        webbrowser.open(pathlib.Path(ruta).as_uri())
        messagebox.showinfo('Reporte generado', f'Se generó el reporte y se abrió en el navegador.\n\n{ruta}\n\n'
                            'Para guardarlo en PDF: en el navegador, Imprimir → Guardar como PDF.', parent=self)

    def verificar_cortes(self):
        ruta = CG.ruta_libro()
        if not ruta or not os.path.exists(ruta):
            messagebox.showinfo('Libro no configurado', 'Primero use "Configurar libro…".', parent=self); return
        try:
            cortes = CG.verificar_cortes(ruta)
        except Exception as e:
            messagebox.showerror('No se pudo verificar', str(e) if isinstance(e, CG.ErrorControlGlosas) else f'{type(e).__name__}: {e}', parent=self)
            return
        if not cortes:
            messagebox.showinfo('Sin cortes', 'Todavía no hay cortes guardados en el libro.', parent=self); return
        lineas = [f'{c["fecha"]:%d-%m-%Y}: {c["motivo"]}' for c in cortes]
        alterados = [c for c in cortes if c['ok'] is False]
        titulo = 'Cortes con alteraciones' if alterados else 'Cortes verificados'
        (messagebox.showwarning if alterados else messagebox.showinfo)(titulo, '\n'.join(lineas), parent=self)

    def guardar_corte_mensual(self):
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure y actualice el libro antes de guardar un corte.', parent=self); return
        hoy = datetime.date.today()
        if not messagebox.askyesno('Guardar corte', f'Se guardará una foto del estado de todas las entregas al {hoy:%d-%m-%Y}.\n\n¿Continuar?', parent=self):
            return
        try:
            r = CG.guardar_corte(self.datos)
        except Exception as e:
            messagebox.showerror('No se pudo guardar el corte', str(e) if isinstance(e, CG.ErrorControlGlosas) else f'{type(e).__name__}: {e}', parent=self)
            return
        pct = f'{r["pct"]:.1%}' if r['pct'] is not None else '-'
        messagebox.showinfo('Corte guardado',
                            f'Corte al {r["fecha"]:%d-%m-%Y}: {r["entregas"]} entregas aplicables, {r["cumplidas"]} cumplidas '
                            f'({pct}), {r["pendientes"]} pendientes y {r["vencidas"]} vencidas sin cumplir.\n\n'
                            'Quedó en las hojas HISTORIAL y CORTES del libro.', parent=self)
        self.recargar()

    def cierre_mensual(self):
        """Pasos del cierre: controles, verificación de cortes, corte del mes y reporte. Se puede repetir."""
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure y actualice el libro antes del cierre.', parent=self); return
        top = tk.Toplevel(self); top.title('Cierre mensual guiado'); top.configure(bg=BLANCO); top.transient(self)
        cuerpo = tk.Frame(top, bg=BLANCO, padx=22, pady=16); cuerpo.pack(fill='both', expand=True)
        tk.Label(cuerpo, text='Cierre mensual guiado', font=self.f['titulo'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
        tk.Label(cuerpo, text='1. Revise los controles.  2. Corrija lo marcado en el libro.  3. Guarde el corte del mes.  '
                              '4. Genere el reporte y archívelo en la carpeta Reportes.',
                 font=self.f['sub'], bg=BLANCO, fg=GRIS_SUAVE, wraplength=720, justify='left').pack(anchor='w', pady=(4, 12))
        lista = tk.Frame(cuerpo, bg=BLANCO); lista.pack(fill='x')
        botones = tk.Frame(cuerpo, bg=BLANCO); botones.pack(fill='x', pady=(16, 0))

        def linea(nombre, estado, ok, detalle=''):
            fila = tk.Frame(lista, bg=BLANCO); fila.pack(fill='x', pady=3)
            tk.Label(fila, text=nombre, font=self.f['normal'], bg=BLANCO, fg=GRIS_TEXTO, width=52, anchor='w').pack(side='left')
            tk.Label(fila, text=estado, font=self.f['neg'], bg=BLANCO, fg='#198754' if ok else '#b02a37', width=28, anchor='w').pack(side='left')
            if detalle:
                tk.Label(lista, text=detalle, font=self.f['chica'], bg=BLANCO, fg=GRIS_SUAVE, wraplength=760, justify='left', anchor='w').pack(fill='x', padx=(0, 0))

        def revisar():
            for w in lista.winfo_children(): w.destroy()
            d = self.datos
            for c in CG.controles_cierre(d):
                if c['ok']:
                    linea(c['control'], 'OK', True)
                else:
                    ids = c['ids'][:8]
                    linea(c['control'], f'REVISAR · {c["casos"]} caso(s)', False,
                          'Entregas: ' + ', '.join(ids) + (' …' if c['casos'] > 8 else ''))
            try:
                cortes = CG.verificar_cortes(CG.ruta_libro())
            except Exception as e:
                linea('Cortes guardados (huella SHA-256)', 'No se pudo leer', False, f'{type(e).__name__}: {e}')
            else:
                alterados = [c for c in cortes if c['ok'] is False]
                if not cortes:
                    linea('Cortes guardados (huella SHA-256)', 'Sin cortes todavía', False, 'Guarde el corte del mes al cerrar.')
                elif alterados:
                    linea('Cortes guardados (huella SHA-256)', f'REVISAR · {len(alterados)} alterado(s)', False,
                          'Use "Verificar cortes" para ver cuáles.')
                else:
                    linea('Cortes guardados (huella SHA-256)', f'OK · {len(cortes)} corte(s)', True)
            vencidas = len(self.vista['vencidas']) if self.vista else 0
            linea('Entregas vencidas sin cumplir (para atención)', str(vencidas), vencidas == 0,
                  'No bloquea el cierre, pero conviene dejarlas explicadas en la minuta.' if vencidas else '')

        def guardar():
            self.guardar_corte_mensual(); revisar()

        ttk.Button(botones, text='Revisar de nuevo', style='Secundario.TButton', command=revisar).pack(side='left')
        ttk.Button(botones, text='Guardar corte de hoy', style='Primario.TButton', command=guardar).pack(side='left', padx=(8, 0))
        ttk.Button(botones, text='Generar reporte HTML', style='Secundario.TButton', command=self.generar_reporte).pack(side='left', padx=(8, 0))
        ttk.Button(botones, text='Cerrar', style='Secundario.TButton', command=top.destroy).pack(side='right')
        revisar()

    def revertir_registro(self):
        """Deshace un registro hecho por el agente (por ejemplo, un insumo marcado por error). Usa la bitácora."""
        ruta = CG.ruta_libro()
        if not self.datos or not ruta:
            messagebox.showinfo('Libro no disponible', 'Configure y actualice el libro antes de revertir.', parent=self); return
        try:
            regs = CG.ultimos_registros(ruta)
        except Exception as e:
            messagebox.showerror('No se pudo leer la bitácora', f'{type(e).__name__}: {e}', parent=self); return
        if not regs:
            messagebox.showinfo('Nada que revertir', 'La bitácora no tiene registros del agente (solo existe desde la versión 2.9).', parent=self); return
        top = tk.Toplevel(self); top.title('Revertir un registro'); top.configure(bg=BLANCO); top.transient(self)
        cuerpo = tk.Frame(top, bg=BLANCO, padx=22, pady=16); cuerpo.pack(fill='both', expand=True)
        tk.Label(cuerpo, text='Revertir un registro', font=self.f['titulo'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
        tk.Label(cuerpo, text='Se restauran los valores anteriores de ese registro. Los PDF que guardó se mueven a la carpeta _revertidos (no se borran).',
                 font=self.f['sub'], bg=BLANCO, fg=GRIS_SUAVE, wraplength=760, justify='left').pack(anchor='w', pady=(4, 10))
        lista = tk.Listbox(cuerpo, width=120, height=14, font=self.f['normal'], activestyle='none')
        lista.pack(fill='both', expand=True)
        claves = []
        for g in regs:
            marca = '  [ya revertido]' if g.get('revertido') else ''
            lista.insert('end', f'{g["fecha"]:%d-%m-%Y} {g["hora"]} · {g["usuario"]} · {g["accion"]} · {g["id"]}{marca}')
            claves.append(g['clave'])
        if regs: lista.selection_set(0)
        def revertir():
            sel = lista.curselection()
            if not sel: return
            g = regs[sel[0]]
            if g.get('revertido'):
                messagebox.showinfo('Ya revertido', 'Ese registro ya fue revertido.', parent=top); return
            if not messagebox.askyesno('Revertir registro', f'¿Revertir "{g["accion"]}" de la entrega {g["id"]}?\n\n'
                                       'Se restauran los valores anteriores y queda anotado en la bitácora.', parent=top):
                return
            try:
                r = CG.revertir(ruta, claves[sel[0]], CG.ruta_repositorio(self.datos))
            except CG.ErrorControlGlosas as e:
                messagebox.showerror('No se pudo revertir', str(e), parent=top); return
            except Exception as e:
                messagebox.showerror('No se pudo revertir', f'{type(e).__name__}: {e}', parent=top); return
            aviso = (f'\n\nPDF movidos a _revertidos: {len(r["movidos"])}' if r['movidos'] else '')
            aviso += f'\n\n{r["advertencia"]}' if r['advertencia'] else ''
            top.destroy()
            messagebox.showinfo('Registro revertido', f'Se restauraron {r["campos"]} campo(s).' + aviso, parent=self)
            self.recargar()
        botones = tk.Frame(cuerpo, bg=BLANCO); botones.pack(fill='x', pady=(12, 0))
        ttk.Button(botones, text='Cerrar', style='Secundario.TButton', command=top.destroy).pack(side='right')
        ttk.Button(botones, text='Revertir seleccionado', style='Primario.TButton', command=revertir).pack(side='right', padx=(8, 0))

    def informe_ops(self):
        """Informe Word para la OPS del Senado y el gabinete, con las cifras al día y los controles."""
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure y actualice el libro antes de generar el informe.', parent=self); return
        try:
            ruta = INF.generar(self.datos, os.path.join(CG.ruta_repositorio(self.datos), 'Reportes'))
        except Exception as e:
            messagebox.showerror('No se pudo generar el informe', f'{type(e).__name__}: {e}', parent=self); return
        try:
            if hasattr(os, 'startfile'): os.startfile(ruta)
            else: webbrowser.open(pathlib.Path(ruta).as_uri())
        except OSError:
            pass
        messagebox.showinfo('Informe generado', f'Se generó el informe en Word:\n\n{ruta}', parent=self)

    # ------------------------------------------------------------ búsqueda y ficha de glosa (3.0)
    def buscar(self):
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure y actualice el libro antes de buscar.', parent=self); return
        texto = self._q.get().strip()
        if not texto: return
        res = CG.buscar(self.datos, texto)
        if not res:
            messagebox.showinfo('Sin resultados', f'Ninguna entrega coincide con "{texto}".', parent=self); return
        top = tk.Toplevel(self); top.title(f'Búsqueda: {texto}'); top.configure(bg=BLANCO); top.transient(self)
        cuerpo = tk.Frame(top, bg=BLANCO, padx=20, pady=14); cuerpo.pack(fill='both', expand=True)
        tk.Label(cuerpo, text=f'{len(res)} entrega(s) encontrada(s). Doble clic para abrir la ficha de la glosa.',
                 font=self.f['sub'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w', pady=(0, 8))
        arb = ttk.Treeview(cuerpo, columns=COLS_BUSQUEDA, show='headings', height=16)
        anchos = [120, 110, 110, 90, 200, 150, 420]
        for c, w in zip(COLS_BUSQUEDA, anchos):
            arb.heading(c, text=c); arb.column(c, width=w, anchor='w')
        arb.pack(fill='both', expand=True)
        idx = {}
        for e in res:
            iid = arb.insert('', 'end', values=[e['id_glosa'], e['responsable'], e['periodo'], _f(e['vence']), e['estado'],
                                                e['oficio'] or e['uproge'], _corta(e['materia'], 120)])
            idx[iid] = e
        def abrir(_e=None):
            e = idx.get(arb.focus())
            if e: self.abrir_ficha(e['id_glosa'])
        arb.bind('<Double-1>', abrir)
        ttk.Button(cuerpo, text='Cerrar', style='Secundario.TButton', command=top.destroy).pack(side='right', pady=(10, 0))

    def abrir_ficha(self, id_glosa):
        """Ficha de una glosa: texto, compromisos, entregas con su oficio e historial de cambios."""
        f = CG.ficha_glosa(self.datos, id_glosa)
        cat = f['catalogo'] or {}
        top = tk.Toplevel(self); top.title(f'Ficha {id_glosa}'); top.configure(bg=BLANCO); top.transient(self)
        cuerpo = tk.Frame(top, bg=BLANCO, padx=22, pady=16); cuerpo.pack(fill='both', expand=True)
        tk.Label(cuerpo, text=id_glosa, font=self.f['titulo'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
        tk.Label(cuerpo, text=f'{f["nivel"] or "Sin tipo"} · {cat.get("programa", "")} · Servicio: {cat.get("servicio", "")}',
                 font=self.f['sub'], bg=BLANCO, fg=GRIS_SUAVE).pack(anchor='w', pady=(0, 8))
        texto = tk.Text(cuerpo, height=6, wrap='word', font=self.f['normal'], relief='flat', bg=GRIS_FONDO, padx=10, pady=8)
        texto.pack(fill='x')
        texto.insert('end', (cat.get('texto') or '(sin texto en el catálogo)') + '\n')
        for c in f['compromisos']:
            texto.insert('end', f'\nCompromiso · {c["responsable"]} · {c["materia"]}')
        texto.configure(state='disabled')
        tk.Label(cuerpo, text='Entregas', font=self.f['neg'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w', pady=(12, 4))
        arb = ttk.Treeview(cuerpo, columns=['Vence', 'Período', 'Responsable', 'Estado', 'Oficio', 'Archivo'], show='headings', height=6)
        for c, w in zip(['Vence', 'Período', 'Responsable', 'Estado', 'Oficio', 'Archivo'], [100, 130, 140, 230, 150, 110]):
            arb.heading(c, text=c); arb.column(c, width=w, anchor='w')
        arb.pack(fill='x')
        idx = {}
        for e in f['entregas']:
            ofs = f['oficios'][e['id']]
            archivo = 'Sí' if ofs else ('Correo' if e['responsable'] == 'SUBSE' else ('—' if not e['estado'].startswith('Cumplido') else 'FALTA'))
            iid = arb.insert('', 'end', values=[_f(e['vence']), e['periodo'], e['responsable'], e['estado'], e['oficio'] or e['uproge'], archivo])
            idx[iid] = (e, ofs)
        def abrir_pdf(_e=None):
            e, ofs = idx.get(arb.focus(), (None, None))
            if not ofs:
                messagebox.showinfo('Sin oficio guardado', 'Esta entrega no tiene oficio conductor guardado en el Repositorio.', parent=top); return
            try:
                if hasattr(os, 'startfile'): os.startfile(ofs[0])
                else: webbrowser.open(pathlib.Path(ofs[0]).as_uri())
            except OSError as ex:
                messagebox.showerror('No se pudo abrir', str(ex), parent=top)
        arb.bind('<Double-1>', abrir_pdf)
        botones = tk.Frame(cuerpo, bg=BLANCO); botones.pack(fill='x', pady=(10, 0))
        def registrar():
            e, _ = idx.get(arb.focus(), (None, None))
            if e is None:
                messagebox.showinfo('Elija una entrega', 'Seleccione una entrega de la lista.', parent=top); return
            self.abrir_ingreso(entrega=e)
        def historial():
            try:
                h = CG.historial_glosa(CG.ruta_libro(), [e['id'] for e in f['entregas']])
            except Exception as ex:
                messagebox.showerror('No se pudo leer la bitácora', str(ex), parent=top); return
            ventana = tk.Toplevel(top); ventana.title(f'Historial de cambios {id_glosa}'); ventana.configure(bg=BLANCO)
            t2 = tk.Text(ventana, width=120, height=20, font=self.f['normal'], wrap='none', padx=10, pady=8)
            t2.pack(fill='both', expand=True)
            if not h:
                t2.insert('end', 'Sin cambios registrados por el agente (la bitácora existe desde la versión 2.9).')
            for r in h:
                t2.insert('end', f'{_f(r["fecha"])} {r["hora"]} · {r["usuario"]} · {r["accion"]} · {r["id"]} · '
                                 f'{r["campo"]}: "{r["anterior"]}" → "{r["nuevo"]}"\n')
            t2.configure(state='disabled')
        ttk.Button(botones, text='Cerrar', style='Secundario.TButton', command=top.destroy).pack(side='right')
        ttk.Button(botones, text='Historial de cambios', style='Secundario.TButton', command=historial).pack(side='right', padx=(8, 0))
        ttk.Button(botones, text='Registrar cumplimiento de la entrega', style='Primario.TButton', command=registrar).pack(side='right', padx=(8, 0))
        ttk.Button(botones, text='Abrir oficio', style='Secundario.TButton', command=abrir_pdf).pack(side='left')

    def recordatorio(self):
        """Borrador de recordatorio de insumos por servicio. Se revisa y se envía desde el correo (Outlook)."""
        if not self.vista or not self.vista['insumos']:
            messagebox.showinfo('Sin insumos pendientes', 'No hay insumos pendientes para pedir en los próximos 60 días.', parent=self); return
        servicios = sorted({s for x in self.vista['insumos'] for s in x['faltan']}, key=CG.SERVICIOS_INSUMO.index)
        top = tk.Toplevel(self); top.title('Recordatorio de insumos'); top.configure(bg=BLANCO); top.transient(self)
        cuerpo = tk.Frame(top, bg=BLANCO, padx=22, pady=16); cuerpo.pack(fill='both', expand=True)
        tk.Label(cuerpo, text='Recordatorio de insumos', font=self.f['titulo'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
        fila = tk.Frame(cuerpo, bg=BLANCO); fila.pack(fill='x', pady=(8, 6))
        tk.Label(fila, text='Servicio:', font=self.f['neg'], bg=BLANCO, fg=GRIS_TEXTO).pack(side='left')
        cb = ttk.Combobox(fila, state='readonly', width=16, values=servicios); cb.current(0); cb.pack(side='left', padx=(8, 0))
        txt = tk.Text(cuerpo, width=84, height=16, font=self.f['normal'], wrap='word', relief='solid', bd=1, padx=8, pady=6)
        txt.pack(fill='both', expand=True)
        estado = {'asunto': ''}

        def cargar(_e=None):
            asunto, cuerpo_txt = CG.texto_recordatorio(self.vista, cb.get())
            estado['asunto'] = asunto
            txt.delete('1.0', 'end'); txt.insert('1.0', cuerpo_txt)
        def texto_actual():
            return txt.get('1.0', 'end').rstrip()
        def copiar():
            top.clipboard_clear(); top.clipboard_append(texto_actual())
            messagebox.showinfo('Copiado', 'El texto quedó en el portapapeles.', parent=top)
        def abrir():
            url = CG.enlace_mailto(estado['asunto'], texto_actual())
            if len(url) > 1900:
                copiar()
                messagebox.showwarning('Texto largo', 'El borrador es demasiado largo para abrirlo directamente en el correo. '
                                       'Se copió al portapapeles: péguelo en el mensaje.', parent=top)
                return
            webbrowser.open(url)
        cb.bind('<<ComboboxSelected>>', cargar)
        botones = tk.Frame(cuerpo, bg=BLANCO); botones.pack(fill='x', pady=(12, 0))
        ttk.Button(botones, text='Cerrar', style='Secundario.TButton', command=top.destroy).pack(side='right')
        ttk.Button(botones, text='Abrir borrador en el correo', style='Primario.TButton', command=abrir).pack(side='right', padx=(8, 0))
        ttk.Button(botones, text='Copiar texto', style='Secundario.TButton', command=copiar).pack(side='right', padx=(8, 0))
        cargar()

    def configurar_repositorio(self):
        actual = CG.ruta_repositorio(self.datos) if self.datos else ''
        r = filedialog.askdirectory(parent=self, title='Carpeta del Repositorio de glosas', initialdir=actual or os.path.expanduser('~'))
        if not r: return
        try:
            CG.guardar_repositorio(os.path.normpath(r))
        except Exception as e:
            messagebox.showerror('No se pudo guardar', f'{type(e).__name__}: {e}', parent=self); return
        self.recargar()

    def configurar_libro(self):
        """Elegir el libro de control de glosas (como 'Configurar carpetas' en Power BI). Se valida antes de guardar."""
        actual = CG.ruta_libro()
        ini = os.path.dirname(actual) if actual and os.path.exists(actual) else os.path.expanduser('~')
        r = filedialog.askopenfilename(parent=self, title='Elegir el libro de control de glosas', initialdir=ini,
                                       filetypes=[('Excel', '*.xlsx')])
        if not r: return
        r = os.path.normpath(r)
        try:
            CG.cargar(r)
        except CG.ErrorControlGlosas as e:
            if 'versión anterior' not in str(e):   # un libro de versión anterior se acepta: el botón de estructura lo actualiza
                messagebox.showerror('Libro no válido', str(e), parent=self); return
        except Exception as e:
            messagebox.showerror('Libro no válido', f'{type(e).__name__}: {e}', parent=self)
            return
        try:
            CG.guardar_ruta(r)
        except Exception as e:
            messagebox.showerror('No se pudo guardar', f'{type(e).__name__}: {e}', parent=self); return
        self.recargar()

    # ------------------------------------------------------------ datos
    def recargar(self):
        ruta = CG.ruta_libro()
        try:
            self.datos = CG.cargar(ruta)
        except CG.ErrorControlGlosas as e:
            self.datos = None
            self.aviso.configure(text=str(e), fg='#b02a37')
            self.lbl_pie.configure(text=f'Versión {VERSION_GLOSAS}')
            self.lbl_sub.configure(text='Libro no disponible')
            self.btn_ingreso.state(['disabled'])
            return
        except Exception as e:
            self.datos = None
            messagebox.showerror('No se pudo leer el libro', f'{type(e).__name__}: {e}', parent=self)
            return
        self.btn_ingreso.state(['!disabled'])
        self.vista = CG.vista_60_dias(self.datos)
        self._pintar()
        try:
            est = CG.estado_libro(ruta)
        except Exception:
            est = {'marca': None, 'corte': None, 'ultimo': None}
        partes = [f'Libro: {os.path.basename(ruta)}']
        partes.append(f'Último corte: {_f(est["corte"])}' if est['corte'] else 'Sin cortes guardados')
        u = est['ultimo']
        partes.append(f'Último cambio: {_f(u["fecha"])} {u["hora"]} por {u["usuario"]}' if u else 'Sin cambios registrados por el agente')
        self.lbl_sub.configure(text=' · '.join(partes))
        self.lbl_pie.configure(text=f'Versión {VERSION_GLOSAS} · Vista al {_f(self.vista["hoy"])} · '
                                    'Revisión 2027: si la ley trae cambios, se informa al equipo.')
        if est['marca'] != LIB.ESTRUCTURA:
            self.aviso.configure(text=f'Este libro tiene la estructura {est["marca"] or "anterior"}. Pulse "Configuración › Actualizar '
                                      'estructura del libro" (se guarda una copia antes).', fg='#b02a37')

    def _pintar(self):
        v, d = self.vista, self.datos
        hoy = v['hoy']
        if not d['entregas']:
            self.aviso.configure(text='El libro no tiene entregas cargadas. Revise la hoja SEGUIMIENTO_2027 o elija otro libro en Configuración.',
                                 fg=AZUL_OSC)
        elif self.aviso.cget('fg') != '#b02a37':
            self.aviso.configure(text='', fg=AZUL_OSC)
        # Resumen y cumplidas (una sola lectura de los oficios del Repositorio)
        self.resumen = CG.resumen_responsables(d)
        exigibles = sum(g['total'] - g['evento'] for g in self.resumen)
        cumplen = sum(g['atiempo'] + g['fuera'] for g in self.resumen)
        pct_total = cumplen / exigibles if exigibles else None
        cumplidas = [e for e in d['entregas'] if e['estado'].startswith('Cumplido')]
        oficios = {e['id']: CG.oficios_de(d, e) for e in cumplidas}
        sin_archivo = [e for e in cumplidas if e['responsable'] != 'SUBSE' and not oficios[e['id']]]
        # Qué hacer hoy: vencidas y pendientes de 15 días, más insumos por pedir
        ids_reg = set()
        items = []
        for e in v['vencidas'] + [e for e in v['pendientes'] if e['vence'] and (e['vence'] - hoy).days <= 15]:
            if e['id'] in ids_reg: continue
            ids_reg.add(e['id']); items.append((e['vence'] or hoy, 'reg', e))
        for x in v['insumos']: items.append((x['plazo'], 'ins', x))
        items.sort(key=lambda t: t[0])

        self.kpi['vencidas'].configure(text=len(v['vencidas']))
        self.kpi['plazos'].configure(text=len(v['plazos']))
        self.kpi['insumos'].configure(text=len(v['insumos']))
        self.kpi['sin_archivo'].configure(text=len(sin_archivo))
        self.kpi['pct'].configure(text=f'{pct_total:.1%}' if pct_total is not None else '—')
        self._fijar_titulo('hoy', len(items))
        self._fijar_titulo('plazos', len(v['plazos']))
        self._fijar_titulo('insumos', len(v['insumos']))
        self._fijar_titulo('pendientes', len(v['pendientes']))
        self._fijar_titulo('cumplidas', len(cumplidas))

        def fila(e):
            comp = d['compromisos'].get(e['id_comp'], {})
            return [_f(e['vence']), _dias(e['vence'], hoy), e['id_glosa'], e['responsable'], e['periodo'], e['estado'],
                    _corta(e['materia'] or comp.get('materia', ''))]
        def tag(e):
            if e['vence'] and e['vence'] < hoy and not e['estado'].startswith('Cumplido'): return ('vencida',)
            if e['vence'] and (e['vence'] - hoy).days <= 15: return ('proxima',)
            return ()
        for arb in (self.arb_plazos, self.arb_pend, self.arb_hoy, self.arb_insumos, self.arb_cump, self.arb_resp):
            arb.delete(*arb.get_children())
        for e in v['plazos']: self.arb_plazos.insert('', 'end', values=fila(e), tags=tag(e))
        for e in v['pendientes']: self.arb_pend.insert('', 'end', values=fila(e), tags=tag(e))
        # Qué hacer hoy
        self._hoy_idx = {}
        for _f_, tipo, obj in items:
            if tipo == 'reg':
                e = obj
                accion = 'Registrar oficio' + (' (vencida)' if e['vence'] and e['vence'] < hoy else '')
                vals = [accion, _f(e['vence']), _dias(e['vence'], hoy), e['id_glosa'], e['responsable'], e['periodo'], e['estado']]
                etq = tag(e)
            else:
                x = obj; e = x['entrega']
                vals = [f'Pedir a {", ".join(x["faltan"])}', _f(e['vence']), f'antes del {_f(x["plazo"])}', e['id_glosa'],
                        e['responsable'], e['periodo'], 'Insumo pendiente']
                etq = ('vencida',) if x['plazo'] < hoy else ('proxima',) if (x['plazo'] - hoy).days <= 15 else ()
            iid = self.arb_hoy.insert('', 'end', values=vals, tags=etq)
            self._hoy_idx[iid] = (tipo, obj)
        # Insumos
        self._insumos_idx = {}
        for x in v['insumos']:
            e = x['entrega']
            iid = self.arb_insumos.insert('', 'end', values=[_f(x['plazo']), _f(e['vence']), e['id_glosa'], e['responsable'], e['periodo'],
                                                             ', '.join(x['faltan']), _corta(e['materia'])],
                                          tags=('vencida',) if x['plazo'] < hoy else ('proxima',) if (x['plazo'] - hoy).days <= 15 else ())
            self._insumos_idx[iid] = x
        # Cumplidas, con el oficio guardado en el Repositorio
        self._cump_idx = {}
        for e in sorted(cumplidas, key=lambda e: e['fecha_oficio'] or datetime.date.min, reverse=True):
            ofs = oficios[e['id']]
            if e['responsable'] == 'SUBSE': archivo, etq = 'Correo SUBSE', ()
            elif ofs: archivo, etq = 'Sí', ('ok',)
            else: archivo, etq = 'FALTA', ('vencida',)
            iid = self.arb_cump.insert('', 'end', values=[e['oficio'] or e['uproge'] or '—', _f(e['fecha_oficio']), e['responsable'],
                                                          e['id_glosa'], e['periodo'], e['estado'], archivo], tags=etq)
            self._cump_idx[iid] = ofs
        # Por responsable (semáforo)
        for g in self.resumen:
            pct = f'{g["pct"]:.1%}' if g['pct'] is not None else '—'
            self.arb_resp.insert('', 'end', values=[g['responsable'], g['suplente'] or '—', g['total'], g['atiempo'], g['fuera'],
                                                    g['pend'], g['venc'], g['sinf'], pct],
                                 tags=('vencida',) if g['venc'] else ())

    def _fijar_titulo(self, clave, n):
        self.nb.tab(self._tab[clave], text=f'{self._titulo_tab[clave]} ({n})')

    def _doble_hoy(self, _e):
        tipo, obj = self._hoy_idx.get(self.arb_hoy.focus(), (None, None))
        if tipo == 'reg': self.abrir_ingreso(entrega=obj)
        elif tipo == 'ins': self._marcar_insumo(obj)

    def _abrir_oficio(self, _e):
        ofs = self._cump_idx.get(self.arb_cump.focus())
        if not ofs:
            messagebox.showinfo('Sin oficio guardado', 'Esta entrega no tiene oficio conductor guardado en el Repositorio.', parent=self)
            return
        try:
            if hasattr(os, 'startfile'): os.startfile(ofs[0])
            else: webbrowser.open(pathlib.Path(ofs[0]).as_uri())
        except OSError as e:
            messagebox.showerror('No se pudo abrir', f'{type(e).__name__}: {e}', parent=self)

    def marcar_insumo_doble(self, _):
        x = self._insumos_idx.get(self.arb_insumos.focus())
        if x: self._marcar_insumo(x)

    def _marcar_insumo(self, x):
        top = tk.Toplevel(self); top.title('Marcar insumo recibido'); top.configure(bg=BLANCO); top.resizable(False, False)
        top.transient(self); top.wait_visibility(); top.grab_set()
        cuerpo = tk.Frame(top, bg=BLANCO, padx=20, pady=16); cuerpo.pack(fill='both')
        tk.Label(cuerpo, text=f'{x["entrega"]["id_glosa"]} · {x["entrega"]["periodo"]}', font=self.f['neg'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
        tk.Label(cuerpo, text='Servicio que entregó el insumo:', bg=BLANCO).pack(anchor='w', pady=(10, 2))
        cb = ttk.Combobox(cuerpo, values=x['faltan'], state='readonly', width=30); cb.current(0); cb.pack(anchor='w')
        def guardar():
            try:
                CG.registrar_insumo(self.datos, x['entrega']['id'], cb.get(), datetime.date.today())
            except CG.ErrorControlGlosas as e:
                messagebox.showerror('No se pudo registrar', str(e), parent=top); return
            top.destroy(); self.recargar()
        fila = tk.Frame(cuerpo, bg=BLANCO); fila.pack(fill='x', pady=(14, 0))
        ttk.Button(fila, text='Cancelar', style='Secundario.TButton', command=top.destroy).pack(side='right', padx=(8, 0))
        ttk.Button(fila, text='Marcar recibido', style='Primario.TButton', command=guardar).pack(side='right')

    def abrir_ingreso(self, entrega=None):
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure archivo_control_glosas en config.ini y pulse Actualizar.', parent=self); return
        IngresoGlosa(self, self.datos, self.recargar, preseleccion=entrega)

    def ir_al_inicio(self):
        self.volver_al_inicio = True; self.destroy()


class IngresoGlosa(tk.Toplevel):
    """Ventana 'Ingreso de cumplimiento de Glosas'.
    Campos comunes: tipo → partida → capítulo → programa → glosa (G#) → materia → entrega → resultado.
    - Institucional: fecha y N° del oficio del servicio, oficio conductor (PDF) y anexos.
    - Ministerial: insumo recibido (servicio, archivo, fecha del correo) y oficio UPROGE (N°, fecha, PDF y anexos).
    - SUBSE: solo la fecha del correo, sin archivos."""
    MODO_INST, MODO_MIN, MODO_SUBSE = 'institucional', 'ministerial', 'subse'

    def __init__(self, padre, datos, al_guardar, preseleccion=None):
        super().__init__(padre)
        self.title('Ingreso de cumplimiento de Glosas'); self.configure(bg=BLANCO)
        self.resizable(True, True); self.transient(padre)
        self.minsize(640, 360)
        self.datos = datos; self.al_guardar = al_guardar
        self.capitulos_map = {}; self.glosas_map = {}; self.entregas_map = {}; self.servicios_map = []
        self.entrega_sel = None
        self.conductor = None; self.anexos = []; self.insumo_archivo = None
        self.e = {}; self.lbl_adj = {}
        # El formulario va en un marco con desplazamiento: en pantallas bajas no se corta
        # Pie con los botones: fijo abajo, siempre visible aunque el formulario tenga desplazamiento
        pie = tk.Frame(self, bg=BLANCO, padx=26, pady=10); pie.pack(side='bottom', fill='x')
        marco = tk.Frame(self, bg=BLANCO); marco.pack(fill='both', expand=True)
        self.lienzo = tk.Canvas(marco, bg=BLANCO, highlightthickness=0, bd=0)
        barra = ttk.Scrollbar(marco, orient='vertical', command=self.lienzo.yview)
        self.lienzo.configure(yscrollcommand=barra.set)
        barra.pack(side='right', fill='y'); self.lienzo.pack(side='left', fill='both', expand=True)
        p = tk.Frame(self.lienzo, bg=BLANCO, padx=26, pady=18)
        self._win_form = self.lienzo.create_window((0, 0), window=p, anchor='nw')
        p.bind('<Configure>', lambda e: self.lienzo.configure(scrollregion=self.lienzo.bbox('all')))
        self.lienzo.bind('<Configure>', lambda e: self.lienzo.itemconfigure(self._win_form, width=e.width))
        self.bind('<MouseWheel>', lambda e: self.lienzo.yview_scroll(int(-e.delta / 120), 'units'))
        self.after_idle(self._dimensionar)
        tk.Label(p, text='Ingreso de cumplimiento de Glosas', font=('Arial', 14, 'bold'), bg=BLANCO, fg=AZUL_OSC)\
            .grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, 12))
        self.c = {}
        fila = [1]
        def combo(etiqueta, clave, ancho=54):
            r = fila[0]; fila[0] += 1
            lab = tk.Label(p, text=etiqueta, bg=BLANCO, fg=GRIS_TEXTO)
            lab.grid(row=r, column=0, sticky='w', padx=(0, 14), pady=4)
            w = ttk.Combobox(p, state='readonly', width=ancho)
            w.grid(row=r, column=1, sticky='w', pady=4); self.c[clave] = w
            self.c[clave + '_lbl'] = lab
            return w
        combo('1. Tipo de glosa', 'tipo'); self.c['tipo']['values'] = CG.TIPOS
        combo('2. Partida', 'partida'); self.c['partida']['values'] = ['13 Ministerio de Agricultura']; self.c['partida'].current(0)
        combo('3. Capítulo', 'capitulo')
        combo('4. Programa', 'programa')
        combo('5. Glosa de información', 'glosa', ancho=12)
        r = fila[0]; fila[0] += 1
        self.lbl_materia = tk.Label(p, text='', bg=GRIS_FONDO, fg=AZUL_OSC, wraplength=720, justify='left', anchor='w',
                                    font=('Arial', 9), padx=10, pady=8)
        self.lbl_materia.grid(row=r, column=0, columnspan=3, sticky='we', pady=(2, 8))
        combo('6. Entrega', 'entrega', ancho=80)
        combo('7. Resultado', 'resultado', ancho=40)
        self.c['resultado']['values'] = ['Cumplido sin observación', 'Cumplido con observación']; self.c['resultado'].set(self.c['resultado']['values'][0])
        combo('Servicio que reporta', 'servicio', ancho=20)
        self.fila_servicio = fila[0] - 1

        self.f_inst = tk.Frame(p, bg=BLANCO); self.f_min = tk.Frame(p, bg=BLANCO); self.f_subse = tk.Frame(p, bg=BLANCO)
        for f in (self.f_inst, self.f_min, self.f_subse): f.grid(row=fila[0], column=0, columnspan=3, sticky='w')
        self._construir_institucional(); self._construir_ministerial(); self._construir_subse()

        botones = tk.Frame(pie, bg=BLANCO); botones.pack(side='right')
        ttk.Button(botones, text='Cerrar', style='Secundario.TButton', command=self.destroy).pack(side='right', padx=(8, 0))
        self.btn_guardar = ttk.Button(botones, text='Guardar cumplimiento', style='Primario.TButton', command=self.guardar)
        self.btn_guardar.pack(side='right')

        self.c['tipo'].bind('<<ComboboxSelected>>', lambda e: self.cambia_tipo())
        self.c['capitulo'].bind('<<ComboboxSelected>>', lambda e: self.cambia_capitulo())
        self.c['programa'].bind('<<ComboboxSelected>>', lambda e: self.cambia_programa())
        self.c['glosa'].bind('<<ComboboxSelected>>', lambda e: self.cambia_glosa())
        self.c['entrega'].bind('<<ComboboxSelected>>', lambda e: self.cambia_entrega())
        self.c['tipo'].set(CG.TIPOS[0]); self.cambia_tipo()
        if preseleccion is not None: self.preseleccionar(preseleccion)
        self.wait_visibility(); self.grab_set()

    # ------------------------------------------------------------ bloques según el tipo
    def _dimensionar(self):
        self.update_idletasks()
        k = PNT.escala(self); sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        # Margen para la barra de tareas y la barra de título: la ventana completa debe quedar visible
        w = min(self.lienzo.winfo_children()[0].winfo_reqwidth() + 40, sw - 40)
        h = min(self.lienzo.winfo_children()[0].winfo_reqheight() + 16 + 80, sh - 120)
        self.geometry(f'{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h) // 4)}')

    def _entrada(self, parent, r, etiqueta, clave, ancho=18, nota=None):
        tk.Label(parent, text=etiqueta, bg=BLANCO, fg=GRIS_TEXTO).grid(row=r, column=0, sticky='w', padx=(0, 14), pady=4)
        w = ttk.Entry(parent, width=ancho); w.grid(row=r, column=1, sticky='w', pady=4)
        if nota: tk.Label(parent, text=nota, bg=BLANCO, fg=GRIS_SUAVE).grid(row=r, column=2, sticky='w', padx=8)
        self.e[clave] = w
        return w

    def _adjunto(self, parent, r, texto, clave):
        ttk.Button(parent, text=texto, style='Secundario.TButton', command=lambda: self.elegir(clave))\
            .grid(row=r, column=0, sticky='w', pady=4)
        lbl = tk.Label(parent, text='(ninguno)', bg=BLANCO, fg=GRIS_SUAVE)
        lbl.grid(row=r, column=1, sticky='w', padx=10)
        self.lbl_adj[clave] = lbl

    def _construir_institucional(self):
        f = self.f_inst
        self._entrada(f, 0, '8. Fecha del oficio', 'fecha_inst', nota='dd-mm-aaaa')
        self._entrada(f, 1, '9. N° oficio del servicio', 'oficio_serv', ancho=40)
        self._adjunto(f, 2, 'Adjuntar Oficio Conductor (.PDF)', 'conductor')
        self._adjunto(f, 3, 'Adjuntar Anexos', 'anexos')

    def _construir_ministerial(self):
        f = self.f_min
        tk.Label(f, text='Insumo recibido de un servicio', font=('Arial', 10, 'bold'), bg=BLANCO, fg=AZUL)\
            .grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, 2))
        tk.Label(f, text='Servicio que envió el insumo', bg=BLANCO, fg=GRIS_TEXTO).grid(row=1, column=0, sticky='w', padx=(0, 14), pady=4)
        self.c['ins_servicio'] = ttk.Combobox(f, state='readonly', width=20, values=CG.SERVICIOS_INSUMO)
        self.c['ins_servicio'].grid(row=1, column=1, sticky='w', pady=4)
        self._adjunto(f, 2, 'Adjuntar archivo del insumo', 'insumo')
        self._entrada(f, 3, 'Fecha de correo', 'ins_fecha', nota='dd-mm-aaaa')
        ttk.Button(f, text='Registrar insumo', style='Secundario.TButton', command=self.registrar_insumo)\
            .grid(row=4, column=1, sticky='w', pady=(4, 10))
        tk.Label(f, text='Oficio UPROGE', font=('Arial', 10, 'bold'), bg=BLANCO, fg=AZUL)\
            .grid(row=5, column=0, columnspan=3, sticky='w', pady=(4, 2))
        self._entrada(f, 6, '8. Fecha del oficio UPROGE', 'fecha_min', nota='dd-mm-aaaa')
        self._entrada(f, 7, '9. N° oficio UPROGE', 'oficio_upr', ancho=40)
        self._adjunto(f, 8, 'Adjuntar Oficio Conductor (.PDF)', 'conductor')
        self._adjunto(f, 9, 'Adjuntar Anexos', 'anexos')

    def _construir_subse(self):
        f = self.f_subse
        tk.Label(f, text='SUBSE responde por correo: solo se registra la fecha del correo.', bg=BLANCO, fg=GRIS_SUAVE)\
            .grid(row=0, column=0, columnspan=3, sticky='w', pady=(0, 4))
        self._entrada(f, 1, 'Fecha del correo', 'fecha_subse', nota='dd-mm-aaaa')

    def _modo(self):
        if self.entrega_sel and self.entrega_sel['responsable'] == 'SUBSE': return self.MODO_SUBSE
        return self.MODO_MIN if self.c['tipo'].get() == 'Ministerial' else self.MODO_INST

    def _actualizar_modo(self):
        modo = self._modo()
        for f, m in ((self.f_inst, self.MODO_INST), (self.f_min, self.MODO_MIN), (self.f_subse, self.MODO_SUBSE)):
            f.grid() if modo == m else f.grid_remove()
        self.btn_guardar.state(['!disabled'] if self.entrega_sel else ['disabled'])

    def _elegir_servicio_visible(self, visible):
        for k in ('servicio', 'servicio_lbl'):
            (self.c[k].grid() if visible else self.c[k].grid_remove())

    # ------------------------------------------------------------ adjuntos
    def elegir(self, clave):
        if clave == 'anexos':
            rutas = filedialog.askopenfilenames(parent=self, title='Adjuntar anexos')
            if rutas:
                self.anexos = list(rutas); self.lbl_adj['anexos'].configure(text=f'{len(rutas)} archivo(s)')
            return
        if clave == 'conductor':
            r = filedialog.askopenfilename(parent=self, title='Oficio conductor (PDF)', filetypes=[('PDF', '*.pdf')])
            if r: self.conductor = os.path.normpath(r); self.lbl_adj['conductor'].configure(text=os.path.basename(r))
            return
        r = filedialog.askopenfilename(parent=self, title='Archivo del insumo')
        if r: self.insumo_archivo = os.path.normpath(r); self.lbl_adj['insumo'].configure(text=os.path.basename(r))

    def _limpiar_adjuntos(self):
        self.conductor = None; self.anexos = []; self.insumo_archivo = None
        for k in self.lbl_adj: self.lbl_adj[k].configure(text='(ninguno)')

    # ------------------------------------------------------------ cascada
    def cambia_tipo(self):
        self.capitulos_map = {}
        for cap, servicio in CG.capitulos(self.datos, self.c['tipo'].get()):
            etiqueta = 'Partida (glosas generales)' if cap == 'Partida' else f'{cap} · {servicio}'
            self.capitulos_map[etiqueta] = cap
        self.c['capitulo']['values'] = list(self.capitulos_map.keys()); self.c['capitulo'].set('')
        for k in ('programa', 'glosa', 'entrega'):
            self.c[k].set(''); self.c[k]['values'] = []
        self.lbl_materia.configure(text='')
        self.entrega_sel = None
        self._elegir_servicio_visible(False)
        self._limpiar_adjuntos(); self._actualizar_modo()

    def cambia_capitulo(self):
        cap = self.capitulos_map.get(self.c['capitulo'].get())
        self.c['programa']['values'] = CG.programas(self.datos, self.c['tipo'].get(), cap) if cap else []
        self.c['programa'].set('')
        self.c['glosa'].set(''); self.c['glosa']['values'] = []

    def cambia_programa(self):
        cap = self.capitulos_map.get(self.c['capitulo'].get())
        gl = CG.glosas_informacion(self.datos, self.c['tipo'].get(), cap, self.c['programa'].get())
        self.glosas_map = {f'G{g["numero"]}': g['id_glosa'] for g in gl}
        self.c['glosa']['values'] = list(self.glosas_map.keys()); self.c['glosa'].set('')
        self.lbl_materia.configure(text='')

    def cambia_glosa(self):
        idg = self.glosas_map.get(self.c['glosa'].get())
        if not idg: return
        g = next(x for x in self.datos['catalogo'] if x['id_glosa'] == idg)
        self.lbl_materia.configure(text=f'{g["id_glosa"]}\n{g["texto"]}')
        es = CG.entregas_de(self.datos, idg)
        self.entregas_map = {f'{e["periodo"]} · vence {_f_(e["vence"])} · {e["estado"]}': e['id'] for e in es}
        self.c['entrega']['values'] = list(self.entregas_map.keys())
        abiertas = [k for k, i in self.entregas_map.items() if not next(e for e in es if e['id'] == i)['estado'].startswith('Cumplido')]
        self.c['entrega'].set(abiertas[0] if abiertas else '')
        self.cambia_entrega()

    def cambia_entrega(self):
        id_ = self.entregas_map.get(self.c['entrega'].get())
        self.entrega_sel = next((e for e in self.datos['entregas'] if e['id'] == id_), None)
        if self.entrega_sel and self.c['tipo'].get() == 'Institucional' and self.entrega_sel['responsable'] != 'SUBSE':
            self.servicios_map = CG.servicios_que_reportan(self.entrega_sel)
            self.c['servicio']['values'] = self.servicios_map
            self.c['servicio'].set(self.servicios_map[0] if len(self.servicios_map) == 1 else '')
            self._elegir_servicio_visible(len(self.servicios_map) > 1)
        else:
            self._elegir_servicio_visible(False)
        self._actualizar_modo()

    def preseleccionar(self, e):
        """Abre el ingreso con la entrega elegida ya seleccionada (desde 'Qué hacer hoy')."""
        self.c['tipo'].set('Ministerial' if CG.es_ministerial(e) else 'Institucional'); self.cambia_tipo()
        cap = CG._capitulo_de(e['id_glosa'])
        etq_cap = next((k for k, v in self.capitulos_map.items() if v == cap), None)
        if not etq_cap: return
        self.c['capitulo'].set(etq_cap); self.cambia_capitulo()
        self.c['programa'].set(e['programa']); self.cambia_programa()
        etq_glosa = next((k for k, v in self.glosas_map.items() if v == e['id_glosa']), None)
        if not etq_glosa: return
        self.c['glosa'].set(etq_glosa); self.cambia_glosa()
        etq_ent = next((k for k, v in self.entregas_map.items() if v == e['id']), None)
        if etq_ent:
            self.c['entrega'].set(etq_ent); self.cambia_entrega()

    # ------------------------------------------------------------ acciones
    @staticmethod
    def _fecha(texto):
        try:
            return datetime.datetime.strptime(texto.strip(), FMT).date()
        except ValueError:
            raise CG.ErrorControlGlosas('Escriba la fecha como dd-mm-aaaa.')

    def _llamar(self, funcion, **kw):
        """Llama a la función de datos. Si el archivo ya existe o el N° de oficio está en otra entrega, pregunta y reintenta."""
        for _ in range(3):
            try:
                return funcion(**kw)
            except CG.OficioRepetido as ex:
                if not messagebox.askyesno('Oficio ya registrado', str(ex), parent=self): return None
                kw['aceptar_repetido'] = True
            except CG.ArchivoExiste as ex:
                if not messagebox.askyesno('Archivo existente', str(ex), parent=self): return None
                kw['sobrescribir'] = True
        return None

    def registrar_insumo(self):
        if not self.entrega_sel: return
        try:
            fecha = self._fecha(self.e['ins_fecha'].get())
            r = self._llamar(CG.registrar_insumo, datos=self.datos, id_entrega=self.entrega_sel['id'],
                             servicio=self.c['ins_servicio'].get(), fecha=fecha, archivo=self.insumo_archivo)
        except CG.ErrorControlGlosas as ex:
            messagebox.showerror('No se pudo registrar el insumo', str(ex), parent=self); return
        if r is None: return
        messagebox.showinfo('Insumo registrado', 'El insumo quedó como recibido.' + (f'\n\nArchivo: {os.path.basename(r["archivo"])}' if r['archivo'] else ''), parent=self)
        self.insumo_archivo = None; self.lbl_adj['insumo'].configure(text='(ninguno)')
        self.e['ins_fecha'].delete(0, 'end')
        self.al_guardar()

    def guardar(self):
        ent = self.entrega_sel
        if not ent:
            messagebox.showwarning('Falta la entrega', 'Seleccione la glosa y la entrega.', parent=self); return
        modo = self._modo()
        try:
            if modo == self.MODO_SUBSE:
                kw = dict(datos=self.datos, id_entrega=ent['id'], resultado=self.c['resultado'].get(),
                          fecha_oficio=self._fecha(self.e['fecha_subse'].get()))
            elif modo == self.MODO_INST:
                kw = dict(datos=self.datos, id_entrega=ent['id'], resultado=self.c['resultado'].get(),
                          fecha_oficio=self._fecha(self.e['fecha_inst'].get()),
                          oficio_servicio=self.e['oficio_serv'].get(), servicio=self.c['servicio'].get() or None,
                          conductor=self.conductor, anexos=self.anexos)
            else:
                kw = dict(datos=self.datos, id_entrega=ent['id'], resultado=self.c['resultado'].get(),
                          fecha_oficio=self._fecha(self.e['fecha_min'].get()),
                          oficio_uproge=self.e['oficio_upr'].get(), conductor=self.conductor, anexos=self.anexos)
            r = self._llamar(CG.registrar, **kw)
        except CG.ErrorControlGlosas as ex:
            messagebox.showerror('No se pudo guardar', str(ex), parent=self); return
        if r is None: return
        detalle = f'Estado: {r["estado"]}.'
        if r['carpeta']: detalle += f'\n\nRepositorio:\n{r["carpeta"]}'
        messagebox.showinfo('Cumplimiento registrado', detalle, parent=self)
        for k in ('fecha_inst', 'oficio_serv', 'fecha_min', 'oficio_upr', 'fecha_subse'):
            self.e[k].delete(0, 'end')
        self._limpiar_adjuntos()
        self.destroy()
        self.al_guardar()


def _f_(d):
    return d.strftime(FMT) if d else 'sin fecha'
