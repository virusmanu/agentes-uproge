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

AZUL = '#006fb3'; AZUL_OSC = '#0a132d'; AZUL_CLARO = '#a8b7c7'; ROJO = '#fe6565'; AMARILLO = '#f2c728'
GRIS_FONDO = '#f8f9fa'; GRIS_BORDE = '#dee2e6'; GRIS_TEXTO = '#4a4a4a'; GRIS_SUAVE = '#6c757d'; BLANCO = '#ffffff'
RAIZ_AGENTE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RECURSOS = os.path.join(RAIZ_AGENTE, 'recursos')
VERSION_GLOSAS = CG.VERSION_AGENTE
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
        k = PNT.escala(self); self._ideal = (round(1120 * k), round(730 * k))
        PNT.tamano(self, self._ideal[0], self._ideal[1], round(900 * k), round(600 * k))
        self.volver_al_inicio = False
        self.datos = None; self.vista = None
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
        self.f = {'normal': (base, T(10)), 'chica': (base, T(9)), 'neg': (base, T(10), 'bold'), 'titulo': (tit, T(17), 'bold'),
                  'sub': (base, T(10)), 'boton': (base, T(11), 'bold'), 'num': (base, T(16), 'bold'), 'numlbl': (base, T(9))}

    def _estilos(self):
        s = ttk.Style(self)
        try: s.theme_use('clam')
        except tk.TclError: pass
        s.configure('.', font=self.f['normal'], background=BLANCO, foreground=GRIS_TEXTO)
        s.configure('Primario.TButton', font=self.f['boton'], foreground=BLANCO, background=AZUL, borderwidth=0, padding=(18, 10))
        s.map('Primario.TButton', background=[('disabled', AZUL_CLARO), ('active', '#005a92')])
        s.configure('Secundario.TButton', foreground=AZUL, background=BLANCO, bordercolor=AZUL, borderwidth=1, padding=(12, 6))
        s.map('Secundario.TButton', background=[('active', '#e6f1f8')])
        s.configure('TCombobox', padding=5); s.configure('TEntry', padding=5)
        s.configure('Treeview', rowheight=PNT.tam(26, PNT.escala(self)), font=self.f['normal'], background=BLANCO, fieldbackground=BLANCO, bordercolor=GRIS_BORDE)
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
        tk.Frame(self, height=1, bg=GRIS_BORDE).pack(fill='x')

    def _cuerpo(self):
        cuerpo = tk.Frame(self, bg=GRIS_FONDO, padx=24, pady=16); cuerpo.pack(fill='both', expand=True)
        self.aviso = tk.Label(cuerpo, text='', font=self.f['sub'], bg=GRIS_FONDO, fg=AZUL_OSC, justify='left', anchor='w')
        self.aviso.pack(fill='x', pady=(0, 10))
        tarjetas = tk.Frame(cuerpo, bg=GRIS_FONDO); tarjetas.pack(fill='x', pady=(0, 14))
        self.kpi = {}
        for clave, titulo in [('vencidas', 'Vencidas sin cumplir'), ('plazos', 'Plazos en 60 días'),
                              ('insumos', 'Insumos por pedir'), ('pendientes', 'Pendientes en 60 días'), ('sin_fecha', 'Sin fecha (por definir)')]:
            t = tk.Frame(tarjetas, bg=BLANCO, highlightbackground=GRIS_BORDE, highlightthickness=1, padx=14, pady=8)
            t.pack(side='left', fill='x', expand=True, padx=(0, 8))
            tk.Label(t, text='—', font=self.f['num'], bg=BLANCO, fg=AZUL_OSC).pack(anchor='w')
            tk.Label(t, text=titulo, font=self.f['numlbl'], bg=BLANCO, fg=GRIS_SUAVE).pack(anchor='w')
            self.kpi[clave] = t.winfo_children()[0]
        self.nb = ttk.Notebook(cuerpo); self.nb.pack(fill='both', expand=True)
        self.arb_plazos = self._tabla('Plazos (próximos 60 días)', ['Vence', 'Días', 'Glosa', 'Responsable', 'Entrega', 'Estado', 'Materia'],
                                      [90, 110, 120, 110, 90, 190, 380])
        self.arb_insumos = self._tabla('Insumos por entregar', ['Pedir antes del', 'Vence', 'Glosa', 'Responsable', 'Entrega', 'Insumos pendientes', 'Materia'],
                                       [110, 90, 120, 110, 90, 200, 360])
        self.arb_insumos.bind('<Double-1>', self.marcar_insumo_doble)
        self.arb_pend = self._tabla('Pendientes (próximos 60 días y vencidas)', ['Vence', 'Días', 'Glosa', 'Responsable', 'Entrega', 'Estado', 'Materia'],
                                    [90, 110, 120, 110, 90, 190, 380])

    def _tabla(self, titulo, cols, anchos):
        pag = tk.Frame(self.nb, bg=BLANCO, padx=8, pady=8)
        self.nb.add(pag, text=titulo)
        marco = tk.Frame(pag, bg=BLANCO); marco.pack(fill='both', expand=True)
        arb = ttk.Treeview(marco, columns=cols, show='headings', selectmode='browse')
        sb = ttk.Scrollbar(marco, orient='vertical', command=arb.yview); arb.configure(yscrollcommand=sb.set)
        k = PNT.escala(self)
        for c, w in zip(cols, anchos):
            arb.heading(c, text=c); arb.column(c, width=max(60, round(w * k)), minwidth=60, anchor='w', stretch=True)
        arb.pack(side='left', fill='both', expand=True); sb.pack(side='right', fill='y')
        arb.tag_configure('vencida', background='#f8d7da'); arb.tag_configure('proxima', background='#fff3cd')
        return arb

    def _pie(self):
        pie = tk.Frame(self, bg=GRIS_FONDO, padx=24, pady=8); pie.pack(fill='x', side='bottom')
        self.lbl_pie = tk.Label(pie, text='', font=self.f['chica'], bg=GRIS_FONDO, fg=GRIS_SUAVE)
        self.lbl_pie.pack(side='top', anchor='w', fill='x', pady=(0, 6))   # descripción en su propia fila
        # Dos filas de botones: en pantallas con escalado alto no se salen por la derecha
        fila1 = tk.Frame(pie, bg=GRIS_FONDO); fila1.pack(side='top', fill='x', pady=(0, 4))
        fila2 = tk.Frame(pie, bg=GRIS_FONDO); fila2.pack(side='top', fill='x')
        ttk.Button(fila1, text='Reporte de cumplimiento (HTML)', style='Primario.TButton', command=self.generar_reporte).pack(side='right')
        ttk.Button(fila1, text='Guardar corte mensual', style='Secundario.TButton', command=self.guardar_corte_mensual).pack(side='right', padx=(0, 8))
        ttk.Button(fila1, text='Verificar cortes', style='Secundario.TButton', command=self.verificar_cortes).pack(side='right', padx=(0, 8))
        ttk.Button(fila1, text='Actualizar', style='Secundario.TButton', command=self.recargar).pack(side='right', padx=(0, 8))
        ttk.Button(fila2, text='Configurar repositorio…', style='Secundario.TButton', command=self.configurar_repositorio).pack(side='right')
        ttk.Button(fila2, text='Configurar libro…', style='Secundario.TButton', command=self.configurar_libro).pack(side='right', padx=(0, 8))
        ttk.Button(fila2, text='Actualizar estructura del libro', style='Secundario.TButton', command=self.actualizar_estructura).pack(side='right', padx=(0, 8))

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
                            'Puede cambiar la fecha de corte y los filtros dentro del reporte.', parent=self)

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
        if alterados:
            messagebox.showwarning(titulo, '\n'.join(lineas), parent=self)
        else:
            messagebox.showinfo(titulo, '\n'.join(lineas), parent=self)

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
            if 'versión anterior' not in str(e):   # un libro de versión 1 se acepta: el botón de estructura lo actualiza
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
            self.btn_ingreso.state(['disabled'])
            return
        except Exception as e:
            self.datos = None
            messagebox.showerror('No se pudo leer el libro', f'{type(e).__name__}: {e}', parent=self)
            return
        self.btn_ingreso.state(['!disabled'])
        self.vista = CG.vista_60_dias(self.datos)
        self._pintar()
        self.lbl_pie.configure(text=f'Versión {VERSION_GLOSAS} · Libro: {os.path.basename(ruta)} · '
                                    f'Vista al {_f(self.vista["hoy"])}. Revisión 2027: si la ley trae cambios, se informa al equipo.')

    def _pintar(self):
        v, d = self.vista, self.datos
        self.aviso.configure(text='', fg=AZUL_OSC)
        self.kpi['vencidas'].configure(text=len(v['vencidas']))
        self.kpi['plazos'].configure(text=len(v['plazos']))
        self.kpi['insumos'].configure(text=len(v['insumos']))
        self.kpi['pendientes'].configure(text=len(v['pendientes']))
        self.kpi['sin_fecha'].configure(text=v['sin_fecha'])
        hoy = v['hoy']
        def fila(e):
            comp = d['compromisos'].get(e['id_comp'], {})
            return [_f(e['vence']), _dias(e['vence'], hoy), e['id_glosa'], e['responsable'], e['periodo'], e['estado'], _corta(e['materia'] or comp.get('materia', ''))]
        def tag(e):
            if e['vence'] and e['vence'] < hoy and not e['estado'].startswith('Cumplido'): return ('vencida',)
            if e['vence'] and (e['vence'] - hoy).days <= 15: return ('proxima',)
            return ()
        for arb in (self.arb_plazos, self.arb_pend): arb.delete(*arb.get_children())
        for e in v['plazos']: self.arb_plazos.insert('', 'end', values=fila(e), tags=tag(e))
        for e in v['pendientes']: self.arb_pend.insert('', 'end', values=fila(e), tags=tag(e))
        self.arb_insumos.delete(*self.arb_insumos.get_children())
        self._insumos_idx = {}
        for x in v['insumos']:
            e = x['entrega']
            iid = self.arb_insumos.insert('', 'end', values=[_f(x['plazo']), _f(e['vence']), e['id_glosa'], e['responsable'], e['periodo'],
                                                             ', '.join(x['faltan']), _corta(e['materia'])], tags=('vencida',) if x['plazo'] < hoy else ('proxima',) if (x['plazo'] - hoy).days <= 15 else ())
            self._insumos_idx[iid] = x

    def marcar_insumo_doble(self, _):
        sel = self.arb_insumos.focus()
        x = getattr(self, '_insumos_idx', {}).get(sel)
        if not x: return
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

    def abrir_ingreso(self):
        if not self.datos:
            messagebox.showinfo('Libro no disponible', 'Configure archivo_control_glosas en config.ini y pulse Actualizar.', parent=self); return
        IngresoGlosa(self, self.datos, self.recargar)

    def ir_al_inicio(self):
        self.volver_al_inicio = True; self.destroy()


class IngresoGlosa(tk.Toplevel):
    """Ventana 'Ingreso de cumplimiento de Glosas'.
    Campos comunes: tipo → partida → capítulo → programa → glosa (G#) → materia → entrega → resultado.
    - Institucional: fecha y N° del oficio del servicio, oficio conductor (PDF) y anexos.
    - Ministerial: insumo recibido (servicio, archivo, fecha del correo) y oficio UPROGE (N°, fecha, PDF y anexos).
    - SUBSE: solo la fecha del correo, sin archivos."""
    MODO_INST, MODO_MIN, MODO_SUBSE = 'institucional', 'ministerial', 'subse'

    def __init__(self, padre, datos, al_guardar):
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

    # ------------------------------------------------------------ acciones
    @staticmethod
    def _fecha(texto):
        try:
            return datetime.datetime.strptime(texto.strip(), FMT).date()
        except ValueError:
            raise CG.ErrorControlGlosas('Escriba la fecha como dd-mm-aaaa.')

    def _llamar(self, funcion, **kw):
        """Llama a la función de datos; si el archivo ya existe, pregunta y vuelve a intentar."""
        try:
            return funcion(**kw)
        except CG.ArchivoExiste as ex:
            if not messagebox.askyesno('Archivo existente', str(ex), parent=self): return None
            kw['sobrescribir'] = True
            return funcion(**kw)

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
