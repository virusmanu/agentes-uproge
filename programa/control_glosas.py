"""Control y Seguimiento Glosas – Partida 13 (ventana).
Se abre desde la ventana de bienvenida (inicio.py), igual que el agente de Ejecución Power BI.
La lógica (lectura y registro en el libro) está en control_glosas_datos.py."""
import os, sys, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, font as tkfont
import control_glosas_datos as CG

AZUL = '#006fb3'; AZUL_OSC = '#0a132d'; AZUL_CLARO = '#a8b7c7'; ROJO = '#fe6565'; AMARILLO = '#f2c728'
GRIS_FONDO = '#f8f9fa'; GRIS_BORDE = '#dee2e6'; GRIS_TEXTO = '#4a4a4a'; GRIS_SUAVE = '#6c757d'; BLANCO = '#ffffff'
RAIZ_AGENTE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RECURSOS = os.path.join(RAIZ_AGENTE, 'recursos')
VERSION_GLOSAS = '2.5b'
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
        self.geometry('1120x730'); self.minsize(1040, 690); self.configure(bg=GRIS_FONDO)
        self.volver_al_inicio = False
        self.datos = None; self.vista = None
        self._fuentes(); self._estilos(); self._icono()
        self._cabecera(); self._cuerpo(); self._pie()
        self.after(100, self.recargar)

    # ------------------------------------------------------------ apariencia
    def _fuentes(self):
        fam = set(tkfont.families())
        base = next((f for f in ('Roboto', 'Segoe UI', 'Arial', 'Helvetica') if f in fam), 'TkDefaultFont')
        tit = next((f for f in ('Roboto Slab', base) if f in fam), base)
        self.f = {'normal': (base, 10), 'chica': (base, 9), 'neg': (base, 10, 'bold'), 'titulo': (tit, 17, 'bold'),
                  'sub': (base, 10), 'boton': (base, 11, 'bold'), 'num': (base, 16, 'bold'), 'numlbl': (base, 9)}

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
        s.configure('Treeview', rowheight=26, font=self.f['normal'], background=BLANCO, fieldbackground=BLANCO, bordercolor=GRIS_BORDE)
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
        for c, w in zip(cols, anchos):
            arb.heading(c, text=c); arb.column(c, width=w, anchor='w', stretch=c in ('Materia', 'Insumos pendientes'))
        arb.pack(side='left', fill='both', expand=True); sb.pack(side='right', fill='y')
        arb.tag_configure('vencida', background='#f8d7da'); arb.tag_configure('proxima', background='#fff3cd')
        return arb

    def _pie(self):
        pie = tk.Frame(self, bg=GRIS_FONDO, padx=24, pady=8); pie.pack(fill='x', side='bottom')
        self.lbl_pie = tk.Label(pie, text='', font=self.f['chica'], bg=GRIS_FONDO, fg=GRIS_SUAVE)
        self.lbl_pie.pack(side='left')
        ttk.Button(pie, text='Actualizar', style='Secundario.TButton', command=self.recargar).pack(side='right')
        ttk.Button(pie, text='Configurar libro…', style='Secundario.TButton', command=self.configurar_libro).pack(side='right', padx=(0, 8))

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
        except Exception as e:
            messagebox.showerror('Libro no válido', str(e) if isinstance(e, CG.ErrorControlGlosas) else f'{type(e).__name__}: {e}', parent=self)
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
                CG.marcar_insumo(self.datos, x['entrega']['id'], cb.get())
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
    """Ventana 'Ingreso de cumplimiento de Glosas'. Orden: tipo → partida → capítulo → programa → glosa de
    información → entrega → resultado → fecha y N° de oficios. Para SUBSE (llega por correo) solo se pide la fecha."""
    def __init__(self, padre, datos, al_guardar):
        super().__init__(padre)
        self.title('Ingreso de cumplimiento de Glosas'); self.configure(bg=BLANCO)
        self.resizable(False, False); self.transient(padre)
        self.datos = datos; self.al_guardar = al_guardar
        self.capitulos_map = {}; self.programas_list = []; self.glosas_map = {}; self.entregas_map = {}
        self.entrega_sel = None
        p = tk.Frame(self, bg=BLANCO, padx=26, pady=18); p.pack(fill='both', expand=True)
        tk.Label(p, text='Ingreso de cumplimiento de Glosas', font=('Arial', 14, 'bold'), bg=BLANCO, fg=AZUL_OSC).grid(row=0, column=0, columnspan=2, sticky='w', pady=(0, 12))
        self.c = {}
        def campo(fila, etiqueta, clave, tipo='combo', ancho=54):
            tk.Label(p, text=etiqueta, bg=BLANCO, fg=GRIS_TEXTO).grid(row=fila, column=0, sticky='w', padx=(0, 14), pady=4)
            if tipo == 'combo':
                w = ttk.Combobox(p, state='readonly', width=ancho)
            else:
                w = ttk.Entry(p, width=ancho)
            w.grid(row=fila, column=1, sticky='w', pady=4)
            self.c[clave] = w
            return w
        campo(1, '1. Tipo de glosa', 'tipo'); self.c['tipo']['values'] = CG.TIPOS
        campo(2, '2. Partida', 'partida'); self.c['partida']['values'] = ['13 Ministerio de Agricultura']; self.c['partida'].current(0)
        campo(3, '3. Capítulo', 'capitulo')
        campo(4, '4. Programa', 'programa')
        campo(5, '5. Glosa de información', 'glosa', ancho=80)
        self.lbl_info = tk.Label(p, text='', bg=BLANCO, fg=GRIS_SUAVE, wraplength=640, justify='left', font=self.padre_fuente())
        self.lbl_info.grid(row=6, column=1, sticky='w', pady=(0, 4))
        campo(7, '6. Entrega', 'entrega', ancho=80)
        campo(8, '7. Resultado', 'resultado'); self.c['resultado']['values'] = ['Cumplido sin observación', 'Cumplido con observación']
        self.lbl_fecha = tk.Label(p, text='8. Fecha del oficio', bg=BLANCO, fg=GRIS_TEXTO)
        self.lbl_fecha.grid(row=9, column=0, sticky='w', padx=(0, 14), pady=4)
        self.c['fecha'] = ttk.Entry(p, width=18); self.c['fecha'].grid(row=9, column=1, sticky='w', pady=4)
        tk.Label(p, text='dd-mm-aaaa', bg=BLANCO, fg=GRIS_SUAVE).grid(row=9, column=1, sticky='w', padx=(130, 0))
        self.lbl_of = tk.Label(p, text='9. N° oficio del servicio', bg=BLANCO, fg=GRIS_TEXTO); self.lbl_of.grid(row=10, column=0, sticky='w', padx=(0, 14), pady=4)
        self.c['oficio_serv'] = ttk.Entry(p, width=40); self.c['oficio_serv'].grid(row=10, column=1, sticky='w', pady=4)
        self.lbl_upr = tk.Label(p, text='10. N° oficio UPROGE', bg=BLANCO, fg=GRIS_TEXTO); self.lbl_upr.grid(row=11, column=0, sticky='w', padx=(0, 14), pady=4)
        self.c['oficio_upr'] = ttk.Entry(p, width=40); self.c['oficio_upr'].grid(row=11, column=1, sticky='w', pady=4)
        self.lbl_nota = tk.Label(p, text='', bg=BLANCO, fg=GRIS_SUAVE, font=self.padre_fuente())
        self.lbl_nota.grid(row=12, column=1, sticky='w')
        botones = tk.Frame(p, bg=BLANCO); botones.grid(row=13, column=0, columnspan=2, sticky='e', pady=(16, 0))
        ttk.Button(botones, text='Cerrar', style='Secundario.TButton', command=self.destroy).pack(side='right', padx=(8, 0))
        ttk.Button(botones, text='Guardar cumplimiento', style='Primario.TButton', command=self.guardar).pack(side='right')
        self.c['tipo'].bind('<<ComboboxSelected>>', lambda e: self.cambia_tipo())
        self.c['capitulo'].bind('<<ComboboxSelected>>', lambda e: self.cambia_capitulo())
        self.c['programa'].bind('<<ComboboxSelected>>', lambda e: self.cambia_programa())
        self.c['glosa'].bind('<<ComboboxSelected>>', lambda e: self.cambia_glosa())
        self.c['entrega'].bind('<<ComboboxSelected>>', lambda e: self.cambia_entrega())
        self.c['tipo'].set(CG.TIPOS[0]); self.cambia_tipo()
        self.wait_visibility(); self.grab_set()

    def padre_fuente(self):
        return ('Arial', 9)

    def cambia_tipo(self):
        self.capitulos_map = {}
        for cap, servicio in CG.capitulos(self.datos, self.c['tipo'].get()):
            etiqueta = 'Partida (glosas generales)' if cap == 'Partida' else f'{cap} · {servicio}'
            self.capitulos_map[etiqueta] = cap
        self.c['capitulo']['values'] = list(self.capitulos_map.keys()); self.c['capitulo'].set('')
        self.c['programa'].set(''); self.c['programa']['values'] = []
        self.c['glosa'].set(''); self.c['glosa']['values'] = []
        self.c['entrega'].set(''); self.c['entrega']['values'] = []
        self.lbl_info.configure(text=''); self.lbl_nota.configure(text='')

    def cambia_capitulo(self):
        cap = self.capitulos_map.get(self.c['capitulo'].get())
        self.programas_list = CG.programas(self.datos, self.c['tipo'].get(), cap) if cap else []
        self.c['programa']['values'] = self.programas_list; self.c['programa'].set('')
        self.c['glosa'].set(''); self.c['glosa']['values'] = []

    def cambia_programa(self):
        cap = self.capitulos_map.get(self.c['capitulo'].get())
        prog = self.c['programa'].get()
        gl = CG.glosas_informacion(self.datos, self.c['tipo'].get(), cap, prog)
        self.glosas_map = {f'{g["numero"]} · {_corta(g["texto"], 110)}': g["id_glosa"] for g in gl}
        self.c['glosa']['values'] = list(self.glosas_map.keys()); self.c['glosa'].set('')
        self.c['entrega'].set(''); self.c['entrega']['values'] = []

    def cambia_glosa(self):
        idg = self.glosas_map.get(self.c['glosa'].get())
        if not idg: return
        g = next(x for x in self.datos['catalogo'] if x['id_glosa'] == idg)
        self.lbl_info.configure(text=g['texto'][:600] + ('…' if len(g['texto']) > 600 else ''))
        es = CG.entregas_de(self.datos, idg)
        self.entregas_map = {f'{e["periodo"]} · vence {_f_(e["vence"])} · {e["estado"]}': e["id"] for e in es}
        self.c['entrega']['values'] = list(self.entregas_map.keys())
        abiertas = [k for k, i in self.entregas_map.items() if not next(e for e in es if e['id'] == i)['estado'].startswith('Cumplido')]
        self.c['entrega'].set(abiertas[0] if abiertas else '')
        self.cambia_entrega()

    def cambia_entrega(self):
        id_ = self.entregas_map.get(self.c['entrega'].get())
        self.entrega_sel = next((e for e in self.datos['entregas'] if e['id'] == id_), None)
        es_subse = bool(self.entrega_sel) and self.entrega_sel['responsable'] == 'SUBSE'
        if es_subse:
            self.lbl_fecha.configure(text='8. Fecha del correo')
            for w in (self.lbl_of, self.c['oficio_serv'], self.lbl_upr, self.c['oficio_upr']): w.grid_remove()
            self.lbl_nota.configure(text='SUBSE responde por correo: se registra solo la fecha.')
        else:
            self.lbl_fecha.configure(text='8. Fecha del oficio')
            self.lbl_of.grid(); self.c['oficio_serv'].grid(); self.lbl_upr.grid(); self.c['oficio_upr'].grid()
            self.lbl_nota.configure(text='')

    def guardar(self):
        if not self.entrega_sel:
            messagebox.showwarning('Falta la entrega', 'Seleccione la glosa y la entrega.', parent=self); return
        try:
            fecha = datetime.datetime.strptime(self.c['fecha'].get().strip(), FMT).date()
        except ValueError:
            messagebox.showwarning('Fecha no válida', 'Escriba la fecha como dd-mm-aaaa.', parent=self); return
        resultado = self.c['resultado'].get() or 'Cumplido sin observación'
        try:
            r = CG.registrar(self.datos, self.entrega_sel['id'], resultado, fecha,
                             self.c['oficio_serv'].get().strip(), self.c['oficio_upr'].get().strip())
        except CG.ErrorControlGlosas as e:
            messagebox.showerror('No se pudo guardar', str(e), parent=self); return
        messagebox.showinfo('Cumplimiento registrado', f'Estado: {r["estado"]}.\n\nCopia de respaldo: {os.path.basename(r["respaldo"])}', parent=self)
        self.c['fecha'].delete(0, 'end'); self.c['oficio_serv'].delete(0, 'end'); self.c['oficio_upr'].delete(0, 'end')
        self.destroy()
        self.al_guardar()


def _f_(d):
    return d.strftime(FMT) if d else 'sin fecha'
