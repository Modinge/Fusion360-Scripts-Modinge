"""Exportador ModInge para Autodesk Fusion.

Abre un panel lateral con la identidad de ModInge (manual de identidad v1.0.2):
eliges el proyecto de la lista (D:\\Freelance y datos del panel) o un modelo de tienda,
el script calcula la versión siguiente, mueve los archivos anteriores de esa pieza a
99_Archivo y exporta con los nombres del manual. El diseño recuerda su proyecto.
"""

import adsk.core, adsk.fusion, traceback, os, sys, json, datetime, webbrowser

CARPETA = os.path.dirname(os.path.realpath(__file__))
if CARPETA not in sys.path:
    sys.path.insert(0, CARPETA)
import importlib  # noqa: E402
import nucleo  # noqa: E402
# Fusion deja Python abierto entre ejecuciones: sin esto seguiría usando el nucleo.py viejo
nucleo = importlib.reload(nucleo)

PALETA_ID = 'ModingeExportadorPanel'
GRUPO_ATRIB = 'ModInge'
handlers = []
app = None
ui = None
paleta = None


# ---------------------------------------------------------------- ajustes

def ajustes():
    datos = {
        'freelance': r'D:\Freelance',
        'datos_panel': r'D:\ModInge\panel\datos',
        'cults3d': r'D:\ModInge\modelos-cults3d',
        'qvapay': r'D:\ModInge\modelos-qvapay',
        'autor': 'R. Díaz Savón',
    }
    try:
        with open(os.path.join(CARPETA, 'ajustes.json'), encoding='utf-8') as f:
            datos.update(json.load(f))
    except Exception:
        pass
    return datos


def raiz_tienda(cfg, tienda):
    return cfg['qvapay'] if tienda == 'qvapay' else cfg['cults3d']


# ---------------------------------------------------------------- diseño

def diseno():
    return adsk.fusion.Design.cast(app.activeProduct)


def leer_recordado(d):
    try:
        a = d.attributes.itemByName(GRUPO_ATRIB, 'exportador')
        return json.loads(a.value) if a else None
    except Exception:
        return None


def guardar_recordado(d, valor):
    try:
        d.attributes.add(GRUPO_ATRIB, 'exportador', json.dumps(valor, ensure_ascii=False))
    except Exception:
        pass


# Lista de cuerpos y componentes guardada: recorrer el ensamble en cada tecla era lo lento.
# Se calcula al abrir el panel y otra vez justo antes de exportar.
_cache = {}


def refrescar_cache(d):
    _cache['cuerpos'] = cuerpos_visibles(d) if d else []
    _cache['componentes'] = componentes_visibles(d) if d else []


def cuerpos_guardados(d):
    if 'cuerpos' not in _cache:
        refrescar_cache(d)
    return _cache['cuerpos']


def componentes_guardados(d):
    if 'componentes' not in _cache:
        refrescar_cache(d)
    return _cache['componentes']


def cuerpos_visibles(d):
    """Cuerpos visibles del diseño (raíz y componentes visibles), con nombre limpio y único."""
    res, usados = [], set()
    for comp in d.allComponents:
        es_raiz = comp == d.rootComponent
        if not es_raiz:
            occs = d.rootComponent.allOccurrencesByComponent(comp)
            if occs.count == 0 or not any(o.isVisible for o in occs):
                continue
        for body in comp.bRepBodies:
            if body.isVisible:
                nombre = body.name if es_raiz else '%s-%s' % (comp.name, body.name)
                base = nucleo.limpiar(nombre) or 'Cuerpo'
                unico, n = base, 2
                while unico.lower() in usados:
                    unico, n = '%s-%d' % (base, n), n + 1
                usados.add(unico.lower())
                res.append((unico, body))
    return res


def componentes_visibles(d):
    """Componentes del ensamble (sin la raíz) con alguna aparición visible, una vez cada uno.
    Devuelve (nombre limpio único, componente, primera aparición visible)."""
    res, usados = [], set()
    for comp in d.allComponents:
        if comp == d.rootComponent:
            continue
        occs = [o for o in d.rootComponent.allOccurrencesByComponent(comp) if o.isVisible]
        if not occs:
            continue
        base = nucleo.limpiar(comp.name) or 'Componente'
        unico, n = base, 2
        while unico.lower() in usados:
            unico, n = '%s-%d' % (base, n), n + 1
        usados.add(unico.lower())
        res.append((unico, comp, occs[0]))
    return res


# ---------------------------------------------------------------- acciones del panel

def base_de(cfg, p):
    """Carpeta donde se exporta: la del proyecto o la del modelo de tienda."""
    if p['destino'] == 'cliente':
        return p['carpeta']
    if p.get('carpeta'):
        return p['carpeta']
    return os.path.join(raiz_tienda(cfg, p['destino']), 'ModInge_%s_v01' % p['pieza'])


def accion_iniciar(_):
    cfg = ajustes()
    d = diseno()
    refrescar_cache(d)
    nombre_diseno = d.parentDocument.name if d and d.parentDocument else ''
    return {
        'proyectos': nucleo.listar_proyectos(cfg['freelance'], cfg['datos_panel']),
        'cults3d': nucleo.listar_modelos(cfg['cults3d']),
        'qvapay': nucleo.listar_modelos(cfg['qvapay']),
        'recordado': leer_recordado(d) if d else None,
        'diseno': nombre_diseno,
        'pieza_sugerida': nucleo.limpiar(nombre_diseno.split(' v')[0]) if nombre_diseno else '',
        'cuerpos': [n for n, _ in cuerpos_guardados(d)],
        'componentes': [n for n, _, _ in componentes_guardados(d)],
        'hay_diseno': bool(d),
        'fecha': datetime.date.today().isoformat(),
        'autor': cfg['autor'],
        'raiz_freelance': cfg['freelance'],
        'raiz_cults3d': cfg['cults3d'],
        'raiz_qvapay': cfg['qvapay'],
    }


def preparar(p):
    cfg = ajustes()
    destino = 'cliente' if p['destino'] == 'cliente' else 'tienda'
    pieza = nucleo.limpiar(p.get('pieza'))
    base = base_de(cfg, dict(p, pieza=pieza))
    codigo = p.get('codigo', '')
    if destino == 'cliente' and base and (p.get('carpeta_libre') or not codigo):
        m = nucleo.RE_PROYECTO.match(os.path.basename(os.path.normpath(base)))
        codigo = m.group(1) if m else codigo  # otra carpeta: el código sale de su nombre si lo tiene
    existentes = nucleo.versiones_existentes(destino, base, codigo, pieza) if pieza else []
    manual = str(p.get('version_manual') or '').strip().lower().lstrip('v')
    if manual.isdigit() and int(manual) > 0:
        version = int(manual)
    elif destino == 'tienda':
        version = int(p.get('version_modelo') or 1)
    else:
        siguiente = (max(existentes) + 1) if existentes else 1
        version = siguiente if p.get('modo_version', 'nueva') == 'nueva' else (max(existentes) if existentes else 1)
    cuerpos, componentes = [], []
    d = diseno()
    if p.get('por_cuerpos') and d:
        cuerpos = [n for n, _ in cuerpos_guardados(d)]
    if p.get('por_componentes') and d:
        componentes = [n for n, _, _ in componentes_guardados(d)]
    fecha = datetime.date.today().isoformat() if p.get('con_fecha') else ''
    plan = nucleo.planificar(destino, base, codigo, pieza, version, p.get('formatos', []),
                             completa=p.get('completa', True), cuerpos=cuerpos, componentes=componentes,
                             fecha=fecha)
    plan['codigo'] = codigo
    return cfg, destino, pieza, base, version, existentes, plan


def accion_plan(p):
    _, destino, pieza, base, version, existentes, plan = preparar(p)
    return {'pieza': pieza, 'base': base, 'version': nucleo.texto_version(version),
            'codigo': plan.get('codigo', ''),
            'existentes': [nucleo.texto_version(v) for v in existentes],
            'archivos': [a['relativa'] for a in plan['archivos']],
            'archivar': [a['relativa'] for a in plan['archivar']],
            'carpeta_archivo': nucleo.carpeta_archivo(destino)}


def enviar(accion, datos):
    try:
        paleta.sendInfoToHTML(accion, json.dumps(datos, ensure_ascii=False))
        adsk.doEvents()
    except Exception:
        pass


def accion_exportar(p):
    d = diseno()
    if not d:
        return {'ok': 0, 'errores': ['No hay ningún diseño abierto.']}
    refrescar_cache(d)          # por si cambiaste algo en el diseño con el panel abierto
    cfg, destino, pieza, base, version, _, plan = preparar(p)
    if not pieza:
        return {'ok': 0, 'errores': ['Falta el nombre de la pieza.']}
    if not plan['archivos']:
        return {'ok': 0, 'errores': ['No hay nada que exportar: elige al menos un formato.']}

    # 1. Archivar lo anterior de esta pieza (nunca se sobrescribe ni se borra nada)
    movidos, errores = nucleo.archivar(plan['archivar'])

    # 2. Exportar
    em = d.exportManager
    root = d.rootComponent
    por_nombre = dict(cuerpos_guardados(d))
    por_comp = {n: (c, o) for n, c, o in componentes_guardados(d)}
    hechos = []
    total = len(plan['archivos'])
    for i, a in enumerate(plan['archivos'], 1):
        enviar('progreso', {'hecho': i - 1, 'total': total, 'archivo': a['nombre']})
        ruta = a['ruta']
        if os.path.exists(ruta):
            errores.append('%s: ya existe y no se pudo archivar; no se ha tocado.' % a['nombre'])
            continue
        try:
            os.makedirs(os.path.dirname(ruta), exist_ok=True)
            ext = a['ext']
            if a.get('tipo') == 'componente':
                comp, occ = por_comp[a['cuerpo']]
                malla, cad = occ, comp          # STL/3MF piden la aparición; STEP/IGES/F3D el componente
            elif a.get('tipo') == 'cuerpo':
                malla, cad = por_nombre[a['cuerpo']], root
            else:
                malla, cad = root, root
            if ext == 'stl':
                opts = em.createSTLExportOptions(malla, ruta)
            elif ext == '3mf':
                opts = em.createC3MFExportOptions(malla, ruta)
            elif ext == 'step':
                opts = em.createSTEPExportOptions(ruta, cad)
            elif ext == 'iges':
                opts = em.createIGESExportOptions(ruta, cad)
            else:
                opts = em.createFusionArchiveExportOptions(ruta, cad)
            em.execute(opts)
            hechos.append(a['relativa'])
        except Exception as e:
            errores.append('%s: %s' % (a['nombre'], e))
        adsk.doEvents()
    enviar('progreso', {'hecho': total, 'total': total, 'archivo': ''})

    # 3. El diseño recuerda su proyecto para la próxima vez
    recordar = {k: p.get(k) for k in ('destino', 'codigo', 'carpeta', 'formatos', 'completa', 'por_cuerpos', 'por_componentes', 'con_fecha')}
    recordar['pieza'] = pieza
    guardar_recordado(d, recordar)

    return {'ok': len(hechos), 'archivos': hechos, 'archivados': len(movidos),
            'carpeta_archivo': nucleo.carpeta_archivo(destino),
            'errores': errores, 'base': base, 'version': nucleo.texto_version(version)}


def accion_elegir_carpeta(p):
    dlg = ui.createFolderDialog()
    dlg.title = 'Elige la carpeta donde exportar'
    inicial = p.get('inicial') or ''
    if inicial and os.path.isdir(inicial):
        dlg.initialDirectory = inicial
    if dlg.showDialog() == adsk.core.DialogResults.DialogOK:
        return {'carpeta': dlg.folder}
    return {'carpeta': ''}


def accion_abrir(p):
    ruta = p.get('ruta')
    if ruta and os.path.isdir(ruta):
        os.startfile(ruta)
    return {}


def accion_contacto(_):
    webbrowser.open('https://lnk.bio/ModInge')
    return {}


ACCIONES = {
    'iniciar': accion_iniciar,
    'plan': accion_plan,
    'exportar': accion_exportar,
    'abrir': accion_abrir,
    'elegir_carpeta': accion_elegir_carpeta,
    'contacto': accion_contacto,
}


# ---------------------------------------------------------------- eventos

class RecibirHTML(adsk.core.HTMLEventHandler):
    def __init__(self):
        super().__init__()

    def notify(self, args):
        try:
            html_args = adsk.core.HTMLEventArgs.cast(args)
            accion = ACCIONES.get(html_args.action)
            if not accion:
                return
            datos = json.loads(html_args.data) if html_args.data else {}
            respuesta = accion(datos)
            respuesta['_id'] = datos.get('_id')
            html_args.returnData = json.dumps(respuesta, ensure_ascii=False)
            # Copia por si la respuesta directa no llega al panel (el panel usa la primera que llegue)
            enviar('respuesta', respuesta)
        except Exception:
            try:
                args.returnData = json.dumps({'errores': [traceback.format_exc()]})
            except Exception:
                pass
            if ui:
                ui.messageBox('Error en el Exportador ModInge:\n{}'.format(traceback.format_exc()))


class CerrarPaleta(adsk.core.UserInterfaceGeneralEventHandler):
    def __init__(self):
        super().__init__()

    def notify(self, args):
        try:
            adsk.terminate()
        except Exception:
            pass


def run(context):
    global app, ui, paleta
    try:
        app = adsk.core.Application.get()
        ui = app.userInterface
        anterior = ui.palettes.itemById(PALETA_ID)
        if anterior:
            anterior.deleteMe()
        # Fusion necesita la ruta con «/»: con «\\» de Windows sale ERR_INVALID_URL
        html = os.path.join(CARPETA, 'recursos', 'panel.html').replace('\\', '/')
        paleta = ui.palettes.add(PALETA_ID, 'Exportador ModInge', html, True, True, True, 440, 860)
        paleta.dockingState = adsk.core.PaletteDockingStates.PaletteDockStateRight

        al_recibir = RecibirHTML()
        paleta.incomingFromHTML.add(al_recibir)
        handlers.append(al_recibir)

        al_cerrar = CerrarPaleta()
        paleta.closed.add(al_cerrar)
        handlers.append(al_cerrar)

        adsk.autoTerminate(False)
    except Exception:
        if ui:
            ui.messageBox('Error:\n{}'.format(traceback.format_exc()))


def stop(context):
    try:
        p = ui.palettes.itemById(PALETA_ID) if ui else None
        if p:
            p.deleteMe()
        handlers.clear()
    except Exception:
        pass
