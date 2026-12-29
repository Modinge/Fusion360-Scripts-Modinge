"""Lógica del Exportador ModInge que no depende de Fusion 360.

Nombres según el manual de identidad (lámina 10):
  Proyecto de cliente:  MOD-AAAA-NNN_Pieza_vNN.ext   (cuerpos: MOD-AAAA-NNN_Pieza-Cuerpo_vNN.ext)
  Modelo de tienda:     ModInge_Pieza_vNN.ext        (cuerpos: ModInge_Pieza_vNN_Cuerpo.ext)
Componentes y cuerpos se añaden a la pieza: Pieza-Componente, Pieza-Componente-Cuerpo.
Con la casilla de fecha, la fecha va justo después de la versión: Pieza_v04_2026-12-29.ext.
Si se elige una carpeta que no es de un proyecto MOD-, el nombre va sin código: Pieza_vNN.ext.
Carpetas (lámina 10.3): STEP, IGES y F3D en 01_CAD\\<EXT>; STL y 3MF en 02_Fabricacion\\<EXT>.
Nunca se sobrescribe ni se borra: lo que ya existe de esa pieza se mueve antes a
99_Archivo (proyectos) o a versiones-anteriores (modelos de tienda).
"""

import json
import os
import re
import shutil
import unicodedata

FORMATOS = ['step', 'iges', 'f3d', 'stl', '3mf']
FORMATOS_CAD = ('step', 'iges', 'f3d')          # pieza completa y componentes (no cuerpos sueltos)
FORMATOS_MALLA = ('stl', '3mf')                  # pieza completa, componentes y cuerpos

RE_PROYECTO = re.compile(r'^(MOD-\d{4}-\d{3})_(.+?)_(.+)$')
RE_MODELO = re.compile(r'^ModInge_(.+)_v(\d{2,})$')


# ---------------------------------------------------------------- nombres

def limpiar(texto):
    """'Sillín de bici 2' -> 'Sillin-De-Bici-2' (sin tildes, ñ, espacios ni símbolos)."""
    texto = unicodedata.normalize('NFKD', str(texto or ''))
    texto = ''.join(c for c in texto if not unicodedata.combining(c))
    partes = re.split(r'[^A-Za-z0-9]+', texto)
    partes = [p[:1].upper() + p[1:] for p in partes if p]
    return '-'.join(partes)


def texto_version(n):
    return 'v%02d' % int(n)


def nombre_archivo(destino, codigo, pieza, version, ext, cuerpo=None, fecha=''):
    v = texto_version(version) + (('_' + fecha) if fecha else '')
    if destino == 'cliente':
        base = '%s%s%s_%s' % ((codigo + '_') if codigo else '', pieza, ('-' + cuerpo) if cuerpo else '', v)
    else:
        base = 'ModInge_%s_%s%s' % (pieza, v, ('_' + cuerpo) if cuerpo else '')
    return '%s.%s' % (base, ext.lower())


def subcarpeta(destino, ext):
    """Carpeta relativa dentro del proyecto (o del modelo) para cada formato."""
    if destino != 'cliente':
        return ''
    ext = ext.lower()
    if ext in FORMATOS_CAD:
        return os.path.join('01_CAD', ext.upper())
    return os.path.join('02_Fabricacion', ext.upper())


def carpeta_archivo(destino):
    return '99_Archivo' if destino == 'cliente' else 'versiones-anteriores'


def patron_pieza(destino, codigo, pieza, ext):
    """Archivos que son de esta pieza (cualquier versión y cuerpo) con esa extensión."""
    e = re.escape(ext.lower())
    if destino == 'cliente':
        prefijo = (re.escape(codigo) + '_') if codigo else ''
        return re.compile(r'^%s%s(-[^_]+)?_v(\d{2,})(_\d{4}-\d{2}-\d{2})?\.%s$' % (prefijo, re.escape(pieza), e), re.I)
    return re.compile(r'^ModInge_%s_v(\d{2,})(_[^.]+)?\.%s$' % (re.escape(pieza), e), re.I)


# ---------------------------------------------------------------- listas

def _leer_json(ruta):
    try:
        with open(ruta, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return None


def listar_proyectos(raiz_freelance, carpeta_datos_panel=None):
    """Proyectos MOD-AAAA-NNN de D:\\Freelance, con el cliente del panel si lo hay."""
    nombres_cliente = {}
    if carpeta_datos_panel:
        proy = (_leer_json(os.path.join(carpeta_datos_panel, 'proyectos.json')) or {}).get('proyectos', {})
        clis = (_leer_json(os.path.join(carpeta_datos_panel, 'clientes.json')) or {}).get('clientes', [])
        if not isinstance(clis, list):
            clis = []
        por_id = {c.get('id'): c.get('nombre') or c.get('empresa') for c in clis if isinstance(c, dict)}
        if isinstance(proy, list):  # por si algún día la lista viene como array
            proy = {d.get('codigo'): d for d in proy if isinstance(d, dict)}
        if not isinstance(proy, dict):
            proy = {}
        for codigo, datos in proy.items():
            if isinstance(datos, dict):
                if datos.get('propio'):
                    nombres_cliente[codigo] = 'ModInge'
                elif datos.get('cliente_id') in por_id:
                    nombres_cliente[codigo] = por_id[datos['cliente_id']]
    lista = []
    try:
        entradas = os.listdir(raiz_freelance)
    except OSError:
        entradas = []
    for nombre in entradas:
        m = RE_PROYECTO.match(nombre)
        if not m or not os.path.isdir(os.path.join(raiz_freelance, nombre)):
            continue
        codigo, cliente, proyecto = m.groups()
        lista.append({
            'codigo': codigo,
            'cliente': nombres_cliente.get(codigo) or cliente.replace('-', ' '),
            'proyecto': proyecto,
            'carpeta': os.path.join(raiz_freelance, nombre),
        })
    lista.sort(key=lambda p: p['codigo'], reverse=True)
    return lista


def listar_modelos(raiz_tienda):
    """Carpetas ModInge_Pieza_vNN de una tienda (Cults3D, QvaPay)."""
    lista = []
    try:
        entradas = os.listdir(raiz_tienda)
    except OSError:
        entradas = []
    for nombre in entradas:
        m = RE_MODELO.match(nombre)
        if m and os.path.isdir(os.path.join(raiz_tienda, nombre)):
            lista.append({'pieza': m.group(1), 'version': int(m.group(2)),
                          'carpeta': os.path.join(raiz_tienda, nombre)})
    lista.sort(key=lambda x: x['pieza'].lower())
    return lista


# ---------------------------------------------------------------- versiones

def versiones_existentes(destino, base, codigo, pieza):
    """Versiones de esta pieza que ya hay en las carpetas de destino."""
    encontradas = set()
    for ext in FORMATOS:
        carpeta = os.path.join(base, subcarpeta(destino, ext))
        patron = patron_pieza(destino, codigo, pieza, ext)
        try:
            nombres = os.listdir(carpeta)
        except OSError:
            continue
        for n in nombres:
            m = patron.match(n)
            if m:
                encontradas.add(int(m.group(2) if destino == 'cliente' else m.group(1)))
    return sorted(encontradas)


def siguiente_version(destino, base, codigo, pieza):
    v = versiones_existentes(destino, base, codigo, pieza)
    return (max(v) + 1) if v else 1


# ---------------------------------------------------------------- plan

def planificar(destino, base, codigo, pieza, version, formatos, completa=True, cuerpos=None, componentes=None,
               fecha=''):
    """Qué se va a escribir y qué se va a archivar antes.

    destino: 'cliente' o 'tienda'.  base: carpeta del proyecto o del modelo.
    componentes: nombres ya limpios de los componentes (todos los formatos).
    cuerpos: nombres ya limpios de los cuerpos (solo STL/3MF).
    """
    cuerpos = cuerpos or []
    componentes = componentes or []
    archivos, usados = [], set()
    for ext in [f for f in FORMATOS if f in formatos]:
        sub = subcarpeta(destino, ext)
        piezas = []
        if completa:
            piezas.append((None, 'completa'))
        piezas.extend((c, 'componente') for c in componentes)
        if ext in FORMATOS_MALLA:
            piezas.extend((c, 'cuerpo') for c in cuerpos)
        for cuerpo, tipo in piezas:
            nombre = nombre_archivo(destino, codigo, pieza, version, ext, cuerpo, fecha)
            n = 2
            while nombre.lower() in usados:      # dos cuerpos con el mismo nombre
                nombre = nombre_archivo(destino, codigo, pieza, version, ext, '%s-%d' % (cuerpo or 'Pieza', n), fecha)
                n += 1
            usados.add(nombre.lower())
            archivos.append({'ext': ext, 'cuerpo': cuerpo, 'tipo': tipo, 'nombre': nombre,
                             'relativa': os.path.join(sub, nombre),
                             'ruta': os.path.join(base, sub, nombre)})
    archivar = []
    for ext in [f for f in FORMATOS if f in formatos]:
        sub = subcarpeta(destino, ext)
        carpeta = os.path.join(base, sub)
        patron = patron_pieza(destino, codigo, pieza, ext)
        try:
            nombres = sorted(os.listdir(carpeta))
        except OSError:
            continue
        for n in nombres:
            if patron.match(n) and os.path.isfile(os.path.join(carpeta, n)):
                archivar.append({'origen': os.path.join(carpeta, n),
                                 'relativa': os.path.join(sub, n),
                                 'destino': os.path.join(base, carpeta_archivo(destino), sub, n)})
    return {'archivos': archivos, 'archivar': archivar}


def destino_libre(ruta):
    """Si ya hay un archivo con ese nombre en el archivo, añade _copia-02, _copia-03…"""
    if not os.path.exists(ruta):
        return ruta
    raiz, ext = os.path.splitext(ruta)
    n = 2
    while os.path.exists('%s_copia-%02d%s' % (raiz, n, ext)):
        n += 1
    return '%s_copia-%02d%s' % (raiz, n, ext)


def archivar(lista):
    """Mueve los archivos anteriores a su carpeta de archivo. Devuelve (movidos, errores)."""
    movidos, errores = [], []
    for item in lista:
        try:
            destino = destino_libre(item['destino'])
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            shutil.move(item['origen'], destino)
            movidos.append({'origen': item['origen'], 'destino': destino})
        except Exception as e:
            errores.append('%s: %s' % (os.path.basename(item['origen']), e))
    return movidos, errores
