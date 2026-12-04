# -*- coding: utf-8 -*-
"""
Dashboard RIFLE · Inventario vs Tránsito vs Venta 2026
------------------------------------------------------
Lee el Excel de revisión de tiendas y los archivos auxiliares (devoluciones,
maestro de tiendas, fits) y genera un index.html autocontenido para GitHub Pages.

Uso (Visual Studio Code / terminal):
    pip install openpyxl pillow
    python generar_dashboard.py
    python generar_dashboard.py --out "C:\\otra\\carpeta"     # otra carpeta de salida
    python generar_dashboard.py --excel "D:\\copia.xlsx"       # otra ruta del Excel

Reglas de negocio aplicadas:
  * Inventario y tránsito: hoja Data A:N, referencia homologada (col N). Negativos -> 0.
  * Venta 2026: hoja Data P:W, referencia homologada (col Q). Unidades netas.
  * Días en tienda: hoja Data Y:AD, homologado vía hoja Homologaciones (N -> O).
  * Solo tiendas activas (Maestro_de_Tiendas.xlsx).
  * Referencias de devolución (Consolidado_Devo.xlsx, marca "X"): su inventario y tránsito
    se excluyen en todas las tiendas excepto los Únicos (POS en UNICOS). La venta se
    conserva (ver EXCLUIR_VENTA_DEVO).
  * Categoría / género / tipo: hoja Maestro R:X, cruzando los 2 primeros dígitos de la ref.
  * Colección: dígitos 3 y 4 de la ref. Icónico = colección que empieza por 0 o = 92.
  * Dscto: hoja TDxREF (col Dscto). Respaldo: regla del Excel (5.º dígito = 1 -> 50 %).
  * FIT: Consolidado fits por referencia.xlsx, hoja LISTA (Ref 7 dígitos -> Fit).
  * Imagen: https://imagenesonline.gco.com.co/pub/Rifle/36_<REF7>_<PANTONE>_0.jpg,
    pantone desde hoja 4000 (EAN col I -> col M).
"""
import argparse
import datetime as dt
import json
import os
import shutil
import sys
import tempfile
import io
import ssl
import time
import urllib.request
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor

import openpyxl

# ============================================================================
# CONFIGURACIÓN
# ============================================================================
RUTA_EXCEL = r"Z:\Producto\ARCHIVOS COMPARTIDOS\05. Tiendas\Revisiones\Inv_Vs_Transtio_Vs_Vta_Act.xlsx"
RUTA_DEVO = r"Z:\Planeacion\Tiendas\Distribucion Producto\DEVOLUCIONES\Consolidado_Devo.xlsx"
RUTA_TIENDAS = r"Z:\Producto\ARCHIVOS COMPARTIDOS\05. Tiendas\Proyecto Claude\Nivelación\Input\Maestro_de_Tiendas.xlsx"
RUTA_FITS = r"Z:\Planeacion\Outlets\Informes\Consolidado fits por referencia.xlsx"

# Si en el PC no existe la unidad Z:, se usa la ruta de red equivalente (Z: = \\Serfsrifle\RIFLE\Comercial)
RAIZ_RED_Z = r"\\Serfsrifle\RIFLE\Comercial"
# Carpeta del repositorio clonado con GitHub Desktop. El script escribe aquí index.html e img/
# directamente; después solo hay que hacer Commit y Push en GitHub Desktop.
# Se usa la PRIMERA de esta lista que exista en el PC donde se corre (sirve para varios PCs).
# {HOME} = carpeta del usuario de Windows, p. ej. C:\Users\juansh
CARPETAS_SALIDA = [
    r"C:\Users\juansh\OneDrive - GCO\Escritorio\INV\Inventarios_Transitos_Ventas",
    r"{HOME}\Documents\GitHub\Inventarios_Transitos_Ventas",           # ruta por defecto de GitHub Desktop
    r"{HOME}\OneDrive - GCO\Documentos\GitHub\Inventarios_Transitos_Ventas",
    r"{HOME}\OneDrive - GCO\Documents\GitHub\Inventarios_Transitos_Ventas",
    r"{HOME}\OneDrive - GCO\Escritorio\INV\Inventarios_Transitos_Ventas",
    r"{HOME}\Desktop\INV\Inventarios_Transitos_Ventas",                 # PC de Valentina
    r"{HOME}\Escritorio\INV\Inventarios_Transitos_Ventas",
    r"{HOME}\OneDrive - GCO\Desktop\INV\Inventarios_Transitos_Ventas",
    r"C:\Repos\Inventarios_Transitos_Ventas",
]


def _carpeta_salida():
    home = os.path.expanduser("~")
    for c in CARPETAS_SALIDA:
        c = c.replace("{HOME}", home)
        if os.path.isdir(c):
            return c
    return CARPETAS_SALIDA[0].replace("{HOME}", home)


CARPETA_SALIDA = _carpeta_salida()

# Opcional: leer el descuento directo del archivo de descuentos vigente (misma lógica
# que la fórmula de TDxREF: XLOOKUP(RefColor, col O, col CG)). Dejar en None para
# usar solo la hoja TDxREF.
RUTA_DCTO = None  # p.ej. r"Z:\Producto\ARCHIVOS COMPARTIDOS\05. Tiendas\1. Descuentos\...\Descuentos BLACK DAYS 18.11.26.xlsx"
DCTO_HOJA = "DCTO ACT NOV"
DCTO_COL_REF = "O"
DCTO_COL_VAL = "CG"

# Únicos: se les muestra inventario aunque la referencia sea devolución.
UNICOS = {"2884", "2812", "2811", "2774", "2708", "2652", "2646", "2135"}

# False (recomendado): en tiendas no-Único se excluyen inventario y tránsito de las refs de
# devolución, pero su venta 2026 se conserva (es venta real de la tienda).
# True: la ref de devolución se excluye completa en tiendas no-Único (también la venta).
EXCLUIR_VENTA_DEVO = False

# True: días promedio calculado solo con tiendas activas. False: con todas las tiendas de la hoja.
DIAS_SOLO_ACTIVAS = True

# Miniaturas: las fotos del servidor pesan hasta 1,5 MB (1613x2000). Cargarlas como
# miniaturas tumba el navegador del celular. El script descarga cada foto UNA vez,
# la reduce a ~5 KB y la guarda en <salida>/img. Hay que subir la carpeta img al repo.
GENERAR_MINIATURAS = True
CARPETA_MINIATURAS = "img"
MINIATURA_ANCHO = 120          # px
DESCARGAS_SIMULTANEAS = 8
VERIFICAR_SSL = True           # poner False solo si el proxy corporativo rompe el certificado
PROXY = None                   # p.ej. "http://proxy.empresa.com:8080" si la red exige proxy

# Tallas válidas en prendas INFERIORES (tipo "Inferior" en Maestro R:X). Cualquier otra talla
# (28/34, 32/LARGO, 8/CORTO, S, M...) se omite: no suma inventario, tránsito ni venta.
# Para no filtrar, deja la lista vacía.
TALLAS_INFERIORES = {
    "Masculino": ["28", "30", "32", "34", "36", "38", "40"],
    "Femenino": ["4", "6", "8", "10", "12", "14", "16"],
}

COLECCIONES_ICONICAS_EXTRA = {"92"}  # además de las que empiezan por "0"
URL_IMAGEN = "https://imagenesonline.gco.com.co/pub/Rifle/36_{ref}_{pantone}_0.jpg"

# Posiciones de columnas en hoja Data (0 = columna A)
INV = dict(pos=4, tienda=5, ref_orig=6, ean=7, talla=8, desc=9, inv=10, tra=11, ref=13)
VTA = dict(ref=16, pos=17, tienda=18, ref_orig=19, ean=20, talla=21, vta=22)
DIA = dict(pos=24, tienda=25, ref_orig=26, dias=28)
FILA_ENCABEZADO_DATA = 10
ENCABEZADOS_ESPERADOS = {4: "POS", 6: "Referencia color", 13: "RefColor", 16: "RefColor",
                         17: "POS", 22: "Total", 24: "POS", 26: "Referencia color"}


# ============================================================================
# UTILIDADES
# ============================================================================
def log(msg):
    print(f"[{dt.datetime.now():%H:%M:%S}] {msg}", flush=True)


def txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def pos_txt(v):
    s = txt(v)
    return s.zfill(4) if s.isdigit() and len(s) < 4 else s


def norm_talla(v):
    s = txt(v).upper()
    if s in ("", "NOAPLICA", "NA", "N/A", "#N/A"):
        return "ÚNICA"
    return s


LETRAS = ["XXS", "XS", "S", "M", "L", "XL", "XXL", "XXXL", "3XL", "4XL"]


def orden_talla(s):
    base, _, suf = s.partition("/")
    if base in LETRAS:
        return (1, LETRAS.index(base), suf)
    try:
        return (0, float(base.replace(",", ".")), suf)
    except ValueError:
        return (3 if s == "ÚNICA" else 2, 0, s)


def col_idx(letra):
    n = 0
    for ch in letra.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def resolver_ruta(ruta):
    """Devuelve la ruta que exista: la original o, si es Z:\\..., su equivalente en red."""
    if ruta and not os.path.exists(ruta) and ruta[:3].upper() == "Z:\\":
        alterna = RAIZ_RED_Z.rstrip("\\") + "\\" + ruta[3:]
        if os.path.exists(alterna):
            return alterna
    return ruta


def copia_local(ruta):
    """Copia el archivo a temp: más rápido que leer en red y evita bloqueos."""
    ruta = resolver_ruta(ruta)
    if not os.path.exists(ruta):
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}  (ni en Z: ni en {RAIZ_RED_Z})")
    tmp = os.path.join(tempfile.gettempdir(), "rfl_" + os.path.basename(ruta))
    shutil.copy2(ruta, tmp)
    return tmp


def abrir(ruta):
    return openpyxl.load_workbook(copia_local(ruta), read_only=True, data_only=True)


# ============================================================================
# LECTURA
# ============================================================================
def leer_excel_principal(ruta):
    log("Copiando y abriendo Excel principal (puede tardar ~1 min)...")
    wb = abrir(ruta)
    req = ["Data", "Maestro", "Homologaciones", "4000", "TDxREF"]
    falt = [h for h in req if h not in wb.sheetnames]
    if falt:
        raise ValueError(f"Faltan hojas en el Excel: {falt}")

    # --- Maestro R:X (LIN, CAT, GENERO, DESCRIPCION, MARCA, DESC DETALLE, Tipo)
    maestro = {}
    for r in wb["Maestro"].iter_rows(min_row=7, min_col=18, max_col=24, values_only=True):
        cat = txt(r[1])
        if cat and cat != "CAT":
            maestro[cat] = dict(genero=txt(r[2]), categoria=txt(r[3]).title(), marca=txt(r[4]), tipo=txt(r[6]))
    log(f"Maestro: {len(maestro)} categorías")

    # --- Homologaciones N:O (REFCOLOR -> REFCOLORACTUAL)
    homol = {}
    for r in wb["Homologaciones"].iter_rows(min_row=3, min_col=14, max_col=15, values_only=True):
        a, b = txt(r[0]), txt(r[1])
        if a and b and a not in homol:
            homol[a] = b
    log(f"Homologaciones: {len(homol)} refcolor")

    # --- 4000: EAN (I) -> Pantone (M)
    pantone = {}
    for r in wb["4000"].iter_rows(min_row=3, min_col=9, max_col=13, values_only=True):
        e, p = txt(r[0]), txt(r[4])
        if e and p:
            pantone[e] = p
    log(f"Hoja 4000: {len(pantone)} EAN con pantone")

    # --- TDxREF: RefColor + Dscto (por nombre de encabezado en fila 7)
    dcto = {}
    ws = wb["TDxREF"]
    enc = next(ws.iter_rows(min_row=7, max_row=7, values_only=True))
    enc = [txt(x) for x in enc]
    if "RefColor" in enc and "Dscto" in enc:
        i_ref, i_dto = enc.index("RefColor"), enc.index("Dscto")
        for r in ws.iter_rows(min_row=8, values_only=True):
            ref = txt(r[i_ref]) if len(r) > i_ref else ""
            if ref and len(r) > i_dto and isinstance(r[i_dto], (int, float)):
                dcto[homol.get(ref, ref)] = float(r[i_dto])
    else:
        log("ADVERTENCIA: no se encontraron columnas RefColor/Dscto en TDxREF fila 7")
    log(f"TDxREF: {len(dcto)} refcolor con descuento")

    # --- Data
    ws = wb["Data"]
    enc = next(ws.iter_rows(min_row=FILA_ENCABEZADO_DATA, max_row=FILA_ENCABEZADO_DATA, values_only=True))
    for i, esperado in ENCABEZADOS_ESPERADOS.items():
        real = txt(enc[i]) if i < len(enc) else ""
        if real != esperado:
            log(f"ADVERTENCIA: Data col {i + 1} se esperaba '{esperado}' y dice '{real}'. Revisa el layout.")
    inv, vta, dias = [], [], []
    def fila_valida(r, i_pos, i_ref):
        # descarta vacíos y la fila "Total general" de las tablas dinámicas exportadas
        pos = txt(r[i_pos])
        return bool(pos) and not pos.lower().startswith("total") and bool(txt(r[i_ref]))

    for r in ws.iter_rows(min_row=FILA_ENCABEZADO_DATA + 1, max_col=30, values_only=True):
        if len(r) < 30:
            r = tuple(r) + (None,) * (30 - len(r))
        if fila_valida(r, INV["pos"], INV["ref_orig"]):
            inv.append(r[0:14])
        if fila_valida(r, VTA["pos"], VTA["ref_orig"]):
            vta.append(r[15:23])
        if fila_valida(r, DIA["pos"], DIA["ref_orig"]):
            dias.append(r[24:30])
    log(f"Data: {len(inv):,} filas inventario · {len(vta):,} filas venta · {len(dias):,} filas días")
    return dict(maestro=maestro, homol=homol, pantone=pantone, dcto=dcto, inv=inv, vta=vta, dias=dias)


def leer_devo(ruta):
    wb = abrir(ruta)
    ws = wb.worksheets[0]
    devo = set()
    for r in ws.iter_rows(min_row=1, max_col=2, values_only=True):
        if txt(r[1]).upper() == "X" and txt(r[0]):
            devo.add(txt(r[0]))
    log(f"Devoluciones: {len(devo):,} refcolor")
    return devo


def leer_tiendas(ruta):
    wb = abrir(ruta)
    ws = wb.worksheets[0]
    filas = ws.iter_rows(values_only=True)
    enc = [txt(x).lower() for x in next(filas)]

    def g(r, nombre):
        return txt(r[enc.index(nombre)]) if nombre in enc else ""

    tiendas = {}
    for r in filas:
        p = pos_txt(r[enc.index("pos")])
        if p:
            tiendas[p] = dict(nombre=g(r, "tienda"), ciudad=g(r, "ciudad").title(), region=g(r, "region").title(),
                              clima=g(r, "clima").title(), categoria=g(r, "categorización"))
    log(f"Tiendas activas: {len(tiendas)}")
    return tiendas


def leer_fits(ruta):
    wb = abrir(ruta)
    ws = wb["LISTA"] if "LISTA" in wb.sheetnames else wb.worksheets[0]
    filas = ws.iter_rows(values_only=True)
    enc = [txt(x).lower() for x in next(filas)]
    i_ref, i_fit = enc.index("ref"), enc.index("fit")
    fits = {}
    for r in filas:
        ref, fit = txt(r[i_ref]), txt(r[i_fit])
        if ref and fit and ref not in fits:
            fits[ref] = fit
    log(f"FIT: {len(fits):,} referencias")
    return fits


def leer_dcto_externo(ruta, homol):
    if not ruta:
        return {}
    ruta = resolver_ruta(ruta)
    if not os.path.exists(ruta):
        log(f"ADVERTENCIA: RUTA_DCTO no existe, se omite: {ruta}")
        return {}
    wb = abrir(ruta)
    ws = wb[DCTO_HOJA]
    ir, iv = col_idx(DCTO_COL_REF), col_idx(DCTO_COL_VAL)
    d = {}
    for r in ws.iter_rows(values_only=True):
        if len(r) > max(ir, iv) and txt(r[ir]) and isinstance(r[iv], (int, float)):
            ref = txt(r[ir])
            d[homol.get(ref, ref)] = float(r[iv])
    log(f"Descuentos externos: {len(d):,} refcolor")
    return d


# ============================================================================
# TRANSFORMACIÓN
# ============================================================================
def construir(x, devo, tiendas, fits, dcto_ext):
    maestro, homol, pantone_ean = x["maestro"], x["homol"], x["pantone"]
    activas = set(tiendas)

    celdas = defaultdict(lambda: [0.0, 0.0, 0.0])  # (pos, ref, talla) -> [inv, tra, vta]
    validas = {g: set(v) for g, v in TALLAS_INFERIORES.items() if v}

    def talla_ok(ref, talla):
        m = maestro.get(ref[:2])
        if not m or m.get("tipo") != "Inferior" or m.get("genero") not in validas:
            return True
        return talla in validas[m["genero"]]

    desc_ref = {}
    pant_propio, pant_todos = defaultdict(Counter), defaultdict(Counter)
    ref_orig7 = {}
    ctrl = Counter()

    def registrar_pantone(ref, ref_orig, ean):
        p = pantone_ean.get(ean)
        if not p:
            return
        pant_todos[ref][p] += 1
        if ref_orig == ref:
            pant_propio[ref][p] += 1
        elif ref not in ref_orig7:
            ref_orig7[ref] = (ref_orig[:7], p)

    # Inventario / tránsito
    for r in x["inv"]:
        pos, ref = pos_txt(r[INV["pos"]]), txt(r[INV["ref"]])
        i = max(num(r[INV["inv"]]), 0.0)
        t = max(num(r[INV["tra"]]), 0.0)
        ctrl["inv_bruto"] += i
        ctrl["tra_bruto"] += t
        if pos not in activas:
            ctrl["inv_inactivas"] += i + t
            continue
        if ref in devo and pos not in UNICOS:
            ctrl["inv_devo_excluido"] += i + t
            continue
        if not (i or t):
            continue
        talla = norm_talla(r[INV["talla"]])
        if not talla_ok(ref, talla):
            ctrl["inv_talla_omitida"] += i + t
            continue
        c = celdas[(pos, ref, talla)]
        c[0] += i
        c[1] += t
        desc_ref.setdefault(ref, txt(r[INV["desc"]]))
        registrar_pantone(ref, txt(r[INV["ref_orig"]]), txt(r[INV["ean"]]))

    # Venta 2026
    for r in x["vta"]:
        pos, ref = pos_txt(r[VTA["pos"] - 15]), txt(r[VTA["ref"] - 15])
        v = num(r[VTA["vta"] - 15])
        ctrl["vta_bruta"] += v
        if pos not in activas:
            continue
        if EXCLUIR_VENTA_DEVO and ref in devo and pos not in UNICOS:
            ctrl["vta_devo_excluida"] += v
            continue
        talla = norm_talla(r[VTA["talla"] - 15])
        if not talla_ok(ref, talla):
            ctrl["vta_talla_omitida"] += v
            continue
        celdas[(pos, ref, talla)][2] += v
        registrar_pantone(ref, txt(r[VTA["ref_orig"] - 15]), txt(r[VTA["ean"] - 15]))

    # Días en tienda (homologado). Si varias refs originales caen en la misma homologada,
    # se toma el mayor (la primera entrada más antigua).
    dias_tienda = {}
    for r in x["dias"]:
        pos = pos_txt(r[DIA["pos"] - 24])
        orig = txt(r[DIA["ref_orig"] - 24])
        ref = homol.get(orig, orig)
        d = num(r[DIA["dias"] - 24])
        if d <= 0:
            continue
        k = (pos, ref)
        dias_tienda[k] = max(dias_tienda.get(k, 0), d)
    acum = defaultdict(list)
    for (pos, ref), d in dias_tienda.items():
        if DIAS_SOLO_ACTIVAS and pos not in activas:
            continue
        acum[ref].append(d)
    dias_prom = {ref: round(sum(v) / len(v)) for ref, v in acum.items()}

    # Universo de referencias y tallas
    refs_set = sorted({k[1] for k, v in celdas.items() if any(v)})
    tallas = sorted({k[2] for k, v in celdas.items() if any(v)}, key=orden_talla)
    t_idx = {t: i for i, t in enumerate(tallas)}
    r_idx = {r: i for i, r in enumerate(refs_set)}
    tiendas_ord = sorted(activas, key=lambda p: tiendas[p]["nombre"])
    s_idx = {p: i for i, p in enumerate(tiendas_ord)}

    refs = []
    sin = Counter()
    for ref in refs_set:
        cat = ref[:2]
        m = maestro.get(cat, {})
        coleccion = ref[2:4]
        ico = coleccion.startswith("0") or coleccion in COLECCIONES_ICONICAS_EXTRA
        if ref in dcto_ext:
            dto, dsrc = dcto_ext[ref], "Archivo dsctos"
        elif ref in x["dcto"]:
            dto, dsrc = x["dcto"][ref], "TDxREF"
        elif len(ref) > 4 and ref[4] == "1":
            dto, dsrc = 0.5, "Regla 5.º dígito"
        else:
            dto, dsrc = None, ""
        pc = pant_propio.get(ref) or pant_todos.get(ref)
        pant = pc.most_common(1)[0][0] if pc else ""
        imgs = []
        if pant:
            imgs.append(URL_IMAGEN.format(ref=ref[:7], pantone=pant))
        if ref in ref_orig7:
            alt = URL_IMAGEN.format(ref=ref_orig7[ref][0], pantone=ref_orig7[ref][1])
            if alt not in imgs:
                imgs.append(alt)
        fit = fits.get(ref[:7], "")
        sin["fit"] += not fit
        sin["dto"] += dto is None
        sin["img"] += not imgs
        sin["cat"] += not m
        refs.append(dict(
            rc=ref, r7=ref[:7], co=ref[8:].strip(), de=desc_ref.get(ref, ""),
            c=cat, cd=m.get("categoria", "Sin maestro"), g=m.get("genero", "Sin maestro"),
            mk=m.get("marca", ""), tp=m.get("tipo", ""),
            col=coleccion, ln="Icónico" if ico else "Moda", fit=fit,
            dto=dto, ds=dsrc, di=dias_prom.get(ref), dv=1 if ref in devo else 0,
            pt=pant, im=imgs,
        ))

    f = []
    for (pos, ref, t), (i, tr, v) in celdas.items():
        if not (i or tr or v):
            continue
        f.append([s_idx[pos], r_idx[ref], t_idx[t], int(round(i)), int(round(tr)), int(round(v))])
    f.sort()
    d = [[s_idx[p], r_idx[r], int(v)] for (p, r), v in dias_tienda.items() if p in s_idx and r in r_idx]

    stores = [dict(p=p, n=tiendas[p]["nombre"], ci=tiendas[p]["ciudad"], rg=tiendas[p]["region"],
                   cl=tiendas[p]["clima"], ct=tiendas[p]["categoria"], u=1 if p in UNICOS else 0)
              for p in tiendas_ord]

    tot = [sum(r[k] for r in f) for k in (3, 4, 5)]
    log(f"Resultado: {len(stores)} tiendas · {len(refs):,} refcolor · {len(tallas)} tallas · {len(f):,} celdas")
    log(f"Totales dashboard -> Inventario {tot[0]:,} · Tránsito {tot[1]:,} · Venta 2026 {tot[2]:,}")
    log(f"Excluido: tiendas inactivas {ctrl['inv_inactivas']:,.0f} und · devolución {ctrl['inv_devo_excluido']:,.0f} und inv+trán"
        f" · venta devolución {ctrl['vta_devo_excluida']:,.0f} und")
    log(f"Tallas fuera de curva en inferiores (omitidas): {ctrl['inv_talla_omitida']:,.0f} und inv+trán · "
        f"{ctrl['vta_talla_omitida']:,.0f} und venta")
    log(f"Sin dato -> FIT {sin['fit']} · Dscto {sin['dto']} · Imagen {sin['img']} · Maestro {sin['cat']}")
    return dict(stores=stores, refs=refs, tallas=tallas, f=f, d=d,
                ctrl={k: round(v) for k, v in ctrl.items()}, sin=dict(sin), tot=tot)



# ============================================================================
# MINIATURAS
# ============================================================================
def generar_miniaturas(refs, carpeta_salida):
    """Miniaturas en <salida>/img. Primero usa las que ya existen (caché); solo descarga las nuevas.
    Si una ref queda sin miniatura, el tablero usa la foto completa del servidor como respaldo."""
    for r in refs:
        r["tb"] = ""
    if not GENERAR_MINIATURAS:
        return
    destino = os.path.join(carpeta_salida, CARPETA_MINIATURAS)
    os.makedirs(destino, exist_ok=True)

    def nombre(url):
        return url.rsplit("/", 1)[-1].replace("36_", "", 1)

    # 1) caché: no requiere Pillow ni red. _sin_foto.txt guarda las fotos que el servidor no tiene (404)
    f404 = os.path.join(destino, "_sin_foto.txt")
    sin_foto = set(open(f404, encoding="utf-8").read().split()) if os.path.exists(f404) else set()
    pendientes = []
    for r in refs:
        if r["im"] and all(nombre(u) in sin_foto for u in r["im"]):
            r["im"] = []  # el servidor no tiene foto: el tablero muestra "Sin foto" sin pedirla
            continue
        for url in r["im"]:
            ruta = os.path.join(destino, nombre(url))
            if os.path.exists(ruta) and os.path.getsize(ruta) > 0:
                r["tb"] = f"{CARPETA_MINIATURAS}/{nombre(url)}"
                break
        if r["im"] and not r["tb"]:
            pendientes.append(r)
    log(f"Miniaturas: {sum(1 for r in refs if r['tb']):,} en caché (carpeta {destino}) · "
        f"{sum(1 for r in refs if not r['im']):,} sin foto en el servidor · {len(pendientes):,} por descargar")
    if not pendientes:
        return
    try:
        from PIL import Image
    except ImportError:
        log("ADVERTENCIA: falta Pillow -> ejecuta:  pip install pillow   (sin esto no se crean miniaturas nuevas;"
            " el tablero usará la foto completa del servidor)")
        return

    ctx = None if VERIFICAR_SSL else ssl._create_unverified_context()
    handlers = [urllib.request.HTTPSHandler(context=ctx)]
    if PROXY:
        handlers.append(urllib.request.ProxyHandler({"http": PROXY, "https": PROXY}))
    opener = urllib.request.build_opener(*handlers)
    errores = Counter()
    ejemplos = []
    nuevos_404 = set()

    def bajar(r):
        for url in r["im"]:
            fn = nombre(url)
            ruta = os.path.join(destino, fn)
            try:
                req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 RFL-dashboard"})
                with opener.open(req, timeout=20) as resp:
                    data = resp.read()
                im = Image.open(io.BytesIO(data)).convert("RGB")
                alto = round(im.height * MINIATURA_ANCHO / im.width)
                im = im.resize((MINIATURA_ANCHO, alto), Image.LANCZOS)
                im.save(ruta, "JPEG", quality=72, optimize=True, progressive=True)
                return r, f"{CARPETA_MINIATURAS}/{fn}", ""
            except Exception as e:  # 404, red, proxy, certificado, imagen corrupta
                err = f"{type(e).__name__}: {e}"
                if getattr(e, "code", None) == 404:
                    nuevos_404.add(fn)
                continue
        return r, "", err

    t = time.time()
    ok = 0
    log(f"Miniaturas: descargando {len(pendientes):,} (primera vez ~5 min; luego solo las nuevas)...")
    with ThreadPoolExecutor(max_workers=DESCARGAS_SIMULTANEAS) as ex:
        for i, (r, tb, err) in enumerate(ex.map(bajar, pendientes), 1):
            r["tb"] = tb
            if tb:
                ok += 1
            else:
                errores[err.split(":")[0]] += 1
                if len(ejemplos) < 3:
                    ejemplos.append(err[:200])
            if i % 250 == 0:
                log(f"  {i:,}/{len(pendientes):,}")
    if nuevos_404:
        with open(f404, "w", encoding="utf-8") as fh:
            fh.write("\n".join(sorted(sin_foto | nuevos_404)))
    log(f"Miniaturas: {ok:,} nuevas · {len(pendientes) - ok:,} fallidas ({time.time() - t:.0f} s)")
    if errores:
        log(f"  Tipos de error: {dict(errores)}")
        for e in ejemplos:
            log(f"  Ejemplo: {e}")
        if ok == 0:
            log("  NINGUNA descarga funcionó. Causas típicas: proxy corporativo (configura PROXY), "
                "certificado SSL del proxy (VERIFICAR_SSL=False) o sin acceso a imagenesonline.gco.com.co.")


# ============================================================================
# PLANTILLA HTML (no editar el marcador /*__DATA__*/)
# ============================================================================
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#0D1B3E">
<title>RFL® · Inventario vs Tránsito vs Venta</title>
<style>
:root{--navy:#0D1B3E;--navy2:#072758;--arena:#C9C3BA;--arena-c:#F0ECE6;--arena-m:#EAE6DF;--gris:#8A8680;--verde:#196B24;--mag:#BF0DB2;--line:#DDD7CE;--txt:#1d2433;--top:44px;--bh:34px}
*{box-sizing:border-box}
html,body{margin:0;background:var(--arena-c);color:var(--txt);font:12px/1.35 Arial,Helvetica,sans-serif;-webkit-text-size-adjust:100%}
button,select,input{font:inherit;color:inherit}
.top{position:sticky;top:0;z-index:30;background:var(--navy);color:#fff;display:flex;align-items:center;gap:14px;padding:8px 14px}
.logo{font:900 20px/1 "Arial Black",Arial,sans-serif;letter-spacing:-.5px}
.logo sup{font-size:9px;font-weight:400;vertical-align:top;margin-left:1px}
.ttl{font-weight:700;letter-spacing:.14em;font-size:11px;text-transform:uppercase;opacity:.92}
.tabs{display:flex;gap:2px;margin-left:auto}
.tabs button{background:transparent;border:1px solid rgba(255,255,255,.25);color:#fff;padding:6px 12px;cursor:pointer;font-weight:700;letter-spacing:.06em;text-transform:uppercase;font-size:10.5px}
.tabs button:first-child{border-radius:4px 0 0 4px}.tabs button:last-child{border-radius:0 4px 4px 0}
.tabs button.on{background:#fff;color:var(--navy)}
.upd{font-size:10px;color:#b9c0cf;white-space:nowrap}
main{padding:10px 14px 30px;max-width:1600px;margin:0 auto}
/* ---------- filtros */
.fbar{display:grid;grid-template-columns:minmax(200px,2.2fr) repeat(7,minmax(92px,1fr));gap:6px;align-items:end;margin-bottom:10px}
.fbar.tie{grid-template-columns:minmax(220px,2fr) minmax(170px,1.6fr) repeat(7,minmax(88px,1fr))}
.fld{min-width:0}
.fld label{display:block;font-size:8.5px;letter-spacing:.12em;text-transform:uppercase;color:var(--gris);margin:0 0 2px 2px}
.fld select,.fld input{width:100%;height:30px;border:1px solid var(--line);border-radius:5px;background:#fff;padding:0 8px;outline:none}
.fld select:focus,.fld input:focus{border-color:var(--navy)}
.fld select.act{border-color:var(--navy);box-shadow:inset 3px 0 0 var(--navy)}
.clr{float:right;border:0;background:transparent;color:var(--navy);text-decoration:underline;cursor:pointer;font-size:9px;letter-spacing:.06em;padding:0;text-transform:none}
.ftg{display:none}
/* combobox tienda */
.cbx{position:relative}
.cbx input{padding-right:26px;font-weight:700;color:var(--navy)}
.cbx .car{position:absolute;right:8px;top:8px;font-size:9px;color:var(--navy);pointer-events:none}
.cbl{position:absolute;top:33px;left:0;right:0;max-height:min(360px,60vh);overflow:auto;background:#fff;border:1px solid var(--navy);border-radius:5px;z-index:40;box-shadow:0 8px 24px rgba(13,27,62,.18)}
.cbl[hidden]{display:none}
.cbl .g{position:sticky;top:0;background:var(--arena-c);font-size:8.5px;letter-spacing:.12em;text-transform:uppercase;color:var(--gris);padding:4px 10px}
.cbl .o{padding:6px 10px;cursor:pointer;display:flex;justify-content:space-between;gap:8px}
.cbl .o small{color:var(--gris)}
.cbl .o:hover,.cbl .o.hl{background:var(--arena-m)}
.cbl .o.on{font-weight:700;color:var(--navy)}
.cbl .nr{padding:10px;color:var(--gris)}
/* ---------- layout */
#rdet,#tdet,.layout>*{min-width:0}
.layout{display:grid;grid-template-columns:300px 1fr;gap:10px;align-items:start}
.rlist{background:#fff;border-radius:7px;max-height:calc(100vh - var(--top) - 20px);overflow:auto;position:sticky;top:calc(var(--top) + 10px)}
.rlist .cnt{position:sticky;top:0;background:var(--navy);color:#fff;font-size:9.5px;letter-spacing:.1em;text-transform:uppercase;padding:6px 10px;z-index:2;display:flex;justify-content:space-between;align-items:center;gap:8px}
.rlist .cnt label{display:flex;align-items:center;gap:4px;text-transform:none;letter-spacing:0;font-size:10px;color:#c9d0de;cursor:pointer}
.ri{display:grid;grid-template-columns:34px 1fr auto;gap:8px;align-items:center;padding:5px 10px;border-bottom:1px solid var(--arena-c);cursor:pointer}
.ri:hover{background:var(--arena-c)}.ri.on{background:var(--arena-m);box-shadow:inset 3px 0 0 var(--navy)}
.ri .r1{font-weight:700;color:var(--navy)}.ri .r2{color:var(--gris);font-size:10.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:170px}
.ri .n{text-align:right;font-weight:700;color:var(--navy)}.ri .n small{display:block;font-weight:400;color:var(--gris);font-size:9.5px}
.th{width:34px;height:42px;object-fit:cover;border-radius:3px;background:var(--arena-m);display:block;flex:none}
.th.ph{display:flex;align-items:center;justify-content:center;font-size:7px;color:var(--gris);text-align:center}
.card{background:#fff;border-radius:7px;padding:10px 12px}
.hdr{display:grid;grid-template-columns:110px 1fr;gap:14px;align-items:start}
.hdr img,.hdr .bigph{width:110px;height:136px;object-fit:cover;border-radius:5px;background:var(--arena-m);cursor:zoom-in}
.hdr .bigph{display:flex;align-items:center;justify-content:center;color:var(--gris);font-size:10px;cursor:default}
.rc{font:900 22px/1.05 "Arial Black",Arial,sans-serif;color:var(--navy)}
.cn{font-weight:700;color:var(--navy);font-size:13px;margin-top:2px}
.de{color:var(--gris);margin:2px 0 8px}
.chips{display:flex;flex-wrap:wrap;gap:5px}
.chip{display:inline-flex;flex-direction:column;background:var(--arena-c);border-radius:4px;padding:3px 8px;min-width:58px}
.chip b{font-size:12px;color:var(--navy)}.chip span{font-size:8px;letter-spacing:.12em;text-transform:uppercase;color:var(--gris)}
.chip.dv b{color:var(--mag)}.chip.ok b{color:var(--verde)}
.kpis{display:grid;grid-template-columns:repeat(5,1fr);gap:8px;margin:10px 0}
.kpi{background:var(--arena-m);border-radius:7px;padding:8px 12px}
.kpi span{display:block;font-size:8.5px;letter-spacing:.14em;text-transform:uppercase;color:var(--gris)}
.kpi b{font:900 21px/1.15 "Arial Black",Arial,sans-serif;color:var(--navy)}
.kpi small{display:block;color:var(--gris);font-size:10px}
.kpi.tot{background:var(--navy)}.kpi.tot b,.kpi.tot span,.kpi.tot small{color:#fff}
.tbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin:4px 0 8px}
.seg{display:inline-flex;border:1px solid var(--navy);border-radius:5px;overflow:hidden}
.seg button{border:0;background:#fff;padding:5px 11px;cursor:pointer;font-size:10.5px;font-weight:700;letter-spacing:.05em;text-transform:uppercase;color:var(--navy)}
.seg button+button{border-left:1px solid var(--navy)}
.seg button.on{background:var(--navy);color:#fff}
.chk{display:inline-flex;align-items:center;gap:5px;color:var(--gris);cursor:pointer;user-select:none}
.note{color:var(--gris);font-size:10.5px}
/* ---------- grupos estilo Excel */
:root{--gi:#3B4A6B;--gi-h:#D9DEE8;--gi-c:#EEF1F6;--gt:#0086BF;--gt-h:#CDEBF7;--gt-c:#E8F6FC;--go:#0D1B3E;--go-h:#C9D1E2;--go-c:#E6EAF2;--gv:#196B24;--gv-h:#D3EAD7;--gv-c:#EAF4EC}
th.gh{text-align:center;font-size:9.5px;letter-spacing:.14em;padding:5px 6px;cursor:default}
th.gh.gi{background:var(--gi)}th.gh.gt{background:var(--gt)}th.gh.go{background:var(--go)}th.gh.gv{background:var(--gv)}
th.sz{font-size:9px;letter-spacing:.02em;padding:4px 4px;text-transform:none}
th.sz.gi{background:var(--gi-h);color:var(--gi)}th.sz.gt{background:var(--gt-h);color:#005F87}th.sz.go{background:var(--go-h);color:var(--go)}th.sz.gv{background:var(--gv-h);color:var(--gv)}
th.bt{font-weight:900}
td.gi{background:var(--gi-c)}td.gt{background:var(--gt-c)}td.go{background:var(--go-c)}td.gv{background:var(--gv-c)}
td.bt{font-weight:700}
td.go.bt{font-weight:900;color:var(--navy)}
th.g0,td.g0{border-left:2px solid #fff}
td.z{color:#B9B3AA}
.tbd tr:nth-child(even) td{box-shadow:inset 0 0 0 999px rgba(13,27,62,.028)}
.tbd tr:hover td{box-shadow:inset 0 0 0 999px rgba(13,27,62,.075)}
.thd td.gi,.thd td.gt,.thd td.go,.thd td.gv{font-weight:900}
.thd tr.sum td{border-top:1px solid #d5cfc6}
.kpi.ki{border-left:4px solid var(--gi)}.kpi.kt{border-left:4px solid var(--gt)}.kpi.kv{border-left:4px solid var(--gv)}
.leg{display:inline-flex;gap:10px;align-items:center;font-size:10px;color:var(--gris)}
.leg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:3px;vertical-align:-1px}
.loading{position:fixed;inset:0;display:flex;align-items:center;justify-content:center;background:var(--arena-c);color:var(--navy);font-weight:700;letter-spacing:.1em;text-transform:uppercase;font-size:12px;z-index:60}
.errb{margin:10px 14px;padding:10px 12px;background:#fde8e8;color:#8b1a1a;border-radius:6px;font-size:12px}
/* ---------- tablas con encabezado fijo (cabecera separada + scroll horizontal sincronizado) */
.tbl{background:#fff;border-radius:7px}
.thd{position:sticky;top:var(--top);z-index:6;overflow-x:auto;overflow-y:hidden;scrollbar-width:none;border-radius:7px 7px 0 0;box-shadow:0 2px 4px rgba(13,27,62,.12)}
.thd::-webkit-scrollbar{display:none}
.tbd{overflow-x:auto;overflow-y:hidden;border-radius:0 0 7px 7px}
table{table-layout:fixed;width:100%;border-collapse:separate;border-spacing:0;font-variant-numeric:tabular-nums}
th{background:var(--navy);color:#fff;font-size:9px;letter-spacing:.08em;text-transform:uppercase;font-weight:700;padding:7px 6px;text-align:right;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;cursor:pointer;user-select:none}
th.l,td.l{text-align:left}
th .ar{opacity:.6;font-size:8px}
th.tt{background:var(--navy2)}
td{padding:3px 5px;text-align:right;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;border-bottom:1px solid #f1ede7;background:#fff}
.thd td{background:var(--arena-m);font-weight:700;color:var(--navy);border-bottom:0}
th.fc,td:first-child{position:sticky;left:0;z-index:2;box-shadow:2px 0 3px rgba(13,27,62,.08)}
.thd tr:first-child th:first-child{z-index:3}
.lk{color:var(--navy);font-weight:700;cursor:pointer;text-decoration:none}
.lk:hover{text-decoration:underline}
.mut{color:var(--gris)}
.bdg{display:inline-block;font-size:8.5px;font-weight:700;letter-spacing:.06em;padding:1px 5px;border-radius:3px;text-transform:uppercase;vertical-align:1px}
.bdg.dv{background:#f6e3f4;color:var(--mag)}
.bdg.un{background:var(--navy);color:#fff}
.bdg.ic{background:var(--navy2);color:#fff}
.sinfo{display:flex;align-items:center;gap:14px;flex-wrap:wrap}
.sinfo .nm{font:900 18px/1.1 "Arial Black",Arial,sans-serif;color:var(--navy)}
.blk{margin-top:10px}
.bh{position:sticky;top:var(--top);z-index:7;height:var(--bh);display:flex;align-items:center;gap:12px;background:var(--navy);color:#fff;border-radius:7px 7px 0 0;padding:0 12px;cursor:pointer;user-select:none;border-bottom:1px solid #2a3a63}
.bh .t{font-weight:900;letter-spacing:.08em;text-transform:uppercase;font-size:11px;white-space:nowrap}
.bh .s{margin-left:auto;display:flex;gap:14px;font-size:10.5px;color:#c9d0de;white-space:nowrap}
.bh .s b{color:#fff}
.bh .cv{font-size:10px;transition:transform .15s}
.blk .thd{top:calc(var(--top) + var(--bh));border-radius:0}
.blk.cl .bh{border-radius:7px}.blk.cl .bh .cv{transform:rotate(-90deg)}.blk.cl .tbl{display:none}
.tcell{display:flex;align-items:center;gap:7px;min-width:0}
.tcell>div{min-width:0;overflow:hidden;text-overflow:ellipsis}
.tcell .th{width:26px;height:32px}
.empty{padding:40px;text-align:center;color:var(--gris);background:#fff;border-radius:7px}
footer{display:flex;justify-content:space-between;padding:8px 14px 18px;color:var(--gris);font-size:9px;letter-spacing:.25em;text-transform:uppercase}
.lb{position:fixed;inset:0;background:rgba(13,27,62,.86);z-index:50;display:flex;align-items:center;justify-content:center;cursor:zoom-out}
.lb img{max-width:92vw;max-height:90vh;border-radius:6px;background:#fff}
.lb[hidden]{display:none}
.more{padding:8px 10px;color:var(--gris);font-size:10.5px;text-align:center}
/* ---------- vista móvil (tarjetas) */
.mtools{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:2px 0 8px}
.tbar .msort,.mtools select{height:30px;border:1px solid var(--line);border-radius:5px;background:#fff;padding:0 8px;font-weight:700;color:var(--navy)}
.mtools .chk{font-size:11px}
.mc{background:#fff;border-radius:8px;margin-bottom:6px;box-shadow:0 1px 0 rgba(13,27,62,.05)}
.mc .mh{display:flex;gap:9px;align-items:center;padding:8px 10px;cursor:pointer;-webkit-tap-highlight-color:transparent}
.mc .mh .th{width:42px;height:52px}
.mc .mt{flex:1;min-width:0}
.mc .nm{font-weight:700;color:var(--navy);font-size:12.5px;line-height:1.2}
.mc .sub{color:var(--gris);font-size:10.5px;margin-top:1px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.mc .cv2{color:var(--gris);font-size:11px;transition:transform .15s;flex:none}
.mc.open .cv2{transform:rotate(180deg)}
.pills{display:grid;grid-template-columns:repeat(4,1fr);gap:4px;margin-top:6px}
.pill{border-radius:5px;padding:3px 4px 4px;text-align:center;line-height:1.1}
.pill span{display:block;font-size:7.5px;letter-spacing:.1em;text-transform:uppercase;opacity:.85}
.pill b{font-size:14px;font-variant-numeric:tabular-nums}
.pill.gi{background:var(--gi-c);color:var(--gi)}.pill.gt{background:var(--gt-c);color:#005F87}
.pill.go{background:var(--go);color:#fff}.pill.gv{background:var(--gv-c);color:var(--gv)}
.pill.z b{opacity:.35}
.mb{display:none;padding:0 10px 10px}
.mc.open .mb{display:block}
.mx{overflow-x:auto;-webkit-overflow-scrolling:touch;border-radius:6px;border:1px solid #eee9e1}
.mx table{table-layout:auto;width:100%;font-size:12px}
.mx th,.mx td{padding:5px 4px;text-align:center;border:0;box-shadow:none!important;position:static!important}
.mx thead th{background:var(--arena-c);color:var(--gris);font-size:9.5px;letter-spacing:.02em;font-weight:700;text-transform:none;cursor:default}
.mx tbody th{text-align:left;font-size:8.5px;letter-spacing:.08em;text-transform:uppercase;color:#fff;padding-left:7px;white-space:nowrap;cursor:default}
.mx tr.gi th{background:var(--gi)}.mx tr.gt th{background:var(--gt)}.mx tr.go th{background:var(--go)}.mx tr.gv th{background:var(--gv)}
.mx tr.gi td{background:var(--gi-c)}.mx tr.gt td{background:var(--gt-c)}.mx tr.go td{background:var(--go-c);font-weight:700;color:var(--navy)}.mx tr.gv td{background:var(--gv-c)}
.mx td.bt{font-weight:900}
.mx td.z{color:#B9B3AA}
.mattr{display:flex;flex-wrap:wrap;gap:5px;margin-top:8px;align-items:center}
.mattr .chip{min-width:0;padding:2px 7px}
.mattr .chip b{font-size:11.5px}
.mattr .go2{margin-left:auto;font-size:11.5px}
.cnav{position:sticky;top:var(--top);z-index:8;display:flex;gap:6px;overflow-x:auto;padding:7px 0;background:var(--arena-c);scrollbar-width:none;margin:0 -8px;padding-left:8px;padding-right:8px}
.cnav::-webkit-scrollbar{display:none}
.cnav a{flex:none;background:#fff;border:1px solid var(--line);border-radius:14px;padding:4px 10px;font-size:11px;font-weight:700;color:var(--navy);text-decoration:none;white-space:nowrap}
.cnav a small{color:var(--gris);font-weight:400;margin-left:3px}
.msec{scroll-margin-top:calc(var(--top) + 46px)}
.msh{display:flex;align-items:center;gap:8px;margin:12px 2px 6px}
.msh .t{font-weight:900;letter-spacing:.08em;text-transform:uppercase;font-size:11.5px;color:var(--navy)}
.msh .g{color:var(--gris);font-size:11px}
.msh .s{margin-left:auto;font-size:10.5px;color:var(--gris)}
.msh .s b{color:var(--navy)}
.mchg{display:none;float:right;font-size:11px;font-weight:700}
@media (max-width:760px){.mchg{display:inline}}
.mgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:8px;align-items:start}
.mgrid .mc{margin-bottom:0}
.vseg button{padding:5px 12px}
@media (min-width:761px){
  .mc .mh .th{width:56px;height:70px}
  .mc .nm{font-size:13px}
  .pill b{font-size:15px}
  .cnav{margin:0;padding:8px 0}
  .msec{scroll-margin-top:calc(var(--top) + 50px)}
  .mtools{margin-top:6px}
}
@media (max-width:760px){.mgrid{grid-template-columns:1fr;gap:6px}}
.mmore{display:block;width:100%;padding:10px;border:1px dashed var(--arena);border-radius:8px;background:transparent;color:var(--navy);font-weight:700;margin-top:4px}
@media (max-width:1100px){
  .fbar,.fbar.tie{grid-template-columns:repeat(4,1fr)}
  .fbar .fld.q{grid-column:1/-1}
  .fbar.tie .fld.st{grid-column:1/-1}
}
@media (max-width:760px){
  :root{--bh:38px}
  .top{flex-wrap:wrap;gap:6px 10px;padding:7px 10px}
  .ttl{display:none}.upd{order:3;width:100%;font-size:9px}
  main{padding:8px 8px 24px}
  .fbar,.fbar.tie{grid-template-columns:repeat(2,1fr);gap:5px}
  .fbar:not(.open) .fld.fx{display:none}
  .ftg{display:block;grid-column:1/-1;height:30px;border:1px solid var(--navy);border-radius:5px;background:#fff;color:var(--navy);font-weight:700;letter-spacing:.06em;text-transform:uppercase;font-size:10.5px}
  .fbar.open .ftg{background:var(--navy);color:#fff}
  .layout{grid-template-columns:1fr}
  .rlist{position:static;max-height:230px}
  .rlist.col{max-height:0;overflow:hidden}
  .hdr{grid-template-columns:84px 1fr;gap:10px}
  .hdr img,.hdr .bigph{width:84px;height:104px}
  .rc{font-size:18px}
  .chips .chip{min-width:0}
  .kpis{grid-template-columns:repeat(4,1fr);gap:5px;margin:8px 0}
  .kpi{padding:6px 7px}.kpi b{font-size:15px}.kpi span{font-size:7.5px;letter-spacing:.08em}
  .kpi small{font-size:9px}
  .kpis .kpi:nth-child(5){grid-column:1/-1;display:flex;align-items:baseline;gap:8px;padding:5px 8px}
  .kpis .kpi:nth-child(5) b{font-size:13px}
  .card.sinfo{padding:8px 10px}.sinfo .nm{font-size:15px}
  .tbar .leg,.tbar .note{display:none}
  .bh{gap:8px;padding:0 10px}
  .bh .s{gap:8px}.bh .s span.h{display:none}
  table{font-size:11.5px}
  td:first-child{white-space:normal}
  .tcell .mut{font-size:10px}
}
</style>
</head>
<body>
<header class="top" id="top">
  <div class="logo">RFL<sup>®</sup></div>
  <div class="ttl">Inventario · Tránsito · Venta 2026</div>
  <nav class="tabs"><button data-tab="ref" class="on">Por referencia</button><button data-tab="tie">Por tienda</button></nav>
  <div class="upd" id="upd"></div>
</header>
<main>
  <section id="tab-ref">
    <div class="fbar" id="fb-ref"></div>
    <div class="layout">
      <aside class="rlist" id="rlist"></aside>
      <div id="rdet"></div>
    </div>
  </section>
  <section id="tab-tie" hidden>
    <div class="fbar tie" id="fb-tie"></div>
    <div id="tdet"></div>
  </section>
</main>
<footer><span>Fuente: Inv_Vs_Transtio_Vs_Vta_Act.xlsx</span><span>Por Rifle&nbsp;&nbsp;Para Colombia</span></footer>
<div class="lb" id="lb" hidden><img alt=""></div>
<div id="loading" class="loading">Cargando datos…</div>
<div id="err" class="errb" hidden></div>
<script id="data" type="application/json">/*__DATA__*/</script>
<script>
window.addEventListener('error',e=>{const b=document.getElementById('err');b.hidden=false;b.textContent='Error al cargar el tablero: '+(e.message||e);const l=document.getElementById('loading');if(l)l.remove();});
(function(){
"use strict";
const D=JSON.parse(document.getElementById('data').textContent);
const S=D.stores,R=D.refs,T=D.tallas;
const $=s=>document.querySelector(s);
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const norm=s=>String(s||'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase();
const nf=new Intl.NumberFormat('es-CO');
const fmt=n=>n?nf.format(n):'';
const fmt0=n=>nf.format(n||0);
const pct=d=>d==null?'s/d':Math.round(d*100)+'%';
const G4=[
  {k:'i',l:'Inventario',c:'gi',v:z=>z[0],tk:'inv'},
  {k:'t',l:'Tránsito',c:'gt',v:z=>z[1],tk:'tra'},
  {k:'o',l:'Total inventario',c:'go',v:z=>z[0]+z[1],tk:'tot'},
  {k:'v',l:'Venta 2026',c:'gv',v:z=>z[2],tk:'vta'},
];
const legHtml='<span class="leg">'+G4.map(g=>`<span><i style="background:var(--${g.c})"></i>${g.l}</span>`).join('')+'</span>';
const isMob=()=>window.innerWidth<=760;
function isMobInit(){return window.innerWidth<=760?60:300;}
// vista en PC: 'cards' (por defecto) o 'tabla'. En celular siempre tarjetas.
let VISTA='cards';try{VISTA=localStorage.getItem('rfl_vista')||'cards';}catch(e){}
const cards=()=>isMob()||VISTA==='cards';
const vistaHtml=()=>isMob()?'':`<div class="seg vseg" title="Cambiar vista"><button data-v="cards" class="${VISTA==='cards'?'on':''}">Tarjetas</button><button data-v="tabla" class="${VISTA==='tabla'?'on':''}">Tabla</button></div>`;
function bindVista(el,rerender){
  el.querySelectorAll('.vseg button').forEach(b=>b.addEventListener('click',()=>{
    if(VISTA===b.dataset.v)return;VISTA=b.dataset.v;try{localStorage.setItem('rfl_vista',VISTA);}catch(e){}rerender();}));
}

// ---------- altura del encabezado superior (para encabezados fijos)
function setTop(){document.documentElement.style.setProperty('--top',$('#top').offsetHeight+'px');}
setTop();

// ---------- índices
const byRef=new Map(),byStore=new Map();
R.forEach((r,i)=>{r.i=i;r.inv=0;r.tra=0;r.vta=0;r.ns=new Set();});
for(const f of D.f){
  (byRef.get(f[1])||byRef.set(f[1],[]).get(f[1])).push(f);
  (byStore.get(f[0])||byStore.set(f[0],[]).get(f[0])).push(f);
  const r=R[f[1]];r.inv+=f[3];r.tra+=f[4];r.vta+=f[5];if(f[3]+f[4]>0)r.ns.add(f[0]);
}
R.forEach(r=>{r.tot=r.inv+r.tra;r.q=norm(r.rc+' '+r.de+' '+r.pt+' '+r.cd);});
S.forEach(s=>{s.q=norm(s.p+' '+s.n+' '+s.ci+' '+s.rg);});
const diasST=new Map();for(const [s,r,v] of D.d)diasST.set(s+'|'+r,v);
$('#upd').textContent='Corte Excel: '+D.meta.excel+' · Generado: '+D.meta.gen;
setTop();window.addEventListener('load',setTop);

// ---------- imágenes
window.imgErr=function(el){
  const r=R[+el.dataset.r],k=(+el.dataset.k||0)+1;
  if(r&&r.im[k]){el.dataset.k=k;el.src=r.im[k];return;}
  const ph=document.createElement('div');ph.className=el.classList.contains('big')?'bigph':'th ph';ph.textContent='Sin foto';el.replaceWith(ph);
};
// miniaturas locales (img/…) en listas y tablas; foto completa solo en la ficha y al ampliar
const thumb=(r,cls)=>{
  if(cls==='big')return r.im.length?`<img class="big" alt="" src="${esc(r.im[0])}" data-r="${r.i}" data-full="${esc(r.im[0])}" onerror="imgErr(this)">`:`<div class="bigph">Sin foto</div>`;
  const src=r.tb||r.im[0]||'';
  return src?`<img class="th" loading="lazy" decoding="async" alt="" src="${esc(src)}" data-r="${r.i}" data-full="${esc(r.im[0]||'')}" onerror="this.outerHTML='<div class=&quot;th ph&quot;>Sin foto</div>'">`:`<div class="th ph">Sin foto</div>`;
};
document.addEventListener('click',e=>{
  const im=e.target.closest('img[data-r]');
  if(im){const lb=$('#lb');lb.querySelector('img').src=im.dataset.full||im.src;lb.hidden=false;e.stopPropagation();}
});
$('#lb').addEventListener('click',()=>{$('#lb').hidden=true;});
document.addEventListener('keydown',e=>{if(e.key==='Escape')$('#lb').hidden=true;});

// ---------- filtros (solo valores con información; nunca vacíos ni "s/d")
const FIL=[
  {k:'cat',l:'Categoría',g:r=>r.cd==='Sin maestro'?'':r.cd},
  {k:'gen',l:'Género',g:r=>r.g==='Sin maestro'?'':r.g},
  {k:'col',l:'Colección',g:r=>r.col},
  {k:'ln',l:'Icónico / Moda',g:r=>r.ln},
  {k:'fit',l:'FIT',g:r=>r.fit||''},
  {k:'dto',l:'Dscto',g:r=>r.dto==null?'':pct(r.dto),o:(a,b)=>parseFloat(a)-parseFloat(b)},
  {k:'dv',l:'Devolución',g:r=>r.dv?'Sí':'No'},
];
function pasa(r,st,omit){
  for(const f of FIL){if(f.k===omit)continue;const v=st.f[f.k];if(v&&f.g(r)!==v)return false;}
  if(st.q){for(const w of st.q.split(/\s+/))if(w&&!r.q.includes(w))return false;}
  return true;
}
function buildFbar(el,st,extraHtml,universe,onChange){
  el.innerHTML=extraHtml+`<button class="ftg" type="button">Filtros</button>`+FIL.map(f=>`<div class="fld fx"><label>${f.l}</label><select data-k="${f.k}"></select></div>`).join('');
  const tg=el.querySelector('.ftg');tg.addEventListener('click',()=>el.classList.toggle('open'));
  const fill=()=>{
    const U=universe();
    // descarta selecciones que ya no tienen datos
    for(const f of FIL){const cur=st.f[f.k];if(cur&&!U.some(r=>f.g(r)===cur&&pasa(r,st,f.k)))st.f[f.k]='';}
    el.querySelectorAll('select[data-k]').forEach(sel=>{
      const f=FIL.find(x=>x.k===sel.dataset.k);
      const cnt=new Map();
      for(const r of U)if(pasa(r,st,f.k)){const v=f.g(r);if(v!=='')cnt.set(v,(cnt.get(v)||0)+1);}
      const cur=st.f[f.k]||'';
      const ks=[...cnt.keys()].sort(f.o||((a,b)=>String(a).localeCompare(String(b),'es',{numeric:true})));
      sel.innerHTML=`<option value="">Todos</option>`+ks.map(v=>`<option value="${esc(v)}"${v===cur?' selected':''}>${esc(v)} (${cnt.get(v)})</option>`).join('');
      sel.classList.toggle('act',!!cur);
    });
    const n=FIL.filter(f=>st.f[f.k]).length;tg.textContent=n?`Filtros · ${n} activo${n>1?'s':''}`:'Filtros';
  };
  el.addEventListener('change',e=>{
    const k=e.target.dataset.k;if(!k)return;
    st.f[k]=e.target.value;fill();onChange();
  });
  return fill;
}

// ---------- tabla ancha estilo Excel: [primera] | Inventario | Tránsito | Total | Venta | [extras]
// Cada bloque: una columna por talla + total del bloque. Encabezado fijo en dos niveles.
const WZ=()=>isMob()?38:42, WT=()=>isMob()?48:54;
function tablaAncha(st,o){
  // o: {first:{k,l}, w1, tz, rows, firstCell(row), extras:[{k,l,w,cls,cell(row)}], sumLabel, sumExtras}
  const tz=o.tz,ex=o.extras||[];
  const widths=[0];G4.forEach(()=>{tz.forEach(()=>widths.push(WZ()));widths.push(WT());});ex.forEach(c=>widths.push(c.w));
  const fixed=widths.reduce((a,b)=>a+b,0);
  const cg='<colgroup>'+widths.map(w=>`<col${w?` style="width:${w}px"`:''}>`).join('')+'</colgroup>';
  const ts=`style="min-width:${fixed+o.w1}px"`;
  const sortTh=(key,label,cls,extra)=>{const on=st.sort.k===key;return `<th class="${cls||''}" data-s="${key}" title="${esc(label)}"${extra||''}>${label}${on?` <span class="ar">${st.sort.d<0?'▼':'▲'}</span>`:''}</th>`;};
  const h1=sortTh(o.first.k,o.first.l,'l fc',' rowspan="2"')+G4.map(g=>`<th class="gh ${g.c} g0" colspan="${tz.length+1}">${g.l}</th>`).join('')+ex.map(c=>sortTh(c.k,c.l,c.cls,' rowspan="2"')).join('');
  const h2=G4.map(g=>tz.map((z,n)=>sortTh(g.k+z,esc(T[z]),`sz ${g.c}${n===0?' g0':''}`)).join('')+sortTh(g.tk,'Total',`sz bt ${g.c}${tz.length===0?' g0':''}`)).join('');
  const sumZ=(g,z)=>o.rows.reduce((a,r)=>a+(r.z[z]?g.v(r.z[z]):0),0);
  const sumT=g=>o.rows.reduce((a,r)=>a+r[g.tk],0);
  const sum=`<tr class="sum"><td class="l">${o.sumLabel}</td>`+G4.map(g=>tz.map((z,n)=>`<td class="${g.c}${n===0?' g0':''}">${fmt0(sumZ(g,z))}</td>`).join('')+`<td class="${g.c} bt">${fmt0(sumT(g))}</td>`).join('')+(o.sumExtras||ex.map(()=>'<td></td>').join(''))+'</tr>';
  const cell=(v,cls)=>`<td class="${cls}${v?'':' z'}">${v?fmt(v):'·'}</td>`;
  const body=o.rows.map(r=>'<tr>'+o.firstCell(r)+G4.map(g=>tz.map((z,n)=>cell(r.z[z]?g.v(r.z[z]):0,g.c+(n===0?' g0':''))).join('')+cell(r[g.tk],g.c+' bt')).join('')+ex.map(c=>c.cell(r)).join('')+'</tr>').join('');
  return `<div class="tbl"><div class="thd"><table ${ts}>${cg}<thead><tr>${h1}</tr><tr>${h2}</tr></thead><tbody>${sum}</tbody></table></div>`+
         `<div class="tbd"><table ${ts}>${cg}<tbody>${body}</tbody></table></div></div>`;
}
const skG4=(o,tz)=>{G4.forEach(g=>tz.forEach(z=>{o.sk[g.k+z]=o.z[z]?g.v(o.z[z]):0;}));};
function syncScroll(el){
  el.querySelectorAll('.tbl').forEach(t=>{
    const h=t.querySelector('.thd'),b=t.querySelector('.tbd');
    b.addEventListener('scroll',()=>{if(h.scrollLeft!==b.scrollLeft)h.scrollLeft=b.scrollLeft;},{passive:true});
    h.addEventListener('scroll',()=>{if(b.scrollLeft!==h.scrollLeft)b.scrollLeft=h.scrollLeft;},{passive:true});
  });
}
function sortRows(rows,st){
  const {k,d}=st.sort;
  rows.sort((a,b)=>{const x=a.sk[k],y=b.sk[k];return (typeof x==='string'?x.localeCompare(y,'es'):x-y)*d;});
}
function onSortClick(el,st,rerender){
  el.querySelectorAll('th[data-s]').forEach(th=>th.addEventListener('click',()=>{
    const k=th.dataset.s;
    if(st.sort.k===k)st.sort.d*=-1;else{st.sort.k=k;st.sort.d=(k==='name'||k==='rc'||k==='fit')?1:-1;}
    rerender();
  }));
}
// ---------- vista móvil
const SHORT={i:'Inv',t:'Trán',o:'Total',v:'Vta'};
function pills(o){
  return '<div class="pills">'+G4.map(g=>`<div class="pill ${g.c}${o[g.tk]?'':' z'}"><span>${g.k==='o'?'Total':g.l.split(' ')[0]}</span><b>${fmt0(o[g.tk])}</b></div>`).join('')+'</div>';
}
function matriz(o,tz){
  const h='<tr><th></th>'+tz.map(z=>`<th>${esc(T[z])}</th>`).join('')+'<th>Total</th></tr>';
  const b=G4.map(g=>`<tr class="${g.c}"><th>${SHORT[g.k]}</th>`+tz.map(z=>{const v=o.z[z]?g.v(o.z[z]):0;return `<td class="${v?'':'z'}">${v?fmt(v):'·'}</td>`;}).join('')+`<td class="bt">${fmt0(o[g.tk])}</td></tr>`).join('');
  return `<div class="mx"><table><thead>${h}</thead><tbody>${b}</tbody></table></div>`;
}
const ORD_REF=[['tot',-1,'Mayor total'],['inv',-1,'Mayor inventario'],['tra',-1,'Mayor tránsito'],['vta',-1,'Mayor venta'],['dias',-1,'Más días en tienda'],['name',1,'Tienda A-Z']];
const ORD_TIE=[['tot',-1,'Mayor total'],['inv',-1,'Mayor inventario'],['tra',-1,'Mayor tránsito'],['vta',-1,'Mayor venta'],['di',-1,'Más días (prom.)'],['dias',-1,'Más días en tienda'],['rc',1,'Referencia A-Z']];
function sortSel(st,opts){
  const cur=st.sort.k+'|'+st.sort.d,hay=opts.some(([k,d])=>cur===k+'|'+d);
  // si el orden viene de clic en una columna (p. ej. una talla), se muestra como "Por columna"
  return `<select class="msort" title="Ordenar">${hay?'':'<option value="" selected disabled>Por columna (clic en encabezado)</option>'}${opts.map(([k,d,l])=>`<option value="${k}|${d}"${cur===k+'|'+d?' selected':''}>${l}</option>`).join('')}</select>`;
}
function bindSort(el,st,rerender){
  const s=el.querySelector('.msort');
  if(s)s.addEventListener('change',()=>{const [k,d]=s.value.split('|');st.sort={k,d:+d};rerender();});
}
function bindMob(el,st,rerender){
  bindSort(el,st,rerender);
  el.querySelectorAll('.mc .mh').forEach(h=>h.addEventListener('click',e=>{
    if(e.target.closest('img[data-r]'))return;
    const c=h.parentElement,id=c.dataset.id;
    const open=!c.classList.contains('open');c.classList.toggle('open',open);
    if(open){st.open.add(id);if(!c.querySelector('.mb').innerHTML)c.querySelector('.mb').innerHTML=c._build();}else st.open.delete(id);
  }));
}
function agrupar(F,keyIdx){
  const m=new Map();
  for(const f of F){
    let o=m.get(f[keyIdx]);if(!o){o={id:f[keyIdx],z:{},inv:0,tra:0,vta:0};m.set(f[keyIdx],o);}
    const zz=o.z[f[2]]||(o.z[f[2]]=[0,0,0]);zz[0]+=f[3];zz[1]+=f[4];zz[2]+=f[5];
    o.inv+=f[3];o.tra+=f[4];o.vta+=f[5];
  }
  return [...m.values()].map(o=>{o.tot=o.inv+o.tra;return o;});
}

// =====================================================================
// PESTAÑA POR REFERENCIA
// =====================================================================
const SR={f:{},q:'',open:new Set(),sel:null,solo:true,all:false,sort:{k:'tot',d:-1},lim:isMobInit()};
const fbRef=$('#fb-ref');
const universoRef=()=>SR.all?R:R.filter(r=>r.tot>0);
const fillRef=buildFbar(fbRef,SR,
  `<div class="fld q"><label>Buscar referencia color <button class="clr" id="clrRef" type="button">Limpiar filtros</button></label><input id="qref" type="search" placeholder="Ej: 109H010, NEGRO, CAMISETA…" autocomplete="off"></div>`,
  universoRef,()=>{SR.lim=LIMR();renderList();});
let tq;
$('#qref').addEventListener('input',e=>{clearTimeout(tq);tq=setTimeout(()=>{SR.q=norm(e.target.value.trim());SR.lim=LIMR();fillRef();renderList();$('#rlist').classList.remove('col');},120);});
$('#qref').addEventListener('focus',()=>$('#rlist').classList.remove('col'));
$('#clrRef').addEventListener('click',()=>{SR.f={};SR.q='';$('#qref').value='';fillRef();renderList();});

const LIMR=()=>isMob()?60:300;
function refsFiltradas(){
  return universoRef().filter(r=>pasa(r,SR)).sort((a,b)=>b.tot-a.tot||b.vta-a.vta||a.rc.localeCompare(b.rc));
}
function renderList(){
  const L=refsFiltradas(),el=$('#rlist');
  const vis=L.slice(0,SR.lim);
  el.innerHTML=`<div class="cnt"><span>${fmt0(L.length)} referencias</span><label><input type="checkbox" id="allRef"${SR.all?' checked':''}> Incluir sin inventario</label></div>`+vis.map(r=>`
    <div class="ri${SR.sel===r.i?' on':''}" data-i="${r.i}">${thumb(r)}
      <div><div class="r1">${esc(r.r7)} <span class="mut" style="font-weight:400">${esc(r.co)}</span></div><div class="r2">${esc(r.cd+' · '+r.g)}</div></div>
      <div class="n">${fmt0(r.tot)}<small>vta ${fmt0(r.vta)}</small></div></div>`).join('')+
    (L.length>vis.length?`<div class="more"><a class="lk" id="moreRefs">Ver ${Math.min(LIMR(),L.length-vis.length)} más</a> · afina la búsqueda</div>`:'')+
    (L.length?'':'<div class="more">Sin referencias con estos filtros</div>');
  const mr=$('#moreRefs');if(mr)mr.addEventListener('click',()=>{SR.lim+=LIMR();renderList();});
  $('#allRef').addEventListener('change',e=>{SR.all=e.target.checked;fillRef();renderList();});
  if(L.length&&(SR.sel==null||!L.some(r=>r.i===SR.sel)))selRef(L[0].i,false);
  if(!L.length){SR.sel=null;renderRef();}
}
$('#rlist').addEventListener('click',e=>{
  if(e.target.closest('img[data-r]')||e.target.closest('.cnt'))return;
  const it=e.target.closest('.ri');if(!it)return;
  selRef(+it.dataset.i,true);
  if(isMob()){$('#rlist').classList.add('col');$('#rdet').scrollIntoView({behavior:'smooth'});}
});
function selRef(i,push){
  if(SR.sel!==i)SR.open.clear();
  SR.sel=i;
  document.querySelectorAll('#rlist .ri').forEach(x=>x.classList.toggle('on',+x.dataset.i===i));
  renderRef();
  if(push)setHash('ref',R[i].rc);
}
function renderRef(){
  const el=$('#rdet');
  if(SR.sel==null){el.innerHTML='<div class="empty">Sin referencias con estos filtros</div>';return;}
  const r=R[SR.sel],F=byRef.get(r.i)||[];
  const tz=[...new Set(F.map(f=>f[2]))].sort((a,b)=>a-b);
  let rows=agrupar(F,0).map(o=>{o.dias=diasST.get(o.id+'|'+r.i)||0;
    o.sk={name:S[o.id].n,inv:o.inv,tra:o.tra,tot:o.tot,vta:o.vta,dias:o.dias};skG4(o,tz);return o;});
  if(SR.solo)rows=rows.filter(o=>o.tot>0);
  sortRows(rows,SR);
  const dv=r.dv?'<div class="chip dv"><span>Devolución</span><b>Sí</b></div>':'<div class="chip ok"><span>Devolución</span><b>No</b></div>';
  const tabla=cards()?'':tablaAncha(SR,{first:{k:'name',l:'Tienda'},w1:isMob()?132:230,tz,rows,
    sumLabel:`TOTAL · ${rows.length} tiendas`,
    firstCell:o=>`<td class="l"><a class="lk" data-go="${o.id}">${esc(S[o.id].n)}</a>${S[o.id].u?' <span class="bdg un">Único</span>':''}</td>`,
    extras:[{k:'dias',l:'Días tda',w:58,cell:o=>`<td class="mut">${o.dias?fmt0(o.dias):''}</td>`}],
    sumExtras:`<td>${r.di!=null?fmt0(r.di):''}</td>`});
  el.innerHTML=`
  <div class="card hdr">${thumb(r,'big')}
    <div><a class="lk mchg" id="mchg">Cambiar ▾</a><div class="rc">${esc(r.r7)}</div><div class="cn">${esc(r.co)}</div>
      <div class="de">${esc(r.de||'')}${r.pt?` · <span class="mut">${esc(r.pt)}</span>`:''}</div>
      <div class="chips">
        <div class="chip"><span>Categoría</span><b>${esc(r.cd)}</b></div>
        <div class="chip"><span>Género</span><b>${esc(r.g)}</b></div>
        <div class="chip"><span>Colección</span><b>${esc(r.col)}</b></div>
        <div class="chip"><span>Línea</span><b>${esc(r.ln)}</b></div>
        ${r.fit?`<div class="chip"><span>FIT</span><b>${esc(r.fit)}</b></div>`:''}
        ${r.dto!=null?`<div class="chip" title="Fuente: ${esc(r.ds)}"><span>Dscto</span><b>${pct(r.dto)}</b></div>`:''}
        ${r.di!=null?`<div class="chip"><span>Días prom.</span><b>${fmt0(r.di)}</b></div>`:''}
        ${dv}
      </div></div></div>
  <div class="kpis">
    <div class="kpi ki"><span>Inventario</span><b>${fmt0(r.inv)}</b></div>
    <div class="kpi kt"><span>Tránsito</span><b>${fmt0(r.tra)}</b></div>
    <div class="kpi tot"><span>Total inventario</span><b>${fmt0(r.tot)}</b></div>
    <div class="kpi kv"><span>Venta 2026</span><b>${fmt0(r.vta)}</b></div>
    <div class="kpi"><span>Tiendas con inv.</span><b>${fmt0(r.ns.size)}</b><small>de ${S.length} activas</small></div>
  </div>
  <div class="tbar">${vistaHtml()}${cards()?'':sortSel(SR,ORD_REF)}<label class="chk"><input type="checkbox" id="soloInv"${SR.solo?' checked':''}> Solo tiendas con inventario/tránsito</label>
    ${cards()?'':legHtml+'<span class="note">Desliza a la derecha para ver todos los bloques</span>'}</div>
  ${!rows.length?'<div class="empty">Sin inventario en tiendas activas. Desmarca “Solo tiendas con inventario” para ver la venta.</div>':cards()?`
    <div class="mtools">${sortSel(SR,ORD_REF)}
      <a class="lk" id="mExp" style="font-size:11.5px">${SR.open.size?'Cerrar tallas':'Ver tallas de todas'}</a></div>
    <div id="mlist" class="mgrid">${rows.map(o=>`<div class="mc${SR.open.has(String(o.id))?' open':''}" data-id="${o.id}"><div class="mh"><div class="mt">
      <div class="nm">${esc(S[o.id].n)}${S[o.id].u?' <span class="bdg un">Único</span>':''}</div>
      <div class="sub">${esc(S[o.id].ci)}${o.dias?` · ${fmt0(o.dias)} días en tienda`:''}</div>${pills(o)}</div><span class="cv2">▼</span></div>
      <div class="mb">${SR.open.has(String(o.id))?matriz(o,tz)+`<div class="mattr"><a class="lk go2" data-go="${o.id}">Ver tienda →</a></div>`:''}</div></div>`).join('')}</div>`:tabla}`;
  bindVista(el,renderRef);
  if(!cards())bindSort(el,SR,renderRef);
  if(cards()){
    const byId=new Map(rows.map(o=>[String(o.id),o]));
    el.querySelectorAll('.mc').forEach(c=>{const o=byId.get(c.dataset.id);c._build=()=>matriz(o,tz)+`<div class="mattr"><a class="lk go2" data-go="${o.id}">Ver tienda →</a></div>`;});
    bindMob(el,SR,renderRef);
    const ex=$('#mExp');if(ex)ex.addEventListener('click',()=>{if(SR.open.size)SR.open.clear();else rows.forEach(o=>SR.open.add(String(o.id)));renderRef();});
  }
  $('#soloInv').addEventListener('change',e=>{SR.solo=e.target.checked;renderRef();});
  $('#mchg').addEventListener('click',()=>{$('#rlist').classList.remove('col');window.scrollTo({top:0,behavior:'smooth'});});
  onSortClick(el,SR,renderRef);syncScroll(el);
}
function irTienda(i){ST.q='';ST.f={};$('#qtie').value='';showTab('tie');pickStore(i);}
$('#rdet').addEventListener('click',e=>{const a=e.target.closest('a[data-go]');if(a){e.preventDefault();irTienda(+a.dataset.go);}});
$('#tdet').addEventListener('click',e=>{const a=e.target.closest('a[data-ref]');if(a){e.preventDefault();goRef(+a.dataset.ref);}});

// =====================================================================
// PESTAÑA POR TIENDA
// =====================================================================
const ST={f:{},q:'',open:new Set(),lim:{},s:0,sinInv:false,sort:{k:'tot',d:-1},closed:new Set()};
const fbTie=$('#fb-tie');
const refsTienda=()=>{const F=byStore.get(ST.s)||[];const ids=new Set();for(const f of F)if(ST.sinInv||f[3]+f[4]>0)ids.add(f[1]);return [...ids].map(i=>R[i]);};
const fillTie=buildFbar(fbTie,ST,
  `<div class="fld st"><label>Tienda · escribe o elige</label><div class="cbx"><input id="qst" type="search" autocomplete="off" spellcheck="false" placeholder="POS, nombre o ciudad…"><span class="car">▼</span><div class="cbl" id="cbl" hidden></div></div></div>
   <div class="fld q"><label>Buscar referencia <button class="clr" id="clrTie" type="button">Limpiar filtros</button></label><input id="qtie" type="search" placeholder="Ref, color, descripción…" autocomplete="off"></div>`,
  refsTienda,()=>renderTie());
let tq2;
$('#qtie').addEventListener('input',e=>{clearTimeout(tq2);tq2=setTimeout(()=>{ST.q=norm(e.target.value.trim());fillTie();renderTie();},150);});
$('#clrTie').addEventListener('click',()=>{ST.f={};ST.q='';$('#qtie').value='';fillTie();renderTie();});

// ----- combobox de tienda (desplegable + escribir / pegar)
const qst=$('#qst'),cbl=$('#cbl');let hl=0,opts=[];
function listarTiendas(q){
  const w=norm(q).split(/\s+/).filter(Boolean);
  opts=S.map((s,i)=>i).filter(i=>w.every(x=>S[i].q.includes(x)));
  hl=0;
  if(!opts.length){cbl.innerHTML='<div class="nr">Sin tiendas que coincidan</div>';cbl.hidden=false;return;}
  const byRg=new Map();opts.forEach(i=>{const g=S[i].rg||'Sin región';(byRg.get(g)||byRg.set(g,[]).get(g)).push(i);});
  const rgs=[...byRg.keys()].sort((a,b)=>a.localeCompare(b,'es'));
  opts=rgs.flatMap(g=>byRg.get(g));
  cbl.innerHTML=rgs.map(g=>`<div class="g">${esc(g)}</div>`+byRg.get(g).map(i=>`<div class="o${i===ST.s?' on':''}" data-i="${i}"><span>${esc(S[i].n)}</span><small>${esc(S[i].ci)}</small></div>`).join('')).join('');
  marcar();cbl.hidden=false;
}
function marcar(){cbl.querySelectorAll('.o').forEach(o=>o.classList.toggle('hl',+o.dataset.i===opts[hl]));const a=cbl.querySelector('.o.hl');if(a)a.scrollIntoView({block:'nearest'});}
qst.addEventListener('focus',()=>{qst.select();listarTiendas('');});
qst.addEventListener('click',()=>{if(cbl.hidden)listarTiendas('');});
qst.addEventListener('input',()=>listarTiendas(qst.value));
qst.addEventListener('keydown',e=>{
  if(e.key==='ArrowDown'){hl=Math.min(hl+1,opts.length-1);marcar();e.preventDefault();}
  else if(e.key==='ArrowUp'){hl=Math.max(hl-1,0);marcar();e.preventDefault();}
  else if(e.key==='Enter'){if(opts.length)pickStore(opts[hl]);e.preventDefault();}
  else if(e.key==='Escape'){cbl.hidden=true;qst.value=S[ST.s].n;qst.blur();}
});
cbl.addEventListener('mousedown',e=>{const o=e.target.closest('.o');if(o){e.preventDefault();pickStore(+o.dataset.i);}});
qst.addEventListener('blur',()=>setTimeout(()=>{cbl.hidden=true;qst.value=S[ST.s].n;},150));
function pickStore(i){
  if(ST.s!==i){ST.open.clear();ST.lim={};}
  ST.s=i;qst.value=S[i].n;cbl.hidden=true;qst.blur();
  fillTie();renderTie();setHash('tienda',S[i].p);
}

function renderTie(){
  const el=$('#tdet'),s=S[ST.s],F=byStore.get(ST.s)||[];
  const all=agrupar(F,1).map(o=>{o.r=R[o.id];return o;});
  const red=A=>A.reduce((a,o)=>{a.inv+=o.inv;a.tra+=o.tra;a.vta+=o.vta;if(o.tot>0)a.n++;return a;},{inv:0,tra:0,vta:0,n:0});
  const kAll=red(all);
  let rows=all.filter(o=>(ST.sinInv||o.tot>0)&&pasa(o.r,ST));
  const k=red(rows);
  const grp=new Map();
  for(const o of rows){const key=o.r.c;(grp.get(key)||grp.set(key,[]).get(key)).push(o);}
  const cats=[...grp.keys()].sort();
  const de=(a,b,suf)=>a!==b?`<small>de ${fmt0(b)}${suf||''}</small>`:'';
  let html=`
  <div class="card sinfo"><div class="nm">${esc(s.n)}</div>${s.u?'<span class="bdg un">Único · muestra devoluciones</span>':''}
    <span class="mut">${esc([s.ci,s.rg,s.cl,s.ct?'Cat. '+s.ct:''].filter(Boolean).join(' · '))}</span></div>
  <div class="kpis">
    <div class="kpi ki"><span>Inventario</span><b>${fmt0(k.inv)}</b>${de(k.inv,kAll.inv)}</div>
    <div class="kpi kt"><span>Tránsito</span><b>${fmt0(k.tra)}</b>${de(k.tra,kAll.tra)}</div>
    <div class="kpi tot"><span>Total inventario</span><b>${fmt0(k.inv+k.tra)}</b>${de(k.inv+k.tra,kAll.inv+kAll.tra)}</div>
    <div class="kpi kv"><span>Venta 2026</span><b>${fmt0(k.vta)}</b>${de(k.vta,kAll.vta,' en la tienda')}</div>
    <div class="kpi"><span>Refs con inv.</span><b>${fmt0(k.n)}</b>${de(k.n,kAll.n)}</div>
  </div>
  <div class="tbar">${vistaHtml()}${cards()?'':sortSel(ST,ORD_TIE)}<label class="chk"><input type="checkbox" id="sinInv"${ST.sinInv?' checked':''}> Incluir refs sin inventario (solo venta)</label>
    ${cards()?'':`<a class="lk" id="tgAll" style="font-weight:400;font-size:11px">${ST.closed.size?'Expandir todo':'Contraer todo'}</a>`+legHtml}<span class="note">${rows.length} referencias · ${cats.length} categorías</span></div>`;
  if(!rows.length){el.innerHTML=html+'<div class="empty">Sin referencias con estos filtros</div>';bindVista(el,renderTie);$('#sinInv').addEventListener('change',e=>{ST.sinInv=e.target.checked;fillTie();renderTie();});return;}
  if(cards()&&rows.length){ renderTieMob(el,html,cats,grp,red); return; }
  for(const c of cats){
    const G=grp.get(c),r0=G[0].r;
    const tz=[...new Set(G.flatMap(o=>Object.keys(o.z).map(Number)))].sort((a,b)=>a-b);
    G.forEach(o=>{o.dias=diasST.get(ST.s+'|'+o.r.i)||0;
      o.sk={rc:o.r.rc,fit:o.r.fit||'',dto:o.r.dto==null?-1:o.r.dto,di:o.r.di||0,dias:o.dias,inv:o.inv,tra:o.tra,tot:o.tot,vta:o.vta};skG4(o,tz);});
    sortRows(G,ST);
    const sm=red(G);
    html+=`<div class="blk${ST.closed.has(c)?' cl':''}" data-c="${esc(c)}">
      <div class="bh"><span class="cv">▼</span><span class="t">${esc(r0.cd)}</span><span style="color:#aab3c5">${esc(r0.g)}</span>
        <span class="s"><span>${G.length} refs</span><span class="h">Inv <b>${fmt0(sm.inv)}</b></span><span class="h">Trán <b>${fmt0(sm.tra)}</b></span><span>Total <b>${fmt0(sm.inv+sm.tra)}</b></span><span>Vta <b>${fmt0(sm.vta)}</b></span></span></div>
      ${tablaAncha(ST,{first:{k:'rc',l:'Referencia color'},w1:isMob()?150:290,tz,rows:G,sumLabel:`Subtotal · ${G.length} refs`,
        firstCell:o=>{const r=o.r;return `<td class="l"><div class="tcell">${thumb(r)}<div><a class="lk" data-ref="${r.i}">${esc(r.r7)}</a> <span class="mut">${esc(r.co)}</span>
          ${r.dv?' <span class="bdg dv">Devo</span>':''}${r.ln==='Icónico'?' <span class="bdg ic">Icónico</span>':''}</div></div></td>`;},
        extras:[
          {k:'fit',l:'FIT',w:78,cls:'l g0',cell:o=>`<td class="l g0">${esc(o.r.fit||'')}</td>`},
          {k:'dto',l:'Dscto',w:54,cell:o=>`<td title="${esc(o.r.ds)}">${o.r.dto==null?'':pct(o.r.dto)}</td>`},
          {k:'di',l:'Días prom',w:70,cell:o=>`<td class="mut">${o.r.di!=null?fmt0(o.r.di):''}</td>`},
          {k:'dias',l:'Días tda',w:62,cell:o=>`<td>${o.dias?fmt0(o.dias):''}</td>`}]})}</div>`;
  }
  el.innerHTML=html;
  $('#sinInv').addEventListener('change',e=>{ST.sinInv=e.target.checked;fillTie();renderTie();});
  bindVista(el,renderTie);bindSort(el,ST,renderTie);
  $('#tgAll').addEventListener('click',()=>{if(ST.closed.size)ST.closed.clear();else cats.forEach(c=>ST.closed.add(c));renderTie();});
  el.querySelectorAll('.bh').forEach(h=>h.addEventListener('click',()=>{const b=h.parentElement,c=b.dataset.c;b.classList.toggle('cl');if(b.classList.contains('cl'))ST.closed.add(c);else ST.closed.delete(c);}));
  onSortClick(el,ST,renderTie);syncScroll(el);
}
function renderTieMob(el,html,cats,grp,red){
  const builders=new Map();
  html=html.replace('<span class="note">','<span class="note" style="display:inline">');
  html+=`<div class="cnav">${cats.map(c=>{const G=grp.get(c);return `<a href="#" data-sec="${esc(c)}">${esc(G[0].r.cd)}<small>${G[0].r.g==='Femenino'?'F':G[0].r.g==='Masculino'?'M':''} ${G.length}</small></a>`;}).join('')}</div>
   <div class="mtools">${sortSel(ST,ORD_TIE)}
     <a class="lk" id="mExpT" style="font-size:11.5px">${ST.open.size?'Cerrar tallas':'Ver tallas de todas'}</a></div>`;
  const visibles=[];
  for(const c of cats){
    const G=grp.get(c),r0=G[0].r,sm=red(G);
    G.forEach(o=>{o.dias=diasST.get(ST.s+'|'+o.r.i)||0;o.sk={rc:o.r.rc,di:o.r.di||0,inv:o.inv,tra:o.tra,tot:o.tot,vta:o.vta};});
    sortRows(G,ST);
    const tz=[...new Set(G.flatMap(o=>Object.keys(o.z).map(Number)))].sort((a,b)=>a-b);
    const lim=ST.lim[c]||40,vis=G.slice(0,lim);
    html+=`<section class="msec" id="sec-${esc(c)}"><div class="msh"><span class="t">${esc(r0.cd)}</span><span class="g">${esc(r0.g)}</span>
      <span class="s">${G.length} refs · Total <b>${fmt0(sm.inv+sm.tra)}</b> · Vta <b>${fmt0(sm.vta)}</b></span></div><div class="mgrid">`+
      vis.map(o=>{const r=o.r,id=String(r.i);visibles.push(id);
        builders.set(id,()=>matriz(o,tz)+`<div class="mattr">${r.fit?`<div class="chip"><span>FIT</span><b>${esc(r.fit)}</b></div>`:''}${r.dto!=null?`<div class="chip"><span>Dscto</span><b>${pct(r.dto)}</b></div>`:''}${r.di!=null?`<div class="chip"><span>Días prom.</span><b>${fmt0(r.di)}</b></div>`:''}${o.dias?`<div class="chip"><span>Días tienda</span><b>${fmt0(o.dias)}</b></div>`:''}<a class="lk go2" data-ref="${r.i}">Ver en todas las tiendas →</a></div>`);
        const sub=[r.fit,r.dto!=null?'Dscto '+pct(r.dto):'',r.di!=null?fmt0(r.di)+' días':''].filter(Boolean).join(' · ');
        return `<div class="mc${ST.open.has(id)?' open':''}" data-id="${id}"><div class="mh">${thumb(r)}<div class="mt">
          <div class="nm">${esc(r.r7)} <span style="font-weight:400;color:var(--gris)">${esc(r.co)}</span>${r.dv?' <span class="bdg dv">Devo</span>':''}${r.ln==='Icónico'?' <span class="bdg ic">Icónico</span>':''}</div>
          <div class="sub">${esc(sub)}</div>${pills(o)}</div><span class="cv2">▼</span></div><div class="mb">${ST.open.has(id)?builders.get(id)():''}</div></div>`;}).join('')+'</div>'+
      (G.length>lim?`<button class="mmore" data-more="${esc(c)}">Ver ${Math.min(40,G.length-lim)} más de ${G.length-lim} restantes</button>`:'')+'</section>';
  }
  el.innerHTML=html;
  el.querySelectorAll('.mc').forEach(c=>{c._build=builders.get(c.dataset.id);});
  bindMob(el,ST,renderTie);bindVista(el,renderTie);
  const xt=$('#mExpT');if(xt)xt.addEventListener('click',()=>{if(ST.open.size)ST.open.clear();else visibles.forEach(id=>ST.open.add(id));const y=window.scrollY;renderTie();window.scrollTo(0,y);});
  $('#sinInv').addEventListener('change',e=>{ST.sinInv=e.target.checked;fillTie();renderTie();});
  const tg=$('#tgAll');if(tg)tg.remove();
  el.querySelectorAll('.cnav a').forEach(a=>a.addEventListener('click',e=>{e.preventDefault();const t=document.getElementById('sec-'+a.dataset.sec);if(t)t.scrollIntoView({behavior:'smooth',block:'start'});}));
  el.querySelectorAll('.mmore').forEach(b=>b.addEventListener('click',()=>{const c=b.dataset.more;ST.lim[c]=(ST.lim[c]||40)+40;const y=window.scrollY;renderTie();window.scrollTo(0,y);}));
}
function goRef(i){
  const r=R[i];SR.f={};SR.q=norm(r.r7);$('#qref').value=r.r7;if(r.tot<=0)SR.all=true;
  fillRef();showTab('ref');SR.sel=i;renderList();selRef(i,true);
}

// ---------- pestañas, hash y redimensionado
let tab='ref';
function showTab(t){
  tab=t;
  document.querySelectorAll('.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.tab===t));
  $('#tab-ref').hidden=t!=='ref';$('#tab-tie').hidden=t!=='tie';window.scrollTo(0,0);
}
document.querySelectorAll('.tabs button').forEach(b=>b.addEventListener('click',()=>{
  showTab(b.dataset.tab);
  if(b.dataset.tab==='tie'){renderTie();setHash('tienda',S[ST.s].p);}else{renderRef();if(SR.sel!=null)setHash('ref',R[SR.sel].rc);}
}));
function setHash(k,v){history.replaceState(null,'','#'+k+'='+encodeURIComponent(v));}
function readHash(){
  const m=location.hash.match(/^#(ref|tienda)=(.+)$/);if(!m)return false;
  const v=decodeURIComponent(m[2]);
  if(m[1]==='tienda'){const i=S.findIndex(s=>s.p===v);if(i>=0){showTab('tie');pickStore(i);return true;}}
  else{const i=R.findIndex(r=>r.rc===v);if(i>=0){goRef(i);return true;}}
  return false;
}
let mob=isMob(),rt;
window.addEventListener('resize',()=>{clearTimeout(rt);rt=setTimeout(()=>{setTop();if(isMob()!==mob){mob=isMob();if(tab==='tie')renderTie();else renderRef();}},150);});
// ---------- inicio
const big=S.map((s,i)=>[i,(byStore.get(i)||[]).reduce((a,f)=>a+f[3]+f[4],0)]).sort((a,b)=>b[1]-a[1]);
ST.s=big.length?big[0][0]:0;qst.value=S[ST.s].n;
fillRef();fillTie();
if(!readHash()){renderList();}
window.addEventListener('hashchange',readHash);
const ld=$('#loading');if(ld)ld.remove();
})();
</script>
</body>
</html>
"""


# ============================================================================
# SALIDA
# ============================================================================
def generar_html(datos, meta):
    payload = dict(meta=meta, stores=datos["stores"], refs=datos["refs"], tallas=datos["tallas"],
                   f=datos["f"], d=datos["d"])
    js = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return HTML_TEMPLATE.replace("/*__DATA__*/", js)


def main():
    ap = argparse.ArgumentParser(description="Genera index.html del dashboard RIFLE Inventario vs Tránsito vs Venta")
    ap.add_argument("--excel", default=RUTA_EXCEL)
    ap.add_argument("--devo", default=RUTA_DEVO)
    ap.add_argument("--tiendas", default=RUTA_TIENDAS)
    ap.add_argument("--fits", default=RUTA_FITS)
    ap.add_argument("--dcto", default=RUTA_DCTO)
    ap.add_argument("--out", default=CARPETA_SALIDA, help="Carpeta donde se escribe index.html")
    a = ap.parse_args()

    t0 = time.time()
    a.out = os.path.abspath(a.out)
    if not os.path.isdir(a.out):
        raise FileNotFoundError(
            f"No encontré la carpeta del repositorio: {a.out}\n"
            "  Rutas revisadas: " + " | ".join(c.replace("{HOME}", os.path.expanduser("~")) for c in CARPETAS_SALIDA) + "\n"
            "  Clona el repo con GitHub Desktop en una de esas rutas o córrelo así:\n"
            '  python generar_dashboard.py --out "C:\\ruta\\Inventarios_Transitos_Ventas"')
    if not os.path.isdir(os.path.join(a.out, ".git")):
        raise FileNotFoundError(
            f"{a.out} no es el repositorio clonado (no tiene carpeta .git). No se escribe nada ahí.\n"
            "  Usa --out con la carpeta que clonó GitHub Desktop (Repository > Show in Explorer).")
    log(f"Salida: {a.out}")
    x = leer_excel_principal(a.excel)
    devo = leer_devo(a.devo)
    tiendas = leer_tiendas(a.tiendas)
    fits = leer_fits(a.fits)
    dcto_ext = leer_dcto_externo(a.dcto, x["homol"])
    datos = construir(x, devo, tiendas, fits, dcto_ext)
    generar_miniaturas(datos["refs"], a.out)

    mtime = dt.datetime.fromtimestamp(os.path.getmtime(resolver_ruta(a.excel)))
    meta = dict(excel=f"{mtime:%d/%m/%Y %H:%M}", gen=f"{dt.datetime.now():%d/%m/%Y %H:%M}",
                thumbs=GENERAR_MINIATURAS,
                tot=datos["tot"], ctrl=datos["ctrl"], sin=datos["sin"])
    os.makedirs(a.out, exist_ok=True)
    destino = os.path.join(a.out, "index.html")
    with open(destino, "w", encoding="utf-8") as fh:
        fh.write(generar_html(datos, meta))
    log(f"OK -> {destino} ({os.path.getsize(destino) / 1e6:.1f} MB) en {time.time() - t0:.0f} s")
    log("Siguiente paso: GitHub Desktop -> Commit to main -> Push origin")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:  # mensaje claro en la terminal de VS Code
        log(f"ERROR: {e}")
        raise
