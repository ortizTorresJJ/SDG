"""
GENERADOR DE ACTAS  (gdi-gpd-f029)
------------------------------------------------------------------
Lee un TXT con UNA o VARIAS reuniones y genera un Excel por reunión.

Uso:
    python generar_actas.py                       -> usa datos_reunion.txt
    python generar_actas.py mi_archivo.txt
    python generar_actas.py --sin-imagenes        -> no pide pantallazos
    python generar_actas.py --inspeccionar        -> muestra celdas de la plantilla
                                                     (para ajustar coordenadas)
Requisitos:  pip install openpyxl pillow
"""

import argparse
import difflib
import hashlib
import io
import os
import re
import sys
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment

# =================================================================
# CONFIGURACIÓN
# =================================================================
BASE_DIR = Path(__file__).resolve().parent

RUTA_TXT = BASE_DIR / "datos_reunion.txt"
RUTA_PLANTILLA = BASE_DIR / "gdi-gpd-f029_v7_light.xlsx"
RUTA_LOGO = BASE_DIR / "LogoSDG.jpg"
CARPETA_SALIDA = BASE_DIR / "actas_generadas"

# Nombre de los archivos: Doc{N}_{Mes}_{ID_FORMATO}_{nombre-de-la-reunion}.xlsx
ID_FORMATO = "gdi-gpd-f029_v7_RPA"
LARGO_MAX_NOMBRE = 60          # caracteres máximos del nombre de la reunión en el archivo

# Valores por defecto (los mismos del bot)
VALORES_POR_DEFECTO = {
    "lugar": "Microsoft Teams",
    "dependencia": "SGL - DGDL",
    "modalidad": "Virtual",
}
CAMPOS_OBLIGATORIOS = {
    "objeto": "Objeto",
    "fecha": "Fecha (DD/MM/AAAA)",
    "hora_inicio": "Hora de inicio (HH:MM)",
    "hora_fin": "Hora de finalización (HH:MM)",
}

# Coordenadas de la plantilla (fila, columna)
CELDA_OBJETO = (2, 3)
CELDA_FECHA = (3, 3)
CELDA_LUGAR = (5, 3)
CELDA_DEPENDENCIA = (7, 3)
CELDA_HORA_INICIO = (3, 7)
CELDA_HORA_FIN = (5, 7)
CELDA_DESARROLLO = (25, 1)   # Si en tu plantilla es A18, cámbialo a (18, 1)

# Compromisos (columnas)
COL_COMP_NUM, COL_COMP_ACTIVIDAD, COL_COMP_RESPONSABLE, COL_COMP_FECHA = 1, 2, 16, 17

# Asistentes: filas 10 a 18 (9 personas como máximo)
ASISTENTES_FILA_INICIO = 10
ASISTENTES_FILA_FIN = 18
# Columnas de la tabla. El script las detecta leyendo los encabezados que
# están justo encima de la fila 10; si no los encuentra usa este orden (A..P).
# Las columnas sin dato (tipo/número de documento, nombre identitario) quedan en blanco.
ASISTENTES_COLUMNAS_POR_DEFECTO = {
    "tipo_documento": 1,      # A  TIPO DE DOCUMENTO
    "numero_documento": 2,    # B  NÚMERO DE DOCUMENTO
    "nombre": 3,              # C  NOMBRES Y APELLIDOS
    "nombre_identitario": 4,  # D  NOMBRE IDENTITARIO
    "entidad": 5,             # E  ENTIDAD
    "dependencia": 6,         # F  DEPENDENCIA
    "asesor": 7,              # G  ASESOR
    "directivo": 8,           # H  DIRECTIVO
    "profesional": 9,         # I  PROFESIONAL
    "tecnico": 10,            # J  TÉCNICO/ TECNÓLOGO
    "auxiliar": 11,           # K  AUXILIAR
    "carrera": 12,            # L  CARRERA
    "provisional": 13,        # M  PROVISIONAL
    "libre": 14,              # N  LIBRE NOMB.
    "contratista": 15,        # O  CONTRATISTA
    "correo": 16,             # P  CORREO ELECTRÓNICO - TELÉFONO
}
MARCA_X = "X"

# Pantallazo de evidencia
ANCHO_MAX_IMAGEN_PX = 600
ALTO_MAX_IMAGEN_PX = 340

# =================================================================
# LISTADO DE PERSONAS
# =================================================================
PERSONAS = [
    # nombre, entidad, dependencia, cargo, vinculación, correo
    ("Angie Natali Quintero Jimenez", "SDG", "DGDL", "Profesional", "Contratista", "natali.quintero@gobiernobogota.gov.co"),
    ("Hada Natalia Ange Cruz", "SDG", "DGDL", "Profesional", "Contratista", "hada.angel@gobiernobogota.gov.co"),
    ("Fredy Giovanny Alayon Garcia", "SDG", "DGDL", "Profesional", "Carrera", "fredy.alayon@gobiernobogota.gov.co"),
    ("Juan José Ortiz Torres", "SDG", "Gestión local", "Profesional", "Contratista", "juanj.ortiz@gobiernobogota.gov.co"),
    ("Enith Lorena Castellanos García", "SDG", "Gestión local", "Profesional", "Contratista", "enith.castellanos@gobiernobogota.gov.co"),
    ("Catalina Hernandez Vera", "SDG", "DGDL", "Profesional", "Contratista", "catalina.hernandez@gobiernobogota.gov.co"),
    ("Francisco Javier Pizarro", "SDG", "FDLK", "Profesional", "", "francisco.pizarro@gobiernobogota.gov.co"),
    ("Gustavo Adolfo Escobar Torres", "SDG", "DGDL", "Profesional", "Contratista", "gustavoa.escobar@gobiernobogota.gov.co"),
    ("Eliana Paola Muñoz Vera", "SDG", "Gestión local", "Profesional", "Contratista", "eliana.munoz@gobiernobogota.gov.co"),
    ("Diego Roldan", "SDG", "DGDL", "Profesional", "Contratista", "diego.roldan@gobiernobogota.gov.co"),
    ("Carlos Cesar Wilches Benitez", "SDG", "DTI", "Profesional", "Contratista", "carlos.wilches@gobiernobogota.gov.co"),
    ("Johan Manuel Aguirre Galeano", "", "", "Profesional", "", "johan.aguirre@gobiernobogota.gov.co"),
    ("Claudia Judith Rodriguez Ladino", "SDG", "DTI", "Profesional", "Carrera", "Judith.Rodriguez@gobiernobogota.gov.co"),
    ("Edgar Junio Carsto Escoria", "SDG", "DTI", "Profesional", "Contratista", "edgar.escorcia@gobiernobogota.gov.co"),
    ("Luis Alejandro Vargas Ruiz", "SDG", "DTI", "Profesional", "Carrera", "alejandro.vargas@gobiernobogota.gov.co"),
]
PERSONAS = [
    dict(zip(("nombre", "entidad", "dependencia", "cargo", "vinculacion", "correo"), p))
    for p in PERSONAS
]


# =================================================================
# UTILIDADES
# =================================================================
def normalizar(texto):
    """minúsculas, sin tildes, sin signos."""
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = re.sub(r"[^a-z0-9@._ ]", " ", texto.lower())
    return re.sub(r"\s+", " ", texto).strip()


def nombre_con_guiones(texto, largo=LARGO_MAX_NOMBRE):
    """'Seguimiento contratos SIPSE' -> 'Seguimiento-contratos-SIPSE' (sin tildes ni símbolos)."""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    palabras = re.findall(r"[A-Za-z0-9]+", t)
    resultado = ""
    for p in palabras:                      # corta por palabras completas
        candidato = f"{resultado}-{p}" if resultado else p
        if len(candidato) > largo:
            break
        resultado = candidato
    return resultado or "reunion"


def siguiente_consecutivo(carpeta):
    """Siguiente número de Doc según los Excel que ya existen en la carpeta."""
    numeros = [int(m.group(1)) for f in carpeta.glob("*.xlsx")
               if (m := re.match(r"Doc(\d+)_", f.name, re.IGNORECASE))]
    return max(numeros, default=len(list(carpeta.glob("*.xlsx")))) + 1


def pedir_mes(valor=None):
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    from datetime import date
    por_defecto = meses[date.today().month - 1]
    mes = valor or input(f"\n🗓  Mes para el nombre de los archivos (ENTER = {por_defecto}): ").strip()
    mes = re.sub(r"[^A-Za-z0-9]", "", nombre_con_guiones(mes or por_defecto))
    return mes[:1].upper() + mes[1:]


def slug(texto, largo=40):
    t = normalizar(texto).replace(" ", "_")
    return re.sub(r"[^a-z0-9_]", "", t)[:largo].strip("_") or "reunion"


def _puntaje_token(t, tokens_p):
    """1 si la palabra coincide exacta, 0.6 si es parecida (errores de transcripción)."""
    if t in tokens_p:
        return 1.0
    if len(t) > 3 and any(difflib.SequenceMatcher(None, t, tp).ratio() >= 0.85 for tp in tokens_p):
        return 0.6
    return 0.0


def buscar_persona(nombre):
    """Devuelve (persona | None, aviso | None). Tolera nombres incompletos,
    sin tildes y pequeños errores de transcripción."""
    tokens = [t for t in normalizar(nombre).split() if len(t) > 1]
    if not tokens:
        return None, None

    puntajes = []
    for p in PERSONAS:
        tokens_p = normalizar(p["nombre"]).split()
        puntajes.append((sum(_puntaje_token(t, tokens_p) for t in tokens), p))
    puntajes.sort(key=lambda x: x[0], reverse=True)
    mejor, persona = puntajes[0]
    segundo = puntajes[1][0] if len(puntajes) > 1 else 0

    if mejor >= 1.6 and mejor > segundo:
        return persona, None
    if mejor == 1 and len(tokens) == 1 and segundo < 1:
        return persona, f"'{nombre}' se asoció a '{persona['nombre']}' solo por un nombre. Verifícalo."
    if mejor >= 1 and mejor == segundo:
        empatados = [p["nombre"] for s, p in puntajes if s == mejor]
        return None, f"'{nombre}' es ambiguo ({', '.join(empatados)}). Se deja como externo."
    return None, None


# =================================================================
# LECTURA DEL TXT (una o varias reuniones)
# =================================================================
MAPA_CLAVES = {
    "objeto": "objeto",
    "fecha": "fecha",
    "lugar": "lugar",
    "dependencia": "dependencia",
    "hora de inicio": "hora_inicio",
    "hora inicio": "hora_inicio",
    "hora de finalizacion": "hora_fin",
    "hora de fin": "hora_fin",
    "hora fin": "hora_fin",
    "modalidad": "modalidad",
}
RE_SECCION = re.compile(r"^=+\s*(.+?)\s*=+$")


def _reunion_vacia():
    return {"asistentes": [], "compromisos": [], "_desarrollo": []}


def _tiene_contenido(r):
    return any(k for k in r if not k.startswith("_") and r[k]) or r["_desarrollo"]


def leer_reuniones(ruta):
    ruta = Path(ruta)
    if not ruta.exists():
        print(f"ERROR: No encontré el archivo '{ruta}'.")
        return []

    reuniones, actual, seccion = [], _reunion_vacia(), None

    def cerrar():
        nonlocal actual
        if _tiene_contenido(actual):
            reuniones.append(actual)
        actual = _reunion_vacia()

    for linea_cruda in ruta.read_text(encoding="utf-8-sig").splitlines():
        linea = linea_cruda.strip()
        m = RE_SECCION.match(linea)
        if m:
            nombre = normalizar(m.group(1))
            if nombre.startswith("reunion") or nombre.startswith("fin reunion"):
                cerrar(); seccion = None
            elif nombre.startswith("informacion general"):
                # Si llega otra INFO GENERAL sin separador, es una reunión nueva
                if _tiene_contenido(actual):
                    cerrar()
                seccion = "INFO"
            elif nombre.startswith("asistentes"):
                seccion = "ASISTENTES"
            elif nombre.startswith("desarrollo"):
                seccion = "DESARROLLO"
            elif nombre.startswith("compromisos"):
                seccion = "COMPROMISOS"
            continue

        if seccion == "DESARROLLO":
            actual["_desarrollo"].append(linea)      # conserva párrafos
            continue
        if not linea or linea.startswith("#"):
            continue

        if seccion == "INFO" and ":" in linea:
            clave, valor = linea.split(":", 1)
            clave = normalizar(clave)
            if clave in MAPA_CLAVES:
                actual[MAPA_CLAVES[clave]] = valor.strip()

        elif seccion == "ASISTENTES":
            partes = [p.strip() for p in linea.lstrip("-•* ").split("|")]
            actual["asistentes"].append({
                "nombre": partes[0],
                "dependencia": partes[1] if len(partes) > 1 else "",
                "cargo": partes[2] if len(partes) > 2 else "",
                "correo": partes[3] if len(partes) > 3 else "",
            })

        elif seccion == "COMPROMISOS":
            partes = [p.strip() for p in linea.split("|")]
            if len(partes) >= 3 and normalizar(partes[0]) != "actividad":
                actual["compromisos"].append(
                    {"actividad": partes[0], "responsable": partes[1], "fecha": partes[2]})
            elif len(partes) == 2:
                actual["compromisos"].append(
                    {"actividad": partes[0], "responsable": partes[1], "fecha": "Por definir"})
    cerrar()

    for r in reuniones:
        r["desarrollo"] = "\n".join(r.pop("_desarrollo")).strip()
    return reuniones


def completar_datos(reunion, numero, total):
    """Aplica valores por defecto, pide en consola lo obligatorio que falte
    y cruza asistentes con el listado de personas."""
    for clave, valor in VALORES_POR_DEFECTO.items():
        if not reunion.get(clave):
            reunion[clave] = valor

    faltantes = [k for k in CAMPOS_OBLIGATORIOS if not reunion.get(k)]
    if faltantes:
        print(f"\n⚠  Reunión {numero}/{total} ('{reunion.get('objeto', 'sin objeto')}') tiene datos faltantes:")
        for k in faltantes:
            reunion[k] = input(f"   {CAMPOS_OBLIGATORIOS[k]}: ").strip()

    if reunion.get("fecha") and not re.fullmatch(r"\d{2}/\d{2}/\d{4}", reunion["fecha"]):
        print(f"   ⚠ La fecha '{reunion['fecha']}' no está en formato DD/MM/AAAA.")

    # Asistentes: enriquecer con la lista y eliminar duplicados
    enriquecidos, vistos = [], set()
    for a in reunion["asistentes"]:
        persona, aviso = buscar_persona(a["nombre"])
        if aviso:
            print(f"   ⚠ {aviso}")
        if persona:
            fila = {**persona, "en_lista": True}
        else:
            fila = {"nombre": a["nombre"], "entidad": "", "dependencia": a["dependencia"],
                    "cargo": a["cargo"], "vinculacion": "", "correo": a["correo"], "en_lista": False}
        clave = normalizar(fila["nombre"])
        if clave not in vistos:
            vistos.add(clave)
            enriquecidos.append(fila)
    reunion["asistentes"] = enriquecidos
    return reunion


# =================================================================
# ESCRITURA EN EXCEL
# =================================================================
def rango_de(ws, fila, col):
    for rango in ws.merged_cells.ranges:
        if rango.min_row <= fila <= rango.max_row and rango.min_col <= col <= rango.max_col:
            return rango
    return None


def escribir(ws, fila, col, valor, alineacion=None):
    celda = ws.cell(row=fila, column=col)
    if isinstance(celda, MergedCell):
        r = rango_de(ws, fila, col)
        celda = ws.cell(row=r.min_row, column=r.min_col)
    celda.value = valor
    if alineacion:
        celda.alignment = alineacion


def texto_celda(ws, fila, col):
    v = ws.cell(row=fila, column=col).value
    return normalizar(v) if isinstance(v, str) else ""


def marcar_modalidad(ws, modalidad):
    objetivo = normalizar(modalidad)
    for row in ws.iter_rows(min_row=1, max_row=15, min_col=7):
        for cell in row:
            if not isinstance(cell.value, str) or "___" not in cell.value:
                continue
            val = normalizar(cell.value)
            for opcion, etiqueta in (("presencial", "Presencial"), ("virtual", "Virtual"),
                                     ("mixta", "Mixta"), ("telefonica", "Telefónica")):
                if opcion in val and opcion in objetivo:
                    escribir(ws, cell.row, cell.column, f"__X__ {etiqueta}")


# Palabras clave de los encabezados de la tabla de asistentes (sin tildes)
CLAVES_ENCABEZADO = [
    ("tipo_documento", ("tipo de documento",)),
    ("numero_documento", ("numero de documento",)),
    ("nombre_identitario", ("identitario",)),
    ("nombre", ("apellidos",)),
    ("entidad", ("entidad",)),
    ("dependencia", ("dependencia",)),
    ("asesor", ("asesor",)),
    ("directivo", ("directivo",)),
    ("profesional", ("profesional",)),
    ("tecnico", ("tecnico", "tecnologo")),
    ("auxiliar", ("auxiliar",)),
    ("carrera", ("carrera",)),
    ("provisional", ("provisional",)),
    ("libre", ("libre",)),
    ("contratista", ("contratista",)),
    ("correo", ("correo",)),
]


def detectar_columnas_asistentes(ws):
    """Lee los encabezados en las 3 filas sobre ASISTENTES_FILA_INICIO.
    Lo que no encuentre lo toma de ASISTENTES_COLUMNAS_POR_DEFECTO."""
    columnas = {}
    for fila in range(ASISTENTES_FILA_INICIO - 1, max(0, ASISTENTES_FILA_INICIO - 4), -1):
        for col in range(1, ws.max_column + 1):
            t = texto_celda(ws, fila, col)
            if not t or ":" in str(ws.cell(row=fila, column=col).value):
                continue  # ignora etiquetas tipo "Dependencia:" del encabezado del acta
            for campo, palabras in CLAVES_ENCABEZADO:
                if campo not in columnas and any(p in t for p in palabras):
                    columnas[campo] = col
                    break
    detectadas = len(columnas)
    if detectadas < 5:   # no parece la tabla: usar el orden por defecto
        return dict(ASISTENTES_COLUMNAS_POR_DEFECTO), 0
    for campo, col in ASISTENTES_COLUMNAS_POR_DEFECTO.items():
        columnas.setdefault(campo, col)
    return columnas, detectadas


def _clasificar(texto):
    """Convierte 'Profesional', 'Técnico', 'Libre nombramiento'... en la columna donde va la X."""
    t = normalizar(texto)
    for campo, palabras in CLAVES_ENCABEZADO[6:15]:   # asesor .. contratista
        if any(p in t for p in palabras):
            return campo
    return None


def escribir_asistentes(ws, asistentes):
    """Escribe en las filas 10-18. Retorna texto para el desarrollo si hay más
    asistentes que filas disponibles."""
    if not asistentes:
        return ""
    cols, _ = detectar_columnas_asistentes(ws)
    capacidad = ASISTENTES_FILA_FIN - ASISTENTES_FILA_INICIO + 1
    centrado = Alignment(horizontal="center", vertical="center")
    ajuste = Alignment(wrap_text=True, vertical="center")

    for i, a in enumerate(asistentes[:capacidad]):
        f = ASISTENTES_FILA_INICIO + i
        escribir(ws, f, cols["nombre"], a["nombre"], ajuste)
        escribir(ws, f, cols["entidad"], a.get("entidad", ""), centrado)
        escribir(ws, f, cols["dependencia"], a.get("dependencia", ""), ajuste)
        escribir(ws, f, cols["correo"], a.get("correo", ""), ajuste)
        datos = re.split(r"[,;/]", f"{a.get('cargo', '')},{a.get('vinculacion', '')}")
        for dato in datos:   # ej. "Profesional, Contratista" -> dos X
            campo = _clasificar(dato) if dato.strip() else None
            if campo:
                escribir(ws, f, cols[campo], MARCA_X, centrado)
        # tipo_documento, numero_documento y nombre_identitario quedan en blanco

    sobrantes = asistentes[capacidad:]
    if sobrantes:
        print(f"   ⚠ Solo caben {capacidad} asistentes (filas {ASISTENTES_FILA_INICIO}-"
              f"{ASISTENTES_FILA_FIN}); {len(sobrantes)} se agregan al texto del desarrollo.")
        return "Otros asistentes: " + "; ".join(_desc(a) for a in sobrantes) + "\n\n"
    return ""


def _desc(a):
    extra = " - ".join(x for x in (a.get("dependencia"), a.get("cargo")) if x)
    return f"{a['nombre']} ({extra})" if extra else a["nombre"]


def escribir_compromisos(ws, compromisos):
    fila_header = None
    for row in ws.iter_rows(min_row=1):
        for cell in row:
            if isinstance(cell.value, str) and "ACTIVIDAD" in cell.value.upper():
                fila_header = cell.row
                break
        if fila_header:
            break
    if not fila_header:
        print("   ⚠ No encontré el encabezado 'ACTIVIDAD' de compromisos.")
        return
    for i, c in enumerate(compromisos):
        f = fila_header + 1 + i
        escribir(ws, f, COL_COMP_NUM, i + 1)
        escribir(ws, f, COL_COMP_ACTIVIDAD, c["actividad"], Alignment(wrap_text=True, vertical="center"))
        escribir(ws, f, COL_COMP_RESPONSABLE, c["responsable"], Alignment(wrap_text=True, vertical="center"))
        escribir(ws, f, COL_COMP_FECHA, c["fecha"], Alignment(horizontal="center", vertical="center"))


def _ancho_px(ws, col):
    from openpyxl.utils import get_column_letter
    w = ws.column_dimensions[get_column_letter(col)].width or 8.43
    return int(w * 7 + 5)


def insertar_evidencia(ws, imagen_pil):
    """Pone el pantallazo en la última fila del bloque de desarrollo/conclusiones,
    agrandando esa fila para que la imagen no tape el texto ni los compromisos."""
    fila, col = CELDA_DESARROLLO
    r = rango_de(ws, fila, col)
    ultima_fila = r.max_row if r else fila
    c_ini, c_fin = (r.min_col, r.max_col) if r else (col, col + 10)

    buffer = io.BytesIO()
    imagen_pil.save(buffer, format="PNG")   # en memoria, no se guarda en disco
    buffer.seek(0)
    img = XLImage(buffer)
    ancho_bloque = sum(_ancho_px(ws, c) for c in range(c_ini, c_fin + 1))
    escala = min(1.0, ANCHO_MAX_IMAGEN_PX / img.width, (ancho_bloque - 20) / img.width,
                 ALTO_MAX_IMAGEN_PX / img.height)
    img.width, img.height = int(img.width * escala), int(img.height * escala)

    # Se agranda la última fila del bloque para que quepa la imagen (puntos = px * 0.75)
    alto_actual = ws.row_dimensions[ultima_fila].height or 15
    ws.row_dimensions[ultima_fila].height = alto_actual + img.height * 0.75 + 10

    # Centrar horizontalmente dentro del bloque
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import pixels_to_EMU

    desplaz = max(0, (ancho_bloque - img.width) // 2)
    col_anc = c_ini
    while col_anc < c_fin and desplaz > _ancho_px(ws, col_anc):
        desplaz -= _ancho_px(ws, col_anc)
        col_anc += 1
    alto_fila_px = int((ws.row_dimensions[ultima_fila].height or 15) / 0.75)
    off_y = max(0, alto_fila_px - img.height - 8)
    marker = AnchorMarker(col=col_anc - 1, colOff=pixels_to_EMU(desplaz),
                          row=ultima_fila - 1, rowOff=pixels_to_EMU(off_y))
    img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(
        pixels_to_EMU(img.width), pixels_to_EMU(img.height)))
    ws.add_image(img)


def generar_acta(reunion, ruta_salida, evidencia=None):
    wb = openpyxl.load_workbook(RUTA_PLANTILLA)
    ws = wb.active

    escribir(ws, *CELDA_OBJETO, reunion.get("objeto", ""))
    escribir(ws, *CELDA_FECHA, reunion.get("fecha", ""))
    escribir(ws, *CELDA_LUGAR, reunion.get("lugar", ""))
    escribir(ws, *CELDA_DEPENDENCIA, reunion.get("dependencia", ""))
    escribir(ws, *CELDA_HORA_INICIO, f"Hora de inicio: {reunion.get('hora_inicio', '')}")
    escribir(ws, *CELDA_HORA_FIN, f"Hora de finalización: {reunion.get('hora_fin', '')}")
    marcar_modalidad(ws, reunion.get("modalidad", ""))

    prefijo = escribir_asistentes(ws, reunion["asistentes"])
    escribir(ws, *CELDA_DESARROLLO, prefijo + reunion.get("desarrollo", ""),
             Alignment(wrap_text=True, vertical="top"))
    escribir_compromisos(ws, reunion["compromisos"])

    if RUTA_LOGO.exists():
        logo = XLImage(str(RUTA_LOGO))
        ws.add_image(logo, "A1")

    if evidencia is not None:
        insertar_evidencia(ws, evidencia)

    wb.save(ruta_salida)


# =================================================================
# PANTALLAZO DESDE EL PORTAPAPELES
# =================================================================
def _leer_portapapeles():
    try:
        from PIL import ImageGrab, Image
    except ImportError:
        print("   (Instala Pillow: pip install pillow)")
        return None
    try:
        contenido = ImageGrab.grabclipboard()
    except Exception as e:
        print(f"   No pude leer el portapapeles: {e}")
        return None
    if contenido is None:
        return None
    if isinstance(contenido, list):          # copiaste un archivo desde el Explorador
        for ruta in contenido:
            if str(ruta).lower().endswith((".png", ".jpg", ".jpeg", ".bmp", ".gif")):
                return Image.open(ruta)
        return None
    return contenido


def pedir_evidencia(numero, total, objeto, hash_anterior):
    """Pide el pantallazo. Devuelve (imagen | None, hash). No guarda nada en disco."""
    from PIL import Image
    print(f"\n📸 Evidencia para la reunión {numero}/{total}: {objeto[:70]}")
    print("   1) Copia el pantallazo (Win+Shift+S o ImprPant).")
    print("   2) Vuelve aquí y presiona ENTER.")
    print("   También puedes arrastrar un archivo de imagen aquí, o escribir 'n' para omitir.")
    while True:
        resp = input("   > ").strip().strip('"').strip("'")
        if resp.lower() in ("n", "no", "omitir", "s"):
            print("   Sin evidencia para esta reunión.")
            return None, hash_anterior
        img = None
        if resp and Path(resp).exists():
            img = Image.open(resp)
        else:
            img = _leer_portapapeles()
        if img is None:
            print("   No hay ninguna imagen en el portapapeles. Copia el pantallazo y presiona ENTER (o 'n').")
            continue

        img = img.convert("RGB")
        h = hashlib.md5(img.tobytes()).hexdigest()
        if h == hash_anterior:
            r = input("   ⚠ Es la MISMA imagen de la reunión anterior. ¿Usarla igual? (s/N): ").strip().lower()
            if r != "s":
                print("   Copia el nuevo pantallazo y presiona ENTER (o 'n').")
                continue
        print(f"   ✔ Imagen capturada ({img.width}x{img.height}).")
        return img, h


# =================================================================
# INSPECCIÓN DE LA PLANTILLA
# =================================================================
def inspeccionar_plantilla():
    wb = openpyxl.load_workbook(RUTA_PLANTILLA)
    ws = wb.active
    print(f"Hoja: {ws.title} | filas: {ws.max_row} | columnas: {ws.max_column}\n")
    for row in ws.iter_rows():
        for c in row:
            if c.value not in (None, "") and not isinstance(c, MergedCell):
                r = rango_de(ws, c.row, c.column)
                txt = str(c.value).replace("\n", " ")[:70]
                print(f"  {c.coordinate:<7} fila={c.row:<3} col={c.column:<3} "
                      f"{'[' + str(r) + ']' if r else '':<14} {txt}")
    cols, n = detectar_columnas_asistentes(ws)
    from openpyxl.utils import get_column_letter
    origen = f"{n} encabezados detectados" if n else "orden por defecto (no se detectaron encabezados)"
    print(f"\nAsistentes filas {ASISTENTES_FILA_INICIO}-{ASISTENTES_FILA_FIN}, columnas ({origen}):")
    for campo, col in sorted(cols.items(), key=lambda x: x[1]):
        print(f"  {get_column_letter(col):<3} {campo}")


# =================================================================
# PRINCIPAL
# =================================================================
def main():
    ap = argparse.ArgumentParser(description="Genera actas en Excel desde un TXT.")
    ap.add_argument("txt", nargs="?", default=str(RUTA_TXT))
    ap.add_argument("--sin-imagenes", action="store_true", help="No pedir pantallazos")
    ap.add_argument("--inspeccionar", action="store_true", help="Mostrar celdas de la plantilla")
    ap.add_argument("--mes", help="Mes para el nombre de los archivos (ej. Nov)")
    args = ap.parse_args()

    if not RUTA_PLANTILLA.exists():
        print(f"ERROR: No encontré la plantilla '{RUTA_PLANTILLA}'.")
        sys.exit(1)
    if args.inspeccionar:
        inspeccionar_plantilla()
        return

    reuniones = leer_reuniones(args.txt)
    if not reuniones:
        print("No se encontraron reuniones en el TXT.")
        sys.exit(1)

    total = len(reuniones)
    print(f"Se encontraron {total} reunión(es) en '{Path(args.txt).name}'.")
    CARPETA_SALIDA.mkdir(exist_ok=True)
    mes = pedir_mes(args.mes)

    hash_anterior, generados = None, []
    for i, r in enumerate(reuniones, 1):
        completar_datos(r, i, total)
        en_lista = sum(a["en_lista"] for a in r["asistentes"])
        print(f"\n── Reunión {i}/{total}: {r['objeto'][:70]}")
        print(f"   Asistentes: {len(r['asistentes'])} ({en_lista} del listado, "
              f"{len(r['asistentes']) - en_lista} externos) | Compromisos: {len(r['compromisos'])}")

        evidencia = None
        if not args.sin_imagenes:
            evidencia, hash_anterior = pedir_evidencia(i, total, r["objeto"], hash_anterior)

        consecutivo = siguiente_consecutivo(CARPETA_SALIDA)
        salida = CARPETA_SALIDA / (f"Doc{consecutivo}_{mes}_{ID_FORMATO}_"
                                   f"{nombre_con_guiones(r['objeto'])}.xlsx")
        try:
            generar_acta(r, salida, evidencia)
            generados.append(salida)
            print(f"   ✔ Generada: {salida.name}")
        except PermissionError:
            print(f"   ✖ No pude guardar '{salida.name}'. ¿Está abierto en Excel? Ciérralo y vuelve a correr.")
        except Exception as e:
            import traceback
            print(f"   ✖ Error en la reunión {i}: {e}\n{traceback.format_exc()}")

    print(f"\nListo: {len(generados)}/{total} actas en '{CARPETA_SALIDA}'.")


if __name__ == "__main__":
    main()