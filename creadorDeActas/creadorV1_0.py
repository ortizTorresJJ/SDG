import openpyxl
from openpyxl.styles import Alignment
from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.image import Image
import os

# ---------------------------------------------------------
# NUEVA FUNCIÓN: LEER EL ARCHIVO TXT
# ---------------------------------------------------------
def leer_datos_txt(ruta_archivo="C:/Users/Pc/OneDrive/Proyectos/Conmigo/creadorDeActas/datos_reunion.txt"):
    datos = {
        "compromisos": [],
        "desarrollo": ""
    }
    
    # Mapeo para traducir lo que escribes en el TXT a las llaves del diccionario
    mapa_claves = {
        "objeto": "objeto",
        "fecha": "fecha",
        "lugar": "lugar",
        "dependencia": "dependencia",
        "hora de inicio": "hora_inicio",
        "hora de finalización": "hora_fin",
        "modalidad": "modalidad"
    }

    if not os.path.exists(ruta_archivo):
        print(f"ERROR: No encontré el archivo '{ruta_archivo}'.")
        return None

    with open(ruta_archivo, "r", encoding="utf-8") as f:
        lines = f.readlines()

    seccion_actual = None
    buffer_desarrollo = []

    for linea in lines:
        linea = linea.strip()
        
        # Detectar cambio de sección
        if linea == "=== INFORMACION GENERAL ===":
            seccion_actual = "INFO"
            continue
        elif linea == "=== DESARROLLO ===":
            seccion_actual = "DESARROLLO"
            continue
        elif linea == "=== COMPROMISOS ===":
            seccion_actual = "COMPROMISOS"
            continue
        
        if not linea: continue # Saltar líneas vacías (excepto en desarrollo, ver lógica abajo)

        # Lógica según la sección
        if seccion_actual == "INFO":
            if ":" in linea:
                clave, valor = linea.split(":", 1)
                clave_limpia = clave.strip().lower()
                valor_limpio = valor.strip()
                
                if clave_limpia in mapa_claves:
                    datos[mapa_claves[clave_limpia]] = valor_limpio

        elif seccion_actual == "DESARROLLO":
            # Para el desarrollo, queremos mantener los párrafos, así que usamos la línea original
            # pero necesitamos saber que estamos dentro del bucle, así que recuperamos la línea con saltos
            # Nota: iteramos sobre 'lines' original arriba, pero aquí 'linea' tiene strip.
            # Mejor estrategia: Acumular texto.
            buffer_desarrollo.append(linea)

        elif seccion_actual == "COMPROMISOS":
            if linea.startswith("#"): continue # Ignorar comentarios
            parts = linea.split("|")
            if len(parts) >= 3:
                datos["compromisos"].append({
                    "actividad": parts[0].strip(),
                    "responsable": parts[1].strip(),
                    "fecha": parts[2].strip()
                })

    # Unir el desarrollo con saltos de línea
    datos["desarrollo"] = "\n".join(buffer_desarrollo)
    
    return datos

# ---------------------------------------------------------
# TU FUNCIÓN GENERADORA (Con tus ajustes)
# ---------------------------------------------------------
def generar_acta_final(datos_reunion, ruta_plantilla="gdi-gpd-f029_v7_light.xlsx", ruta_salida="Doc1 gdi-gpd-f029_v7_RPA.xlsx"):
    try:
        wb = openpyxl.load_workbook(ruta_plantilla)
        ws = wb.active

        def escribir_seguro(fila, columna, valor, alineacion=None):
            celda = ws.cell(row=fila, column=columna)
            if isinstance(celda, MergedCell):
                for rango in ws.merged_cells.ranges:
                    if celda.coordinate in rango:
                        celda_madre = ws.cell(row=rango.min_row, column=rango.min_col)
                        celda_madre.value = valor
                        if alineacion: celda_madre.alignment = alineacion
                        return
            else:
                celda.value = valor
                if alineacion: celda.alignment = alineacion

        # 1. ENCABEZADOS IZQUIERDOS
        escribir_seguro(2, 3, datos_reunion.get("objeto", ""))
        escribir_seguro(3, 3, datos_reunion.get("fecha", ""))
        escribir_seguro(5, 3, datos_reunion.get("lugar", "")) 
        escribir_seguro(7, 3, datos_reunion.get("dependencia", ""))

        # 2. ENCABEZADOS DERECHOS
        texto_hora_inicio = f"Hora de inicio: {datos_reunion.get('hora_inicio', '')}"
        escribir_seguro(3, 7, texto_hora_inicio)

        texto_hora_fin = f"Hora de finalización: {datos_reunion.get('hora_fin', '')}"
        escribir_seguro(5, 7, texto_hora_fin)

        # Modalidad
        modalidad_target = datos_reunion.get("modalidad", "").lower()
        for row in ws.iter_rows(min_row=1, max_row=15, min_col=7): 
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    val = cell.value.lower()
                    nuevo_valor = None
                    es_checkbox = "____" in val or "___" in val 
                    
                    if es_checkbox:
                        if "presencial" in val and "presencial" in modalidad_target:
                            nuevo_valor = "__X__ Presencial"
                        elif "virtual" in val and "virtual" in modalidad_target:
                            nuevo_valor = "__X__ Virtual"
                        elif "mixta" in val and "mixta" in modalidad_target:
                            nuevo_valor = "__X__ Mixta"
                        elif "telefónica" in val and "telefónica" in modalidad_target:
                            nuevo_valor = "__X__ Telefónica"
                        
                        if nuevo_valor:
                            escribir_seguro(cell.row, cell.column, nuevo_valor)

        # 3. DESARROLLO Y CONCLUSIONES
        # Nota: Mantengo fila=25 como en tu código, pero recuerda verificar si es A18 en tu plantilla combinada.
        escribir_seguro(
            fila=25, 
            columna=1, 
            valor=datos_reunion.get("desarrollo", ""), 
            alineacion=Alignment(wrap_text=True, vertical='top')
        )

        # 4. COMPROMISOS
        fila_header = None
        for row in ws.iter_rows(min_row=40): 
            for cell in row:
                if cell.value and "ACTIVIDAD" in str(cell.value).upper():
                    fila_header = cell.row
                    break
            if fila_header: break

        if fila_header:
            fila_actual = fila_header + 1
            compromisos = datos_reunion.get("compromisos", [])
            for idx, comp in enumerate(compromisos):
                escribir_seguro(fila_actual, 1, idx + 1)
                escribir_seguro(fila_actual, 2, comp.get("actividad", ""), Alignment(wrap_text=True))
                escribir_seguro(fila_actual, 16, comp.get("responsable", ""), Alignment(wrap_text=True))
                escribir_seguro(fila_actual, 17, comp.get("fecha", ""))
                fila_actual += 1
        
        # ---------------------------------------------------------
        # 5. INSERTAR LOGO (NUEVO BLOQUE)
        # ---------------------------------------------------------
        ruta_logo = "LogoSDG.jpg" # Asegúrate que esté en la misma carpeta
        if os.path.exists(ruta_logo):
            try:
                img = Image(ruta_logo)
                
                # Opcional: Ajustar tamaño si es muy grande
                # img.width = 150
                # img.height = 100
                
                ws.add_image(img, 'A1')
                print(f"Imagen {ruta_logo} insertada en A1")
            except Exception as img_error:
                print(f"No se pudo insertar la imagen: {img_error}")
        else:
            print(f"Advertencia: No se encontró la imagen en {ruta_logo}, se generará sin logo.")

        wb.save(ruta_salida)
        return f"¡Éxito! Acta generada en: {ruta_salida}"

    except Exception as e:
        import traceback
        return f"Error generando el acta: {str(e)}\n{traceback.format_exc()}"

# --- EJECUCIÓN PRINCIPAL ---
if __name__ == "__main__":
    print("Leyendo datos desde datos_reunion.txt...")
    datos = leer_datos_txt("datos_reunion.txt")
    
    if datos:
        print("Datos leídos correctamente. Generando Excel...")
        resultado = generar_acta_final(datos)
        print(resultado)
    else:
        print("No se pudieron cargar los datos.")