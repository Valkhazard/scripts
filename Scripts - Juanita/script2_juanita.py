import pandas as pd
from docx import Document
from tkinter import Tk, filedialog
import re

# Funciones auxiliares para obtener las columnas correctas según la alternativa
def obtener_columna_formacion(alternativa):
    if alternativa == 0:
        return "Requisitos Por Formación Académica"
    elif alternativa == 1:
        return "Requisitos Por Formación Académica Alt"
    elif alternativa == 2:
        return "Requisitos Por Formación Académica Alt 2"
    elif alternativa == 3:
        return "Requisitos Por Formación Académica Alt 3"
    return "Requisitos Por Formación Académica"

def obtener_columna_experiencia(alternativa):
    if alternativa == 0:
        return "Requisitos Experiencia"
    elif alternativa == 1:
        return "Requisitos Experiencia Alt"
    elif alternativa == 2:
        return "Requisitos Experiencia Alt 2"
    elif alternativa == 3:
        return "Requisitos Experiencia Alt 3"
    return "Requisitos Experiencia"

# Selección de archivo
def seleccionar_archivo():
    Tk().withdraw()
    archivo = filedialog.askopenfilename(
        title="Selecciona el archivo Word",
        filetypes=[("Documentos Word", "*.docx")]
    )
    return archivo

# Limpieza y numeración automática mejorada
def limpiar_y_numerar(texto):
    if not texto or not texto.strip():
        return ""
    
    # Separar por líneas y limpiar
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    
    # Palabras/frases que no deben ser numeradas
    palabras_no_numerar = ['o', 'y', 'y/o', 'o bien', 'alternativamente', 'también']
    
    # Subtítulos que deben ser removidos
    subtitulos_remover = [
        'experiencia', 'formación académica', 'formacion academica',
        'requisitos', 'competencias', 'conocimientos'
    ]
    
    limpio = []
    contador = 1
    
    for linea in lineas:
        linea_lower = linea.lower().strip()
        
        # Saltar líneas vacías o muy cortas
        if len(linea_lower) < 2:
            continue
            
        # Remover subtítulos comunes
        es_subtitulo = any(subtitulo in linea_lower for subtitulo in subtitulos_remover)
        if es_subtitulo and len(linea_lower) < 25:  # Solo si es corto (probablemente solo el subtítulo)
            continue
        
        # Limpiar subtítulos del contenido pero mantener el resto
        linea_limpia = linea
        for subtitulo in subtitulos_remover:
            # Remover subtítulo solo si está al inicio de la línea
            pattern = rf'^{re.escape(subtitulo)}\s*:?\s*'
            linea_limpia = re.sub(pattern, '', linea_limpia, flags=re.IGNORECASE)
        
        linea_limpia = linea_limpia.strip()
        if not linea_limpia:
            continue
        
        # Verificar si es una palabra de conexión que no debe numerarse
        es_conector = linea_limpia.lower() in palabras_no_numerar
        
        # Evitar duplicados
        if linea_limpia not in [item.split('. ', 1)[-1] if '. ' in item else item for item in limpio]:
            if es_conector:
                limpio.append(linea_limpia)  # Sin numeración
            else:
                limpio.append(f"{contador}. {linea_limpia}")
                contador += 1
    
    return "\n".join(limpio)

def limpiar_texto_simple(texto):
    """Función para limpiar texto sin numerar - para secciones como Propósito Principal"""
    if not texto or not texto.strip():
        return ""
    
    # Eliminar duplicados y limpiar
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    lineas_unicas = []
    
    for linea in lineas:
        if linea not in lineas_unicas:
            lineas_unicas.append(linea)
    
    return " ".join(lineas_unicas).strip()

def procesar_documento():
    ruta_docx = seleccionar_archivo()
    if not ruta_docx:
        print("No se seleccionó archivo")
        return

    doc = Document(ruta_docx)

    perfiles = []
    perfil_actual = {}
    seccion_actual = None
    dentro_de_comunes = False
    dentro_de_jerarquico = False
    
    # Variables para manejar requisitos
    dentro_de_requisitos = False
    alternativa_actual = 0  # 0=principal, 1=alt1, 2=alt2, 3=alt3
    
    # Mapeo secciones
    secciones = {
        "II. ÁREA FUNCIONAL": "Área Funcional",
        "II. AREA FUNCIONAL": "Área Funcional",
        "III. PROPÓSITO PRINCIPAL": "Propósito Principal", 
        "III. PROPOSITO PRINCIPAL": "Propósito Principal",
        "IV. DESCRIPCIÓN DE LAS FUNCIONES ESENCIALES": "Descripción de las Funciones Escenciales",
        "IV. DESCRIPCION DE LAS FUNCIONES ESENCIALES": "Descripción de las Funciones Escenciales",
        "V. CONOCIMIENTOS BÁSICOS O ESENCIALES": "Conocimientos Básicos o Esenciales",
        "V. CONOCIMIENTOS BASICOS O ESENCIALES": "Conocimientos Básicos o Esenciales",
        "VI. COMPETENCIAS COMPORTAMENTALES": "Competencias",
        "VII. REQUISITOS DE FORMACIÓN": "Requisitos",
        "VII. REQUISITOS DE FORMACION": "Requisitos",
        "VIII. REQUISITOS DE ESTUDIO Y EXPERIENCIA": "Requisitos"
    }

    # Columnas esperadas
    columnas = [
        "Área", "Nivel", "Denominación del Empleo", "Código", "Grado", "No. de cargos",
        "Dependencia", "Cargo del Jefe Inmediato", "Área Funcional", "Propósito Principal",
        "Descripción de las Funciones Escenciales", "Conocimientos Básicos o Esenciales",
        "Competencias comunes", "Competencias Por Nivel Jerárquico",
        "Requisitos Por Formación Académica", "Requisitos Experiencia",
        "Requisitos Por Formación Académica Alt", "Requisitos Experiencia Alt",
        "Requisitos Por Formación Académica Alt 2", "Requisitos Experiencia Alt 2",
        "Requisitos Por Formación Académica Alt 3", "Requisitos Experiencia Alt 3"
    ]

    print("Procesando documento...")
    
    for tabla in doc.tables:
        print(f"Procesando tabla con {len(tabla.rows)} filas...")
        
        for idx_fila, fila in enumerate(tabla.rows):
            # Procesar cada celda individualmente
            celdas_texto = [c.text.strip() for c in fila.cells]
            
            # Debug: mostrar contenido de la fila
            if any(celda for celda in celdas_texto if celda):
                texto_completo = " ".join([c for c in celdas_texto if c])
                print(f"Fila {idx_fila}: {texto_completo[:100]}...")
                
                # Detectar inicio de nuevo perfil
                if ("IDENTIFICACION" in texto_completo.upper() or "IDENTIFICACIÓN" in texto_completo.upper()) and "I." in texto_completo:
                    print("🔥 Nuevo perfil detectado!")
                    
                    # Guardar perfil anterior si existe
                    if perfil_actual:
                        # Limpiar y procesar perfil anterior
                        for col in perfil_actual:
                            if col in [
                                "Descripción de las Funciones Escenciales",
                                "Conocimientos Básicos o Esenciales",
                                "Competencias comunes",
                                "Competencias Por Nivel Jerárquico",
                                "Requisitos Por Formación Académica",
                                "Requisitos Experiencia",
                                "Requisitos Por Formación Académica Alt",
                                "Requisitos Experiencia Alt",
                                "Requisitos Por Formación Académica Alt 2",
                                "Requisitos Experiencia Alt 2",
                                "Requisitos Por Formación Académica Alt 3",
                                "Requisitos Experiencia Alt 3",
                            ]:
                                perfil_actual[col] = limpiar_y_numerar(perfil_actual[col])
                            elif col == "Propósito Principal":
                                perfil_actual[col] = limpiar_texto_simple(perfil_actual[col])
                            else:
                                perfil_actual[col] = perfil_actual[col].strip()
                        perfiles.append(perfil_actual)
                        print(f"✅ Perfil guardado. Total perfiles: {len(perfiles)}")
                    
                    # Inicializar nuevo perfil
                    perfil_actual = {col: "" for col in columnas}
                    seccion_actual = "Identificación"
                    dentro_de_comunes = False
                    dentro_de_jerarquico = False
                    dentro_de_requisitos = False
                    alternativa_actual = 0
                    continue

                # Detectar secciones
                seccion_encontrada = None
                for clave, seccion in secciones.items():
                    if texto_completo.upper().startswith(clave):
                        seccion_encontrada = seccion
                        print(f"📍 Sección encontrada: {seccion}")
                        break
                
                if seccion_encontrada:
                    seccion_actual = seccion_encontrada
                    dentro_de_comunes = (seccion_encontrada == "Competencias")
                    dentro_de_jerarquico = False
                    dentro_de_requisitos = (seccion_encontrada == "Requisitos")
                    alternativa_actual = 0
                    continue
                
                # Procesar contenido según la sección actual
                if seccion_actual == "Identificación":
                    print(f"📝 Procesando identificación: {texto_completo}")
                    
                    # Método simple: buscar cada campo individualmente
                    for i, celda in enumerate(celdas_texto):
                        celda = celda.strip()
                        if not celda:
                            continue
                        
                        # Buscar campos específicos
                        if celda == "Nivel:" and i + 1 < len(celdas_texto):
                            perfil_actual["Nivel"] = celdas_texto[i + 1].strip()
                            print(f"  ✓ Nivel: {perfil_actual['Nivel']}")
                        elif celda == "Denominación del Empleo:" and i + 1 < len(celdas_texto):
                            perfil_actual["Denominación del Empleo"] = celdas_texto[i + 1].strip()
                            print(f"  ✓ Denominación: {perfil_actual['Denominación del Empleo']}")
                        elif celda == "Código:" and i + 1 < len(celdas_texto):
                            perfil_actual["Código"] = celdas_texto[i + 1].strip()
                            print(f"  ✓ Código: {perfil_actual['Código']}")
                        elif celda == "Grado:" and i + 1 < len(celdas_texto):
                            perfil_actual["Grado"] = celdas_texto[i + 1].strip()
                            print(f"  ✓ Grado: {perfil_actual['Grado']}")
                        elif celda == "No. de cargos:" and i + 1 < len(celdas_texto):
                            perfil_actual["No. de cargos"] = celdas_texto[i + 1].strip()
                            print(f"  ✓ No. de cargos: {perfil_actual['No. de cargos']}")
                        elif celda == "Dependencia:" and i + 1 < len(celdas_texto):
                            valor = celdas_texto[i + 1].strip()
                            # Si está vacío, buscar en la siguiente celda
                            if not valor and i + 2 < len(celdas_texto):
                                valor = celdas_texto[i + 2].strip()
                            perfil_actual["Dependencia"] = valor
                            print(f"  ✓ Dependencia: {perfil_actual['Dependencia']}")
                        elif celda == "Cargo del Jefe Inmediato:" and i + 1 < len(celdas_texto):
                            perfil_actual["Cargo del Jefe Inmediato"] = celdas_texto[i + 1].strip()
                            print(f"  ✓ Cargo Jefe: {perfil_actual['Cargo del Jefe Inmediato']}")
                
                elif seccion_actual == "Área Funcional":
                    if not perfil_actual["Área Funcional"]:  # Solo la primera vez
                        perfil_actual["Área Funcional"] = texto_completo
                        # También extraer el área principal
                        perfil_actual["Área"] = texto_completo.split('\n')[0].strip()
                        print(f"  ✓ Área Funcional: {perfil_actual['Área Funcional']}")
                        
                elif seccion_actual == "Propósito Principal":
                    if not perfil_actual["Propósito Principal"]:  # Solo la primera vez
                        perfil_actual["Propósito Principal"] = texto_completo
                        print(f"  ✓ Propósito: {texto_completo[:50]}...")
                    
                elif seccion_actual == "Descripción de las Funciones Escenciales":
                    perfil_actual["Descripción de las Funciones Escenciales"] += texto_completo + "\n"
                    
                elif seccion_actual == "Conocimientos Básicos o Esenciales":
                    perfil_actual["Conocimientos Básicos o Esenciales"] += texto_completo + "\n"
                    
                elif seccion_actual == "Competencias":
                    if "Por Nivel Jerárquico" in texto_completo or "Por Nivel Jerarquico" in texto_completo:
                        dentro_de_comunes = False
                        dentro_de_jerarquico = True
                        print("  📊 Cambiando a competencias jerárquicas")
                    elif "Comunes" in texto_completo:
                        dentro_de_comunes = True
                        dentro_de_jerarquico = False
                        print("  📊 Cambiando a competencias comunes")
                    elif dentro_de_comunes or (not dentro_de_jerarquico and not dentro_de_comunes):
                        # Si no está definido, asumir comunes
                        perfil_actual["Competencias comunes"] += texto_completo + "\n"
                        dentro_de_comunes = True
                    elif dentro_de_jerarquico:
                        perfil_actual["Competencias Por Nivel Jerárquico"] += texto_completo + "\n"
                        
                elif seccion_actual == "Requisitos":
                    # Detectar alternativas
                    if "ALTERNATIVAS" in texto_completo.upper():
                        alternativa_actual += 1
                        print(f"  🔄 Alternativa {alternativa_actual}")
                        continue
                    
                    # Procesar requisitos de formación y experiencia
                    formacion_procesada = False
                    experiencia_procesada = False
                    
                    for i, celda in enumerate(celdas_texto):
                        if not celda:
                            continue
                        
                        celda_limpia = celda.replace("**", "").strip()
                        
                        # Detectar formación académica
                        if "Formación Académica" in celda and not formacion_procesada:
                            contenido = re.sub(r'^.*?formación académica\s*:?\s*', '', celda_limpia, flags=re.IGNORECASE).strip()
                            if contenido:
                                columna = obtener_columna_formacion(alternativa_actual)
                                perfil_actual[columna] += contenido + "\n"
                            formacion_procesada = True
                        
                        # Detectar experiencia
                        elif "Experiencia" in celda and not experiencia_procesada:
                            contenido = re.sub(r'^.*?experiencia\s*:?\s*', '', celda_limpia, flags=re.IGNORECASE).strip()
                            if contenido:
                                columna = obtener_columna_experiencia(alternativa_actual)
                                perfil_actual[columna] += contenido + "\n"
                            experiencia_procesada = True
                        
                        # Si no hay subtítulos, clasificar por contenido
                        elif not ("Formación Académica" in celda or "Experiencia" in celda):
                            contiene_experiencia = any(palabra in celda_limpia.lower() for palabra in [
                                "meses de experiencia", "experiencia profesional", "no se requiere experiencia",
                                "años de experiencia", "experiencia relacionada", "no se requiere"
                            ])
                            
                            if contiene_experiencia and not experiencia_procesada:
                                columna = obtener_columna_experiencia(alternativa_actual)
                                perfil_actual[columna] += celda_limpia + "\n"
                                experiencia_procesada = True
                            elif not formacion_procesada:
                                columna = obtener_columna_formacion(alternativa_actual)
                                perfil_actual[columna] += celda_limpia + "\n"
                                formacion_procesada = True

    # Guardar último perfil
    if perfil_actual:
        for col in perfil_actual:
            if col in [
                "Descripción de las Funciones Escenciales",
                "Conocimientos Básicos o Esenciales", 
                "Competencias comunes",
                "Competencias Por Nivel Jerárquico",
                "Requisitos Por Formación Académica",
                "Requisitos Experiencia",
                "Requisitos Por Formación Académica Alt",
                "Requisitos Experiencia Alt",
                "Requisitos Por Formación Académica Alt 2",
                "Requisitos Experiencia Alt 2",
                "Requisitos Por Formación Académica Alt 3",
                "Requisitos Experiencia Alt 3",
            ]:
                perfil_actual[col] = limpiar_y_numerar(perfil_actual[col])
            elif col == "Propósito Principal":
                perfil_actual[col] = limpiar_texto_simple(perfil_actual[col])
            else:
                perfil_actual[col] = perfil_actual[col].strip()
        perfiles.append(perfil_actual)
        print(f"✅ Último perfil guardado. Total perfiles: {len(perfiles)}")

    # Exportar Excel
    if perfiles:
        df = pd.DataFrame(perfiles, columns=columnas)
        df.to_excel("perfiles_limpios.xlsx", index=False)
        print(f"✅ Archivo generado: perfiles_limpios.xlsx con {len(perfiles)} perfiles")
        
        # Mostrar resumen de lo que se capturó
        for i, perfil in enumerate(perfiles):
            print(f"\nPerfil {i+1}:")
            print(f"  Nivel: {perfil['Nivel']}")
            print(f"  Denominación: {perfil['Denominación del Empleo']}")
            print(f"  Código: {perfil['Código']}")
    else:
        print("❌ No se encontraron perfiles para procesar")

if __name__ == "__main__":
    procesar_documento()