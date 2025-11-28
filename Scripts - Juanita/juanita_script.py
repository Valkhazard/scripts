import pandas as pd
from docx import Document
from tkinter import Tk, filedialog
import re
import os

def seleccionar_archivo():
    #Ventana pa abrir el doc de Word
    Tk().withdraw()
    archivo = filedialog.askopenfilename(
        title="Selecciona el archivo de Word con las tablas convertidas a texto",
        filetypes=[("Documentos de Word", "*.docx")]
    )
    return archivo

def enumerar_lineas_conservar(texto):
    #Enumeración
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    enumeradas = []
    contador = 1
    for linea in lineas:
        if re.match(r'^\d+[\.\)]\s+', linea):
            enumeradas.append(linea)
        else:
            enumeradas.append(f"{contador}. {linea}")
            contador += 1
    return '\n'.join(enumeradas)

def limpiar_cortes(texto):
    #Función para conservar los saltos de linea y limpiar palabras que puede que queden mal
    texto = re.sub(r'(?<=\w)\n(?=\w)', '', texto) #Une palabras partidas
    texto = re.sub(r'[ \t]+', ' ', texto) #Limpia espacios múltiples
    lineas = [l.strip() for l in texto.splitlines() if l.strip()]
    return '\n'.join(lineas)

def procesar_documento():
    ruta_docx = seleccionar_archivo()
    if not ruta_docx:
        print("No se seleccionó ningún archivo.")
        return

    try:
        doc = Document(ruta_docx)
    except Exception as e:
        print(f"Error al abrir el documento: {e}")
        return

    print("Procesando documento...")

    full_text = [p.text for p in doc.paragraphs]
    full_text_string = '\n'.join(full_text)

    perfiles_texto = re.split(r'I\.\s*IDENTIFICACI(?:ÓN|ON)', full_text_string, flags=re.IGNORECASE)

    if len(perfiles_texto) <= 1:
        print("\n No se encontraron perfiles para procesar.")
        return

    perfiles_list = []

    columnas = [
        "Área","Nivel","Denominación del Empleo","Código","Grado","No. de cargos",
        "Dependencia","Cargo del Jefe Inmediato","Área Funcional","Propósito Principal",
        "Descripción de las Funciones Escenciales","Conocimientos Básicos o Esenciales",
        "Competencias comunes","Compentecias Por Nivel Jerárquico",
        "Requisitos Por Formación Académica","Requisitos Experiencia",
        "Requisitos Por Formación Académica Alt","Requisitos Experiencia Alt",
        "Requisitos Por Formación Académica Alt 2","Requisitos Experiencia Alt 2",
        "Requisitos Por Formación Académica Alt 3","Requisitos Experiencia Alt 3"
    ]

    for i, perfil_texto in enumerate(perfiles_texto):
        if not perfil_texto.strip():
            continue

        perfil = {col:"" for col in columnas}

        #Campos principales
        campos = {
            "Nivel": r'Nivel:\s*(.*?)\s*(?:Denominación del Empleo:|$)',
            "Denominación del Empleo": r'Denominación del Empleo:\s*(.*?)\s*(?:Código:|$)',
            "Código": r'Código:\s*(.*?)\s*(?:Grado:|$)',
            "Grado": r'Grado:\s*(.*?)\s*(?:No\. de cargos:|$)',
            "No. de cargos": r'No\. de cargos:\s*(.*?)\s*(?:Dependencia:|$)',
            "Dependencia": r'Dependencia:\s*(.*?)\s*(?:Cargo del Jefe Inmediato:|$)',
            "Cargo del Jefe Inmediato": r'Cargo del Jefe Inmediato:\s*(.*?)\s*(?:II\.|$)'
        }
        for col, patron in campos.items():
            match = re.search(patron, perfil_texto, re.DOTALL | re.IGNORECASE)
            if match:
                perfil[col] = ' '.join(match.group(1).split()).strip()

        #Área funcional y propósito principal
        match = re.search(r'II\. ÁREA FUNCIONAL\s*(.*?)(?:III\. PROPÓSITO PRINCIPAL|$)', perfil_texto, re.DOTALL | re.IGNORECASE)
        if match:
            area_funcional = ' '.join(match.group(1).split()).strip()
            perfil["Área Funcional"] = area_funcional
            perfil["Área"] = area_funcional #Área igual Área Funcional

        match = re.search(r'III\. PROPÓSITO PRINCIPAL\s*(.*?)(?:IV\. DESCRIPCIÓN DE LAS FUNCIONES ESENCIALES|$)', perfil_texto, re.DOTALL | re.IGNORECASE)
        if match:
            perfil["Propósito Principal"] = ' '.join(match.group(1).split()).strip()

        #Funciones esenciales
        match = re.search(r'IV\. DESCRIPCIÓN DE LAS FUNCIONES ESENCIALES\s*(.*?)(?:V\. CONOCIMIENTOS BÁSICOS O ESENCIALES|$)', perfil_texto, re.DOTALL | re.IGNORECASE)
        if match:
            perfil["Descripción de las Funciones Escenciales"] = limpiar_cortes(enumerar_lineas_conservar(match.group(1)))

        #Conocimientos básicos
        match = re.search(r'V\. CONOCIMIENTOS BÁSICOS O ESENCIALES\s*(.*?)(?:VI\. COMPETENCIAS COMPORTAMENTALES|$)', perfil_texto, re.DOTALL | re.IGNORECASE)
        if match:
            perfil["Conocimientos Básicos o Esenciales"] = limpiar_cortes(enumerar_lineas_conservar(match.group(1)))

        #Competencias comunes
        match = re.search(r'VI\. COMPETENCIAS COMPORTAMENTALES.*?Comunes\s*(.*?)(?:Por Nivel Jerárquico|$)', perfil_texto, re.DOTALL | re.IGNORECASE)
        if match:
            competencias_comunes = re.sub(r'\s+o\s+|,\s*', '\n', match.group(1)).strip()
            perfil["Competencias comunes"] = limpiar_cortes(enumerar_lineas_conservar(competencias_comunes))

        #Competencias por nivel jerárquico
        match = re.search(r'Por Nivel Jerárquico\s*(.*?)(?=VII\. REQUISITOS|VIII\.|$)', perfil_texto,re.DOTALL | re.IGNORECASE)
        if match:
            competencias_jerarquicas = re.sub(r'\s+o\s+|,\s*', '\n', match.group(1)).strip()
            perfil["Compentecias Por Nivel Jerárquico"] = limpiar_cortes(enumerar_lineas_conservar(competencias_jerarquicas))

        #Requisitos principales
        match_req = re.search(r'VII\. REQUISITOS DE FORMACIÓN ACADÉMICA Y EXPERIENCIA\s*Formación Académica\s*(.*?)\s*Experiencia',perfil_texto,re.DOTALL | re.IGNORECASE)
        if match_req:
            formacion_academica = match_req.group(1).strip()
            perfil["Requisitos Por Formación Académica"] = limpiar_cortes(re.sub(r'\s+y\s+|\s+o\s+', '\n', formacion_academica).replace('. ', '.\n').strip())

        match_exp = re.search(r'Experiencia\s*(.*?)\s*(?:ALTERNATIVAS|$)', perfil_texto,re.DOTALL | re.IGNORECASE)
        if match_exp:
            experiencia_texto_completo = match_exp.group(1)
            lineas_experiencia = re.findall(r'(\w+\s*\(\d+\)\s*.*?meses de experiencia profesional relacionada\.)', experiencia_texto_completo)
            perfil["Requisitos Experiencia"] = limpiar_cortes('\n'.join(lineas_experiencia).strip())
            if 'No se requiere.' in experiencia_texto_completo:
                perfil["Requisitos Experiencia"] = 'No se requiere.'

        #Alternativas
        match_alt = re.search(r'ALTERNATIVAS\s*(.*?)$',perfil_texto,re.DOTALL | re.IGNORECASE)
        if match_alt:
            alt_bloque = match_alt.group(1)

            #Formación Académica Alternativa
            match_formacion_alt = re.search(r'Formación Académica\s*(.*?)(?:Experiencia|$)',alt_bloque,re.DOTALL | re.IGNORECASE)
            if match_formacion_alt:
                formacion_alt_val = ' '.join(match_formacion_alt.group(1).split()).strip()
                perfil["Requisitos Por Formación Académica Alt"] = limpiar_cortes(re.sub(r'\s+y\s+|\s+o\s+', '\n', formacion_alt_val))
                perfil["Requisitos Por Formación Académica Alt 2"] = perfil["Requisitos Por Formación Académica Alt"]
                perfil["Requisitos Por Formación Académica Alt 3"] = perfil["Requisitos Por Formación Académica Alt"]

            #Experiencia Alternativa
            patron_exp_alt = r'Experiencia\s*(.*?)(?=\s*Título profesional|\s*Tarjeta.*?Ley|\s*Noventa y seis|$)'
            experiencia_bloque = re.search(patron_exp_alt, alt_bloque,re.DOTALL | re.IGNORECASE)
            if experiencia_bloque:
                experiencia_limpia = ' '.join(experiencia_bloque.group(1).split()).strip()
                perfil["Requisitos Experiencia Alt"] = limpiar_cortes(experiencia_limpia.replace('o','\no').replace('. ','.\n'))
                perfil["Requisitos Experiencia Alt 2"] = perfil["Requisitos Experiencia Alt"]
                perfil["Requisitos Experiencia Alt 3"] = perfil["Requisitos Experiencia Alt"]

        perfiles_list.append(perfil)
        print(f"Perfil {i} procesado exitosamente")

    if perfiles_list:
        df = pd.DataFrame(perfiles_list,columns=columnas)
        nombre_excel = "Base_Manuales.xlsx"
        df.to_excel(nombre_excel,index=False)
        print(f"\nNombre del archivo de excel: {nombre_excel}")
        print(f"Total de perfiles/tablas procesados: {len(perfiles_list)}")
    else:
        print("\n No se encontraron perfiles/tablas para procesar.")

if __name__ == "__main__":
    procesar_documento()
