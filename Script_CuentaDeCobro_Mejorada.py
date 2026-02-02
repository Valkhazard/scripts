import os
import shutil
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.shared import OxmlElement, qn
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from PIL import Image
from docx2pdf import convert
import subprocess
import math
import re
import hashlib
import time


RUTA_PRINCIPAL = r"C:\Users\user\OneDrive\Documentos\Cuenta de cobro Amorchis"

CARPETA_WORD = os.path.join(RUTA_PRINCIPAL, 'WORD')
CARPETA_PDF = os.path.join(RUTA_PRINCIPAL, 'PDF')

EXT_IMAGEN = {'.jpg', '.jpeg', '.png', '.bmp', '.gif', '.tiff', '.webp'}

os.makedirs(CARPETA_WORD, exist_ok=True)
os.makedirs(CARPETA_PDF, exist_ok=True)

# configuracion de margenes y tamanos
# pagina A4: 21cm x 29.7cm
# margenes tipicos de Word: 2.5cm por lado
PAGINA_ANCHO_CM = 21.0
PAGINA_ALTO_CM = 29.7
MARGEN_HORIZONTAL_CM = 2.5
MARGEN_VERTICAL_CM = 2.5
ESPACIO_ENTRE_IMAGENES_CM = 0.5

# area util para imagenes
AREA_UTIL_ANCHO_CM = PAGINA_ANCHO_CM - (2 * MARGEN_HORIZONTAL_CM)  # ~16cm
AREA_UTIL_ALTO_CM = PAGINA_ALTO_CM - (2 * MARGEN_VERTICAL_CM) - 4  # ~23cm (restamos espacio para titulo)

# configuracion para diferentes layouts
LAYOUT_1_IMG = {
    'max_width': AREA_UTIL_ANCHO_CM * 0.9,  # 90% del ancho util
    'max_height': AREA_UTIL_ALTO_CM * 0.8   # 80% del alto util
}

LAYOUT_2_IMG = {
    'max_width': AREA_UTIL_ANCHO_CM * 0.48,  # 48% del ancho util cada una
    'max_height': AREA_UTIL_ALTO_CM * 0.8
}

LAYOUT_4_IMG = {
    'max_width': AREA_UTIL_ANCHO_CM * 0.48,  # 48% del ancho util
    'max_height': (AREA_UTIL_ALTO_CM * 0.4) - ESPACIO_ENTRE_IMAGENES_CM  # 40% del alto util menos espacio
}

def get_image_dimensions_cm(img_path):
    """obtiene las dimensiones reales de la imagen en cm"""
    try:
        with Image.open(img_path) as img:
            width_px, height_px = img.size
            # obtener DPI, usar 96 como default si no esta disponible
            dpi = img.info.get('dpi', (96, 96))
            if isinstance(dpi, tuple):
                dpi = dpi[0]
            
            # convertir pixeles a cm
            width_cm = width_px / dpi * 2.54
            height_cm = height_px / dpi * 2.54
            
            return width_cm, height_cm, width_px / height_px  # aspect ratio
    except Exception as e:
        print(f"Error al leer dimensiones de {img_path}: {e}")
        return 10.0, 10.0, 1.0  # valores por defecto

def calcular_dimensiones_optimas(img_path, max_width_cm, max_height_cm, min_width_cm=4.0):
    """calcula las dimensiones optimas para una imagen respetando limites y aspect ratio"""
    width_cm, height_cm, aspect_ratio = get_image_dimensions_cm(img_path)
    
    # calcular escalas necesarias
    escala_ancho = max_width_cm / width_cm if width_cm > max_width_cm else 1.0
    escala_alto = max_height_cm / height_cm if height_cm > max_height_cm else 1.0
    
    # usar la escala mas restrictiva para mantener proporciones
    escala = min(escala_ancho, escala_alto)
    
    # aplicar escala
    new_width = width_cm * escala
    new_height = height_cm * escala
    
    # verificar ancho minimo
    if new_width < min_width_cm:
        factor_min = min_width_cm / new_width
        new_width = min_width_cm
        new_height = new_height * factor_min
        
        # si despues del ajuste minimo excede el alto maximo, ajustar proporcionalmente
        if new_height > max_height_cm:
            factor_alto = max_height_cm / new_height
            new_height = max_height_cm
            new_width = new_width * factor_alto
    
    return new_width, new_height

def evaluar_capacidad_pagina(imagenes_grupo):
    """evalua si un grupo de imagenes puede caber en una pagina"""
    if len(imagenes_grupo) <= 1:
        return True
    
    # calcular dimensiones que tendria cada imagen en el layout de 4
    dimensiones_calculadas = []
    for img in imagenes_grupo:
        width_cm, height_cm = calcular_dimensiones_optimas(
            img, 
            LAYOUT_4_IMG['max_width'], 
            LAYOUT_4_IMG['max_height']
        )
        dimensiones_calculadas.append((width_cm, height_cm))
    
    # verificar si pueden organizarse en cuadricula 2x2
    if len(imagenes_grupo) <= 4:
        # calcular altura total necesaria para 2 filas
        fila1_altura = max(dimensiones_calculadas[0][1], dimensiones_calculadas[1][1] if len(dimensiones_calculadas) > 1 else 0)
        fila2_altura = 0
        if len(dimensiones_calculadas) > 2:
            fila2_altura = max(dimensiones_calculadas[2][1], dimensiones_calculadas[3][1] if len(dimensiones_calculadas) > 3 else 0)
        
        altura_total = fila1_altura + fila2_altura + ESPACIO_ENTRE_IMAGENES_CM
        
        # verificar si cabe en el area util
        return altura_total <= AREA_UTIL_ALTO_CM
    
    return False

def agrupar_imagenes_inteligente(imagenes):
    """agrupa imagenes de manera inteligente priorizando 4 por pagina cuando sea posible"""
    if len(imagenes) <= 1:
        return [imagenes]
    
    grupos = []
    imagenes_restantes = imagenes.copy()
    
    # procesar de 4 en 4 mientras sea posible
    while len(imagenes_restantes) >= 4:
        grupo_candidato = imagenes_restantes[:4]
        
        # verificar si estas 4 imagenes pueden caber juntas
        if evaluar_capacidad_pagina(grupo_candidato):
            grupos.append(grupo_candidato)
            imagenes_restantes = imagenes_restantes[4:]
        else:
            # si no caben 4, intentar con 2
            grupo_candidato = imagenes_restantes[:2]
            if evaluar_capacidad_pagina(grupo_candidato):
                grupos.append(grupo_candidato)
                imagenes_restantes = imagenes_restantes[2:]
            else:
                # si ni siquiera caben 2, poner 1 sola
                grupos.append([imagenes_restantes[0]])
                imagenes_restantes = imagenes_restantes[1:]
    
    # procesar imagenes restantes
    if len(imagenes_restantes) > 0:
        if len(imagenes_restantes) <= 2:
            # si quedan 1 o 2, verificar si pueden ir con el grupo anterior
            if grupos and len(grupos[-1]) + len(imagenes_restantes) <= 4:
                # verificar si el grupo combinado puede caber
                grupo_combinado = grupos[-1] + imagenes_restantes
                if evaluar_capacidad_pagina(grupo_combinado):
                    grupos[-1] = grupo_combinado
                else:
                    grupos.append(imagenes_restantes)
            else:
                grupos.append(imagenes_restantes)
        else:
            # si quedan 3, verificar si caben todas juntas
            if evaluar_capacidad_pagina(imagenes_restantes):
                grupos.append(imagenes_restantes)
            else:
                # dividir en grupos mas pequenos
                grupos.append(imagenes_restantes[:2])
                grupos.append(imagenes_restantes[2:])
    
    return grupos

def agregar_imagen_al_documento(doc, img_path, layout_config, centrada=True):
    """agrega una imagen al documento con la configuracion especificada"""
    try:
        width_cm, height_cm = calcular_dimensiones_optimas(
            img_path, 
            layout_config['max_width'], 
            layout_config['max_height']
        )
        
        p = doc.add_paragraph()
        if centrada:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        run = p.add_run()
        run.add_picture(img_path, width=Cm(width_cm), height=Cm(height_cm))
        
        return True
    except Exception as e:
        print(f"Error al agregar imagen {img_path}: {e}")
        return False

def agregar_espacio_entre_imagenes(doc, espacio_cm=0.3):
    """agrega un pequeno espacio entre imagenes"""
    p = doc.add_paragraph()
    p.space_after = Pt(espacio_cm * 28.35)  # convertir cm a puntos

def copiar_archivo_con_reintentos(origen, destino, max_intentos=3, espera_segundos=1):
    """
    Copia un archivo con reintentos en caso de error de permisos.
    Útil cuando el archivo puede estar siendo usado por otro proceso.
    """
    for intento in range(max_intentos):
        try:
            shutil.copy2(origen, destino)
            return True
        except PermissionError as e:
            if intento < max_intentos - 1:
                print(f"    Advertencia: El archivo está en uso. Reintentando en {espera_segundos} segundo(s)... ({intento + 1}/{max_intentos})")
                time.sleep(espera_segundos)
            else:
                print(f"    ERROR: No se pudo copiar el archivo después de {max_intentos} intentos.")
                print(f"    El archivo {origen} puede estar abierto en Word u otro programa.")
                print(f"    Por favor, cierra el archivo e intenta copiarlo manualmente a: {destino}")
                return False
        except Exception as e:
            print(f"    ERROR al copiar archivo: {e}")
            return False
    return False

def obtener_imagenes_existentes_en_documento(doc):
    """
    Obtiene los nombres de archivo de las imagenes que ya estan en el documento.
    Retorna un set con los nombres de archivo (sin ruta).
    """
    nombres_imagenes_existentes = set()
    
    try:
        # Obtener todas las relaciones de imagenes del documento
        part = doc.part
        
        # Buscar imagenes en todos los párrafos y runs
        for para in doc.paragraphs:
            for run in para.runs:
                # Buscar elementos de imagen (blip) - namespace para dibujos
                blips = run._element.xpath('.//a:blip', namespaces={
                    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
                })
                for blip in blips:
                    # Obtener el rId de la relacion
                    embed = blip.get(qn('r:embed'))
                    if embed:
                        try:
                            # Obtener la parte relacionada
                            image_part = part.related_parts[embed]
                            # Obtener el nombre del archivo de la relacion
                            if hasattr(image_part, 'partname'):
                                # Extraer el nombre del archivo de la ruta
                                # Ejemplo: /word/media/image1.png -> image1.png
                                nombre_archivo = os.path.basename(str(image_part.partname))
                                nombres_imagenes_existentes.add(nombre_archivo)
                        except (KeyError, AttributeError) as e:
                            pass
        
        # Tambien buscar en tablas
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        for run in para.runs:
                            blips = run._element.xpath('.//a:blip', namespaces={
                                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                                'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
                            })
                            for blip in blips:
                                embed = blip.get(qn('r:embed'))
                                if embed:
                                    try:
                                        image_part = part.related_parts[embed]
                                        if hasattr(image_part, 'partname'):
                                            nombre_archivo = os.path.basename(str(image_part.partname))
                                            nombres_imagenes_existentes.add(nombre_archivo)
                                    except (KeyError, AttributeError):
                                        pass
        
        # Método alternativo: buscar en todas las relaciones del documento
        try:
            for rel_id, rel_part in part.related_parts.items():
                if hasattr(rel_part, 'partname'):
                    partname_str = str(rel_part.partname)
                    # Si es una imagen (está en /word/media/)
                    if '/media/' in partname_str.lower() or partname_str.endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.webp')):
                        nombre_archivo = os.path.basename(partname_str)
                        nombres_imagenes_existentes.add(nombre_archivo)
        except Exception:
            pass
            
    except Exception as e:
        print(f"    Advertencia: Error al leer imagenes existentes: {e}")
    
    return nombres_imagenes_existentes

def calcular_hash_imagen(img_path):
    """Calcula el hash MD5 de una imagen"""
    try:
        with open(img_path, 'rb') as f:
            return hashlib.md5(f.read()).hexdigest()
    except Exception:
        return None

def obtener_hashes_imagenes_documento(doc):
    """
    Obtiene los hashes MD5 de las imagenes que ya estan en el documento.
    Retorna un set con los hashes.
    """
    hashes_existentes = set()
    
    try:
        part = doc.part
        
        # Buscar en todas las relaciones del documento
        for rel_id, rel_part in part.related_parts.items():
            if hasattr(rel_part, 'partname'):
                partname_str = str(rel_part.partname)
                # Si es una imagen (está en /word/media/)
                if '/media/' in partname_str.lower() or any(partname_str.lower().endswith(ext) for ext in ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.webp']):
                    try:
                        # Leer el contenido de la imagen y calcular su hash
                        imagen_bytes = rel_part.blob
                        if imagen_bytes:
                            hash_imagen = hashlib.md5(imagen_bytes).hexdigest()
                            hashes_existentes.add(hash_imagen)
                    except Exception:
                        pass
    except Exception:
        pass
    
    return hashes_existentes

def verificar_imagenes_nuevas(doc, lista_imagenes):
    """
    Verifica que imagenes no estan ya en el documento para evitar duplicados.
    Usa comparación por nombre de archivo y por hash MD5 para mayor precisión.
    Retorna solo las imagenes que NO estan en el documento.
    """
    if not lista_imagenes:
        return []
    
    # Obtener nombres de archivos de imagenes que queremos agregar
    nombres_imagenes_nuevas = {}
    for img_path in lista_imagenes:
        nombre_archivo = os.path.basename(img_path)
        nombres_imagenes_nuevas[nombre_archivo] = img_path
    
    # Método 1: Comparar por nombre de archivo (rápido pero puede fallar si Word renombró)
    nombres_imagenes_existentes = obtener_imagenes_existentes_en_documento(doc)
    
    # Método 2: Comparar por hash MD5 (más preciso, detecta duplicados incluso si cambió el nombre)
    hashes_existentes = obtener_hashes_imagenes_documento(doc)
    
    # Filtrar solo las imagenes que NO estan en el documento
    imagenes_a_agregar = []
    imagenes_duplicadas = []
    
    for nombre_archivo, img_path in nombres_imagenes_nuevas.items():
        # Calcular hash de la imagen actual
        hash_imagen = calcular_hash_imagen(img_path)
        
        # Verificar si ya existe por nombre O por hash
        existe_por_nombre = nombre_archivo in nombres_imagenes_existentes
        existe_por_hash = hash_imagen and hash_imagen in hashes_existentes
        
        if existe_por_nombre or existe_por_hash:
            imagenes_duplicadas.append(nombre_archivo)
        else:
            imagenes_a_agregar.append(img_path)
    
    # Mostrar información sobre imágenes duplicadas
    if imagenes_duplicadas:
        print(f"    Se encontraron {len(imagenes_duplicadas)} imagen(es) ya existentes (se omitirán):")
        for nombre in imagenes_duplicadas[:5]:  # Mostrar máximo 5
            print(f"      - {nombre}")
        if len(imagenes_duplicadas) > 5:
            print(f"      ... y {len(imagenes_duplicadas) - 5} más")
    
    return imagenes_a_agregar

def extraer_titulo_comentario(doc):
    """
    extrae el titulo (primer heading o parrafo centrado grande) y el comentario (primer parrafo centrado despues del titulo)
    del documento Word. devuelve (titulo, comentario).
    """
    titulo = None
    comentario = None
    # buscar heading nivel 0 o 1 como titulo preferente
    for para in doc.paragraphs:
        if para.style.name.startswith('Heading'):
            if not titulo:
                titulo = para.text.strip()
            continue
        # si no hay heading, buscar centrados grandes
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER and para.text.strip():
            if not titulo:
                titulo = para.text.strip()
            elif not comentario:
                comentario = para.text.strip()
                break
    return titulo, comentario

def agregar_hipervinculo(paragraph, url, texto):
    """
    Agrega un hipervinculo a un parrafo.
    url: la URL del enlace
    texto: el texto que se mostrara como enlace
    """
    # Obtener la parte del documento
    part = paragraph.part
    
    # Crear la relacion del hipervinculo
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    
    # Crear el elemento w:hyperlink
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    
    # Crear el elemento w:r (run)
    new_run = OxmlElement('w:r')
    
    # Crear el elemento rPr (propiedades del run)
    rPr = OxmlElement('w:rPr')
    
    # Estilo del hipervinculo (azul y subrayado)
    color = OxmlElement('w:color')
    color.set(qn('w:val'), '0563C1')  # Azul estándar de Word para links
    rPr.append(color)
    
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)
    
    new_run.append(rPr)
    
    # Agregar el texto
    text = OxmlElement('w:t')
    text.set(qn('xml:space'), 'preserve')
    text.text = texto
    new_run.append(text)
    
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    
    return hyperlink

def insertar_imagenes_dos_por_pagina(doc, imagenes):
    """
    inserta imagenes en el documento, 2 por pagina. si ambas imagenes son largas (alto/ancho > 1.2), las coloca en horizontal (lado a lado).
    si no, usa la logica vertical (una encima de otra). si hay una sola imagen, ocupa toda la pagina.
    siempre asegura que los pares de imagenes esten juntos en la misma pagina.
    """
    n = len(imagenes)
    if n == 0:
        return
    idx = 0
    while idx < n:
        grupo = imagenes[idx:idx+2]
        if len(grupo) == 1:
            # solo una imagen en la pagina, usar todo el alto util
            ancho_util = AREA_UTIL_ANCHO_CM
            alto_util = AREA_UTIL_ALTO_CM
            width_cm, height_cm, aspect = get_image_dimensions_cm(grupo[0])
            escala_ancho = ancho_util / width_cm
            escala_alto = alto_util / height_cm
            escala = min(escala_ancho, escala_alto, 1.0)
            new_width = width_cm * escala
            new_height = height_cm * escala
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run()
            run.add_picture(grupo[0], width=Cm(new_width), height=Cm(new_height))
        elif len(grupo) == 2:
            # detectar si ambas son largas
            w1, h1, _ = get_image_dimensions_cm(grupo[0])
            w2, h2, _ = get_image_dimensions_cm(grupo[1])
            es_larga_1 = h1 / w1 > 1.2
            es_larga_2 = h2 / w2 > 1.2
            if es_larga_1 and es_larga_2:
                # layout horizontal: lado a lado
                table = doc.add_table(rows=1, cols=2)
                table.autofit = False
                cell1, cell2 = table.rows[0].cells
                ancho_img = AREA_UTIL_ANCHO_CM / 2
                alto_img = AREA_UTIL_ALTO_CM
                for img, cell in zip(grupo, [cell1, cell2]):
                    width_cm, height_cm, _ = get_image_dimensions_cm(img)
                    escala_ancho = ancho_img / width_cm
                    escala_alto = alto_img / height_cm
                    escala = min(escala_ancho, escala_alto, 1.0)
                    new_width = width_cm * escala
                    new_height = height_cm * escala
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = p.add_run()
                    run.add_picture(img, width=Cm(new_width), height=Cm(new_height))
            else:
                # layout vertical: una encima de otra
                for img in grupo:
                    ancho_util = AREA_UTIL_ANCHO_CM
                    alto_util = AREA_UTIL_ALTO_CM / 2
                    width_cm, height_cm, _ = get_image_dimensions_cm(img)
                    escala_ancho = ancho_util / width_cm
                    escala_alto = alto_util / height_cm
                    escala = min(escala_ancho, escala_alto, 1.0)
                    new_width = width_cm * escala
                    new_height = height_cm * escala
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = p.add_run()
                    run.add_picture(img, width=Cm(new_width), height=Cm(new_height))
        idx += 2
        # solo agregar salto de pagina si hay mas imagenes despues
        if idx < n:
            doc.add_page_break()

def detectar_urls(texto):
    """
    Detecta URLs en un texto y las devuelve como lista.
    Maneja URLs pegadas sin espacios entre ellas.
    """
    if not texto:
        return []
    
    urls = []
    i = 0
    texto_len = len(texto)
    
    # Buscar patrones http:// o https://
    while i < texto_len:
        # Buscar el inicio de una URL
        if texto[i:i+7] == 'http://':
            inicio = i
            i += 7
            # Continuar hasta encontrar un carácter que no sea válido en una URL
            # o hasta encontrar el inicio de otra URL
            while i < texto_len:
                char = texto[i]
                # Si encontramos el inicio de otra URL, terminar la actual
                if texto[i:i+7] == 'http://' or texto[i:i+8] == 'https://':
                    break
                # Caracteres válidos en URL: letras, números, y algunos especiales
                if char.isalnum() or char in '-._~:/?#[]@!$&\'()*+,;=%':
                    i += 1
                else:
                    # Carácter no válido, terminar la URL
                    break
            url = texto[inicio:i]
            if url.startswith('http://') or url.startswith('https://'):
                urls.append(url)
        elif texto[i:i+8] == 'https://':
            inicio = i
            i += 8
            # Continuar hasta encontrar un carácter que no sea válido en una URL
            # o hasta encontrar el inicio de otra URL
            while i < texto_len:
                char = texto[i]
                # Si encontramos el inicio de otra URL, terminar la actual
                if texto[i:i+7] == 'http://' or texto[i:i+8] == 'https://':
                    break
                # Caracteres válidos en URL
                if char.isalnum() or char in '-._~:/?#[]@!$&\'()*+,;=%':
                    i += 1
                else:
                    # Carácter no válido, terminar la URL
                    break
            url = texto[inicio:i]
            if url.startswith('http://') or url.startswith('https://'):
                urls.append(url)
        else:
            i += 1
    
    return urls

def procesar_links_pegados(texto_entrada):
    """
    Procesa texto que puede contener múltiples links pegados.
    Maneja URLs pegadas sin espacios entre ellas.
    Retorna una lista de URLs válidas y únicas.
    """
    if not texto_entrada:
        return []
    
    # Limpiar el texto: eliminar espacios al inicio y final
    texto_entrada = texto_entrada.strip()
    
    # Usar la función mejorada de detección que maneja URLs pegadas
    urls_detectadas = detectar_urls(texto_entrada)
    
    if urls_detectadas:
        # Limpiar las URLs (eliminar espacios al final, caracteres especiales)
        urls_limpias = []
        for url in urls_detectadas:
            # Limpiar la URL: eliminar espacios, saltos de línea, comas al final
            url_limpia = url.rstrip(' \n\r\t,;. ')
            # Verificar que sigue siendo una URL válida y tiene al menos el protocolo y dominio
            if (url_limpia.startswith('http://') or url_limpia.startswith('https://')) and len(url_limpia) > 10:
                urls_limpias.append(url_limpia)
        
        # Retornar URLs únicas manteniendo el orden
        return list(dict.fromkeys(urls_limpias))
    
    # Si no se detectaron URLs, intentar separar manualmente por delimitadores
    # Separar por saltos de línea, espacios múltiples, comas, punto y coma, etc.
    posibles_links = re.split(r'[\s,\n\r\t;]+', texto_entrada)
    
    # Filtrar solo los que parecen URLs
    links_validos = []
    for posible_link in posibles_links:
        posible_link = posible_link.strip().rstrip('.,;')
        if posible_link:
            # Verificar si parece una URL (empieza con http:// o https://)
            if posible_link.startswith('http://') or posible_link.startswith('https://'):
                links_validos.append(posible_link)
            # También intentar detectar URLs en el texto
            else:
                urls_en_texto = detectar_urls(posible_link)
                links_validos.extend(urls_en_texto)
    
    # Eliminar duplicados manteniendo el orden
    return list(dict.fromkeys(links_validos))

def procesar_texto_con_links(paragraph, texto):
    """
    Procesa un texto y agrega hipervinculos donde encuentre URLs.
    Si no hay URLs, agrega el texto normal.
    """
    urls = detectar_urls(texto)
    
    if not urls:
        # No hay URLs, agregar texto normal
        paragraph.add_run(texto)
        return
    
    # Hay URLs, procesar el texto
    ultimo_indice = 0
    for url in urls:
        # Agregar texto antes de la URL
        indice_url = texto.find(url, ultimo_indice)
        if indice_url > ultimo_indice:
            texto_antes = texto[ultimo_indice:indice_url]
            if texto_antes:
                paragraph.add_run(texto_antes)
        
        # Agregar el hipervinculo
        agregar_hipervinculo(paragraph, url, url)
        
        ultimo_indice = indice_url + len(url)
    
    # Agregar texto restante despues de la ultima URL
    if ultimo_indice < len(texto):
        texto_restante = texto[ultimo_indice:]
        if texto_restante:
            paragraph.add_run(texto_restante)

def ordenar_carpetas_numericamente(lista_carpetas):
    """
    Ordena las carpetas numéricamente basándose en el número después de 'Obligación'.
    Ejemplo: 'Obligación 1', 'Obligación 2', 'Obligación 10' -> 1, 2, 10 (no 1, 10, 2)
    """
    def extraer_numero(carpeta):
        # Buscar el patrón "Obligación" seguido de un número
        match = re.search(r'Obligaci[oó]n\s*(\d+)', carpeta, re.IGNORECASE)
        if match:
            # Retornar el número como entero para ordenamiento numérico
            return int(match.group(1))
        else:
            # Si no tiene número, ponerlo al final
            return float('inf')
    
    # Ordenar usando la función de extracción de número
    return sorted(lista_carpetas, key=extraer_numero)

# Obtener lista de carpetas
carpetas = [d for d in os.listdir(RUTA_PRINCIPAL)
            if os.path.isdir(os.path.join(RUTA_PRINCIPAL, d)) and d not in ['WORD', 'PDF']]

# Ordenar carpetas numéricamente
carpetas = ordenar_carpetas_numericamente(carpetas)

carpetas_no_procesadas = []
carpetas_sin_imagenes_para_agregar = []
carpetas_vacias_procesadas = []

print("="*60)
print("PROCESAMIENTO CARPETA POR CARPETA")
print("="*60)

# Procesar cada carpeta individualmente
print("\n💡 TIPS: Puedes omitir una carpeta escribiendo 'omitir' o 'skip'")
print("   Puedes cancelar todo el proceso con Ctrl+C\n")

for carpeta in carpetas:
    print(f"\n{'='*60}")
    print(f"Procesando carpeta: {carpeta}")
    print(f"{'='*60}")
    
    ruta_carpeta = os.path.join(RUTA_PRINCIPAL, carpeta)
    nombre_word = f"{carpeta}.docx"
    ruta_word = os.path.join(ruta_carpeta, nombre_word)  # SIEMPRE en la subcarpeta
    ruta_word_copia = os.path.join(CARPETA_WORD, nombre_word)  # copia para PDF

    # obtener lista de imagenes
    imagenes = []
    nombres_vistos = set()
    for archivo in os.listdir(ruta_carpeta):
        nombre, ext = os.path.splitext(archivo)
        if ext.lower() in EXT_IMAGEN and archivo not in nombres_vistos:
            imagenes.append(os.path.join(ruta_carpeta, archivo))
            nombres_vistos.add(archivo)
    imagenes.sort()

    # si ya existe el documento Word en la subcarpeta
    if os.path.exists(ruta_word):
        try:
            doc = Document(ruta_word)
            titulo_existente, comentario_existente = extraer_titulo_comentario(doc)
            print(f"[INFO] Documento existente: {nombre_word}")
            print(f"  Titulo detectado: {titulo_existente}")
            print(f"  Comentario detectado: {comentario_existente}")
            if imagenes:
                print(f"  Anadiendo imagenes al documento existente...")
                print(f"  Imagenes encontradas en la carpeta: {len(imagenes)}")
                imagenes_a_agregar = verificar_imagenes_nuevas(doc, imagenes)
                if not imagenes_a_agregar:
                    print(f"  No hay imagenes nuevas para agregar.")
                else:
                    print(f"  Se agregaran {len(imagenes_a_agregar)} imagenes nuevas")
                    insertar_imagenes_dos_por_pagina(doc, imagenes_a_agregar)
                    print(f"  Imagenes anadidas exitosamente")
            else:
                print(f"  No se encontraron imagenes en la carpeta")
                carpetas_sin_imagenes_para_agregar.append(carpeta)
            
            # Guardar y copiar siempre, incluso si no se agregaron imagenes
            doc.save(ruta_word)
            print(f"  Documento guardado: {ruta_word}")
            if copiar_archivo_con_reintentos(ruta_word, ruta_word_copia):
                print(f"  Copia creada en: {ruta_word_copia}")
        except Exception as e:
            print(f"  ERROR al procesar documento existente {nombre_word}: {e}")
            import traceback
            traceback.print_exc()
        continue

    # Si no hay imagenes, preguntar titulo, comentario y links (siempre se ofrece la opción)
    if not imagenes:
        print(f"\n[INFO] Carpeta vacia (sin imagenes): {carpeta}")
        print("  Se te preguntara titulo, comentario y links. Puedes omitir la carpeta en cualquier paso.")
        
        # Usar el nombre de la carpeta como título por defecto
        titulo_default = carpeta
        titulo = None
        comentario = None
        links = []
        cambiar_titulo = ''
        agregar_links = ''
        confirmar = ''
        
        # Bucle principal para permitir navegación hacia atrás
        while True:
            # Paso 1: Título
            while True:
                if titulo is None:
                    cambiar_titulo = input(f"  Titulo por defecto: {titulo_default}\n  ¿Deseas cambiar el titulo? (s/N/omitir/atras): ").strip().lower()
                else:
                    cambiar_titulo = input(f"  Titulo actual: {titulo}\n  ¿Deseas cambiar el titulo? (s/N/omitir/atras): ").strip().lower()
                
                if cambiar_titulo in ['omitir', 'skip', 'o']:
                    print(f"  ✓ Carpeta omitida: {carpeta}")
                    break
                
                if cambiar_titulo in ['atras', 'back', 'b']:
                    # Volver a la pregunta anterior (crear documento)
                    break
                
                if cambiar_titulo == 's':
                    titulo_input = input("  Ingresa el nuevo titulo (o 'atras' para volver): ").strip()
                    if titulo_input.lower() in ['atras', 'back', 'b']:
                        continue  # Volver a preguntar
                    titulo = titulo_input if titulo_input else titulo_default
                    break
                else:
                    titulo = titulo_default
                    break
            
            if cambiar_titulo in ['omitir', 'skip', 'o']:
                break
            if cambiar_titulo in ['atras', 'back', 'b']:
                break
            
            # Paso 2: Comentario
            while True:
                comentario_input = input(f"  Comentario para el documento (o 'atras' para volver al titulo): ").strip()
                if comentario_input.lower() in ['atras', 'back', 'b']:
                    break  # Volver al título
                comentario = comentario_input
                break
            
            if comentario_input.lower() in ['atras', 'back', 'b']:
                continue  # Volver al paso del título
            
            # Paso 3: Links
            while True:
                agregar_links = input("  ¿Deseas agregar links? (s/N/omitir/atras): ").strip().lower()
                
                if agregar_links in ['omitir', 'skip', 'o']:
                    print(f"  ✓ Carpeta omitida: {carpeta}")
                    break
                
                if agregar_links in ['atras', 'back', 'b']:
                    break  # Volver al comentario
                
                if agregar_links == 's':
                    print("  Puedes pegar todos los links de una vez desde WhatsApp (Ctrl+V):")
                    print("  O ingresar uno por uno (presiona Enter sin texto para terminar):")
                    texto_links = input("    Links (o 'atras' para volver): ").strip()
                    
                    if texto_links.lower() in ['atras', 'back', 'b']:
                        continue  # Volver a preguntar sobre links
                    
                    if texto_links:
                        links_procesados = procesar_links_pegados(texto_links)
                        links.extend(links_procesados)
                        
                        if links_procesados:
                            print(f"    ✓ Se detectaron {len(links_procesados)} link(s):")
                            for idx, link in enumerate(links_procesados[:3], 1):
                                print(f"      {idx}. {link[:60]}{'...' if len(link) > 60 else ''}")
                            if len(links_procesados) > 3:
                                print(f"      ... y {len(links_procesados) - 3} más")
                        else:
                            print("    No se detectaron links automáticamente. Modo manual:")
                            while True:
                                link = input("      Link (o 'atras' para volver): ").strip()
                                if link.lower() in ['atras', 'back', 'b']:
                                    break
                                if not link:
                                    break
                                links_procesados = procesar_links_pegados(link)
                                links.extend(links_procesados)
                    else:
                        while True:
                            link = input("    Link (o 'atras' para volver): ").strip()
                            if link.lower() in ['atras', 'back', 'b']:
                                break
                            if not link:
                                break
                            links_procesados = procesar_links_pegados(link)
                            links.extend(links_procesados)
                    
                    links = list(dict.fromkeys(links))
                    break
                else:
                    links = []
                    break
            
            if agregar_links in ['omitir', 'skip', 'o']:
                break
            if agregar_links in ['atras', 'back', 'b']:
                continue  # Volver al comentario
            
            # Paso 4: Confirmación
            print(f"\n  Resumen del documento:")
            print(f"    Titulo: {titulo}")
            print(f"    Comentario: {comentario[:50]}{'...' if len(comentario) > 50 else ''}")
            print(f"    Links: {len(links)}")
            
            confirmar = input("\n  ¿Confirmar y crear el documento? (s/N/omitir/atras): ").strip().lower()
            
            if confirmar in ['omitir', 'skip', 'o']:
                print(f"  ✓ Carpeta omitida: {carpeta}")
                break
            
            if confirmar in ['atras', 'back', 'b']:
                continue  # Volver a preguntar sobre links
            
            if confirmar == 's':
                break  # Continuar con la creación del documento
            else:
                print(f"  ✓ Documento no creado para: {carpeta}")
                break
        
        if cambiar_titulo in ['omitir', 'skip', 'o', 'atras', 'back', 'b'] or agregar_links in ['omitir', 'skip', 'o'] or confirmar in ['omitir', 'skip', 'o']:
            continue
        if confirmar != 's':
            continue
        
        # Crear documento (carpeta vacia)
        doc = Document()
        sections = doc.sections
        for section in sections:
            section.top_margin = Cm(MARGEN_VERTICAL_CM)
            section.bottom_margin = Cm(MARGEN_VERTICAL_CM)
            section.left_margin = Cm(MARGEN_HORIZONTAL_CM)
            section.right_margin = Cm(MARGEN_HORIZONTAL_CM)
        
        # Agregar titulo
        if titulo:
            doc.add_heading(titulo, 0)
        
        # Agregar comentario
        if comentario and comentario.strip():
            p_comentario = doc.add_paragraph()
            # Procesar comentario para detectar links automaticamente
            procesar_texto_con_links(p_comentario, comentario)
            # Aplicar formato a todos los runs del comentario (excepto hipervinculos)
            for run in p_comentario.runs:
                # Verificar si el run contiene un hipervinculo
                if not run._element.xpath('.//w:hyperlink'):
                    run.font.name = 'Arial Black'
                    run.font.size = Pt(16)
            p_comentario.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_comentario.paragraph_format.space_after = Pt(14)
        
        # Agregar links si los hay
        if links:
            doc.add_paragraph()  # Espacio
            p_links = doc.add_paragraph()
            p_links.add_run("Links:").bold = True
            p_links.paragraph_format.space_after = Pt(6)
            
            for link in links:
                p_link = doc.add_paragraph()
                p_link.alignment = WD_ALIGN_PARAGRAPH.LEFT
                agregar_hipervinculo(p_link, link, link)
                p_link.paragraph_format.space_after = Pt(4)
        
        doc.save(ruta_word)
        print(f"  Documento Word creado: {ruta_word}")
        if copiar_archivo_con_reintentos(ruta_word, ruta_word_copia):
            print(f"  Copia creada en: {ruta_word_copia}")
        carpetas_vacias_procesadas.append(carpeta)
        continue  # Siguiente carpeta; no ejecutar bloque "con imagenes"

    # crear nuevo documento en la subcarpeta (con imagenes)
    print(f"\n[INFO] Carpeta con imagenes: {carpeta}")
    print(f"  Imagenes encontradas: {len(imagenes)}")
    
    # Usar el nombre de la carpeta como título por defecto
    titulo_default = carpeta
    titulo = None
    comentario = None
    links = []
    cambiar_titulo = ''
    agregar_links = ''
    confirmar = ''
    
    # Bucle principal para permitir navegación hacia atrás
    while True:
        # Paso 1: Título
        while True:
            if titulo is None:
                cambiar_titulo = input(f"  Titulo por defecto: {titulo_default}\n  ¿Deseas cambiar el titulo? (s/N/omitir/atras): ").strip().lower()
            else:
                cambiar_titulo = input(f"  Titulo actual: {titulo}\n  ¿Deseas cambiar el titulo? (s/N/omitir/atras): ").strip().lower()
            
            if cambiar_titulo in ['omitir', 'skip', 'o']:
                print(f"  ✓ Carpeta omitida: {carpeta}")
                break
            
            if cambiar_titulo in ['atras', 'back', 'b']:
                # No hay paso anterior, solo omitir
                print(f"  ✓ Carpeta omitida: {carpeta}")
                break
            
            if cambiar_titulo == 's':
                titulo_input = input("  Ingresa el nuevo titulo (o 'atras' para volver): ").strip()
                if titulo_input.lower() in ['atras', 'back', 'b']:
                    continue  # Volver a preguntar
                titulo = titulo_input if titulo_input else titulo_default
                break
            else:
                titulo = titulo_default
                break
        
        if cambiar_titulo in ['omitir', 'skip', 'o', 'atras', 'back', 'b']:
            break
        
        # Paso 2: Comentario
        while True:
            comentario_input = input(f"  Comentario para el documento (o 'atras' para volver al titulo): ").strip()
            if comentario_input.lower() in ['atras', 'back', 'b']:
                break  # Volver al título
            comentario = comentario_input
            break
        
        if comentario_input.lower() in ['atras', 'back', 'b']:
            continue  # Volver al paso del título
        
        # Paso 3: Links
        while True:
            agregar_links = input("  ¿Deseas agregar links? (s/N/omitir/atras): ").strip().lower()
            
            if agregar_links in ['omitir', 'skip', 'o']:
                print(f"  ✓ Carpeta omitida: {carpeta}")
                break
            
            if agregar_links in ['atras', 'back', 'b']:
                break  # Volver al comentario
            
            if agregar_links == 's':
                print("  Puedes pegar todos los links de una vez desde WhatsApp (Ctrl+V):")
                print("  O ingresar uno por uno (presiona Enter sin texto para terminar):")
                texto_links = input("    Links (o 'atras' para volver): ").strip()
                
                if texto_links.lower() in ['atras', 'back', 'b']:
                    continue  # Volver a preguntar sobre links
                
                if texto_links:
                    # Procesar links pegados (pueden ser múltiples en una línea)
                    links_procesados = procesar_links_pegados(texto_links)
                    links.extend(links_procesados)
                    
                    # Si se detectaron links, mostrarlos
                    if links_procesados:
                        print(f"    ✓ Se detectaron {len(links_procesados)} link(s):")
                        # Mostrar los primeros 3 links como ejemplo
                        for idx, link in enumerate(links_procesados[:3], 1):
                            print(f"      {idx}. {link[:60]}{'...' if len(link) > 60 else ''}")
                        if len(links_procesados) > 3:
                            print(f"      ... y {len(links_procesados) - 3} más")
                    else:
                        # Si no se detectaron, intentar modo uno por uno
                        print("    No se detectaron links automáticamente. Modo manual:")
                        while True:
                            link = input("      Link (o 'atras' para volver): ").strip()
                            if link.lower() in ['atras', 'back', 'b']:
                                break
                            if not link:
                                break
                            links_procesados = procesar_links_pegados(link)
                            links.extend(links_procesados)
                else:
                    # Modo uno por uno si no se ingresó nada
                    while True:
                        link = input("    Link (o 'atras' para volver): ").strip()
                        if link.lower() in ['atras', 'back', 'b']:
                            break
                        if not link:
                            break
                        links_procesados = procesar_links_pegados(link)
                        links.extend(links_procesados)
                
                # Eliminar duplicados finales
                links = list(dict.fromkeys(links))
                break
            else:
                links = []
                break
        
        if agregar_links in ['omitir', 'skip', 'o']:
            break
        if agregar_links in ['atras', 'back', 'b']:
            continue  # Volver al comentario
        
        # Paso 4: Confirmación
        print(f"\n  Resumen del documento:")
        print(f"    Titulo: {titulo}")
        print(f"    Comentario: {comentario[:50]}{'...' if len(comentario) > 50 else ''}")
        print(f"    Links: {len(links)}")
        print(f"    Imagenes a procesar: {len(imagenes)}")
        
        confirmar = input("\n  ¿Confirmar y crear el documento? (s/N/omitir/atras): ").strip().lower()
        
        if confirmar in ['omitir', 'skip', 'o']:
            print(f"  ✓ Carpeta omitida: {carpeta}")
            break
        
        if confirmar in ['atras', 'back', 'b']:
            continue  # Volver a preguntar sobre links
        
        if confirmar == 's':
            break  # Continuar con la creación del documento
        else:
            print(f"  ✓ Documento no creado para: {carpeta}")
            break
    
    if cambiar_titulo in ['omitir', 'skip', 'o', 'atras', 'back', 'b'] or agregar_links in ['omitir', 'skip', 'o'] or confirmar in ['omitir', 'skip', 'o']:
        continue
    if confirmar != 's':
        continue

    doc = Document()
    sections = doc.sections
    for section in sections:
        section.top_margin = Cm(MARGEN_VERTICAL_CM)
        section.bottom_margin = Cm(MARGEN_VERTICAL_CM)
        section.left_margin = Cm(MARGEN_HORIZONTAL_CM)
        section.right_margin = Cm(MARGEN_HORIZONTAL_CM)
    
    # Agregar titulo
    if titulo:
        doc.add_heading(titulo, 0)
    
    # Agregar comentario
    if comentario and comentario.strip():
        p_comentario = doc.add_paragraph()
        # Procesar comentario para detectar links automaticamente
        procesar_texto_con_links(p_comentario, comentario)
        # Aplicar formato a todos los runs del comentario (excepto hipervinculos)
        for run in p_comentario.runs:
            # Verificar si el run contiene un hipervinculo
            if not run._element.xpath('.//w:hyperlink'):
                run.font.name = 'Arial Black'
                run.font.size = Pt(16)
        p_comentario.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_comentario.paragraph_format.space_after = Pt(14)
    
    # Agregar links adicionales si los hay
    if links:
        doc.add_paragraph()  # Espacio
        p_links = doc.add_paragraph()
        p_links.add_run("Links:").bold = True
        p_links.paragraph_format.space_after = Pt(6)
        
        for link in links:
            p_link = doc.add_paragraph()
            p_link.alignment = WD_ALIGN_PARAGRAPH.LEFT
            agregar_hipervinculo(p_link, link, link)
            p_link.paragraph_format.space_after = Pt(4)
    
    # Agregar imagenes
    total_imgs = len(imagenes)
    print(f"  Procesando {total_imgs} imagenes...")
    if total_imgs > 0:
        insertar_imagenes_dos_por_pagina(doc, imagenes)
    
    doc.save(ruta_word)
    print(f"  Documento Word creado: {ruta_word}")
    if copiar_archivo_con_reintentos(ruta_word, ruta_word_copia):
        print(f"  Copia creada en: {ruta_word_copia}")

# convertir Word a PDF
print("\n" + "="*60)
print("CONVERSION A PDF")
print("="*60)
print("\nAbriendo documentos Word para revision...")
docs_word = [f for f in os.listdir(CARPETA_WORD) if f.lower().endswith('.docx')]

if not docs_word:
    print("No se encontraron documentos Word para procesar.")
    exit(0)

for docx_file in docs_word:
    ruta_docx = os.path.join(CARPETA_WORD, docx_file)
    try:
        subprocess.Popen(['start', '', ruta_docx], shell=True)
    except Exception as e:
        print(f"No se pudo abrir {ruta_docx}: {e}")

# Preguntar si quiere borrar ANTES de revisar (opcional)
while True:
    borrar_word_antes = input("\n¿Quieres borrar los documentos Word generados ANTES de revisarlos? (s/N): ").strip().lower()
    if borrar_word_antes == 's':
        for docx_file in docs_word:
            ruta_docx = os.path.join(CARPETA_WORD, docx_file)
            try:
                if os.path.exists(ruta_docx):
                    os.remove(ruta_docx)
                    print(f"Borrado: {ruta_docx}")
            except Exception as e:
                print(f"No se pudo borrar {ruta_docx}: {e}")
        print("\nTodos los documentos Word han sido borrados. puedes volver a ejecutar el script si necesitas modificar algo.")
        exit(0)
    elif borrar_word_antes == 'n' or borrar_word_antes == '':
        print("Continuando con la revision de documentos...")
        break
    else:
        print("Por favor, responde solo con 's' para borrar o 'n' para no borrar.")

# Actualizar la lista de documentos Word antes de convertir (por si se borraron manualmente)
docs_word = [f for f in os.listdir(CARPETA_WORD) if f.lower().endswith('.docx')]

if not docs_word:
    print("No hay documentos Word disponibles para convertir a PDF.")
    exit(0)

input("\n¿Deseas continuar con la conversion a PDF? (Presiona Enter para continuar o Ctrl+C para cancelar)")

print("Convirtiendo documentos a PDF...")
for docx_file in docs_word:
    ruta_docx = os.path.join(CARPETA_WORD, docx_file)
    ruta_pdf = os.path.join(CARPETA_PDF, docx_file.replace('.docx', '.pdf'))
    if not os.path.exists(ruta_docx):
        print(f"Advertencia: El archivo {ruta_docx} no existe, saltando...")
        continue
    try:
        convert(ruta_docx, ruta_pdf)
        print(f"Convertido: {docx_file} -> PDF")
    except Exception as e:
        print(f"Error convirtiendo {docx_file} a PDF: {e}")

# Preguntar si quiere borrar DESPUES de convertir a PDF
print("\n" + "="*60)
while True:
    borrar_word_despues = input("¿Quieres borrar los documentos Word generados DESPUES de la conversion? (s/N): ").strip().lower()
    if borrar_word_despues == 's':
        # Actualizar la lista de documentos Word
        docs_word_para_borrar = [f for f in os.listdir(CARPETA_WORD) if f.lower().endswith('.docx')]
        borrados = 0
        for docx_file in docs_word_para_borrar:
            ruta_docx = os.path.join(CARPETA_WORD, docx_file)
            try:
                if os.path.exists(ruta_docx):
                    os.remove(ruta_docx)
                    print(f"Borrado: {ruta_docx}")
                    borrados += 1
            except Exception as e:
                print(f"No se pudo borrar {ruta_docx}: {e}")
        if borrados > 0:
            print(f"\n✓ Se borraron {borrados} documento(s) Word.")
        else:
            print("\nNo se encontraron documentos Word para borrar.")
        break
    elif borrar_word_despues == 'n' or borrar_word_despues == '':
        print("No se borraron los documentos Word generados.")
        break
    else:
        print("Por favor, responde solo con 's' para borrar o 'n' para no borrar.")

# reportes finales
print("\n" + "="*60)
print("REPORTE FINAL")
print("="*60)

if carpetas_no_procesadas:
    print("\nCarpetas no procesadas (ya tenian Word):")
    for c in carpetas_no_procesadas:
        print(f"- {c}")

if carpetas_sin_imagenes_para_agregar:
    print("\nCarpetas con Word existente sin imagenes para agregar:")
    for c in carpetas_sin_imagenes_para_agregar:
        print(f"- {c}")

if carpetas_vacias_procesadas:
    print("\nCarpetas vacias procesadas (documentos creados sin imagenes):")
    for c in carpetas_vacias_procesadas:
        print(f"- {c}")

print(f"\nDocumentos Word procesados: {len(docs_word)}")
print(f"Ubicacion de archivos Word: {CARPETA_WORD}")
print(f"Ubicacion de archivos PDF: {CARPETA_PDF}")
print("\n¡Proceso completado!")

