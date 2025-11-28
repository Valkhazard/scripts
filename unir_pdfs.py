import os
from PyPDF2 import PdfMerger
import tkinter as tk
from tkinter import filedialog, messagebox

def seleccionar_archivos_pdf():
    """
    Abre un diálogo para seleccionar archivos PDF.
    Retorna una lista con las rutas de los archivos seleccionados.
    """
    root = tk.Tk()
    root.withdraw()  # Ocultar la ventana principal
    
    archivos = filedialog.askopenfilenames(
        title="Selecciona los archivos PDF a unir",
        filetypes=[("Archivos PDF", "*.pdf"), ("Todos los archivos", "*.*")]
    )
    
    root.destroy()
    return list(archivos)

def unir_pdfs(archivos_pdf, archivo_salida):
    """
    Une múltiples archivos PDF en uno solo.
    
    Args:
        archivos_pdf: Lista con las rutas de los archivos PDF a unir
        archivo_salida: Ruta del archivo PDF resultante
    """
    if len(archivos_pdf) < 2:
        raise ValueError("Se necesitan al menos 2 archivos PDF para unir")
    
    merger = PdfMerger()
    
    try:
        print(f"\nUniendo {len(archivos_pdf)} archivo(s) PDF...")
        
        for i, archivo in enumerate(archivos_pdf, 1):
            if not os.path.exists(archivo):
                raise FileNotFoundError(f"El archivo no existe: {archivo}")
            
            print(f"  [{i}/{len(archivos_pdf)}] Agregando: {os.path.basename(archivo)}")
            merger.append(archivo)
        
        # Guardar el archivo resultante
        print(f"\nGuardando archivo unido: {archivo_salida}")
        merger.write(archivo_salida)
        merger.close()
        
        print(f"✓ ¡Archivos unidos exitosamente!")
        print(f"  Archivo resultante: {archivo_salida}")
        
        return True
        
    except Exception as e:
        merger.close()
        raise e

def main():
    """
    Función principal del script.
    """
    print("="*60)
    print("UNIR ARCHIVOS PDF")
    print("="*60)
    
    # Seleccionar archivos PDF
    print("\nSelecciona los archivos PDF que deseas unir...")
    archivos_pdf = seleccionar_archivos_pdf()
    
    if not archivos_pdf:
        print("No se seleccionaron archivos. Operación cancelada.")
        return
    
    if len(archivos_pdf) < 2:
        print("Error: Se necesitan al menos 2 archivos PDF para unir.")
        return
    
    print(f"\nArchivos seleccionados ({len(archivos_pdf)}):")
    for i, archivo in enumerate(archivos_pdf, 1):
        print(f"  {i}. {os.path.basename(archivo)}")
    
    # Confirmar orden
    print("\nLos archivos se unirán en el orden mostrado arriba.")
    cambiar_orden = input("¿Deseas cambiar el orden? (s/N): ").strip().lower()
    
    if cambiar_orden == 's':
        print("\nIngresa el nuevo orden (ejemplo: 2 1 3 para intercambiar el primero y segundo):")
        nuevo_orden = input("Orden: ").strip().split()
        try:
            indices = [int(x) - 1 for x in nuevo_orden]
            if len(indices) != len(archivos_pdf) or any(i < 0 or i >= len(archivos_pdf) for i in indices):
                print("Error: Orden inválido. Se usará el orden original.")
            else:
                archivos_pdf = [archivos_pdf[i] for i in indices]
                print("\nNuevo orden:")
                for i, archivo in enumerate(archivos_pdf, 1):
                    print(f"  {i}. {os.path.basename(archivo)}")
        except ValueError:
            print("Error: Orden inválido. Se usará el orden original.")
    
    # Seleccionar ubicación y nombre del archivo resultante
    print("\nSelecciona dónde guardar el archivo PDF unido...")
    root = tk.Tk()
    root.withdraw()
    
    archivo_salida = filedialog.asksaveasfilename(
        title="Guardar PDF unido como",
        defaultextension=".pdf",
        filetypes=[("Archivos PDF", "*.pdf"), ("Todos los archivos", "*.*")]
    )
    
    root.destroy()
    
    if not archivo_salida:
        print("Operación cancelada.")
        return
    
    # Unir los PDFs
    try:
        unir_pdfs(archivos_pdf, archivo_salida)
        
        # Preguntar si desea abrir el archivo
        abrir = input("\n¿Deseas abrir el archivo PDF resultante? (s/N): ").strip().lower()
        if abrir == 's':
            try:
                os.startfile(archivo_salida)  # Windows
            except AttributeError:
                try:
                    os.system(f'open "{archivo_salida}"')  # macOS
                except:
                    os.system(f'xdg-open "{archivo_salida}"')  # Linux
    except Exception as e:
        print(f"\n❌ Error al unir los archivos PDF: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nOperación cancelada por el usuario.")
    except Exception as e:
        print(f"\n❌ Error inesperado: {e}")
        import traceback
        traceback.print_exc()

