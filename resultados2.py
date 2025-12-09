import shutil
import os

# Configuración de rutas
ruta_origen = r"\\DESKTOP-P7REVFK\Copiatotalv2\resultados\resultados2.csv"
ruta_destino = r"C:\ccopia\Archivos"

try:
    # Copiar el archivo
    shutil.copy2(ruta_origen, ruta_destino)
    print(f"Archivo copiado exitosamente a: {ruta_destino}")
    
except FileNotFoundError:
    print("Error: Archivo de origen no encontrado")
    print(f"Verifica la ruta: {ruta_origen}")
except PermissionError:
    print("Error: Sin permisos para acceder al archivo o carpeta")
except Exception as e:
    print(f"Error inesperado: {e}")