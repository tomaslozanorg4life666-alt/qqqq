import os
import json
import warnings
import pandas as pd
from thefuzz import process
from openpyxl import load_workbook
from tkinter import Tk, filedialog
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import getpass
import traceback
from datetime import datetime

# --- IGNORAR ADVERTENCIAS ---
warnings.filterwarnings("ignore", category=FutureWarning)

# --- RUTA DE TRABAJO ---
carpeta = r"C:\ccopia\Archivos"
config_path = os.path.join(carpeta, "configgg.json")
config_email_path = os.path.join(carpeta, "email_config.json")

# ======================================================
#  FUNCIONES DE CONFIGURACIÓN EMAIL
# ======================================================

def guardar_config_email(smtp_server, smtp_port, email_remitente, email_password, destinatario):
    """Guarda la configuración del email"""
    config = {
        "smtp_server": smtp_server,
        "smtp_port": smtp_port,
        "email_remitente": email_remitente,
        "email_password": email_password,
        "destinatario": destinatario
    }
    with open(config_email_path, "w") as f:
        json.dump(config, f)

def cargar_config_email():
    """Carga la configuración del email"""
    if os.path.exists(config_email_path):
        with open(config_email_path, "r") as f:
            return json.load(f)
    return None

def configurar_email():
    """Configura los parámetros del email"""
    print("\n📧 CONFIGURACIÓN DE CORREO ELECTRÓNICO")
    print("=" * 40)
    
    # Configuración SMTP
    print("\n🔧 Configuración del servidor SMTP:")
    print("   - Gmail: smtp.gmail.com, puerto 587")
    print("   - Outlook: smtp.office365.com, puerto 587")
    print("   - Yahoo: smtp.mail.yahoo.com, puerto 587")
    
    smtp_server = input("\n📨 Servidor SMTP (ej: smtp.gmail.com): ").strip()
    smtp_port = input("🔌 Puerto SMTP (ej: 587): ").strip()
    
    # Credenciales
    email_remitente = input("📤 Email remitente: ").strip()
    email_password = getpass.getpass("🔒 Contraseña del email (no se mostrará): ")
    destinatario = input("📥 Email destinatario: ").strip()
    
    # Guardar configuración
    guardar_config_email(smtp_server, smtp_port, email_remitente, email_password, destinatario)
    print("\n✅ Configuración de email guardada correctamente.")

# ======================================================
#  FUNCIÓN: ENVIAR CORREO CON REPORTE
# ======================================================

def enviar_correo_reporte():
    """Envía el reporte de usuarios que no subieron por correo"""
    try:
        # Cargar configuración de email
        config_email = cargar_config_email()
        if not config_email:
            print("❌ No hay configuración de email guardada.")
            print("   Por favor, configura el email primero (Opción 8).")
            return
        
        # Buscar el archivo de reporte más reciente
        archivos_reporte = [f for f in os.listdir(carpeta) if f.startswith("reporte_no_subieron_") and f.endswith(".xlsx")]
        if not archivos_reporte:
            print("❌ No se encontraron archivos de reporte en la carpeta.")
            print("   Genera un reporte primero (Opción 7).")
            return
        
        # Tomar el archivo más reciente
        archivo_reporte = max(archivos_reporte, key=lambda x: os.path.getctime(os.path.join(carpeta, x)))
        ruta_archivo = os.path.join(carpeta, archivo_reporte)
        
        print(f"\n📧 PREPARANDO ENVÍO DE CORREO")
        print(f"   Archivo: {archivo_reporte}")
        print(f"   De: {config_email['email_remitente']}")
        print(f"   Para: {config_email['destinatario']}")
        
        # Confirmar envío
        confirmar = input("\n¿Deseas enviar el correo? (s/n): ").strip().lower()
        if confirmar != 's':
            print("❌ Envío cancelado.")
            return
        
        # Crear mensaje
        msg = MIMEMultipart()
        msg['From'] = config_email['email_remitente']
        msg['To'] = config_email['destinatario']
        msg['Subject'] = f"REPORTE DE LAS CARPETAS QUE NO SUBIERON "
        
        # Cuerpo del mensaje
        cuerpo = f"""
        Buen día Sr.Jesus,
        
        Adjunto este archivo que dice las carpetas que no subieron.
        
        Este es un mensaje automático no responder.
        """
        msg.attach(MIMEText(cuerpo, 'plain'))
        
        # Adjuntar archivo
        with open(ruta_archivo, "rb") as attachment:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment.read())
        
        encoders.encode_base64(part)
        part.add_header(
            'Content-Disposition',
            f'attachment; filename= {archivo_reporte}'
        )
        msg.attach(part)
        
        # Enviar correo
        print("\n🔄 Conectando al servidor SMTP...")
        server = smtplib.SMTP(config_email['smtp_server'], config_email['smtp_port'])
        server.starttls()
        server.login(config_email['email_remitente'], config_email['email_password'])
        text = msg.as_string()
        server.sendmail(config_email['email_remitente'], config_email['destinatario'], text)
        server.quit()
        
        print("✅ Correo enviado exitosamente!")
        
    except smtplib.SMTPAuthenticationError:
        print("❌ Error de autenticación. Verifica usuario y contraseña.")
    except smtplib.SMTPException as e:
        print(f"❌ Error SMTP: {e}")
    except Exception as e:
        print(f"❌ Error enviando correo: {e}")

# ======================================================
#  FUNCIONES DE CONFIGURACIÓN
# ======================================================

def guardar_config(archivo):
    config = {"archivo": archivo}
    with open(config_path, "w") as f:
        json.dump(config, f)

def cargar_config():
    if os.path.exists(config_path):
        with open(config_path, "r") as f:
            return json.load(f)
    return None

def borrar_config():
    if os.path.exists(config_path):
        os.remove(config_path)
        print("🗑️ Configuración eliminada.\n")
    else:
        print("⚠️ No hay configuración guardada.\n")

def borrar_archivos_resultados():
    archivos = [
        os.path.join(carpeta, "resul.csv"),
        os.path.join(carpeta, "antepenultimos.xlsx"),
        os.path.join(carpeta, "reporte_no_subieron.xlsx")
    ]

    # Agregar archivos de reporte antiguos
    archivos_reporte = [f for f in os.listdir(carpeta) if f.startswith("reporte_no_subieron_") and f.endswith(".xlsx")]
    archivos.extend([os.path.join(carpeta, f) for f in archivos_reporte])

    encontrados = [a for a in archivos if os.path.exists(a)]
    if not encontrados:
        print("⚠️ No hay archivos de resultados para borrar.\n")
        return

    print("\n🚨 Se borrarán estos archivos:")
    for a in encontrados:
        print(" -", os.path.basename(a))

    confirmar = input("\n¿Deseas continuar? (s/n): ").lower()
    if confirmar == "s":
        for a in encontrados:
            try:
                os.remove(a)
                print("✅ Eliminado:", os.path.basename(a))
            except Exception as e:
                print(f"❌ No se pudo borrar {a}: {e}")
    else:
        print("❎ Cancelado.")

# ======================================================
#  FUNCIÓN DE MATCH
# ======================================================

def match_usuario(nombre, lista_usuarios):
    if pd.isna(nombre):
        return None
    match, score = process.extractOne(str(nombre), lista_usuarios)
    return match if score > 80 else None

# ======================================================
#  PROCESAMIENTO PRINCIPAL - MODIFICADO PARA CARPETAS
# ======================================================

def procesamiento_principal(archivo_seleccionado):
    """Ejecuta el procesamiento principal para el archivo de carpetas"""
    try:
        print("\n🔄 Iniciando procesamiento principal...")
        
        # Verificar archivo CSV
        ruta_csv = os.path.join(carpeta, "resul.csv")
        if not os.path.exists(ruta_csv):
            print("❌ No se encuentra resul.csv en la carpeta.")
            return
        
        # Cargar y procesar CSV
        df = pd.read_csv(ruta_csv)
        
        # Mostrar las columnas reales del CSV para depuración
        print("📊 Columnas encontradas en el CSV:")
        for i, col in enumerate(df.columns):
            print(f"   {i}: '{col}'")
        
        print("\n📊 Primeras filas del CSV:")
        print(df.head())
        
        # Identificar automáticamente las columnas
        columna_carpeta = None
        columna_tamano = None
        
        for col in df.columns:
            col_lower = str(col).lower()
            if 'carpeta' in col_lower or 'folder' in col_lower:
                columna_carpeta = col
            elif 'tama' in col_lower or 'size' in col_lower or 'bytes' in col_lower:
                columna_tamano = col
        
        if not columna_carpeta:
            # Tomar la primera columna como carpeta por defecto
            columna_carpeta = df.columns[0]
        
        if not columna_tamano:
            # Tomar la segunda columna como tamaño por defecto
            columna_tamano = df.columns[1] if len(df.columns) > 1 else None
        
        print(f"\n🔍 Columnas identificadas:")
        print(f"   Carpeta: '{columna_carpeta}'")
        print(f"   Tamaño: '{columna_tamano}'")
        
        # Extraer usuario (tomar directamente la carpeta como usuario)
        df["Usuario"] = df[columna_carpeta]
        
        # Limpiar datos - convertir tamaño a entero
        def limpiar_bytes(valor):
            if pd.isna(valor):
                return 0
            # Convertir a string y limpiar
            s = str(valor)
            # Remover comas de separadores de miles
            s = s.replace(',', '')
            # Quitar espacios
            s = s.replace(' ', '')
            # Convertir a entero
            try:
                return int(float(s)) if s else 0
            except:
                return 0
        
        if columna_tamano:
            df["Tamaño_Total_bytes"] = df[columna_tamano].apply(limpiar_bytes)
        else:
            df["Tamaño_Total_bytes"] = 0
        
        # Filtrar solo las columnas necesarias
        df = df[["Usuario", "Tamaño_Total_bytes"]]
        
        print("\n📊 Datos procesados:")
        print(df.head())
        print(f"\nTotal registros: {len(df)}")
        
        # Generar antepenúltimos (último registro por usuario)
        df_antepenultimos = (
            df.groupby("Usuario", group_keys=False)
            .apply(lambda x: x.iloc[-1])
            .reset_index(drop=True)
        )
        
        # Renombrar columna para consistencia
        df_antepenultimos = df_antepenultimos.rename(columns={"Tamaño_Total_bytes": "Tamaño Total (bytes)"})
        
        # Guardar antepenúltimos
        ante_path = os.path.join(carpeta, "antepenultimos.xlsx")
        df_antepenultimos.to_excel(ante_path, index=False)
        print(f"\n✅ Archivo antepenultimos.xlsx generado")
        print(f"   Registros guardados: {len(df_antepenultimos)}")
        
        # Preguntar día
        try:
            dia = int(input("\n📅 Ingresa el número de día de la hoja: "))
        except:
            print("❌ Día inválido.")
            return
        
        nombre_hoja = f"Dia {dia}"
        
        # Cargar archivo Excel de carpetas
        wb = load_workbook(archivo_seleccionado)
        
        if nombre_hoja not in wb.sheetnames:
            print(f"❌ La hoja {nombre_hoja} no existe en el archivo.")
            print(f"   Hojas disponibles: {wb.sheetnames}")
            return
        
        ws = wb[nombre_hoja]
        
        # ENCONTRAR LA TABLA QUE COMIENZA EN COLUMNA H
        # Buscar la fila donde empieza la tabla (fila con "Hora" en columna H)
        start_row = None
        for row in range(1, ws.max_row + 1):
            cell_value = ws.cell(row=row, column=8).value  # Columna H = 8
            if cell_value and "hora" in str(cell_value).lower():
                start_row = row
                break
        
        if not start_row:
            # Buscar cualquier celda con "hora" cerca de la columna H
            for row in range(1, 50):  # Buscar en primeras 50 filas
                for col in range(7, 10):  # Columnas G a I
                    cell_value = ws.cell(row=row, column=col).value
                    if cell_value and "hora" in str(cell_value).lower():
                        start_row = row
                        # Ajustar offset si no está exactamente en columna H
                        if col != 8:
                            print(f"⚠️  'Hora' encontrada en columna {chr(64+col)}, ajustando...")
                        break
                if start_row:
                    break
        
        if not start_row:
            # Si no encuentra, asumir que empieza en la fila 2
            start_row = 2
            print("⚠️ No se encontró el encabezado 'Hora'. Asumiendo fila 2 como inicio.")
        else:
            print(f"✅ Encabezado encontrado en fila {start_row}")
        
        # Leer los nombres de la columna I (columna 9)
        nombres_excel = []
        row_num = start_row + 1  # Saltar encabezado
        max_rows = 1000  # Límite para búsqueda
        
        for i in range(row_num, row_num + max_rows):
            nombre_val = ws.cell(row=i, column=9).value  # Columna I = 9
            if nombre_val and str(nombre_val).strip():
                nombres_excel.append((i, str(nombre_val).strip()))
            else:
                # Detenerse si encontramos una fila vacía
                break
        
        print(f"\n🔍 Encontrados {len(nombres_excel)} nombres en el Excel")
        
        # Hacer fuzzy match
        lista_usuarios = df_antepenultimos["Usuario"].astype(str).tolist()
        
        print("\n🔄 Realizando matching de usuarios...")
        matches = 0
        for excel_row, nombre_excel in nombres_excel:
            match = match_usuario(nombre_excel, lista_usuarios)
            if match:
                # Encontrar los bytes correspondientes
                mask = df_antepenultimos["Usuario"] == match
                bytes_nuevos = df_antepenultimos.loc[mask, "Tamaño Total (bytes)"].values
                if len(bytes_nuevos) > 0:
                    # Escribir en columna K (columna 11)
                    ws.cell(row=excel_row, column=11, value=bytes_nuevos[0])
                    print(f"   ✓ {nombre_excel} -> {match}: {bytes_nuevos[0]:,} bytes")
                    matches += 1
                else:
                    print(f"   ✗ {nombre_excel} -> {match}: No se encontraron bytes")
            else:
                print(f"   ✗ {nombre_excel}: No se encontró match")
        
        # Guardar cambios
        wb.save(archivo_seleccionado)
        
        print(f"\n✅ Procesamiento completado exitosamente!")
        print(f"📊 Hoja actualizada: {nombre_hoja}")
        print(f"👥 Usuarios emparejados: {matches}/{len(nombres_excel)}")
        print(f"💾 Archivo guardado: {archivo_seleccionado}")
        
    except Exception as e:
        print(f"❌ Error en el procesamiento principal: {e}")
        traceback.print_exc()

# ======================================================
#  FUNCIÓN: REPORTE DE USUARIOS QUE NO SUBIERON - MODIFICADO
# ======================================================

def generar_reporte_no_subieron():
    """
    Genera un reporte independiente de usuarios que NO subieron o disminuyeron
    para el archivo de carpetas
    """
    try:
        print("\n📄 Iniciando GENERAR REPORTE...")
        
        # 1) Cargar antepenúltimos
        ante_path = os.path.join(carpeta, "antepenultimos.xlsx")
        if not os.path.exists(ante_path):
            print("❌ No existe antepenultimos.xlsx. Ejecuta el procesamiento principal primero.")
            return
        
        ante = pd.read_excel(ante_path)
        print("✅ Cargado antepenultimos.xlsx")
        
        # 2) Seleccionar archivo de carpetas
        cfg = cargar_config()
        if cfg and os.path.exists(cfg.get("archivo", "")):
            usar_cfg = input(f"ℹ️ Usar archivo guardado '{cfg['archivo']}'? (s/n): ").strip().lower()
            if usar_cfg == "s":
                archivo_excel = cfg["archivo"]
            else:
                archivo_excel = None
        else:
            archivo_excel = None
        
        if not archivo_excel:
            print("\n📂 Selecciona el archivo de carpetas (.xlsx)...")
            Tk().withdraw()
            archivo_excel = filedialog.askopenfilename(
                title="Selecciona archivo de carpetas", 
                initialdir=carpeta, 
                filetypes=[("Excel", "*.xlsx")]
            )
            if not archivo_excel:
                print("❌ No seleccionaste archivo.")
                return
        
        # 3) Preguntar día
        dia = input("📅 Ingresa el número de día de la hoja (ej. 1): ").strip()
        if not dia.isdigit():
            print("❌ Día inválido.")
            return
        
        nombre_hoja = f"Dia {int(dia)}"
        
        # 4) Leer hoja y encontrar la tabla
        try:
            # Cargar el workbook
            wb = load_workbook(archivo_excel, data_only=True)
            
            if nombre_hoja not in wb.sheetnames:
                print(f"❌ La hoja {nombre_hoja} no existe.")
                print(f"   Hojas disponibles: {wb.sheetnames}")
                return
                
            ws = wb[nombre_hoja]
            
            # Buscar la tabla que comienza en columna H
            start_row = None
            for row in range(1, ws.max_row + 1):
                cell_value = ws.cell(row=row, column=8).value  # Columna H = 8
                if cell_value and "hora" in str(cell_value).lower():
                    start_row = row
                    break
            
            if not start_row:
                print("❌ No se encontró la tabla en columna H")
                return
            
            # Extraer datos de la tabla
            data = []
            current_row = start_row + 1
            
            while True:
                # Leer valores de las columnas H a K
                hora = ws.cell(row=current_row, column=8).value  # H
                nombre = ws.cell(row=current_row, column=9).value  # I
                bytes_antiguo = ws.cell(row=current_row, column=10).value  # J
                bytes_nuevo = ws.cell(row=current_row, column=11).value  # K
                
                # Detener si no hay nombre
                if not nombre or str(nombre).strip() == "":
                    break
                
                data.append({
                    "Hora": hora,
                    "Nombre": str(nombre).strip(),
                    "Bytes_Antiguo": bytes_antiguo,
                    "Bytes_Nuevo": bytes_nuevo
                })
                current_row += 1
            
            df_copia = pd.DataFrame(data)
            print(f"✅ Tabla cargada: {len(df_copia)} registros")
            
        except Exception as e:
            print(f"❌ Error leyendo hoja: {e}")
            traceback.print_exc()
            return
        
        # 5) Hacer fuzzy match con los usuarios de antepenúltimos
        print("\n🔍 Realizando matching de usuarios...")
        ante_usuarios = ante["Usuario"].astype(str).tolist()
        df_copia["Usuario_match"] = df_copia["Nombre"].apply(lambda x: match_usuario(x, ante_usuarios))
        
        # Estadísticas del matching
        matches_exitosos = df_copia["Usuario_match"].notna().sum()
        print(f"   Matching exitoso: {matches_exitosos}/{len(df_copia)} usuarios")
        
        # 6) Merge con antepenúltimos
        df_merge = df_copia.merge(
            ante[["Usuario", "Tamaño Total (bytes)"]], 
            left_on="Usuario_match", 
            right_on="Usuario", 
            how="left"
        )
        df_merge = df_merge.rename(columns={"Tamaño Total (bytes)": "Bytes_Esperados"})
        
        # 7) CONVERSIÓN SEGURA DE BYTES
        def safe_to_int(x):
            try:
                if pd.isna(x): 
                    return 0
                # Convertir a string y limpiar
                s = str(x).strip()
                # Remover comas de separadores de miles
                s = s.replace(',', '')
                # Quitar espacios
                s = s.replace(' ', '')
                # Convertir a float y luego a int
                return int(float(s)) if s else 0
            except Exception as e:
                return 0
        
        print(f"\n🔄 Convirtiendo valores de bytes...")
        df_merge["Bytes_Antiguo_Clean"] = df_merge["Bytes_Antiguo"].apply(safe_to_int)
        df_merge["Bytes_Nuevo_Clean"] = df_merge["Bytes_Nuevo"].apply(safe_to_int)
        df_merge["Bytes_Esperados"] = df_merge["Bytes_Esperados"].fillna(0).astype(int)
        
        # Usar Bytes_Nuevo_Clean para comparar (lo que está en el Excel)
        df_merge["Bytes_Comparar"] = df_merge["Bytes_Nuevo_Clean"]
        
        # 8) Calcular diferencia
        df_merge["Diferencia"] = df_merge["Bytes_Comparar"] - df_merge["Bytes_Antiguo_Clean"]
        
        # 9) Filtrar problemáticos
        criterio_problematicos = (df_merge["Diferencia"] <= 0) | (df_merge["Bytes_Comparar"] == 0)
        df_alertas = df_merge[criterio_problematicos].copy()
        
        def estado_row(row):
            if row["Bytes_Comparar"] == 0:
                return "No subió (0 bytes nuevos)"
            elif row["Diferencia"] < 0:
                return f"Disminuyó ({abs(row['Diferencia']):,} bytes)"
            elif row["Diferencia"] == 0:
                return "No subió (igual)"
            return "OK"
        
        df_alertas["Estado"] = df_alertas.apply(estado_row, axis=1)
        
        # 10) Preparar reporte final
        columnas_reporte = ["Nombre", "Bytes_Antiguo_Clean", "Bytes_Comparar", "Diferencia", "Estado"]
        
        # Renombrar para claridad
        df_alertas = df_alertas.rename(columns={
            "Bytes_Antiguo_Clean": "Bytes_Antiguo",
            "Bytes_Comparar": "Bytes_Nuevo"
        })
        
        columnas_reporte = [c for c in columnas_reporte if c in df_alertas.columns]
        reporte_final = df_alertas[columnas_reporte]
        
        # 11) Guardar reporte
        fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_reporte = os.path.join(carpeta, f"reporte_no_subieron_{fecha}.xlsx")
        reporte_final.to_excel(ruta_reporte, index=False)
        
        print(f"\n🎉 REPORTE GENERADO EXITOSAMENTE")
        print(f"📁 Archivo: {ruta_reporte}")
        print(f"📊 Total registros analizados: {len(df_merge)}")
        print(f"🚨 Registros problemáticos: {len(reporte_final)}")
        
        if not reporte_final.empty:
            print(f"\n📈 RESUMEN POR ESTADO:")
            resumen = reporte_final["Estado"].value_counts()
            for estado, cantidad in resumen.items():
                print(f"   {estado}: {cantidad} usuarios")
            
            # Mostrar primeros problemas detectados
            print(f"\n🔍 PRIMEROS REGISTROS PROBLEMÁTICOS:")
            for i in range(min(3, len(reporte_final))):
                row = reporte_final.iloc[i]
                print(f"   {row['Nombre']}: {row['Estado']}")
        
        else:
            print("✅ ¡No se encontraron usuarios problemáticos!")
        
    except Exception as e:
        print(f"❌ Error generando reporte: {e}")
        traceback.print_exc()

# ======================================================
#  MENÚ PRINCIPAL
# ======================================================

def menu_principal():
    """Menú principal del programa"""
    while True:
        print("\n" + "="*50)
        print("           SISTEMA DE CONTROL DE CARPETAS")
        print("="*50)
        print("1️⃣  Ejecutar procesamiento principal")
        print("2️⃣  Seleccionar nuevo archivo de carpetas")
        print("3️⃣  Ver archivo guardado")
        print("4️⃣  Borrar configuración guardada")
        print("5️⃣  Salir")
        print("6️⃣  Borrar archivos de resultados")
        print("7️⃣  📊 Generar reporte de usuarios que NO subieron")
        print("8️⃣  📧 Configurar envío por correo")
        print("9️⃣  📤 Enviar reporte por correo")
        
        opcion = input("\n👉 Elige una opción (1-9): ").strip()
        
        if opcion == "1":
            config = cargar_config()
            if config and os.path.exists(config["archivo"]):
                print(f"\n📄 Usando archivo guardado: {config['archivo']}")
                return "1", config["archivo"]
            else:
                print("\n⚠️ No hay archivo guardado válido. Usa la opción 2 primero.")
                continue
        
        elif opcion == "2":
            print("\n📂 Selecciona el archivo de carpetas (.xlsx)...")
            Tk().withdraw()
            archivo_excel = filedialog.askopenfilename(
                title="Selecciona archivo de carpetas", 
                initialdir=carpeta, 
                filetypes=[("Excel", "*.xlsx")]
            )
            if archivo_excel:
                guardar_config(archivo_excel)
                print(f"✅ Archivo guardado: {archivo_excel}")
                return "2", archivo_excel
            else:
                print("❌ No seleccionaste archivo.")
                continue
        
        elif opcion == "3":
            config = cargar_config()
            if config:
                print(f"\n📄 Archivo guardado: {config['archivo']}")
                print(f"   Existe: {'✅ Sí' if os.path.exists(config['archivo']) else '❌ No'}")
            else:
                print("\n⚠️ No hay archivo guardado.")
        
        elif opcion == "4":
            borrar_config()
        
        elif opcion == "6":
            borrar_archivos_resultados()
        
        elif opcion == "7":
            generar_reporte_no_subieron()
            input("\nPresiona ENTER para continuar...")
        
        elif opcion == "8":
            configurar_email()
            input("\nPresiona ENTER para continuar...")
        
        elif opcion == "9":
            enviar_correo_reporte()
            input("\nPresiona ENTER para continuar...")
        
        elif opcion == "5":
            print("👋 Saliendo del sistema...")
            exit()
        
        else:
            print("❌ Opción inválida.")

# ======================================================
#  EJECUCIÓN PRINCIPAL
# ======================================================

if __name__ == "__main__":
    # Verificar carpeta
    if not os.path.exists(carpeta):
        print(f"📁 Creando carpeta: {carpeta}")
        os.makedirs(carpeta, exist_ok=True)
    
    print("🚀 INICIANDO SISTEMA DE CONTROL DE CARPETAS")
    
    # Ejecutar menú
    try:
        opcion, archivo = menu_principal()
        
        # Si se seleccionó opción 1 o 2, ejecutar procesamiento
        if opcion in ("1", "2"):
            procesamiento_principal(archivo)
        
        input("\n🎯 Presiona ENTER para finalizar...")
    except Exception as e:
        print(f"❌ Error en el menú principal: {e}")
        traceback.print_exc()
        input("\nPresiona ENTER para salir...")