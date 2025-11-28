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
config_path = os.path.join(carpeta, "config.json")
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
        msg['Subject'] = f"Reporte de usuarios que NO subieron - {archivo_reporte}"
        
        # Cuerpo del mensaje
        cuerpo = f"""
        Buen día,
        
        Adjunto se encuentra el reporte de usuarios que no subieron archivos o disminuyeron su tamaño.
        
        Archivo: {archivo_reporte}
        Fecha de generación: {archivo_reporte.replace('reporte_no_subieron_', '').replace('.xlsx', '')}
        
        Este es un mensaje automático.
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
        os.path.join(carpeta, "resultados1.csv"),
        os.path.join(carpeta, "resultados2.csv"),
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
    match, score = process.extractOne(str(nombre), lista_usuarios)
    return match if score > 80 else None

# ======================================================
#  FUNCIÓN: REPORTE DE USUARIOS QUE NO SUBIERON (SIMPLIFICADA)
# ======================================================

def generar_reporte_no_subieron():
    """
    Genera un reporte independiente de usuarios que NO subieron o disminuyeron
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

        # 2) Seleccionar archivo CopiaTotal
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
            print("\n📂 Selecciona el archivo CopiaTotal (.xlsx)...")
            Tk().withdraw()
            archivo_excel = filedialog.askopenfilename(
                title="Selecciona CopiaTotal", 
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

        # 4) Leer hoja y mostrar estructura REAL
        try:
            df_copia = pd.read_excel(archivo_excel, sheet_name=nombre_hoja)
            print(f"✅ Hoja '{nombre_hoja}' cargada")
            
            # Mostrar estructura real del Excel
            print(f"\n🔍 ESTRUCTURA DEL EXCEL:")
            print(f"   Filas: {len(df_copia)}, Columnas: {len(df_copia.columns)}")
            print(f"   Primeras filas para referencia:")
            print(df_copia.head(3).to_string())
            
        except Exception as e:
            print(f"❌ Error leyendo hoja: {e}")
            return

        # 5) DETECCIÓN INTELIGENTE DE COLUMNAS
        print(f"\n🎯 DETECTANDO COLUMNAS...")
        
        # Buscar columna de usuarios (normalmente columna B)
        columna_usuarios = None
        for i, col in enumerate(df_copia.columns):
            col_name = str(col).lower()
            # Buscar por nombre o por posición
            if any(keyword in col_name for keyword in ['usuario', 'user', 'nombre', 'name']) or i == 1:
                columna_usuarios = col
                print(f"✅ Columna de usuarios detectada: '{col}' (índice {i})")
                break
        
        if not columna_usuarios and len(df_copia.columns) > 1:
            columna_usuarios = df_copia.columns[1]  # Columna B por defecto
            print(f"⚠️  Usando columna por posición para usuarios: '{columna_usuarios}'")

        # Buscar columna de bytes antiguos (normalmente columna C)  
        columna_bytes_antiguos = None
        for i, col in enumerate(df_copia.columns):
            col_name = str(col).lower()
            if any(keyword in col_name for keyword in ['bytes', 'tamaño', 'size', 'antiguo', 'anterior', 'disco']):
                columna_bytes_antiguos = col
                print(f"✅ Columna de bytes antiguos detectada: '{col}' (índice {i})")
                break

        if not columna_bytes_antiguos and len(df_copia.columns) > 2:
            columna_bytes_antiguos = df_copia.columns[2]  # Columna C por defecto
            print(f"⚠️  Usando columna por posición para bytes: '{columna_bytes_antiguos}'")

        # CONFIRMACIÓN FINAL
        print(f"\n📋 CONFIGURACIÓN DETECTADA:")
        print(f"   👤 Columna usuarios: '{columna_usuarios}'")
        print(f"   💾 Columna bytes antiguos: '{columna_bytes_antiguos}'")
        
        confirmar = input("\n¿La configuración es correcta? (s/n): ").strip().lower()
        if confirmar != 's':
            print("❌ Configuración rechazada. Cancelando reporte.")
            return

        # 6) Hacer fuzzy match con los usuarios
        print("\n🔍 Realizando matching de usuarios...")
        ante_usuarios = ante["Usuario"].astype(str).tolist()
        df_copia["Usuario_match"] = df_copia[columna_usuarios].apply(lambda x: match_usuario(x, ante_usuarios))

        # Estadísticas del matching
        matches_exitosos = df_copia["Usuario_match"].notna().sum()
        print(f"   Matching exitoso: {matches_exitosos}/{len(df_copia)} usuarios")

        # 7) Merge con antepenúltimos
        df_merge = df_copia.merge(
            ante[["Usuario", "Tamaño Total (bytes)"]], 
            left_on="Usuario_match", 
            right_on="Usuario", 
            how="left"
        )
        df_merge = df_merge.rename(columns={"Tamaño Total (bytes)": "Bytes_Nuevo"})

        # 8) CONVERSIÓN SEGURA DE BYTES
        def safe_to_int(x):
            try:
                if pd.isna(x): 
                    return 0
                # Convertir a string y limpiar (quitar puntos como separadores de miles)
                s = str(x).strip()
                # Remover puntos que son separadores de miles, pero mantener punto decimal si existe
                if '.' in s and len(s.split('.')[-1]) <= 3:  # Probablemente separador de miles
                    s = s.replace('.', '')
                # Reemplazar coma decimal por punto
                s = s.replace(',', '.')
                # Convertir a float y luego a int
                return int(float(s)) if s else 0
            except Exception as e:
                print(f"⚠️  Error convirtiendo valor '{x}': {e}")
                return 0

        print(f"\n🔄 Convirtiendo valores de bytes...")
        df_merge["Bytes_Antiguo"] = df_merge[columna_bytes_antiguos].apply(safe_to_int)
        df_merge["Bytes_Nuevo"] = df_merge["Bytes_Nuevo"].fillna(0).astype(int)

        # Mostrar algunos ejemplos de conversión
        print("   Ejemplos de conversión:")
        for i in range(min(3, len(df_merge))):
            original = df_merge[columna_bytes_antiguos].iloc[i]
            convertido = df_merge["Bytes_Antiguo"].iloc[i]
            print(f"   '{original}' -> {convertido}")

        # 9) Calcular diferencia
        df_merge["Diferencia"] = df_merge["Bytes_Nuevo"] - df_merge["Bytes_Antiguo"]

        # 10) Filtrar problemáticos
        criterio_problematicos = (df_merge["Diferencia"] <= 0) | (df_merge["Bytes_Nuevo"] == 0)
        df_alertas = df_merge[criterio_problematicos].copy()

        def estado_row(row):
            if row["Bytes_Nuevo"] == 0:
                return "No subió (0 bytes nuevos)"
            elif row["Diferencia"] < 0:
                return f"Disminuyó ({abs(row['Diferencia']):,} bytes)"
            elif row["Diferencia"] == 0:
                return "No subió (igual)"
            return "OK"

        df_alertas["Estado"] = df_alertas.apply(estado_row, axis=1)

        # 11) Preparar reporte final
        columnas_reporte = []
        
        # Renombrar columnas para claridad
        if columna_usuarios in df_alertas.columns:
            df_alertas = df_alertas.rename(columns={columna_usuarios: "Usuario_Original"})
            columnas_reporte.append("Usuario_Original")
        
        if "Usuario_match" in df_alertas.columns:
            columnas_reporte.append("Usuario_Match")
        
        columnas_reporte.extend(["Bytes_Antiguo", "Bytes_Nuevo", "Diferencia", "Estado"])
        
        # Filtrar columnas que existen
        columnas_reporte = [c for c in columnas_reporte if c in df_alertas.columns]
        reporte_final = df_alertas[columnas_reporte]

        # 12) Guardar reporte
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
                print(f"   {row['Usuario_Original']}: {row['Estado']}")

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
        print("           SISTEMA DE CONTROL DE COPIAS")
        print("="*50)
        print("1️⃣  Ejecutar procesamiento principal")
        print("2️⃣  Seleccionar nuevo archivo CopiaTotal")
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
            print("\n📂 Selecciona el archivo CopiaTotal (.xlsx)...")
            Tk().withdraw()
            archivo_excel = filedialog.askopenfilename(
                title="Selecciona CopiaTotal", 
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
#  PROCESAMIENTO PRINCIPAL
# ======================================================

def procesamiento_principal(archivo_seleccionado):
    """Ejecuta el procesamiento principal del archivo"""
    try:
        print("\n🔄 Iniciando procesamiento principal...")
        
        # Verificar archivos CSV
        r1 = os.path.join(carpeta, "resultados1.csv")
        r2 = os.path.join(carpeta, "resultados2.csv")
        
        if not os.path.exists(r1) or not os.path.exists(r2):
            print("❌ No se encuentran resultados1.csv y/o resultados2.csv")
            return

        # Cargar y procesar CSVs
        df1 = pd.read_csv(r1)
        df2 = pd.read_csv(r2)
        df = pd.concat([df1, df2], ignore_index=True)

        # Extraer usuario
        df[["Area", "Usuario"]] = df["Carpeta"].str.split("\\", expand=True)

        # Limpiar datos
        df["Cantidad de Archivos"] = (
            df["Cantidad de Archivos"].astype(str)
            .str.extract(r"(\d+)")
            .fillna("0")
            .astype(int)
        )

        col_tamano = [c for c in df.columns if "Tamaño Total" in c][0]
        df["Tamaño Total (bytes)"] = (
            df[col_tamano].astype(str)
            .str.replace(r"[^\d]", "", regex=True)
            .replace("", "0")
            .astype(int)
        )

        df = df[["Area", "Usuario", "Cantidad de Archivos", "Tamaño Total (bytes)"]]

        # Generar antepenúltimos
        df_antepenultimos = (
            df.groupby("Usuario", group_keys=False)
            .apply(lambda x: x.iloc[-2] if len(x) >= 3 else x.iloc[-1])
            .reset_index(drop=True)
        )

        ante_path = os.path.join(carpeta, "antepenultimos.xlsx")
        df_antepenultimos.to_excel(ante_path, index=False)
        print("✅ Archivo antepenúltimos.xlsx generado")

        # Preguntar día
        try:
            dia = int(input("\n📅 Ingresa el número de día de la hoja: "))
        except:
            print("❌ Día inválido.")
            return

        nombre_hoja = f"Dia {dia}"

        # Actualizar Excel
        wb = load_workbook(archivo_seleccionado)

        if nombre_hoja not in wb.sheetnames:
            print(f"❌ La hoja {nombre_hoja} no existe en el archivo.")
            return

        ws = wb[nombre_hoja]
        df_copia = pd.read_excel(archivo_seleccionado, sheet_name=nombre_hoja)

        # Fuzzy match
        df_copia["Usuario_match"] = df_copia["Unnamed: 1"].apply(
            lambda x: match_usuario(x, df_antepenultimos["Usuario"].tolist())
        )

        df_final = df_copia.merge(
            df_antepenultimos[["Usuario", "Tamaño Total (bytes)"]],
            left_on="Usuario_match", right_on="Usuario",
            how="left"
        )

        df_final["Unnamed: 3"] = df_final["Tamaño Total (bytes)"]

        # Escribir en Excel (columna D)
        for i, value in enumerate(df_final["Unnamed: 3"].values, start=2):
            ws.cell(row=i, column=4, value=value)

        wb.save(archivo_seleccionado)

        print(f"\n✅ Procesamiento completado exitosamente!")
        print(f"📊 Hoja actualizada: {nombre_hoja}")
        print(f"💾 Archivo guardado: {archivo_seleccionado}")

    except Exception as e:
        print(f"❌ Error en el procesamiento principal: {e}")
        traceback.print_exc()

# ======================================================
#  EJECUCIÓN PRINCIPAL
# ======================================================

if __name__ == "__main__":
    # Verificar carpeta
    if not os.path.exists(carpeta):
        print(f"📁 Creando carpeta: {carpeta}")
        os.makedirs(carpeta, exist_ok=True)

    print("🚀 INICIANDO SISTEMA DE CONTROL DE COPIAS")
    
    # Ejecutar menú
    opcion, archivo = menu_principal()
    
    # Si se seleccionó opción 1 o 2, ejecutar procesamiento
    if opcion in ("1", "2"):
        procesamiento_principal(archivo)
    
    input("\n🎯 Presiona ENTER para finalizar...")