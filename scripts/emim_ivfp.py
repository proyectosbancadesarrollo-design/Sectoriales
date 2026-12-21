import os
import re
import glob
import shutil
import tempfile
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

def descargar_emim():
    """Descarga el tabulado y devuelve la ruta del archivo recién descargado (data/raw/<nombre>.xlsx).
    Lanza TimeoutError si no termina, para no procesar por error un archivo de una descarga anterior."""
    print("⏳ Iniciando descarga automatizada desde INEGI...")
    # Configuramos la ruta absoluta para que Chrome reconozca bien el directorio destino
    ruta_raw = os.path.abspath(os.path.join(os.getcwd(), "data", "raw"))
    os.makedirs(ruta_raw, exist_ok=True)
    # Se descarga en una carpeta temporal vacía: así, cualquier Excel que aparezca ahí es el nuevo
    ruta_descarga = tempfile.mkdtemp(prefix="emim_ivfp_")

    opciones = webdriver.ChromeOptions()
    prefs = {
        "download.default_directory": ruta_descarga,
        "download.prompt_for_download": False,
        "directory_upgrade": True
    }
    opciones.add_experimental_option("prefs", prefs)
    # Se añade la ejecución en segundo plano (headless)
    opciones.add_argument("--headless")
    opciones.add_argument("--window-size=1920,1080")

    driver = None
    try:
        driver = webdriver.Chrome(options=opciones)
        driver.get("https://www.inegi.org.mx/app/tabulados/interactivos/?pxq=EMIM_EMIM_NACIONAL_50_ae478f3a-dfc9-4bbd-9a12-54cd2d732c99")
        
        # Esperar a que el botón principal de descarga sea clickeable
        btn_dropdown = WebDriverWait(driver, 20).until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "button.btn-vt"))
        )
        btn_dropdown.click()
        
        # Esperar a que aparezca en el DOM y dar clic al ícono de Excel
        btn_excel = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//img[@alt='Consulta las variables seleccionadas en formato Excel (XLSX).']"))
        )
        btn_excel.click()
        
        print("📥 Descarga iniciada, esperando a que el archivo finalice...")
        
        # Esperar a que exista el Excel y no quede ningún temporal de Chrome (.crdownload)
        limite = time.time() + 120
        while True:
            descargados = glob.glob(os.path.join(ruta_descarga, "*.xlsx"))
            if descargados and not glob.glob(os.path.join(ruta_descarga, "*.crdownload")):
                break
            if time.time() > limite:
                raise TimeoutError("La descarga del INEGI no terminó en 120 segundos; no se modificó ningún dato.")
            time.sleep(1)

        destino = os.path.join(ruta_raw, os.path.basename(descargados[0]))
        shutil.copyfile(descargados[0], destino)  # sustituye la descarga anterior
        print(f"✅ Descarga finalizada con éxito: {destino}")
        return destino
    finally:
        if driver is not None:
            driver.quit()
        shutil.rmtree(ruta_descarga, ignore_errors=True)

def procesar_emim_ivfp(ruta_raw):
    """Convierte el tabulado `ruta_raw` en data/intermediate/emim_ivfp.csv."""
    os.makedirs(os.path.join("data", "intermediate"), exist_ok=True)

    print(f"📄 Procesando archivo: {ruta_raw}")
    
    # Leer el Excel completo sin cabeceras para ubicar dinámicamente dónde empieza la tabla
    df = pd.read_excel(ruta_raw, header=None)
    
    # Buscar la fila donde inician los encabezados (donde la primera columna dice 'Variable')
    start_idx = df[df[0] == "Variable"].index
    if len(start_idx) > 0:
        header_idx = start_idx[0]
    else:
        # Fallback de seguridad en caso de que cambien el nombre de la columna principal
        header_idx = 5 
        
    # Extraer las dos filas de encabezados: Años y Meses
    # Se utiliza forward fill (ffill) en los años para cubrir las celdas combinadas de Excel
    anios_row = df.iloc[header_idx].ffill()
    meses_row = df.iloc[header_idx + 1]
    
    # Cortar los datos a partir de la fila siguiente a los encabezados
    data = df.iloc[header_idx + 2:].copy()
    
    # Eliminar filas basura o notas al pie (si el Sector SCIAN en la columna 2 está vacío, se descarta)
    data = data.dropna(subset=[2])
    
    # Extraer los nombres de los sectores
    sectores = data[2].astype(str).str.strip()
    
    # Las columnas de años y meses inician a partir del índice 3
    anios = anios_row[3:].astype(str).str.replace(r'\.0$', '', regex=True)
    meses = meses_row[3:].astype(str).str.strip()
    
    # Mapeo de meses en español a formato numérico de dos dígitos
    meses_map = {
        "enero": "01", "febrero": "02", "marzo": "03", "abril": "04",
        "mayo": "05", "junio": "06", "julio": "07", "agosto": "08",
        "septiembre": "09", "octubre": "10", "noviembre": "11", "diciembre": "12"
    }
    
    # Construir el listado unificado de Periodos en formato YYYY/MM
    periodos = []
    for a, m in zip(anios, meses):
        mes_num = meses_map.get(m.lower(), "00")
        periodo_str = f"{a}/{mes_num}"
        periodos.append(periodo_str)
        
    # Extraer únicamente los valores correspondientes a los periodos
    valores = data.iloc[:, 3:].copy()
    valores.columns = periodos
    valores.insert(0, "Sector_SCIAN_raw", sectores)
    
    # Transformar la estructura ancha en una estructura de panel largo (Melt)
    print("🔄 Transformando y limpiando la estructura de datos...")
    df_melted = valores.melt(id_vars=["Sector_SCIAN_raw"], var_name="Periodo", value_name="Valor")
    
    # Función para parsear el Sector SCIAN obteniendo Código, Identación e Indicador
    def parse_sector(sector_str):
        codigo = ""
        ind_nombre = sector_str
        identacion = 0
        
        # El regex ahora abarca hasta 6 dígitos para capturar clases completas como 311110
        match = re.match(r'^(\d{2,6}|31-33|48-49)\s+(.*)', sector_str)
        if match:
            codigo = match.group(1)
            ind_nombre = match.group(2).strip()
            if codigo in ['31-33', '48-49'] or len(codigo) == 2:
                identacion = 2
            else:
                identacion = len(codigo)
        else:
            if ind_nombre.lower() == 'total':
                identacion = 0
            else:
                identacion = 1
        
        # Blindar el código forzándolo como string para evitar que pandas pierda los ceros a la izquierda al exportar
        return pd.Series([str(codigo), identacion, ind_nombre])
        
    df_melted[['Codigo', 'Identacion', 'Indicador']] = df_melted['Sector_SCIAN_raw'].apply(parse_sector)
    
    # Función para estandarizar los valores (removiendo comas, 'ND', vacíos o asteriscos de INEGI)
    def clean_val(raw_val):
        if pd.isna(raw_val): 
            return 0.0
        val_str = str(raw_val).strip()
        if val_str in ['ND', '*', '']: 
            return 0.0
        try:
            return float(val_str.replace(',', ''))
        except ValueError:
            return 0.0
            
    df_melted['Valor'] = df_melted['Valor'].apply(clean_val)
    
    # Seleccionar las columnas finales alineadas a tu otro proceso base
    df_final = df_melted[['Codigo', 'Identacion', 'Indicador', 'Periodo', 'Valor']].copy()
    
    # Ordenar por Código y luego por Periodo para mayor legibilidad como serie de tiempo
    df_final = df_final.sort_values(by=['Codigo', 'Periodo']).reset_index(drop=True)
    
    # Guardar en la carpeta intermedia
    ruta_salida = os.path.join("data", "intermediate", "emim_ivfp.csv")
    df_final.to_csv(ruta_salida, index=False)
    
    print(f"✅ ¡Procesamiento completado exitosamente! Se exportaron {len(df_final)} registros a: {ruta_salida}")

if __name__ == "__main__":
    procesar_emim_ivfp(descargar_emim())