import os
import requests
import zipfile
from tqdm import tqdm
import pandas as pd
import shutil
import glob

def agregar_denue(ruta_raw="data/raw/denue", ruta_intermediate="data/intermediate"):
    """
    Agrega los CSV del DENUE (ya descargados en raw) a conteos por estado, clase SCIAN y estrato.
    Se puede correr solo, sin volver a descargar: python -c "from scripts.denue import agregar_denue; agregar_denue()"
    """
    print("\nComprimiendo y agregando los datos para la carpeta intermediate...")
    ruta_limpia = os.path.join(ruta_intermediate, "denue.csv")

    # Agrupamos por cve_ent (Estado), codigo_act (Clase SCIAN) y per_ocu (Tamaño/Estrato)
    # (equivalente al método Cuantificar). dtype=str preserva los ceros a la izquierda.
    # El patrón **/denue_inegi_*.csv ignora los diccionarios de datos y lee solo la base.
    #
    # IMPORTANTE — codificación: INEGI publica los CSV en latin-1. La versión anterior los leía con
    # DuckDB como UTF-8 con ignore_errors=true, y así se perdía TODO el estrato "251 y más personas"
    # (la "á" no es UTF-8 válido). Tampoco sirve read_csv(encoding='latin-1') de DuckDB: algunos
    # archivos (p. ej. denue_inegi_12_.csv) traen bytes de control sueltos y DuckDB los rechaza.
    # pandas con encoding="latin-1" acepta cualquier byte, así que no se descarta ningún renglón.
    archivos = sorted(glob.glob(os.path.join(ruta_raw, "**", "denue_inegi_*.csv"), recursive=True))
    if not archivos:
        raise FileNotFoundError(f"No hay archivos denue_inegi_*.csv en {ruta_raw}")
    columnas = {"cve_ent": "estado", "codigo_act": "clase_scian", "per_ocu": "tamano"}
    partes = []
    for archivo in tqdm(archivos, desc="Agregando DENUE"):
        # Desde la edición 11/2026 INEGI publica los encabezados en MAYÚSCULAS: se normalizan a minúsculas
        d = (pd.read_csv(archivo, encoding="latin-1", usecols=lambda c: c.lower() in columnas, dtype=str)
               .rename(columns=str.lower))
        partes.append(d.rename(columns=columnas)
                       .groupby(list(columnas.values()), dropna=False).size())
    # Un estado puede venir en varios archivos (p. ej. 15_1 y 15_2): se suman
    conteo = (pd.concat(partes).groupby(level=[0, 1, 2], dropna=False).sum()
                .rename("total_establecimientos").reset_index()
                .sort_values(["estado", "clase_scian", "tamano"]))
    conteo.to_csv(ruta_limpia, index=False, encoding="utf-8")

    print(f"¡Éxito! {conteo['total_establecimientos'].sum():,} establecimientos; "
          f"conteo comprimido guardado en: {os.path.abspath(ruta_limpia)}")
    return ruta_limpia


def descargar_y_procesar_denue(ruta_raw="data/raw/denue", ruta_intermediate="data/intermediate"):
    """
    Descarga y extrae la base de datos completa del DENUE de INEGI en raw.
    Posteriormente, estandariza y guarda una versión consolidada en intermediate.
    """
    os.makedirs(ruta_raw, exist_ok=True)
    os.makedirs(ruta_intermediate, exist_ok=True)
    ruta_destino = ruta_raw  # Mantenemos esta variable para la lógica de descarga
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36"
    }

    def descargar_y_extraer(url, nombre_zip):
        ruta_zip = os.path.join(ruta_destino, nombre_zip)
        print(f"Descargando: {url}")
        
        try:
            with requests.get(url, stream=True, headers=headers, timeout=30) as r:
                r.raise_for_status()
                total_size = int(r.headers.get('content-length', 0))
                
                with open(ruta_zip, 'wb') as f, tqdm(
                    desc=nombre_zip,
                    total=total_size,
                    unit='B',
                    unit_scale=True,
                    unit_divisor=1024,
                ) as bar:
                    for chunk in r.iter_content(chunk_size=8192):
                        if chunk:
                            f.write(chunk)
                            bar.update(len(chunk))
                            
            print("Extrayendo...")
            with zipfile.ZipFile(ruta_zip, 'r') as zip_ref:
                zip_ref.extractall(ruta_destino)
                
            os.remove(ruta_zip)
            return True
            
        except requests.exceptions.HTTPError as err:
            print(f"Error HTTP {err.response.status_code} en {url}")
            if os.path.exists(ruta_zip):
                os.remove(ruta_zip)
            return False
        except Exception as e:
            print(f"Error descargando {url}: {e}")
            if os.path.exists(ruta_zip):
                os.remove(ruta_zip)
            return False

    # Intento 1: Archivo Nacional Completo
    url_nacional = "https://www.inegi.org.mx/contenidos/masiva/denue/denue_00_csv.zip"
    print("Intentando descargar la base de datos nacional completa...")
    
    if descargar_y_extraer(url_nacional, "denue_nacional.zip"):
        print(f"\n¡Éxito! Base nacional extraída en: {os.path.abspath(ruta_destino)}")
    else:
        # Fallback: Descarga de los 32 estados si el nacional falla
        print("\nEl archivo nacional no está disponible. Iniciando descarga por entidad federativa...")
        for i in range(1, 33):
            codigo_estado = str(i).zfill(2)
            url_estado_base = f"https://www.inegi.org.mx/contenidos/masiva/denue/denue_{codigo_estado}_csv.zip"
            
            # Intenta primero la ruta estándar de un solo archivo
            exito_base = descargar_y_extraer(url_estado_base, f"denue_{codigo_estado}.zip")
            
            if not exito_base:
                print(f"La ruta base falló. Buscando archivos divididos para la entidad {codigo_estado}...")
                parte = 1
                while True:
                    url_estado_parte = f"https://www.inegi.org.mx/contenidos/masiva/denue/denue_{codigo_estado}_{parte}_csv.zip"
                    exito_parte = descargar_y_extraer(url_estado_parte, f"denue_{codigo_estado}_{parte}.zip")
                    
                    if not exito_parte:
                        # Si la descarga falla, asumimos que hemos llegado al final de las partes de este estado
                        break
                    
                    parte += 1
        
    print(f"\n¡Proceso de descarga finalizado! Los CSVs están listos en: {os.path.abspath(ruta_destino)}")
    
    agregar_denue(ruta_raw, ruta_intermediate)

    print("\nLimpiando archivos innecesarios en la carpeta raw...")
    # Eliminar cualquier .zip residual que haya quedado tras errores
    for zip_residual in glob.glob(os.path.join(ruta_destino, "*.zip")):
        try:
            os.remove(zip_residual)
        except Exception:
            pass
            
    # Eliminar carpetas que no contienen los datos requeridos (diccionarios y metadatos)
    for carpeta_basura in ["diccionario_de_datos", "metadatos"]:
        for ruta_carpeta in glob.glob(os.path.join(ruta_destino, "**", carpeta_basura), recursive=True):
            shutil.rmtree(ruta_carpeta, ignore_errors=True)
            
    print("¡Limpieza finalizada!")

if __name__ == "__main__":
    descargar_y_procesar_denue()