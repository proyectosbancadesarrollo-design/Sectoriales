import random
import time
import requests
import pandas as pd
import concurrent.futures
from tqdm.auto import tqdm
import os
import re

# ==========================================
# CONFIGURACIÓN DE TOKENS
# ==========================================
from config import TOKENS_INEGI

def obtener_token():
    return random.choice(TOKENS_INEGI)

# ==========================================
# DICCIONARIO DE INDICADORES (ENEC)
# ==========================================
indicadores = {
    "722077": "Total",
    "722108": "Total (pu)",
    "722139": "Total (pr)",
    "722078": "\tEdificación",
    "722109": "\tEdificación (pu)",
    "722140": "\tEdificación (pr)",
    "722079": "\t\tVivienda",
    "722110": "\t\tVivienda (pu)",
    "722141": "\t\tVivienda (pr)",
    "722080": "\t\tEdificios industriales, comeciales y de servicios",
    "722111": "\t\tEdificios industriales, comeciales y de servicios (pu)",
    "722142": "\t\tEdificios industriales, comeciales y de servicios (pr)",
    "722081": "\t\tEscuelas",
    "722112": "\t\tEscuelas (pu)",
    "722143": "\t\tEscuelas (pr)",
    "722082": "\t\tHospitales y clinicas",
    "722113": "\t\tHospitales y clinicas (pu)",
    "722144": "\t\tHospitales y clinicas (pr)",
    "722083": "\t\tObras y trabajos auxiliares para la edificación",
    "722114": "\t\tObras y trabajos auxiliares para la edificación (pu)",
    "722145": "\t\tObras y trabajos auxiliares para la edificación (pr)",
    "722084": "\tAgua, riego y saneamiento",
    "722115": "\tAgua, riego y saneamiento (pu)",
    "722146": "\tAgua, riego y saneamiento (pr)",
    "722085": "\t\tSistemas de agua potable y alcantarillado",
    "722116": "\t\tSistemas de agua potable y alcantarillado (pu)",
    "722147": "\t\tSistemas de agua potable y alcantarillado (pr)",
    "722086": "\t\tPresas y obras de riego",
    "722117": "\t\tPresas y obras de riego (pu)",
    "722148": "\t\tPresas y obras de riego (pr)",
    "722087": "\t\tObras y trabajos auxiliares para agua, riego y saneamiento",
    "722118": "\t\tObras y trabajos auxiliares para agua, riego y saneamiento (pu)",
    "722149": "\t\tObras y trabajos auxiliares para agua, riego y saneamiento (pr)",
    "722088": "\tElectricidad y telecomunicaciones",
    "722119": "\tElectricidad y telecomunicaciones (pu)",
    "722150": "\tElectricidad y telecomunicaciones (pr)",
    "722089": "\t\tInfraestructura para la generación y distribución de electricidad",
    "722120": "\t\tInfraestructura para la generación y distribución de electricidad (pu)",
    "722151": "\t\tInfraestructura para la generación y distribución de electricidad (pr)",
    "722090": "\t\tInfraestructura para telecomunicaciones",
    "722121": "\t\tInfraestructura para telecomunicaciones (pu)",
    "722152": "\t\tInfraestructura para telecomunicaciones (pr)",
    "722091": "\t\tObras y trabajos auxiliares para la electricidad y telecomunicaciones",
    "722122": "\t\tObras y trabajos auxiliares para la electricidad y telecomunicaciones (pu)",
    "722153": "\t\tObras y trabajos auxiliares para la electricidad y telecomunicaciones (pr)",
    "722092": "\tTransporte y urbanización",
    "722123": "\tTransporte y urbanización (pu)",
    "722154": "\tTransporte y urbanización (pr)",
    "722093": "\t\tObras de transporte en ciudades y carreteras",
    "722124": "\t\tObras de transporte en ciudades y carreteras (pu)",
    "722155": "\t\tObras de transporte en ciudades y carreteras (pr)",
    "722094": "\t\tCarreteras, caminos y puentes",
    "722125": "\t\tCarreteras, caminos y puentes (pu)",
    "722156": "\t\tCarreteras, caminos y puentes (pr)",
    "722095": "\t\tAeropuertos",
    "722126": "\t\tAeropuertos (pu)",
    "722157": "\t\tAeropuertos (pr)",
    "722096": "\t\tObras ferroviarias",
    "722127": "\t\tObras ferroviarias (pu)",
    "722158": "\t\tObras ferroviarias (pr)",
    "722097": "\t\tInfraestructura marítimo y fluvial",
    "722128": "\t\tInfraestructura marítimo y fluvial (pu)",
    "722159": "\t\tInfraestructura marítimo y fluvial (pr)",
    "722098": "\t\tObras y trabajos auxiliares para transporte",
    "722129": "\t\tObras y trabajos auxiliares para transporte (pu)",
    "722160": "\t\tObras y trabajos auxiliares para transporte (pr)",
    "722099": "\tPetróleo y petroquímica",
    "722130": "\tPetróleo y petroquímica (pu)",
    "722161": "\tPetróleo y petroquímica (pr)",
    "722100": "\t\tRefinerías y plantas petroleras",
    "722131": "\t\tRefinerías y plantas petroleras (pu)",
    "722162": "\t\tRefinerías y plantas petroleras (pr)",
    "722101": "\t\tOleoductos y gasoductos",
    "722132": "\t\tOleoductos y gasoductos (pu)",
    "722163": "\t\tOleoductos y gasoductos (pr)",
    "722102": "\t\tObras y trabajos auxiliares para petróleo y petroquímica",
    "722133": "\t\tObras y trabajos auxiliares para petróleo y petroquímica (pu)",
    "722164": "\t\tObras y trabajos auxiliares para petróleo y petroquímica (pr)",
    "722103": "\tOtras construcciones",
    "722134": "\tOtras construcciones (pu)",
    "722165": "\tOtras construcciones (pr)",
    "722104": "\t\tInstalaciones en edificaciones",
    "722135": "\t\tInstalaciones en edificaciones (pu)",
    "722166": "\t\tInstalaciones en edificaciones (pr)",
    "722105": "\t\tMontaje de estructuras",
    "722136": "\t\tMontaje de estructuras (pu)",
    "722167": "\t\tMontaje de estructuras (pr)",
    "722106": "\t\tTrabajos de albañilería y acabados",
    "722137": "\t\tTrabajos de albañilería y acabados (pu)",
    "722168": "\t\tTrabajos de albañilería y acabados (pr)",
    "722107": "\t\tObras y trabajos auxiliares para otras construcciones",
    "722138": "\t\tObras y trabajos auxiliares para otras construcciones (pu)",
    "722169": "\t\tObras y trabajos auxiliares para otras construcciones (pr)"
}

# ==========================================
# LÓGICA DE EXTRACCIÓN (ENEC)
# ==========================================
def hacer_peticion(tarea):
    ind_clave, ind_nombre_raw, clave_estado = tarea
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/{ind_clave}/es/{clave_estado}/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    # Extraemos la identación directamente de los tabuladores antes de limpiar
    identacion = ind_nombre_raw.count('\t')
    
    ind_nombre_raw = ind_nombre_raw.strip()
    
    # 1. Determinación de la Categoría y Limpieza del Indicador
    if "(pu)" in ind_nombre_raw:
        categoria = "Pública"
        ind_nombre_limpio = ind_nombre_raw.replace("(pu)", "").strip()
    elif "(pr)" in ind_nombre_raw:
        categoria = "Privada"
        ind_nombre_limpio = ind_nombre_raw.replace("(pr)", "").strip()
    else:
        categoria = "Total"
        ind_nombre_limpio = ind_nombre_raw
        
    # Limpiamos posibles dobles espacios generados al remover los sufijos
    ind_nombre_limpio = re.sub(r'\s+', ' ', ind_nombre_limpio)
        
    errores_locales = 0
    for intento in range(3):
        try:
            r = requests.get(url, timeout=10)
            if r.status_code == 200:
                try:
                    data = r.json()
                    res_locales = []
                    if 'Series' in data and data['Series']:
                        serie = data['Series'][0].get('OBSERVATIONS', [])
                        serie_sorted = sorted(serie, key=lambda x: x.get('TIME_PERIOD', ''))
                        
                        for obs in serie_sorted:
                            raw_val = obs.get('OBS_VALUE')
                            val_limpio = 0.0
                            
                            if raw_val is not None and str(raw_val).strip():
                                try:
                                    val_limpio = float(str(raw_val).strip())
                                except ValueError:
                                    val_limpio = 0.0
                                    
                            raw_periodo = obs.get('TIME_PERIOD', '0')
                            try:
                                periodo_limpio = int(raw_periodo)
                            except ValueError:
                                periodo_limpio = raw_periodo 

                            res_locales.append({
                                'Identacion': identacion,
                                'Indicador': ind_nombre_limpio, 
                                'Categoria': categoria,
                                'Clave_Indicador': ind_clave,
                                'Periodo': periodo_limpio, 
                                'Valor': val_limpio
                            })
                    return res_locales, errores_locales, "EXITO"
                except Exception:
                    return [], errores_locales, "NO_DATA"
            elif r.status_code == 429 or r.status_code >= 500:
                errores_locales += 1
                time.sleep(1 + random.uniform(0.1, 1.5))
            else:
                return [], errores_locales, "NO_DATA"
        except requests.exceptions.RequestException:
            errores_locales += 1
            time.sleep(1 + random.uniform(0.1, 1.5))
    return [], errores_locales, "RETRY"

def obtener_inpp_construccion():
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/910502/es/00/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    for intento in range(3):
        try:
            r = requests.get(url, timeout=10)
            if r.status_code == 200:
                data = r.json()
                inpp_dict = {}
                if 'Series' in data and data['Series']:
                    serie = data['Series'][0].get('OBSERVATIONS', [])
                    for obs in serie:
                        raw_periodo = obs.get('TIME_PERIOD', '0')
                        try:
                            periodo = int(raw_periodo)
                        except ValueError:
                            periodo = raw_periodo
                            
                        raw_val = obs.get('OBS_VALUE')
                        if raw_val is not None and str(raw_val).strip():
                            try:
                                inpp_dict[periodo] = float(str(raw_val).strip())
                            except ValueError:
                                pass
                return inpp_dict
            elif r.status_code == 429 or r.status_code >= 500:
                time.sleep(1 + random.uniform(0.1, 1.5))
        except requests.exceptions.RequestException:
            time.sleep(1 + random.uniform(0.1, 1.5))
    return {}

def procesar_enec_nacional():
    print("⏳ [ENEC] Iniciando extracción del INPP (Sector 23) y ENEC (Nacional)...")
    
    diccionario_inpp = obtener_inpp_construccion()
    
    resultados = []
    # Limitado a "00" (Nacional)
    tareas = [(ind_clave, ind_nombre, "00") for ind_clave, ind_nombre in indicadores.items()]
    tareas_pendientes = tareas.copy()
    errores_totales = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=len(TOKENS_INEGI) * 2) as executor:
        barra_progreso = tqdm(
            total=len(tareas_pendientes), 
            desc="🏗️ ENEC Mensual  ", 
            unit="req",
            position=0,
            leave=True
        )
        
        while tareas_pendientes:
            futuros = {executor.submit(hacer_peticion, t): t for t in tareas_pendientes}
            tareas_pendientes = []
            
            for futuro in concurrent.futures.as_completed(futuros):
                t = futuros[futuro]
                res, errs, estado = futuro.result()
                
                if res: 
                    resultados.extend(res)
                errores_totales += errs
                
                if estado == "RETRY":
                    tareas_pendientes.append(t)
                else:
                    barra_progreso.update(1)
                    
                if errores_totales > 0:
                    barra_progreso.set_postfix({"Errores de Red": errores_totales})
                    
        barra_progreso.close()

    if resultados:
        df = pd.DataFrame(resultados)
        
        # 2. Cruce con INPP y deflactación
        df['INPP'] = df['Periodo'].map(diccionario_inpp)
        
        # Calcular Valor Constante: (Valor Corriente / INPP) * 100
        df['Valor_Constante'] = df.apply(
            lambda row: (row['Valor'] / row['INPP']) * 100 if pd.notnull(row['INPP']) and row['INPP'] > 0 else None, 
            axis=1
        )
        
        # Renombramos el Valor original y eliminamos la columna INPP temporal
        df = df.rename(columns={'Valor': 'Valor_Corriente'})
        df = df.drop(columns=['INPP'])
        
        # Guardado en tu ruta de archivos intermedios
        ruta_directorio = os.path.join("data", "intermediate")
        os.makedirs(ruta_directorio, exist_ok=True)
        ruta_salida = os.path.join(ruta_directorio, "enec_vac.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [ENEC] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [ENEC] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_enec_nacional()