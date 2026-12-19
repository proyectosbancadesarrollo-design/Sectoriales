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
# DICCIONARIO DE INDICADORES (EMS)
# ==========================================
indicadores = {
    "715722": "Servicios privados no financieros",
    "715723": "48-49 Transportes, correos y almacenamiento",
    "716010": "4811 Transporte aéreo regular",
    "716011": "4812 Transporte aéreo no regular",
    "716012": "4821 Transporte por ferrocarril",
    "716013": "4841 Autotransporte de carga general",
    "716014": "4842 Autotransporte de carga especializado",
    "716015": "4851 Transporte colectivo urbano y suburbano de pasajeros de ruta fija",
    "716016": "4852 Transporte colectivo foráneo de pasajeros de ruta fija",
    "716017": "4854 Transporte escolar y de personal",
    "716018": "4881 Servicios relacionados con el transporte aéreo",
    "716019": "4883 Servicios relacionados con el transporte por agua",
    "716020": "4884 Servicios relacionados con el transporte por carretera",
    "716021": "4885 Servicios de intermediación para el transporte de carga",
    "716022": "4921 Servicios de mensajería y paquetería foránea",
    "716023": "4931 Servicios de almacenamiento",
    "715724": "51 Información en medios masivos",
    "716025": "5111 Edición de periódicos, revistas, libros y similares, y edición de estas publicaciones integrada con la impresión",
    "716026": "5121 Industria fílmica y del video",
    "716027": "5151 Transmisión de programas de radio y televisión",
    "716029": "5182 Procesamiento electrónico de información, hospedaje y otros servicios relacionados",
    "715725": "53 Servicios inmobiliarios y de alquiler de bienes muebles e intangibles",
    "716031": "5311 Alquiler sin intermediación de bienes raíces",
    "716032": "5312 Inmobiliarias y corredores de bienes raíces",
    "716033": "5313 Servicios relacionados con los servicios inmobiliarios",
    "716034": "5321 Alquiler de automóviles, camiones y otros transportes terrestres",
    "716035": "5324 Alquiler de maquinaria y equipo agropecuario, pesquero, industrial, comercial y de servicios",
    "715726": "54 Servicios profesionales, científicos y técnicos",
    "716037": "5411 Servicios legales",
    "716038": "5412 Servicios de contabilidad, auditoría y servicios relacionados",
    "716039": "5413 Servicios de arquitectura, ingeniería y actividades relacionadas",
    "716040": "5415 Servicios de diseño de sistemas de cómputo y servicios relacionados",
    "716041": "5416 Servicios de consultoría administrativa, científica y técnica",
    "716042": "5418 Servicios de publicidad y actividades relacionadas",
    "716043": "5419 Otros servicios profesionales, científicos y técnicos",
    "715727": "56 Servicios de apoyo a los negocios y manejo de residuos, y servicios de remediación",
    "716045": "5611 Servicios de administración de negocios",
    "716046": "5613 Servicios de empleo",
    "716047": "5614 Servicios de apoyo secretarial, fotocopiado, cobranza, investigación crediticia y similares",
    "716048": "5615 Agencias de viajes y servicios de reservaciones",
    "716049": "5616 Servicios de investigación, protección y seguridad",
    "716050": "5617 Servicios de limpieza",
    "716051": "5619 Otros servicios de apoyo a los negocios",
    "716052": "562 Manejo de residuos y servicios de remediación",
    "715728": "61 Servicios educativos",
    "716054": "6111 Escuelas de educación básica, media y para necesidades especiales",
    "716055": "6113 Escuelas de educación superior",
    "716056": "6116 Otros servicios educativos",
    "715729": "62 Servicios de salud y de asistencia social",
    "716058": "6211 Consultorios médicos",
    "716059": "6212 Consultorios dentales",
    "716060": "6213 Otros consultorios para el cuidado de la salud",
    "716061": "6214 Centros para la atención de pacientes que no requieren hospitalización",
    "716062": "6215 Laboratorios médicos y de diagnóstico",
    "716063": "6221 Hospitales generales",
    "716064": "6223 Hospitales de otras especialidades médicas",
    "716065": "6244 Guarderías",
    "715730": "71 Servicios de esparcimiento culturales y deportivos, y otros servicios recreativos",
    "716067": "7112 Deportistas y equipos deportivos profesionales",
    "716068": "7113 Promotores de espectáculos artísticos, culturales, deportivos y similares",
    "716069": "7121 Museos, sitios históricos, zoológicos y similares",
    "716070": "7131 Parques con instalaciones recreativas y casas de juegos electrónicos",
    "716071": "7132 Casinos, loterías y otros juegos de azar",
    "716072": "7139 Otros servicios recreativos",
    "715731": "72 Servicios de alojamiento temporal y de preparación de alimentos y bebidas",
    "716074": "7211 Hoteles, moteles y similares",
    "716075": "7224 Centros nocturnos, bares, cantinas y similares",
    "716076": "7225 Servicios de preparación de alimentos y bebidas alcohólicas y no alcohólicas",
    "715732": "81 Otros servicios excepto actividades gubernamentales",
    "716078": "811 Servicios de reparación y mantenimiento",
    "716079": "812 Servicios personales"
}

# ==========================================
# LÓGICA DE EXTRACCIÓN (EMS MENSUAL)
# ==========================================
def hacer_peticion(tarea):
    ind_clave, ind_nombre_raw, clave_estado = tarea
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/{ind_clave}/es/{clave_estado}/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    ind_nombre = ind_nombre_raw.strip()
    codigo = ""
    
    # Expresión Regular mejorada: Detecta dígitos con guiones (ej. 48-49) o bloques de puros dígitos numéricos
    match = re.match(r'^(\d+-\d+|\d+)\s+(.*)', ind_nombre)
    
    if match:
        codigo = match.group(1)
        ind_nombre = match.group(2)
        # Si tiene guion (como 48-49) vale 2. Si no, su identación es la longitud del número (2, 3 o 4)
        identacion = 2 if '-' in codigo else len(codigo)
    else:
        # Para el total de "Servicios privados no financieros"
        identacion = 0 
        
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
                                periodo_limpio = raw_periodo # Mantendrá el texto limpio en formato Mensual (ej. "2024/01")

                            res_locales.append({
                                'Codigo': codigo,
                                'Identacion': identacion,
                                'Indicador': ind_nombre, 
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

def procesar_ems_nacional():
    print("⏳ [EMS] Iniciando extracción de la Encuesta Mensual de Servicios (Nacional)...")
    
    resultados = []
    # Usamos explícitamente "00" para evitar el bucle innecesario de 32 estados y hacer solo 1 petición por código
    tareas = [(ind_clave, ind_nombre, "00") for ind_clave, ind_nombre in indicadores.items()]
    tareas_pendientes = tareas.copy()
    errores_totales = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=len(TOKENS_INEGI) * 2) as executor:
        barra_progreso = tqdm(
            total=len(tareas_pendientes), 
            desc="📊 EMS Mensual   ", 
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
        
        # Guardado del archivo
        ruta_directorio = os.path.join("data", "intermediate")
        os.makedirs(ruta_directorio, exist_ok=True)
        ruta_salida = os.path.join(ruta_directorio, "ems_ipsbs.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [EMS] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [EMS] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_ems_nacional()