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
# DICCIONARIO DE INDICADORES (EMEC)
# ==========================================
indicadores = {
    "718480": "43 Comercio al por mayor",
    "719705": "431 Comercio al por mayor de abarrotes, alimentos, bebidas, hielo y tabaco",
    "719706": "4311 Comercio al por mayor de abarrotes y alimentos",
    "719707": "4312 Comercio al por mayor de bebidas, hielo y tabaco",
    "719708": "432 Comercio al por mayor de productos textiles y calzado",
    "719709": "4321 Comercio al por mayor de productos textiles y calzado",
    "719710": "433 Comercio al por mayor de productos farmacéuticos, de perfumería, artículos para el esparcimiento, electrodomésticos menores y aparatos de línea blanca",
    "719711": "4331 Comercio al por mayor de productos farmacéuticos",
    "719712": "4332 Comercio al por mayor de artículos de perfumería, cosméticos y joyería",
    "719713": "4333 Comercio al por mayor de discos, juguetes y artículos deportivos",
    "719714": "4334 Comercio al por mayor de artículos de papelería, libros, revistas y periódicos",
    "719715": "4335 Comercio al por mayor de electrodomésticos menores y aparatos de línea blanca",
    "719716": "434 Comercio al por mayor de materias primas agropecuarias y forestales, para la industria, y materiales de desecho",
    "719717": "4341 Comercio al por mayor de materias primas agropecuarias y forestales",
    "719718": "4342 Comercio al por mayor de materias primas para la industria",
    "719719": "4343 Comercio al por mayor de materiales de desecho",
    "719720": "435 Comercio al por mayor de maquinaria, equipo y mobiliario para actividades agropecuarias, industriales, de servicios y comerciales, y de otra maquinaria y equipo de uso general",
    "719721": "4351 Comercio al por mayor de maquinaria y equipo agropecuario, forestal y para la pesca",
    "719722": "4352 Comercio al por mayor de maquinaria y equipo para la industria",
    "719723": "4353 Comercio al por mayor de maquinaria y equipo para los servicios y para actividades comerciales",
    "719724": "4354 Comercio al por mayor de mobiliario y equipo de cómputo y de oficina, y de otra maquinaria y equipo de uso general",
    "719725": "436 Comercio al por mayor de camiones y de partes y refacciones nuevas para automóviles, camionetas y camiones",
    "719726": "4361 Comercio al por mayor de camiones y de partes y refacciones nuevas para automóviles, camionetas y camiones",
    "719727": "437 Intermediación de comercio al por mayor",
    "718482": "46 Comercio al por menor",
    "719729": "461 Comercio al por menor de abarrotes, alimentos, bebidas, hielo y tabaco",
    "719730": "4611 Comercio al por menor de abarrotes y alimentos",
    "719731": "4612 Comercio al por menor de bebidas, hielo y tabaco",
    "719732": "462 Comercio al por menor en tiendas de autoservicio y departamentales",
    "719733": "4621 Comercio al por menor en tiendas de autoservicio",
    "719734": "4622 Comercio al por menor en tiendas departamentales",
    "719735": "463 Comercio al por menor de productos textiles, bisutería, accesorios de vestir y calzado",
    "719736": "4631 Comercio al por menor de productos textiles, excepto ropa",
    "719737": "4632 Comercio al por menor de ropa, bisutería y accesorios de vestir",
    "719738": "4633 Comercio al por menor de calzado",
    "719739": "464 Comercio al por menor de artículos para el cuidado de la salud",
    "719740": "4641 Comercio al por menor de artículos para el cuidado de la salud",
    "719741": "465 Comercio al por menor de artículos de papelería, para el esparcimiento y otros artículos de uso personal",
    "719742": "4651 Comercio al por menor de artículos de perfumería y joyería",
    "719743": "4652 Comercio al por menor de artículos para el esparcimiento",
    "719744": "4653 Comercio al por menor de artículos de papelería, libros, revistas y periódicos",
    "719745": "4659 Comercio al por menor de mascotas, regalos, artículos religiosos, desechables, artesanías y otros artículos de uso personal",
    "719746": "466 Comercio al por menor de enseres domésticos, computadoras, artículos para la decoración de interiores y artículos usados",
    "719747": "4661 Comercio al por menor de muebles para el hogar y otros enseres domésticos",
    "719748": "4662 Comercio al por menor de mobiliario, equipo y accesorios de cómputo, teléfonos y otros aparatos de comunicación",
    "719749": "4663 Comercio al por menor de artículos para la decoración de interiores",
    "719750": "4664 Comercio al por menor de artículos usados",
    "719751": "467 Comercio al por menor de artículos de ferretería, tlapalería y vidrios",
    "719752": "4671 Comercio al por menor de artículos de ferretería, tlapalería y vidrios",
    "719753": "468 Comercio al por menor de vehículos de motor, refacciones, combustibles y lubricantes",
    "719754": "4681 Comercio al por menor de automóviles y camionetas",
    "719755": "4682 Comercio al por menor de partes y refacciones para automóviles, camionetas y camiones",
    "719756": "4683 Comercio al por menor de motocicletas y otros vehículos de motor",
    "719757": "4684 Comercio al por menor de combustibles, aceites y grasas lubricantes",
    "719758": "469 Comercio al por menor exclusivamente a través de internet, y catálogos impresos, televisión y similares",
    "719759": "4691 Comercio al por menor exclusivamente a través de Internet, y catálogos impresos, televisión y similares"
}

# ==========================================
# LÓGICA DE EXTRACCIÓN (EMEC)
# ==========================================
def hacer_peticion(tarea):
    ind_clave, ind_nombre_raw, clave_estado = tarea
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/{ind_clave}/es/{clave_estado}/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    ind_nombre = ind_nombre_raw.strip()
    codigo = ""
    
    # Extraemos el código numérico inicial para determinar la identación
    match = re.match(r'^(\d+)\s+(.*)', ind_nombre)
    if match:
        codigo = match.group(1)
        ind_nombre = match.group(2)
        identacion = len(codigo) # Detecta si son 2, 3 o 4 dígitos
    else:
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
                                periodo_limpio = raw_periodo 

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

def procesar_emec_nacional():
    print("⏳ [EMEC] Iniciando extracción de la Encuesta Mensual sobre Empresas Comerciales (Nacional)...")
    
    resultados = []
    # Usamos explícitamente "00" para evitar el bucle innecesario de 32 estados y hacer la consulta ultra eficiente
    tareas = [(ind_clave, ind_nombre, "00") for ind_clave, ind_nombre in indicadores.items()]
    tareas_pendientes = tareas.copy()
    errores_totales = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=len(TOKENS_INEGI) * 2) as executor:
        barra_progreso = tqdm(
            total=len(tareas_pendientes), 
            desc="🏪 EMEC Mensual  ", 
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
        
        # Guardado en tu ruta de archivos intermedios
        ruta_directorio = os.path.join("data", "intermediate")
        os.makedirs(ruta_directorio, exist_ok=True)
        ruta_salida = os.path.join(ruta_directorio, "emec_po.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [EMEC] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [EMEC] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_emec_nacional()