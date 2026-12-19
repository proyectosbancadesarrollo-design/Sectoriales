import random
import time
import requests
import pandas as pd
import concurrent.futures
from tqdm.auto import tqdm
import os

# ==========================================
# CONFIGURACIÓN
# ==========================================
from config import TOKENS_INEGI

def obtener_token():
    return random.choice(TOKENS_INEGI)

# ==========================================
# DICCIONARIO DE INDICADORES (CON INDENTACIÓN)
# ==========================================
indicadores = {
    "733671": "Total",
    "733674": "    Actividades primarias",
    "733675": "        11 Agricultura, cría y explotación de animales, aprovechamiento forestal, pesca y caza",
    "733676": "            111 Agricultura",
    "733677": "            112 Cría y explotación de animales",
    "733678": "            113 Aprovechamiento forestal",
    "733679": "            114 Pesca, caza y captura",
    "733680": "            115 Servicios relacionados con las actividades agropecuarias y forestales",
    "733681": "    Actividades secundarias",
    "733682": "        21 Minería",
    "733683": "            211 Extracción de petróleo y gas",
    "733684": "            212 Minería de minerales metálicos y no metálicos, excepto petróleo y gas",
    "733685": "            213 Servicios relacionados con la minería",
    "733686": "        22 Generación, transmisión y distribución de energía eléctrica, suministro de agua y de gas por ductos al consumidor final",
    "733687": "            221 Generación, transmisión, distribución y comercialización de energía eléctrica, suministro de agua y de gas natural por ductos al consumidor final",
    "733688": "        23 Construcción",
    "733689": "            236 Edificación",
    "733690": "            237 Construcción de obras de ingeniería civil",
    "733691": "            238 Trabajos especializados para la construcción",
    "733692": "        31-33 Industrias manufactureras",
    "733693": "            311 Industria alimentaria",
    "733694": "                3111 Elaboración de alimentos para animales",
    "733695": "                3112 Molienda de granos y de semillas y obtención de aceites y grasas",
    "733696": "                3113 Elaboración de azúcares, chocolates, dulces y similares",
    "733697": "                3114 Conservación de frutas, verduras, guisos y otros alimentos preparados",
    "733698": "                3115 Elaboración de productos lácteos",
    "733699": "                3116 Matanza, empacado y procesamiento de carne de ganado, aves y otros animales comestibles",
    "733700": "                3117 Preparación y envasado de pescados y mariscos",
    "733701": "                3118 Elaboración de productos de panadería y tortillas",
    "733702": "                3119 Otras industrias alimentarias",
    "733703": "            312 Industria de las bebidas y del tabaco",
    "733704": "                3121 Industria de las bebidas",
    "733705": "                3122 Industria del tabaco",
    "733706": "            313 Fabricación de insumos textiles y acabado de textiles",
    "733707": "                3131 Preparación e hilado de fibras textiles, y fabricación de hilos",
    "733708": "                3132 Fabricación de telas",
    "733709": "                3133 Acabado de productos textiles y fabricación de telas recubiertas",
    "733710": "            314 Fabricación de productos textiles, excepto prendas de vestir",
    "733711": "                3141 Confección de alfombras, blancos y similares",
    "733712": "                3149 Fabricación de otros productos textiles, excepto prendas de vestir",
    "733713": "            315 Fabricación de prendas de vestir",
    "733714": "                3151 Fabricación de prendas de vestir de tejido de punto",
    "733715": "                3152 Confección de prendas de vestir",
    "733716": "                3159 Confección de accesorios de vestir y otras prendas de vestir no clasificados en otra parte",
    "733717": "            316 Curtido y acabado de cuero y piel, y fabricación de productos de cuero, piel y materiales sucedáneos",
    "733718": "                3161 Curtido y acabado de cuero y piel",
    "733719": "                3162 Fabricación de calzado",
    "733720": "                3169 Fabricación de otros productos de cuero, piel y materiales sucedáneos",
    "733721": "            321 Industria de la madera",
    "733722": "                3211 Aserrado y conservación de la madera",
    "733723": "                3212 Fabricación de laminados y aglutinados de madera",
    "733724": "                3219 Fabricación de otros productos de madera",
    "733725": "            322 Industria del papel",
    "733726": "                3221 Fabricación de pulpa, papel y cartón",
    "733727": "                3222 Fabricación de productos de cartón y papel",
    "733728": "            323 Impresión e industrias conexas",
    "733729": "                3231 Impresión e industrias conexas",
    "733730": "            324 Fabricación de productos derivados del petróleo y del carbón",
    "733731": "                3241 Fabricación de productos derivados del petróleo y del carbón",
    "733732": "            325 Industria química",
    "733733": "                3251 Fabricación de productos químicos básicos",
    "733734": "                3252 Fabricación de resinas y hules sintéticos, y fibras químicas",
    "733735": "                3253 Fabricación de fertilizantes, pesticidas y otros agroquímicos",
    "733736": "                3254 Fabricación de productos farmacéuticos",
    "733737": "                3255 Fabricación de pinturas, recubrimientos y adhesivos",
    "733738": "                3256 Fabricación de jabones, limpiadores y preparaciones de tocador",
    "733739": "                3259 Fabricación de otros productos químicos",
    "733740": "            326 Industria del plástico y del hule",
    "733741": "                3261 Fabricación de productos de plástico",
    "733742": "                3262 Fabricación de productos de hule",
    "733743": "            327 Fabricación de productos a base de minerales no metálicos",
    "733744": "                3271 Fabricación de productos a base de arcillas y minerales refractarios",
    "733745": "                3272 Fabricación de vidrio y productos de vidrio",
    "733746": "                3273 Fabricación de cemento y productos de concreto",
    "733747": "                3274 Fabricación de cal, yeso y productos de yeso",
    "733748": "                3279 Fabricación de otros productos a base de minerales no metálicos",
    "733749": "            331 Industrias metálicas básicas",
    "733750": "                3311 Industria básica del hierro y del acero",
    "733751": "                3312 Fabricación de productos de hierro y acero",
    "733752": "                3313 Industria básica del aluminio",
    "733753": "                3314 Industrias de metales no ferrosos, excepto aluminio",
    "733754": "                3315 Moldeo por fundición de piezas metálicas",
    "733755": "            332 Fabricación de productos metálicos",
    "733756": "                3321 Fabricación de productos metálicos forjados y troquelados",
    "733757": "                3322 Fabricación de herramientas de mano sin motor y utensilios de cocina metálicos",
    "733758": "                3323 Fabricación de estructuras metálicas y productos de herrería",
    "733759": "                3324 Fabricación de calderas, tanques y envases metálicos",
    "733760": "                3325 Fabricación de herrajes y cerraduras",
    "733761": "                3326 Fabricación de alambre, productos de alambre y resortes",
    "733762": "                3327 Maquinado de piezas metálicas y fabricación de tornillos",
    "733763": "                3328 Recubrimientos y terminados metálicos",
    "733764": "                3329 Fabricación de otros productos metálicos",
    "733765": "            333 Fabricación de maquinaria y equipo",
    "733766": "                3331 Fabricación de maquinaria y equipo agropecuario, para la construcción y para la industria extractiva",
    "733767": "                3332 Fabricación de maquinaria y equipo para las industrias manufactureras, excepto la metalmecánica",
    "733768": "                3333 Fabricación de maquinaria y equipo para el comercio y los servicios",
    "733769": "                3334 Fabricación de equipo de aire acondicionado, calefacción, y de refrigeración industrial y comercial",
    "733770": "                3335 Fabricación de maquinaria y equipo para la industria metalmecánica",
    "733771": "                3336 Fabricación de motores de combustión interna, turbinas y transmisiones",
    "733772": "                3339 Fabricación de otra maquinaria y equipo para la industria en general",
    "733773": "            334 Fabricación de equipo de computación, comunicación, medición y de otros equipos, componentes y accesorios electrónicos",
    "733774": "                3341 Fabricación de computadoras y equipo periférico",
    "733775": "                3342 Fabricación de equipo de comunicación",
    "733776": "                3343 Fabricación de equipo de audio y de video",
    "733777": "                3344 Fabricación de componentes electrónicos",
    "733778": "                3345 Fabricación de instrumentos de medición, control, navegación, y equipo médico electrónico",
    "733779": "                3346 Fabricación y reproducción de medios magnéticos y ópticos",
    "733780": "            335 Fabricación de accesorios, aparatos eléctricos y equipo de generation de energía eléctrica",
    "733781": "                3351 Fabricación de accesorios de iluminación",
    "733782": "                3352 Fabricación de aparatos eléctricos de uso doméstico",
    "733783": "                3353 Fabricación de equipo de generación y distribución de energía eléctrica",
    "733784": "                3359 Fabricación de otros equipos y accesorios eléctricos",
    "733785": "            336 Fabricación de equipo de transporte",
    "733786": "                3361 Fabricación de automóviles y camiones",
    "733787": "                3362 Fabricación de carrocerías y remolques",
    "733788": "                3363 Fabricación de partes para vehículos automotores",
    "733789": "                3364 Fabricación de equipo aeroespacial",
    "733790": "                3365 Fabricación de equipo ferroviario",
    "733791": "                3366 Fabricación de embarcaciones",
    "733792": "                3369 Fabricación de otro equipo de transporte",
    "733793": "            337 Fabricación de muebles, colchones y persianas",
    "733794": "                3371 Fabricación de muebles, excepto de oficina y estantería",
    "733795": "                3372 Fabricación de muebles de oficina y estantería",
    "733796": "                3379 Fabricación de colchones, persianas y cortineros",
    "733797": "            339 Otras industrias manufactureras",
    "733798": "                3391 Fabricación de equipo no electrónico y material desechable de uso médico, dental y para laboratorio, y artículos oftálmicos",
    "733799": "                3399 Otras industrias manufactureras",
    "733800": "    Actividades terciarias",
    "733801": "        43 Comercio al por mayor",
    "733802": "        46 Comercio al por menor",
    "733803": "        48-49 Transportes, correos y almacenamiento",
    "733804": "            481 Transporte aéreo",
    "733805": "            482 Transporte por ferrocarril",
    "733806": "            483 Transporte por agua",
    "733807": "            484 Autotransporte de carga",
    "733808": "            485 Transporte terrestre de pasajeros, excepto por ferrocarril",
    "733809": "            486 Transporte por ductos",
    "733810": "            487 Transporte turístico",
    "733811": "            488 Servicios relacionados con el transporte",
    "733812": "            491 Servicios postales",
    "733813": "            492 Servicios de mensajería y paquetería",
    "733814": "            493 Servicios de almacenamiento",
    "733815": "        51 Información en medios masivos",
    "733816": "            511 Edición de periódicos, revistas, libros, software y otros materiales, y edición de estas publicaciones integrada con la impresión",
    "733817": "            512 Industria fílmica y del video, e industria del sonido",
    "733818": "            515 Radio y televisión",
    "733819": "            517 Telecomunicaciones",
    "733820": "            518 Procesamiento electrónico de información, hospedaje y otros servicios relacionados",
    "733821": "            519 Otros servicios de información",
    "733822": "        52 Servicios financieros y de seguros",
    "733823": "            521 Banca central",
    "733824": "            522 Instituciones de intermediación crediticia y financiera no bursátil",
    "733825": "            523 Actividades bursátiles, cambiarias y de inversión financiera",
    "733826": "            524 Compañías de fianzas, seguros y pensiones",
    "733828": "            531 Servicios inmobiliarios",
    "733829": "            532 Servicios de alquiler de bienes muebles",
    "733830": "            533 Servicios de alquiler de marcas registradas, patentes y franquicias",
    "733831": "        54 Servicios profesionales, científicos y técnicos",
    "733832": "        55 Corporativos",
    "733833": "        56 Servicios de apoyo a los negocios y manejo de desechos y servicios de remediación",
    "733834": "            561 Servicios de apoyo a los negocios",
    "733835": "            562 Manejo de residuos y desechos, y servicios de remediación",
    "733836": "        61 Servicios educativos",
    "733837": "        62 Servicios de salud y de asistencia social",
    "733838": "            621 Servicios médicos de consulta externa y servicios relacionados",
    "733839": "            622 Hospitales",
    "733840": "            623 Residencias de asistencia social y para el cuidado de la salud",
    "733841": "            624 Otros servicios de asistencia social",
    "733842": "        71 Servicios de esparcimiento culturales y deportivos, y otros servicios recreativos",
    "733843": "            711 Servicios artísticos, culturales y deportivos, y otros servicios relacionados",
    "733844": "            712 Museos, sitios históricos, zoológicos y similares",
    "733845": "            713 Servicios de entretenimiento en instalaciones recreativas y otros servicios recreativos",
    "733846": "        72 Servicios de alojamiento temporal y de preparación de alimentos y bebidas",
    "733847": "            721 Servicios de alojamiento temporal",
    "733848": "            722 Servicios de preparación de alimentos y bebidas",
    "733849": "        81 Otros servicios excepto actividades gubernamentales",
    "733850": "            811 Servicios de reparación y mantenimiento",
    "733851": "            812 Servicios personales",
    "733852": "            813 Asociaciones y organizaciones",
    "733853": "            814 Hogares con empleados domésticos",
    "733854": "        93 Actividades legislativas, gubernamentales, de impartición de justicia y de organismos internacionales y extraterritoriales"
}

# ==========================================
# LÓGICA DE EXTRACCIÓN
# ==========================================
def hacer_peticion(tarea):
    ind_clave, ind_nombre_raw, clave_estado = tarea
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/{ind_clave}/es/{clave_estado}/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    import re
    ind_nombre = ind_nombre_raw.strip()
    codigo = ""
    match = re.match(r'^(\d{2,4}|31-33|48-49)\s+(.*)', ind_nombre)
    
    if match:
        codigo = match.group(1)
        ind_nombre = match.group(2)
        identacion = 2 if (codigo in ['31-33', '48-49'] or len(codigo) == 2) else len(codigo)
    else:
        identacion = 0 if ind_nombre.lower() == 'total' else 1
        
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

def procesar_pib_desagregado():
    print("⏳ [PIB Trimestral] Iniciando extracción de catálogo desagregado (Nacional)...")
    
    # Preparamos las tareas: iteramos sobre el diccionario solo para clave nacional (00)
    resultados = []
    tareas = [(ind_clave, ind_nombre, "00") for ind_clave, ind_nombre in indicadores.items()]
    tareas_pendientes = tareas.copy()
    errores_totales = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=len(TOKENS_INEGI) * 2) as executor:
        barra_progreso = tqdm(
            total=len(tareas_pendientes), 
            desc="📊 PIB Trimestral ", 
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
                
                if res: resultados.extend(res)
                errores_totales += errs
                
                if estado == "RETRY":
                    tareas_pendientes.append(t)
                else:
                    barra_progreso.update(1)
                    
                if errores_totales > 0:
                    barra_progreso.set_postfix({"Errores de Red": errores_totales})
                    
        barra_progreso.close()

    # Guardado de la información
    if resultados:
        df = pd.DataFrame(resultados)
        
        # Opcional: Asegurar que el directorio de salida exista
        ruta_directorio = os.path.join("data", "intermediate")
        os.makedirs(ruta_directorio, exist_ok=True)
        ruta_salida = os.path.join(ruta_directorio, "pib.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [PIB Trimestral] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [PIB Trimestral] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_pib_desagregado()