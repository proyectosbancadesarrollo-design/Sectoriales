import random
import time
import requests
import pandas as pd
import concurrent.futures
from tqdm.auto import tqdm
import os
import re

# ==========================================
# CONFIGURACIÓN
# ==========================================
from config import TOKENS_INEGI

def obtener_token():
    return random.choice(TOKENS_INEGI)

# ==========================================
# DICCIONARIO DE INDICADORES (EMIM)
# ==========================================
indicadores = {
    "702844": "Total Industrias manufactureras",
    "702845": "311 Industria alimentaria",
    "702846": "3111 Elaboración de alimentos para animales",
    "702847": "311110 Elaboración de alimentos para animales",
    "702848": "3112 Molienda de granos y de semillas y obtención de aceites y grasas",
    "702849": "311212 Elaboración de harina de trigo",
    "702850": "311213 Elaboración de harina de maíz",
    "702851": "311221 Elaboración de féculas y otros almidones y sus derivados",
    "702852": "311222 Elaboración de aceites y grasas vegetales comestibles",
    "702853": "311230 Elaboración de cereales para el desayuno",
    "702854": "3113 Elaboración de azúcares, chocolates, dulces y similares",
    "702855": "311311 Elaboración de azúcar de caña",
    "702856": "311340 Elaboración de dulces, chicles y productos de confitería que no sean de chocolate",
    "702857": "311350 Elaboración de chocolate y productos de chocolate",
    "702858": "3114 Conservación de frutas, verduras, guisos y otros alimentos preparados",
    "702859": "311411 Congelación de frutas y verduras",
    "702860": "311422 Conservación de frutas y verduras por procesos distintos a la congelación y la deshidratación",
    "702861": "311423 Conservación de guisos y otros alimentos preparados por procesos distintos a la congelación",
    "702862": "3115 Elaboración de productos lácteos",
    "702863": "311511 Elaboración de leche líquida",
    "702864": "311512 Elaboración de leche en polvo, condensada y evaporada",
    "702865": "311513 Elaboración de derivados y fermentos lácteos",
    "702866": "311520 Elaboración de helados y paletas",
    "702867": "3116 Matanza, empacado y procesamiento de carne de ganado, aves y otros animales comestibles",
    "702868": "311611 Matanza de ganado, aves y otros animales comestibles",
    "702869": "311612 Corte y empacado de carne de ganado, aves y otros animales comestibles",
    "702870": "311613 Preparación de embutidos y otras conservas de carne de ganado, aves y otros animales comestibles",
    "702871": "3117 Preparación y envasado de pescados y mariscos",
    "702872": "311710 Preparación y envasado de pescados y mariscos",
    "702873": "3118 Elaboración de productos de panadería y tortillas",
    "702874": "311811 Panificación industrial",
    "702875": "311812 Panificación tradicional",
    "702876": "311820 Elaboración de galletas y pastas para sopa",
    "702877": "311830 Elaboración de tortillas de maíz y molienda de nixtamal",
    "702878": "3119 Otras industrias alimentarias",
    "702879": "311910 Elaboración de botanas",
    "702880": "311923 Elaboración de café instantáneo",
    "702881": "311930 Elaboración de concentrados, polvos, jarabes y esencias de sabor para bebidas",
    "702882": "311940 Elaboración de condimentos y aderezos",
    "702883": "311993 Elaboración de alimentos frescos para consumo inmediato",
    "702884": "311999 Elaboración de otros alimentos",
    "702885": "312 Industria de las bebidas y del tabaco",
    "702886": "3121 Industria de las bebidas",
    "702887": "312111 Elaboración de refrescos y otras bebidas no alcohólicas",
    "702888": "312112 Purificación y embotellado de agua",
    "702889": "312120 Elaboración de cerveza",
    "702890": "312142 Elaboración de bebidas destiladas de agave",
    "702891": "3122 Industria del tabaco",
    "702892": "312221 Elaboración de cigarros",
    "702893": "313 Fabricación de insumos textiles y acabado de textiles",
    "702894": "3131 Preparación e hilado de fibras textiles, y fabricación de hilos",
    "702895": "313112 Preparación e hilado de fibras blandas naturales",
    "702896": "313113 Fabricación de hilos para coser y bordar",
    "702897": "3132 Fabricación de telas",
    "702898": "313210 Fabricación de telas anchas de tejido de trama",
    "702899": "313230 Fabricación de telas no tejidas (comprimidas)",
    "702900": "313240 Fabricación de telas de tejido de punto",
    "702901": "3133 Acabado de productos textiles y fabricación de telas recubiertas",
    "702902": "313310 Acabado de productos textiles",
    "702903": "313320 Fabricación de telas recubiertas",
    "702904": "314 Fabricación de productos textiles, excepto prendas de vestir",
    "702905": "3141 Confección de alfombras, blancos y similares",
    "702906": "314120 Confección de cortinas, blancos y similares",
    "702907": "3149 Fabricación de otros productos textiles, excepto prendas de vestir",
    "702908": "314911 Confección de costales",
    "702909": "314912 Confección de productos de textiles recubiertos y de materiales sucedáneos",
    "702910": "314991 Confección, bordado y deshilado de productos textiles",
    "702911": "314992 Fabricación de redes y otros productos de cordelería",
    "702912": "314993 Fabricación de productos textiles reciclados",
    "702913": "315 Fabricación de prendas de vestir",
    "702914": "3151 Fabricación de prendas de vestir de tejido de punto",
    "702915": "315110 Fabricación de calcetines y medias de tejido de punto",
    "702916": "315191 Fabricación de ropa interior de tejido de punto",
    "702917": "315192 Fabricación de ropa exterior de tejido de punto",
    "702918": "3152 Confección de prendas de vestir",
    "702919": "315221 Confección en serie de ropa interior y de dormir",
    "702920": "315223 Confección en serie de uniformes",
    "702921": "315229 Confección en serie de otra ropa exterior de materiales textiles",
    "702922": "3159 Confección de accesorios de vestir y otras prendas de vestir no clasificados en otra parte",
    "702923": "315991 Confección de sombreros y gorras",
    "702924": "315999 Confección de otros accesorios y prendas de vestir no clasificados en otra parte",
    "702925": "316 Curtido y acabado de cuero y piel, y fabricación de productos de cuero, piel y materiales sucedáneos",
    "702926": "3161 Curtido y acabado de cuero y piel",
    "702927": "316110 Curtido y acabado de cuero y piel",
    "702928": "3162 Fabricación de calzado",
    "702929": "316211 Fabricación de calzado con corte de piel y cuero",
    "702930": "316213 Fabricación de calzado de plástico",
    "702931": "3169 Fabricación de otros productos de cuero, piel y materiales sucedáneos",
    "702932": "316991 Fabricación de bolsos de mano, maletas y similares",
    "702933": "316999 Fabricación de otros productos de cuero, piel y materiales sucedáneos",
    "702934": "321 Industria de la madera",
    "702935": "3211 Aserrado y conservación de la madera",
    "702936": "321111 Aserraderos integrados",
    "702937": "321112 Aserrado de tablas y tablones",
    "702938": "3212 Fabricación de laminados y aglutinados de madera",
    "702939": "321210 Fabricación de laminados y aglutinados de madera",
    "702940": "3219 Fabricación de otros productos de madera",
    "702941": "321910 Fabricación de productos de madera para la construcción",
    "702942": "321920 Fabricación de productos para embalaje y envases de madera",
    "702943": "321999 Fabricación de otros productos de madera",
    "702944": "322 Industria del papel",
    "702945": "3221 Fabricación de pulpa, papel y cartón",
    "702946": "322122 Fabricación de papel a partir de pulpa",
    "702947": "322132 Fabricación de cartón y cartoncillo a partir de pulpa",
    "702948": "3222 Fabricación de productos de cartón y papel",
    "702949": "322210 Fabricación de envases de cartón",
    "702950": "322220 Fabricación de bolsas de papel y productos celulósicos recubiertos y tratados",
    "702951": "322291 Fabricación de pañales desechables y productos sanitarios",
    "702952": "323 Impresión e industrias conexas",
    "702953": "3231 Impresión e industrias conexas",
    "702954": "323111 Impresión de libros, periódicos y revistas",
    "702955": "323119 Impresión de formas continuas y otros impresos",
    "702956": "324 Fabricación de productos derivados del petróleo y del carbón",
    "702957": "3241 Fabricación de productos derivados del petróleo y del carbón",
    "702958": "324110 Refinación de petróleo",
    "702959": "324120 Fabricación de productos de asfalto",
    "702960": "324191 Fabricación de aceites y grasas lubricantes",
    "702961": "325 Industria química",
    "702962": "3251 Fabricación de productos químicos básicos",
    "702963": "325110 Fabricación de petroquímicos básicos del gas natural y del petróleo refinado",
    "702964": "325120 Fabricación de gases industriales",
    "702965": "325130 Fabricación de pigmentos y colorantes sintéticos",
    "702966": "325180 Fabricación de otros productos químicos básicos inorgánicos",
    "702967": "325190 Fabricación de otros productos químicos básicos orgánicos",
    "702968": "3252 Fabricación de resinas y hules sintéticos, y fibras químicas",
    "702969": "325211 Fabricación de resinas sintéticas",
    "702970": "325212 Fabricación de hules sintéticos",
    "702971": "325220 Fabricación de fibras químicas",
    "702972": "3253 Fabricación de fertilizantes, pesticidas y otros agroquímicos",
    "702973": "325310 Fabricación de fertilizantes",
    "702974": "325320 Fabricación de pesticidas y otros agroquímicos, excepto fertilizantes",
    "702975": "3254 Fabricación de productos farmacéuticos",
    "702976": "325411 Fabricación de materias primas para la industria farmacéutica",
    "702977": "325412 Fabricación de preparaciones farmacéuticas",
    "702978": "3255 Fabricación de pinturas, recubrimientos y adhesivos",
    "702979": "325510 Fabricación de pinturas y recubrimientos",
    "702980": "325520 Fabricación de adhesivos",
    "702981": "3256 Fabricación de jabones, limpiadores y preparaciones de tocador",
    "702982": "325610 Fabricación de jabones, limpiadores y dentífricos",
    "702983": "325620 Fabricación de cosméticos, perfumes y otras preparaciones de tocador",
    "702984": "3259 Fabricación de otros productos químicos",
    "702985": "325910 Fabricación de tintas para impresión",
    "702986": "325993 Fabricación de resinas de plásticos reciclados",
    "702987": "325999 Fabricación de otros productos químicos",
    "702988": "326 Industria del plástico y del hule",
    "702989": "3261 Fabricación de productos de plástico",
    "702990": "326110 Fabricación de bolsas y películas de plástico flexible",
    "702991": "326120 Fabricación de tubería y conexiones, y tubos para embalaje",
    "702992": "326140 Fabricación de espumas y productos de poliestireno",
    "702993": "326150 Fabricación de espumas y productos de uretano",
    "702994": "326160 Fabricación de botellas de plástico",
    "702995": "326191 Fabricación de productos de plástico para el hogar con y sin reforzamiento",
    "702996": "326192 Fabricación de autopartes de plástico con y sin reforzamiento",
    "702997": "326193 Fabricación de envases y contenedores de plástico para embalaje con y sin reforzamiento",
    "702998": "326194 Fabricación de otros productos de plástico de uso industrial sin reforzamiento",
    "702999": "3262 Fabricación de productos de hule",
    "703000": "326211 Fabricación de llantas y cámaras",
    "703001": "326220 Fabricación de bandas y mangueras de hule y de plástico",
    "703002": "326290 Fabricación de otros productos de hule",
    "703003": "327 Fabricación de productos a base de minerales no metálicos",
    "703004": "3271 Fabricación de productos a base de arcillas y minerales refractarios",
    "703005": "327112 Fabricación de muebles de baño",
    "703006": "327122 Fabricación de azulejos y losetas",
    "703007": "327123 Fabricación de productos refractarios",
    "703008": "3272 Fabricación de vidrio y productos de vidrio",
    "703009": "327211 Fabricación de vidrio",
    "703010": "327213 Fabricación de envases y ampolletas de vidrio",
    "703011": "327215 Fabricación de artículos de vidrio de uso doméstico",
    "703012": "3273 Fabricación de cemento y productos de concreto",
    "703013": "327310 Fabricación de cemento y productos a base de cemento en plantas integradas",
    "703014": "327320 Fabricación de concreto",
    "703015": "327330 Fabricación de tubos y bloques de cemento y concreto",
    "703016": "3274 Fabricación de cal, yeso y productos de yeso",
    "703017": "327410 Fabricación de cal",
    "703018": "327420 Fabricación de yeso y productos de yeso",
    "703019": "3279 Fabricación de otros productos a base de minerales no metálicos",
    "703020": "327910 Fabricación de productos abrasivos",
    "703021": "327991 Fabricación de productos a base de piedras de cantera",
    "703022": "327999 Fabricación de otros productos a base de minerales no metálicos",
    "703023": "331 Industrias metálicas básicas",
    "703024": "3311 Industria básica del hierro y del acero",
    "703025": "331111 Complejos siderúrgicos",
    "703026": "331112 Fabricación de desbastes primarios y ferroaleaciones",
    "703027": "3312 Fabricación de productos de hierro y acero",
    "703028": "331210 Fabricación de tubos y postes de hierro y acero",
    "703029": "331220 Fabricación de otros productos de hierro y acero",
    "703030": "3313 Industria básica del aluminio",
    "703031": "331310 Industria básica del aluminio",
    "703032": "3314 Industrias de metales no ferrosos, excepto aluminio",
    "703033": "331411 Fundición y refinación de cobre",
    "703034": "331412 Fundición y refinación de metales preciosos",
    "703035": "331419 Fundición y refinación de otros metales no ferrosos",
    "703036": "331420 Laminación secundaria de cobre",
    "703037": "3315 Moldeo por fundición de piezas metálicas",
    "703038": "331510 Moldeo por fundición de piezas de hierro y acero",
    "703039": "331520 Moldeo por fundición de piezas metálicas no ferrosas",
    "703040": "332 Fabricación de productos metálicos",
    "703041": "3321 Fabricación de productos metálicos forjados y troquelados",
    "703042": "332110 Fabricación de productos metálicos forjados y troquelados",
    "703043": "3322 Fabricación de herramientas de mano sin motor y utensilios de cocina metálicos",
    "703044": "332211 Fabricación de herramientas de mano metálicas sin motor",
    "703045": "3323 Fabricación de estructuras metálicas y productos de herrería",
    "703046": "332310 Fabricación de estructuras metálicas",
    "703047": "332320 Fabricación de productos de herrería",
    "703048": "3324 Fabricación de calderas, tanques y envases metálicos",
    "703049": "332410 Fabricación de calderas industriales",
    "703050": "332420 Fabricación de tanques metálicos de calibre grueso",
    "703051": "332430 Fabricación de envases metálicos de calibre ligero",
    "703052": "3325 Fabricación de herrajes y cerraduras",
    "703053": "332510 Fabricación de herrajes y cerraduras",
    "703054": "3326 Fabricación de alambre, productos de alambre y resortes",
    "703055": "332610 Fabricación de alambre, productos de alambre y resortes",
    "703056": "3327 Maquinado de piezas y fabricación de tornillos",
    "703057": "332710 Maquinado de piezas para maquinaria y equipo en general",
    "703058": "3328 Recubrimientos y terminados metálicos",
    "703059": "332810 Recubrimientos y terminados metálicos",
    "703060": "3329 Fabricación de otros productos metálicos",
    "703061": "332910 Fabricación de válvulas metálicas",
    "703062": "332991 Fabricación de baleros y rodamientos",
    "703063": "332999 Fabricación de otros productos metálicos",
    "703064": "333 Fabricación de maquinaria y equipo",
    "703065": "3331 Fabricación de maquinaria y equipo agropecuario, para la construcción y para la industria extractiva",
    "703066": "333111 Fabricación de maquinaria y equipo agrícola",
    "703067": "333120 Fabricación de maquinaria y equipo para la construcción",
    "703068": "3332 Fabricación de maquinaria y equipo para las industrias manufactureras, excepto la metalmecánica",
    "703069": "333243 Fabricación de maquinaria y equipo para la industria alimentaria y de las bebidas",
    "703070": "333249 Fabricación de maquinaria y equipo para otras industrias manufactureras",
    "703071": "3333 Fabricación de maquinaria y equipo para el comercio y los servicios",
    "703072": "333319 Fabricación de otra maquinaria y equipo para el comercio y los servicios",
    "703073": "3334 Fabricación de equipo de aire acondicionado, calefacción, y de refrigeración industrial y comercial",
    "703074": "333411 Fabricación de equipo de aire acondicionado y calefacción",
    "703075": "333412 Fabricación de equipo de refrigeración industrial y comercial",
    "703076": "3335 Fabricación de maquinaria y equipo para la industria metalmecánica",
    "703077": "333510 Fabricación de maquinaria y equipo para la industria metalmecánica",
    "703078": "3336 Fabricación de motores de combustión interna, turbinas y transmisiones",
    "703079": "333610 Fabricación de motores de combustión interna, turbinas y transmisiones",
    "703080": "3339 Fabricación de otra maquinaria y equipo para la industria en general",
    "703081": "333910 Fabricación de bombas y sistemas de bombeo",
    "703082": "333920 Fabricación de maquinaria y equipo para levantar y trasladar",
    "703083": "333991 Fabricación de equipo para soldar y soldaduras",
    "703084": "333999 Fabricación de otra maquinaria y equipo para la industria en general",
    "703085": "334 Fabricación de equipo de computación, comunicación, medición y de otros equipos, componentes y accesorios electrónicos",
    "703086": "3341 Fabricación de computadoras y equipo periférico",
    "703087": "334110 Fabricación de computadoras y equipo periférico",
    "703088": "3342 Fabricación de equipo de comunicación",
    "703089": "334210 Fabricación de equipo telefónico",
    "703090": "334220 Fabricación de equipo de transmisión y recepción de señales de radio y televisión, y equipo de comunicación inalámbrico",
    "703091": "334290 Fabricación de otros equipos de comunicación",
    "703092": "3343 Fabricación de equipo de audio y de video",
    "703093": "334310 Fabricación de equipo de audio y de video",
    "703094": "3344 Fabricación de componentes electrónicos",
    "703095": "334410 Fabricación de componentes electrónicos",
    "703096": "3345 Fabricación de instrumentos de medición, control, navegación, y equipo médico electrónico",
    "703097": "334519 Fabricación de otros instrumentos de medición, control, navegación, y equipo médico electrónico",
    "703098": "3346 Fabricación y reproducción de medios magnéticos y ópticos",
    "703099": "334610 Fabricación y reproducción de medios magnéticos y ópticos",
    "703100": "335 Fabricación de accesorios, aparatos eléctricos y equipo de generación de energía eléctrica",
    "703101": "3351 Fabricación de accesorios de iluminación",
    "703102": "335110 Fabricación de focos",
    "703103": "335120 Fabricación de lámparas ornamentales",
    "703104": "3352 Fabricación de aparatos eléctricos de uso doméstico",
    "703105": "335220 Fabricación de aparatos de línea blanca",
    "703106": "3353 Fabricación de equipo de generación y distribución de energía eléctrica",
    "703107": "335311 Fabricación de motores y generadores eléctricos",
    "703108": "335312 Fabricación de equipo y aparatos de distribución de energía eléctrica",
    "703109": "3359 Fabricación de otros equipos y accesorios eléctricos",
    "703110": "335910 Fabricación de acumuladores y pilas",
    "703111": "335920 Fabricación de cables de conducción eléctrica",
    "703112": "335930 Fabricación de enchufes, contactos, fusibles y otros accesorios para instalaciones eléctricas",
    "703113": "335999 Fabricación de otros productos eléctricos",
    "703114": "336 Fabricación de equipo de transporte",
    "703115": "3361 Fabricación de automóviles y camiones",
    "703116": "336110 Fabricación de automóviles y camionetas",
    "703117": "336120 Fabricación de camiones y tractocamiones",
    "703118": "3362 Fabricación de carrocerías y remolques",
    "703119": "336210 Fabricación de carrocerías y remolques",
    "703120": "3363 Fabricación de partes para vehículos automotores",
    "703121": "336310 Fabricación de motores y sus partes para vehículos automotrices",
    "703122": "336320 Fabricación de equipo eléctrico y electrónico y sus partes para vehículos automotores",
    "703123": "336330 Fabricación de partes de sistemas de dirección y de suspensión para vehículos automotrices",
    "703124": "336340 Fabricación de partes de sistemas de frenos para vehículos automotrices",
    "703125": "336350 Fabricación de partes de sistemas de transmisión para vehículos automotores",
    "703126": "336360 Fabricación de asientos y accesorios interiores para vehículos automotores",
    "703127": "336370 Fabricación de piezas metálicas troqueladas para vehículos automotrices",
    "703128": "336390 Fabricación de otras partes para vehículos automotrices",
    "703129": "3364 Fabricación de equipo aeroespacial",
    "703130": "336410 Fabricación de equipo aeroespacial",
    "703131": "3365 Fabricación de equipo ferroviario",
    "703132": "336510 Fabricación de equipo ferroviario",
    "703133": "3366 Fabricación de embarcaciones",
    "703134": "336610 Fabricación de embarcaciones",
    "703135": "3369 Fabricación de otro equipo de transporte",
    "703136": "336991 Fabricación de motocicletas",
    "703137": "336992 Fabricación de bicicletas y triciclos",
    "703138": "337 Fabricación de muebles, colchones y persianas",
    "703139": "3371 Fabricación de muebles, excepto de oficina y estantería",
    "703140": "337120 Fabricación de muebles, excepto cocinas integrales, muebles modulares de baño y muebles de oficina y estantería",
    "703141": "3372 Fabricación de muebles de oficina y estantería",
    "703142": "337210 Fabricación de muebles de oficina y estantería",
    "703143": "3379 Fabricación de colchones, persianas y cortineros",
    "703144": "337910 Fabricación de colchones",
    "703145": "337920 Fabricación de persianas y cortineros",
    "703146": "339 Otras industrias manufactureras",
    "703147": "3391 Fabricación de equipo no electrónico y material desechable de uso médico, dental y para laboratorio, y artículos oftálmicos",
    "703148": "339111 Fabricación de equipo no electrónico para uso médico, dental y para laboratorio",
    "703149": "339112 Fabricación de material desechable de uso médico",
    "703150": "3399 Otras industrias manufactureras",
    "703151": "339912 Orfebrería y joyería de metales y piedras preciosos",
    "703152": "339930 Fabricación de juguetes",
    "703153": "339940 Fabricación de artículos y accesorios para escritura, pintura, dibujo y actividades de oficina",
    "703154": "339950 Fabricación de anuncios y señalamientos",
    "703155": "339993 Fabricación de escobas, cepillos y similares",
    "703156": "339994 Fabricación de velas y veladoras",
    "703157": "339999 Otras industrias manufactureras"
}

# ==========================================
# LÓGICA DE EXTRACCIÓN
# ==========================================
def hacer_peticion(tarea):
    ind_clave, ind_nombre_raw, clave_estado = tarea
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/{ind_clave}/es/{clave_estado}/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    ind_nombre = ind_nombre_raw.strip()
    codigo = ""
    match = re.match(r'^(\d+)\s+(.*)', ind_nombre)
    
    if match:
        codigo = match.group(1)
        ind_nombre = match.group(2)
        identacion = len(codigo) # Detecta automáticamente si son 3, 4 o 6 dígitos
    else:
        identacion = 0 if ind_nombre.lower().startswith('total') else 1
        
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
                                periodo_limpio = raw_periodo # Mantendrá el texto si es "2023/01"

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

def procesar_emim_nacional():
    print("⏳ [EMIM] Iniciando extracción de Población Ocupada (Nacional)...")
    
    resultados = []
    # Usamos explícitamente "00" para evitar el bucle innecesario de 32 estados
    tareas = [(ind_clave, ind_nombre, "00") for ind_clave, ind_nombre in indicadores.items()]
    tareas_pendientes = tareas.copy()
    errores_totales = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=len(TOKENS_INEGI) * 2) as executor:
        barra_progreso = tqdm(
            total=len(tareas_pendientes), 
            desc="👥 EMIM Mensual   ", 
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

    if resultados:
        df = pd.DataFrame(resultados)
        
        ruta_directorio = os.path.join("data", "intermediate")
        os.makedirs(ruta_directorio, exist_ok=True)
        ruta_salida = os.path.join(ruta_directorio, "emim_po.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [EMIM] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [EMIM] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_emim_nacional()