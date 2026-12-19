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
    "710694": "Total Industrias manufactureras",
    "710695": "311 Industria alimentaria",
    "710696": "3111 Elaboración de alimentos para animales",
    "710697": "311110 Elaboración de alimentos para animales",
    "710698": "3112 Molienda de granos y de semillas y obtención de aceites y grasas",
    "710699": "311212 Elaboración de harina de trigo",
    "710700": "311213 Elaboración de harina de maíz",
    "710701": "311221 Elaboración de féculas y otros almidones y sus derivados",
    "710702": "311222 Elaboración de aceites y grasas vegetales comestibles",
    "710703": "311230 Elaboración de cereales para el desayuno",
    "710704": "3113 Elaboración de azúcares, chocolates, dulces y similares",
    "710705": "311311 Elaboración de azúcar de caña",
    "710706": "311340 Elaboración de dulces, chicles y productos de confitería que no sean de chocolate",
    "710707": "311350 Elaboración de chocolate y productos de chocolate",
    "710708": "3114 Conservación de frutas, verduras, guisos y otros alimentos preparados",
    "710709": "311411 Congelación de frutas y verduras",
    "710710": "311422 Conservación de frutas y verduras por procesos distintos a la congelación y la deshidratación",
    "710711": "311423 Conservación de guisos y otros alimentos preparados por procesos distintos a la congelación",
    "710712": "3115 Elaboración de productos lácteos",
    "710713": "311511 Elaboración de leche líquida",
    "710714": "311512 Elaboración de leche en polvo, condensada y evaporada",
    "710715": "311513 Elaboración de derivados y fermentos lácteos",
    "710716": "311520 Elaboración de helados y paletas",
    "710717": "3116 Matanza, empacado y procesamiento de carne de ganado, aves y otros animales comestibles",
    "710718": "311611 Matanza de ganado, aves y otros animales comestibles",
    "710719": "311612 Corte y empacado de carne de ganado, aves y otros animales comestibles",
    "710720": "311613 Preparación de embutidos y otras conservas de carne de ganado, aves y otros animales comestibles",
    "710721": "3117 Preparación y envasado de pescados y mariscos",
    "710722": "311710 Preparación y envasado de pescados y mariscos",
    "710723": "3118 Elaboración de productos de panadería y tortillas",
    "710724": "311811 Panificación industrial",
    "710725": "311812 Panificación tradicional",
    "710726": "311820 Elaboración de galletas y pastas para sopa",
    "710727": "311830 Elaboración de tortillas de maíz y molienda de nixtamal",
    "710728": "3119 Otras industrias alimentarias",
    "710729": "311910 Elaboración de botanas",
    "710730": "311923 Elaboración de café instantáneo",
    "710731": "311930 Elaboración de concentrados, polvos, jarabes y esencias de sabor para bebidas",
    "710732": "311940 Elaboración de condimentos y aderezos",
    "710733": "311993 Elaboración de alimentos frescos para consumo inmediato",
    "710734": "311999 Elaboración de otros alimentos",
    "710735": "312 Industria de las bebidas y del tabaco",
    "710736": "3121 Industria de las bebidas",
    "710737": "312111 Elaboración de refrescos y otras bebidas no alcohólicas",
    "710738": "312112 Purificación y embotellado de agua",
    "710739": "312120 Elaboración de cerveza",
    "710740": "312142 Elaboración de bebidas destiladas de agave",
    "710741": "3122 Industria del tabaco",
    "710742": "312221 Elaboración de cigarros",
    "710743": "313 Fabricación de insumos textiles y acabado de textiles",
    "710744": "3131 Preparación e hilado de fibras textiles, y fabricación de hilos",
    "710745": "313112 Preparación e hilado de fibras blandas naturales",
    "710746": "313113 Fabricación de hilos para coser y bordar",
    "710747": "3132 Fabricación de telas",
    "710748": "313210 Fabricación de telas anchas de tejido de trama",
    "710749": "313230 Fabricación de telas no tejidas (comprimidas)",
    "710750": "313240 Fabricación de telas de tejido de punto",
    "710751": "3133 Acabado de productos textiles y fabricación de telas recubiertas",
    "710752": "313310 Acabado de productos textiles",
    "710753": "313320 Fabricación de telas recubiertas",
    "710754": "314 Fabricación de productos textiles, excepto prendas de vestir",
    "710755": "3141 Confección de alfombras, blancos y similares",
    "710756": "314120 Confección de cortinas, blancos y similares",
    "710757": "3149 Fabricación de otros productos textiles, excepto prendas de vestir",
    "710758": "314911 Confección de costales",
    "710759": "314912 Confección de productos de textiles recubiertos y de materiales sucedáneos",
    "710760": "314991 Confección, bordado y deshilado de productos textiles",
    "710761": "314992 Fabricación de redes y otros productos de cordelería",
    "710762": "314993 Fabricación de productos textiles reciclados",
    "710763": "315 Fabricación de prendas de vestir",
    "710764": "3151 Fabricación de prendas de vestir de tejido de punto",
    "710765": "315110 Fabricación de calcetines y medias de tejido de punto",
    "710766": "315191 Fabricación de ropa interior de tejido de punto",
    "710767": "315192 Fabricación de ropa exterior de tejido de punto",
    "710768": "3152 Confección de prendas de vestir",
    "710769": "315221 Confección en serie de ropa interior y de dormir",
    "710770": "315223 Confección en serie de uniformes",
    "710771": "315229 Confección en serie de otra ropa exterior de materiales textiles",
    "710772": "3159 Confección de accesorios de vestir y otras prendas de vestir no clasificados en otra parte",
    "710773": "315991 Confección de sombreros y gorras",
    "710774": "315999 Confección de otros accesorios y prendas de vestir no clasificados en otra parte",
    "710775": "316 Curtido y acabado de cuero y piel, y fabricación de productos de cuero, piel y materiales sucedáneos",
    "710776": "3161 Curtido y acabado de cuero y piel",
    "710777": "316110 Curtido y acabado de cuero y piel",
    "710778": "3162 Fabricación de calzado",
    "710779": "316211 Fabricación de calzado con corte de piel y cuero",
    "710780": "316213 Fabricación de calzado de plástico",
    "710781": "3169 Fabricación de otros productos de cuero, piel y materiales sucedáneos",
    "710782": "316991 Fabricación de bolsos de mano, maletas y similares",
    "710783": "316999 Fabricación de otros productos de cuero, piel y materiales sucedáneos",
    "710784": "321 Industria de la madera",
    "710785": "3211 Aserrado y conservación de la madera",
    "710786": "321111 Aserraderos integrados",
    "710787": "321112 Aserrado de tablas y tablones",
    "710788": "3212 Fabricación de laminados y aglutinados de madera",
    "710789": "321210 Fabricación de laminados y aglutinados de madera",
    "710790": "3219 Fabricación de otros productos de madera",
    "710791": "321910 Fabricación de productos de madera para la construcción",
    "710792": "321920 Fabricación de productos para embalaje y envases de madera",
    "710793": "321999 Fabricación de otros productos de madera",
    "710794": "322 Industria del papel",
    "710795": "3221 Fabricación de pulpa, papel y cartón",
    "710796": "322122 Fabricación de papel a partir de pulpa",
    "710797": "322132 Fabricación de cartón y cartoncillo a partir de pulpa",
    "710798": "3222 Fabricación de productos de cartón y papel",
    "710799": "322210 Fabricación de envases de cartón",
    "710800": "322220 Fabricación de bolsas de papel y productos celulósicos recubiertos y tratados",
    "710801": "322291 Fabricación de pañales desechables y productos sanitarios",
    "710802": "323 Impresión e industrias conexas",
    "710803": "3231 Impresión e industrias conexas",
    "710804": "323111 Impresión de libros, periódicos y revistas",
    "710805": "323119 Impresión de formas continuas y otros impresos",
    "710806": "324 Fabricación de productos derivados del petróleo y del carbón",
    "710807": "3241 Fabricación de productos derivados del petróleo y del carbón",
    "710808": "324110 Refinación de petróleo",
    "710809": "324120 Fabricación de productos de asfalto",
    "710810": "324191 Fabricación de aceites y grasas lubricantes",
    "710811": "325 Industria química",
    "710812": "3251 Fabricación de productos químicos básicos",
    "710813": "325110 Fabricación de petroquímicos básicos del gas natural y del petróleo refinado",
    "710814": "325120 Fabricación de gases industriales",
    "710815": "325130 Fabricación de pigmentos y colorantes sintéticos",
    "710816": "325180 Fabricación de otros productos químicos básicos inorgánicos",
    "710817": "325190 Fabricación de otros productos químicos básicos orgánicos",
    "710818": "3252 Fabricación de resinas y hules sintéticos, y fibras químicas",
    "710819": "325211 Fabricación de resinas sintéticas",
    "710820": "325212 Fabricación de hules sintéticos",
    "710821": "325220 Fabricación de fibras químicas",
    "710822": "3253 Fabricación de fertilizantes, pesticidas y otros agroquímicos",
    "710823": "325310 Fabricación de fertilizantes",
    "710824": "325320 Fabricación de pesticidas y otros agroquímicos, excepto fertilizantes",
    "710825": "3254 Fabricación de productos farmacéuticos",
    "710826": "325411 Fabricación de materias primas para la industria farmacéutica",
    "710827": "325412 Fabricación de preparaciones farmacéuticas",
    "710828": "3255 Fabricación de pinturas, recubrimientos y adhesivos",
    "710829": "325510 Fabricación de pinturas y recubrimientos",
    "710830": "325520 Fabricación de adhesivos",
    "710831": "3256 Fabricación de jabones, limpiadores y preparaciones de tocador",
    "710832": "325610 Fabricación de jabones, limpiadores y dentífricos",
    "710833": "325620 Fabricación de cosméticos, perfumes y otras preparaciones de tocador",
    "710834": "3259 Fabricación de otros productos químicos",
    "710835": "325910 Fabricación de tintas para impresión",
    "710836": "325993 Fabricación de resinas de plásticos reciclados",
    "710837": "325999 Fabricación de otros productos químicos",
    "710838": "326 Industria del plástico y del hule",
    "710839": "3261 Fabricación de productos de plástico",
    "710840": "326110 Fabricación de bolsas y películas de plástico flexible",
    "710841": "326120 Fabricación de tubería y conexiones, y tubos para embalaje",
    "710842": "326140 Fabricación de espumas y productos de poliestireno",
    "710843": "326150 Fabricación de espumas y productos de uretano",
    "710844": "326160 Fabricación de botellas de plástico",
    "710845": "326191 Fabricación de productos de plástico para el hogar con y sin reforzamiento",
    "710846": "326192 Fabricación de autopartes de plástico con y sin reforzamiento",
    "710847": "326193 Fabricación de envases y contenedores de plástico para embalaje con y sin reforzamiento",
    "710848": "326194 Fabricación de otros productos de plástico de uso industrial sin reforzamiento",
    "710849": "3262 Fabricación de productos de hule",
    "710850": "326211 Fabricación de llantas y cámaras",
    "710851": "326220 Fabricación de bandas y mangueras de hule y de plástico",
    "710852": "326290 Fabricación de otros productos de hule",
    "710853": "327 Fabricación de productos a base de minerales no metálicos",
    "710854": "3271 Fabricación de productos a base de arcillas y minerales refractarios",
    "710855": "327112 Fabricación de muebles de baño",
    "710856": "327122 Fabricación de azulejos y losetas",
    "710857": "327123 Fabricación de productos refractarios",
    "710858": "3272 Fabricación de vidrio y productos de vidrio",
    "710859": "327211 Fabricación de vidrio",
    "710860": "327213 Fabricación de envases y ampolletas de vidrio",
    "710861": "327215 Fabricación de artículos de vidrio de uso doméstico",
    "710862": "3273 Fabricación de cemento y productos de concreto",
    "710863": "327310 Fabricación de cemento y productos a base de cemento en plantas integradas",
    "710864": "327320 Fabricación de concreto",
    "710865": "327330 Fabricación de tubos y bloques de cemento y concreto",
    "710866": "3274 Fabricación de cal, yeso y productos de yeso",
    "710867": "327410 Fabricación de cal",
    "710868": "327420 Fabricación de yeso y productos de yeso",
    "710869": "3279 Fabricación de otros productos a base de minerales no metálicos",
    "710870": "327910 Fabricación de productos abrasivos",
    "710871": "327991 Fabricación de productos a base de piedras de cantera",
    "710872": "327999 Fabricación de otros productos a base de minerales no metálicos",
    "710873": "331 Industrias metálicas básicas",
    "710874": "3311 Industria básica del hierro y del acero",
    "710875": "331111 Complejos siderúrgicos",
    "710876": "331112 Fabricación de desbastes primarios y ferroaleaciones",
    "710877": "3312 Fabricación de productos de hierro y acero",
    "710878": "331210 Fabricación de tubos y postes de hierro y acero",
    "710879": "331220 Fabricación de otros productos de hierro y acero",
    "710880": "3313 Industria básica del aluminio",
    "710881": "331310 Industria básica del aluminio",
    "710882": "3314 Industrias de metales no ferrosos, excepto aluminio",
    "710883": "331411 Fundición y refinación de cobre",
    "710884": "331412 Fundición y refinación de metales preciosos",
    "710885": "331419 Fundición y refinación de otros metales no ferrosos",
    "710886": "331420 Laminación secundaria de cobre",
    "710887": "3315 Moldeo por fundición de piezas metálicas",
    "710888": "331510 Moldeo por fundición de piezas de hierro y acero",
    "710889": "331520 Moldeo por fundición de piezas metálicas no ferrosas",
    "710890": "332 Fabricación de productos metálicos",
    "710891": "3321 Fabricación de productos metálicos forjados y troquelados",
    "710892": "332110 Fabricación de productos metálicos forjados y troquelados",
    "710893": "3322 Fabricación de herramientas de mano sin motor y utensilios de cocina metálicos",
    "710894": "332211 Fabricación de herramientas de mano metálicas sin motor",
    "710895": "3323 Fabricación de estructuras metálicas y productos de herrería",
    "710896": "332310 Fabricación de estructuras metálicas",
    "710897": "332320 Fabricación de productos de herrería",
    "710898": "3324 Fabricación de calderas, tanques y envases metálicos",
    "710899": "332410 Fabricación de calderas industriales",
    "710900": "332420 Fabricación de tanques metálicos de calibre grueso",
    "710901": "332430 Fabricación de envases metálicos de calibre ligero",
    "710902": "3325 Fabricación de herrajes y cerraduras",
    "710903": "332510 Fabricación de herrajes y cerraduras",
    "710904": "3326 Fabricación de alambre, productos de alambre y resortes",
    "710905": "332610 Fabricación de alambre, productos de alambre y resortes",
    "710906": "3327 Maquinado de piezas y fabricación de tornillos",
    "710907": "332710 Maquinado de piezas para maquinaria y equipo en general",
    "710908": "3328 Recubrimientos y terminados metálicos",
    "710909": "332810 Recubrimientos y terminados metálicos",
    "710910": "3329 Fabricación de otros productos metálicos",
    "710911": "332910 Fabricación de válvulas metálicas",
    "710912": "332991 Fabricación de baleros y rodamientos",
    "710913": "332999 Fabricación de otros productos metálicos",
    "710914": "333 Fabricación de maquinaria y equipo",
    "710915": "3331 Fabricación de maquinaria y equipo agropecuario, para la construcción y para la industria extractiva",
    "710916": "333111 Fabricación de maquinaria y equipo agrícola",
    "710917": "333120 Fabricación de maquinaria y equipo para la construcción",
    "710918": "3332 Fabricación de maquinaria y equipo para las industrias manufactureras, excepto la metalmecánica",
    "710919": "333243 Fabricación de maquinaria y equipo para la industria alimentaria y de las bebidas",
    "710920": "333249 Fabricación de maquinaria y equipo para otras industrias manufactureras",
    "710921": "3333 Fabricación de maquinaria y equipo para el comercio y los servicios",
    "710922": "333319 Fabricación de otra maquinaria y equipo para el comercio y los servicios",
    "710923": "3334 Fabricación de equipo de aire acondicionado, calefacción, y de refrigeración industrial y comercial",
    "710924": "333411 Fabricación de equipo de aire acondicionado y calefacción",
    "710925": "333412 Fabricación de equipo de refrigeración industrial y comercial",
    "710926": "3335 Fabricación de maquinaria y equipo para la industria metalmecánica",
    "710927": "333510 Fabricación de maquinaria y equipo para la industria metalmecánica",
    "710928": "3336 Fabricación de motores de combustión interna, turbinas y transmisiones",
    "710929": "333610 Fabricación de motores de combustión interna, turbinas y transmisiones",
    "710930": "3339 Fabricación de otra maquinaria y equipo para la industria en general",
    "710931": "333910 Fabricación de bombas y sistemas de bombeo",
    "710932": "333920 Fabricación de maquinaria y equipo para levantar y trasladar",
    "710933": "333991 Fabricación de equipo para soldar y soldaduras",
    "710934": "333999 Fabricación de otra maquinaria y equipo para la industria en general",
    "710935": "334 Fabricación de equipo de computación, comunicación, medición y de otros equipos, componentes y accesorios electrónicos",
    "710936": "3341 Fabricación de computadoras y equipo periférico",
    "710937": "334110 Fabricación de computadoras y equipo periférico",
    "710938": "3342 Fabricación de equipo de comunicación",
    "710939": "334210 Fabricación de equipo telefónico",
    "710940": "334220 Fabricación de equipo de transmisión y recepción de señales de radio y televisión, y equipo de comunicación inalámbrico",
    "710941": "334290 Fabricación de otros equipos de comunicación",
    "710942": "3343 Fabricación de equipo de audio y de video",
    "710943": "334310 Fabricación de equipo de audio y de video",
    "710944": "3344 Fabricación de componentes electrónicos",
    "710945": "334410 Fabricación de componentes electrónicos",
    "710946": "3345 Fabricación de instrumentos de medición, control, navegación, y equipo médico electrónico",
    "710947": "334519 Fabricación de otros instrumentos de medición, control, navegación, y equipo médico electrónico",
    "710948": "3346 Fabricación y reproducción de medios magnéticos y ópticos",
    "710949": "334610 Fabricación y reproducción de medios magnéticos y ópticos",
    "710950": "335 Fabricación de accesorios, aparatos eléctricos y equipo de generación de energía eléctrica",
    "710951": "3351 Fabricación de accesorios de iluminación",
    "710952": "335110 Fabricación de focos",
    "710953": "335120 Fabricación de lámparas ornamentales",
    "710954": "3352 Fabricación de aparatos eléctricos de uso doméstico",
    "710955": "335220 Fabricación de aparatos de línea blanca",
    "710956": "3353 Fabricación de equipo de generación y distribución de energía eléctrica",
    "710957": "335311 Fabricación de motores y generadores eléctricos",
    "710958": "335312 Fabricación de equipo y aparatos de distribución de energía eléctrica",
    "710959": "3359 Fabricación de otros equipos y accesorios eléctricos",
    "710960": "335910 Fabricación de acumuladores y pilas",
    "710961": "335920 Fabricación de cables de conducción eléctrica",
    "710962": "335930 Fabricación de enchufes, contactos, fusibles y otros accesorios para instalaciones eléctricas",
    "710963": "335999 Fabricación de otros productos eléctricos",
    "710964": "336 Fabricación de equipo de transporte",
    "710965": "3361 Fabricación de automóviles y camiones",
    "710966": "336110 Fabricación de automóviles y camionetas",
    "710967": "336120 Fabricación de camiones y tractocamiones",
    "710968": "3362 Fabricación de carrocerías y remolques",
    "710969": "336210 Fabricación de carrocerías y remolques",
    "710970": "3363 Fabricación de partes para vehículos automotores",
    "710971": "336310 Fabricación de motores y sus partes para vehículos automotrices",
    "710972": "336320 Fabricación de equipo eléctrico y electrónico y sus partes para vehículos automotores",
    "710973": "336330 Fabricación de partes de sistemas de dirección y de suspensión para vehículos automotrices",
    "710974": "336340 Fabricación de partes de sistemas de frenos para vehículos automotrices",
    "710975": "336350 Fabricación de partes de sistemas de transmisión para vehículos automotores",
    "710976": "336360 Fabricación de asientos y accesorios interiores para vehículos automotores",
    "710977": "336370 Fabricación de piezas metálicas troqueladas para vehículos automotrices",
    "710978": "336390 Fabricación de otras partes para vehículos automotrices",
    "710979": "3364 Fabricación de equipo aeroespacial",
    "710980": "336410 Fabricación de equipo aeroespacial",
    "710981": "3365 Fabricación de equipo ferroviario",
    "710982": "336510 Fabricación de equipo ferroviario",
    "710983": "3366 Fabricación de embarcaciones",
    "710984": "336610 Fabricación de embarcaciones",
    "710985": "3369 Fabricación de otro equipo de transporte",
    "710986": "336991 Fabricación de motocicletas",
    "710987": "336992 Fabricación de bicicletas y triciclos",
    "710988": "337 Fabricación de muebles, colchones y persianas",
    "710989": "3371 Fabricación de muebles, excepto de oficina y estantería",
    "710990": "337120 Fabricación de muebles, excepto cocinas integrales, muebles modulares de baño y muebles de oficina y estantería",
    "710991": "3372 Fabricación de muebles de oficina y estantería",
    "710992": "337210 Fabricación de muebles de oficina y estantería",
    "710993": "3379 Fabricación de colchones, persianas y cortineros",
    "710994": "337910 Fabricación de colchones",
    "710995": "337920 Fabricación de persianas y cortineros",
    "710996": "339 Otras industrias manufactureras",
    "710997": "3391 Fabricación de equipo no electrónico y material desechable de uso médico, dental y para laboratorio, y artículos oftálmicos",
    "710998": "339111 Fabricación de equipo no electrónico para uso médico, dental y para laboratorio",
    "710999": "339112 Fabricación de material desechable de uso médico",
    "711000": "3399 Otras industrias manufactureras",
    "711001": "339912 Orfebrería y joyería de metales y piedras preciosos",
    "711002": "339930 Fabricación de juguetes",
    "711003": "339940 Fabricación de artículos y accesorios para escritura, pintura, dibujo y actividades de oficina",
    "711004": "339950 Fabricación de anuncios y señalamientos",
    "711005": "339993 Fabricación de escobas, cepillos y similares",
    "711006": "339994 Fabricación de velas y veladoras",
    "711007": "339999 Otras industrias manufactureras"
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
        ruta_salida = os.path.join(ruta_directorio, "emim_vppe.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [EMIM] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [EMIM] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_emim_nacional()