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
# DICCIONARIO DE INDICADORES (PIB CBS)
# ==========================================
indicadores = {
    "782389": "Producto Interno Bruto",
    "782392": "11 Agricultura, cría y explotación de animales, aprovechamiento forestal, pesca y caza",
    "782393": "111 Agricultura",
    "782394": "1111 Cultivo de semillas oleaginosas, leguminosas y cereales",
    "782395": "1112 Cultivo de hortalizas",
    "782396": "1113 Cultivo de frutales y nueces",
    "782397": "1114 Cultivo en invernaderos y otras estructuras agrícolas protegidas, y floricultura",
    "782398": "1119 Otros cultivos",
    "782399": "112 Cría y explotación de animales",
    "782400": "1121 Explotación de bovinos",
    "782401": "1122 Explotación de porcinos",
    "782402": "1123 Explotación avícola",
    "782403": "1124 Explotación de ovinos y caprinos",
    "782404": "1125 Acuicultura",
    "782405": "1129 Explotación de otros animales",
    "782406": "113 Aprovechamiento forestal",
    "782407": "1131 Silvicultura",
    "782408": "1132 Viveros forestales y recolección de productos forestales",
    "782409": "1133 Tala de árboles",
    "782410": "114 Pesca, caza y captura",
    "782411": "1141 Pesca",
    "782412": "1142 Caza y captura",
    "782413": "115 Servicios relacionados con las actividades agropecuarias y forestales",
    "782414": "1151 Servicios relacionados con la agricultura",
    "782415": "1152 Servicios relacionados con la cría y explotación de animales",
    "782416": "1153 Servicios relacionados con el aprovechamiento forestal",
    "782417": "21 Minería",
    "782418": "211 Extracción de petróleo y gas",
    "782419": "2111 Extracción de petróleo y gas",
    "782420": "212 Minería de minerales metálicos y no metálicos, excepto petróleo y gas",
    "782421": "2121 Minería de carbón mineral",
    "782422": "2122 Minería de minerales metálicos",
    "782423": "2123 Minería de minerales no metálicos",
    "782424": "213 Servicios relacionados con la minería",
    "782425": "2131 Servicios relacionados con la minería",
    "782426": "22 Generación, transmisión, distribución y comercialización de energía eléctrica, suministro de agua y de gas natural por ductos al consumidor final",
    "782427": "221 Generación, transmisión, distribución y comercialización de energía eléctrica, suministro de agua y de gas natural por ductos al consumidor final",
    "782428": "2211 Generación, transmisión, distribución y comercialización de energía eléctrica",
    "782429": "2212 Suministro de gas natural por ductos al consumidor final",
    "782430": "2213 Captación, tratamiento y suministro de agua",
    "782431": "23 Construcción",
    "782432": "236 Edificación",
    "782433": "2361 Edificación residencial",
    "782434": "2362 Edificación no residencial",
    "782435": "237 Construcción de obras de ingeniería civil",
    "782436": "2371 Construcción de obras para el suministro de agua, petróleo, gas, energía eléctrica y telecomunicaciones",
    "782437": "2372 División de terrenos y construcción de obras de urbanización",
    "782438": "2373 Construcción de vías de comunicación",
    "782439": "2379 Otras construcciones de ingeniería civil",
    "782440": "238 Trabajos especializados para la construcción",
    "782441": "2381 Cimentaciones, montaje de estructuras prefabricadas y trabajos en exteriores",
    "782442": "2382 Instalaciones y equipamiento en construcciones",
    "782443": "2383 Trabajos de acabados en edificaciones",
    "782444": "2389 Otros trabajos especializados para la construcción",
    "782445": "31-33 Industrias manufactureras",
    "782446": "311 Industria alimentaria",
    "782447": "3111 Elaboración de alimentos para animales",
    "782448": "3112 Molienda de granos y de semillas y obtención de aceites y grasas",
    "782449": "3113 Elaboración de azúcares, chocolates, dulces y similares",
    "782450": "3114 Conservación de frutas, verduras, guisos y otros alimentos preparados",
    "782451": "3115 Elaboración de productos lácteos",
    "782452": "3116 Matanza, empacado y procesamiento de carne de ganado, aves y otros animales comestibles",
    "782453": "3117 Preparación y envasado de pescados y mariscos",
    "782454": "3118 Elaboración de productos de panadería y tortillas",
    "782455": "3119 Otras industrias alimentarias",
    "782456": "312 Industria de las bebidas y del tabaco",
    "782457": "3121 Industria de las bebidas",
    "782458": "3122 Industria del tabaco",
    "782459": "313 Fabricación de insumos textiles y acabado de textiles",
    "782460": "3131 Preparación e hilado de fibras textiles, y fabricación de hilos",
    "782461": "3132 Fabricación de telas",
    "782462": "3133 Acabado de productos textiles y fabricación de telas recubiertas",
    "782463": "314 Fabricación de productos textiles, excepto prendas de vestir",
    "782464": "3141 Confección de alfombras, blancos y similares",
    "782465": "3149 Fabricación de otros productos textiles, excepto prendas de vestir",
    "782466": "315 Fabricación de prendas de vestir",
    "782467": "3151 Fabricación de prendas de vestir de tejido de punto",
    "782468": "3152 Confección de prendas de vestir",
    "782469": "3159 Confección de accesorios de vestir y otras prendas de vestir no clasificados en otra parte",
    "782470": "316 Curtido y acabado de cuero y piel, y fabricación de productos de cuero, piel y materiales sucedáneos",
    "782471": "3161 Curtido y acabado de cuero y piel",
    "782472": "3162 Fabricación de calzado",
    "782473": "3169 Fabricación de otros productos de cuero, piel y materiales sucedáneos",
    "782474": "321 Industria de la madera",
    "782475": "3211 Aserrado y conservación de la madera",
    "782476": "3212 Fabricación de laminados y aglutinados de madera",
    "782477": "3219 Fabricación de otros productos de madera",
    "782478": "322 Industria del papel",
    "782479": "3221 Fabricación de pulpa, papel y cartón",
    "782480": "3222 Fabricación de productos de cartón y papel",
    "782481": "323 Impresión e industrias conexas",
    "782482": "3231 Impresión e industrias conexas",
    "782483": "324 Fabricación de productos derivados del petróleo y del carbón",
    "782484": "3241 Fabricación de productos derivados del petróleo y del carbón",
    "782485": "325 Industria química",
    "782486": "3251 Fabricación de productos químicos básicos",
    "782487": "3252 Fabricación de resinas y hules sintéticos, y fibras químicas",
    "782488": "3253 Fabricación de fertilizantes, pesticidas y otros agroquímicos",
    "782489": "3254 Fabricación de productos farmacéuticos",
    "782490": "3255 Fabricación de pinturas, recubrimientos y adhesivos",
    "782491": "3256 Fabricación de jabones, limpiadores y preparaciones de tocador",
    "782492": "3259 Fabricación de otros productos químicos",
    "782493": "326 Industria del plástico y del hule",
    "782494": "3261 Fabricación de productos de plástico",
    "782495": "3262 Fabricación de productos de hule",
    "782496": "327 Fabricación de productos a base de minerales no metálicos",
    "782497": "3271 Fabricación de productos a base de arcillas y minerales refractarios",
    "782498": "3272 Fabricación de vidrio y productos de vidrio",
    "782499": "3273 Fabricación de cemento y productos de concreto",
    "782500": "3274 Fabricación de cal, yeso y productos de yeso",
    "782501": "3279 Fabricación de otros productos a base de minerales no metálicos",
    "782502": "331 Industrias metálicas básicas",
    "782503": "3311 Industria básica del hierro y del acero",
    "782504": "3312 Fabricación de productos de hierro y acero",
    "782505": "3313 Industria básica del aluminio",
    "782506": "3314 Industrias de metales no ferrosos, excepto aluminio",
    "782507": "3315 Moldeo por fundición de piezas metálicas",
    "782508": "332 Fabricación de productos metálicos",
    "782509": "3321 Fabricación de productos metálicos forjados y troquelados",
    "782510": "3322 Fabricación de herramientas de mano sin motor y utensilios de cocina metálicos",
    "782511": "3323 Fabricación de estructuras metálicas y productos de herrería",
    "782512": "3324 Fabricación de calderas, tanques y envases metálicos",
    "782513": "3325 Fabricación de herrajes y cerraduras",
    "782514": "3326 Fabricación de alambre, productos de alambre y resortes",
    "782515": "3327 Maquinado de piezas y fabricación de tornillos",
    "782516": "3328 Recubrimientos y terminados metálicos",
    "782517": "3329 Fabricación de otros productos metálicos",
    "782518": "333 Fabricación de maquinaria y equipo",
    "782519": "3331 Fabricación de maquinaria y equipo agropecuario, para la construcción y para la industria extractiva",
    "782520": "3332 Fabricación de maquinaria y equipo para las industrias manufactureras, excepto la metalmecánica",
    "782521": "3333 Fabricación de maquinaria y equipo para el comercio y los servicios",
    "782522": "3334 Fabricación de equipo de aire acondicionado, calefacción, y de refrigeración industrial y comercial",
    "782523": "3335 Fabricación de maquinaria y equipo para la industria metalmecánica",
    "782524": "3336 Fabricación de motores de combustión interna, turbinas y transmisiones",
    "782525": "3339 Fabricación de otra maquinaria y equipo para la industria en general",
    "782526": "334 Fabricación de equipo de computación, comunicación, medición y de otros equipos, componentes y accesorios electrónicos",
    "782527": "3341 Fabricación de computadoras y equipo periférico",
    "782528": "3342 Fabricación de equipo de comunicación",
    "782529": "3343 Fabricación de equipo de audio y de video",
    "782530": "3344 Fabricación de componentes electrónicos",
    "782531": "3345 Fabricación de instrumentos de medición, control, navegación, y equipo médico electrónico",
    "782532": "3346 Fabricación y reproducción de medios magnéticos y ópticos",
    "782533": "335 Fabricación de accesorios, aparatos eléctricos y equipo de generación de energía eléctrica",
    "782534": "3351 Fabricación de accesorios de iluminación",
    "782535": "3352 Fabricación de aparatos eléctricos de uso doméstico",
    "782536": "3353 Fabricación de equipo de generación y distribución de energía eléctrica",
    "782537": "3359 Fabricación de otros equipos y accesorios eléctricos",
    "782538": "336 Fabricación de equipo de transporte",
    "782539": "3361 Fabricación de automóviles y camiones",
    "782540": "3362 Fabricación de carrocerías y remolques",
    "782541": "3363 Fabricación de partes para vehículos automotores",
    "782542": "3364 Fabricación de equipo aeroespacial",
    "782543": "3365 Fabricación de equipo ferroviario",
    "782544": "3366 Fabricación de embarcaciones",
    "782545": "3369 Fabricación de otro equipo de transporte",
    "782546": "337 Fabricación de muebles, colchones y persianas",
    "782547": "3371 Fabricación de muebles, excepto de oficina y estantería",
    "782548": "3372 Fabricación de muebles de oficina y estantería",
    "782549": "3379 Fabricación de colchones, persianas y cortineros",
    "782550": "339 Otras industrias manufactureras",
    "782551": "3391 Fabricación de equipo no electrónico y material desechable de uso médico, dental y para laboratorio, y artículos oftálmicos",
    "782552": "3399 Otras industrias manufactureras",
    "782553": "43 Comercio al por mayor",
    "782554": "430 Comercio al por mayor",
    "782555": "4300 Comercio al por mayor",
    "782556": "46 Comercio al por menor",
    "782557": "460 Comercio al por menor",
    "782558": "4600 Comercio al por menor",
    "782559": "48-49 Transportes, correos y almacenamiento",
    "782560": "481 Transporte aéreo",
    "782561": "4811 Transporte aéreo regular",
    "782562": "4812 Transporte aéreo no regular",
    "782563": "482 Transporte por ferrocarril",
    "782564": "4821 Transporte por ferrocarril",
    "782565": "483 Transporte por agua",
    "782566": "4831 Transporte marítimo",
    "782567": "4832 Transporte por aguas interiores",
    "782568": "484 Autotransporte de carga",
    "782569": "4841 Autotransporte de carga general",
    "782570": "4842 Autotransporte de carga especializado",
    "782571": "485 Transporte terrestre de pasajeros, excepto por ferrocarril",
    "782572": "4851 Transporte colectivo urbano y suburbano de pasajeros de ruta fija",
    "782573": "4852 Transporte colectivo foráneo de pasajeros de ruta fija",
    "782574": "4853 Servicio de taxis y limusinas",
    "782575": "4854 Transporte escolar y de personal",
    "782576": "4855 Alquiler de autobuses con chofer",
    "782577": "4859 Otro transporte terrestre de pasajeros",
    "782578": "486 Transporte por ductos",
    "782579": "4861 Transporte de petróleo crudo por ductos",
    "782580": "4862 Transporte de gas natural por ductos",
    "782581": "4869 Transporte por ductos de otros productos",
    "782582": "487 Transporte turístico",
    "782583": "4871 Transporte turístico por tierra",
    "782584": "4872 Transporte turístico por agua",
    "782585": "4879 Otro transporte turístico",
    "782586": "488 Servicios relacionados con el transporte",
    "782587": "4881 Servicios relacionados con el transporte aéreo",
    "782588": "4882 Servicios relacionados con el transporte por ferrocarril",
    "782589": "4883 Servicios relacionados con el transporte por agua",
    "782590": "4884 Servicios relacionados con el transporte por carretera",
    "782591": "4885 Servicios de intermediación para el transporte de carga",
    "782592": "4889 Otros servicios relacionados con el transporte",
    "782593": "491 Servicios postales",
    "782594": "4911 Servicios postales",
    "782595": "492 Servicios de mensajería y paquetería",
    "782596": "4921 Servicios de mensajería y paquetería foránea",
    "782597": "4922 Servicios de mensajería y paquetería local",
    "782598": "493 Servicios de almacenamiento",
    "782599": "4931 Servicios de almacenamiento",
    "782600": "51 Información en medios masivos",
    "782601": "511 Edición de periódicos, revistas, libros, software y otros materiales, y edición de estas publicaciones integrada con la impresión",
    "782602": "5111 Edición de periódicos, revistas, libros y similares, y edición de estas publicaciones integrada con la impresión",
    "782603": "5112 Edición de software y edición de software integrada con la reproducción",
    "782604": "512 Industria fílmica y del video, e industria del sonido",
    "782605": "5121 Industria fílmica y del video",
    "782606": "5122 Industria del sonido",
    "782607": "515 Radio y televisión",
    "782608": "5151 Transmisión de programas de radio y televisión",
    "782609": "5152 Producción de programación de canales para sistemas de televisión por cable o satelitales",
    "782610": "517 Telecomunicaciones",
    "782611": "5173 Operadores de servicios de telecomunicaciones alámbricas e inalámbricas",
    "782612": "5174 Operadores de servicios de telecomunicaciones vía satélite",
    "782613": "5179 Otros servicios de telecomunicaciones",
    "782614": "518 Procesamiento electrónico de información, hospedaje y otros servicios relacionados",
    "782615": "5182 Procesamiento electrónico de información, hospedaje y otros servicios relacionados",
    "782616": "519 Otros servicios de información",
    "782617": "5191 Otros servicios de información",
    "782618": "52 Servicios financieros y de seguros",
    "782619": "521 Banca central",
    "782620": "5211 Banca central",
    "782621": "522 Instituciones de intermediación crediticia y financiera no bursátil",
    "782622": "5221 Banca múltiple",
    "782623": "5222 Instituciones financieras de fomento económico",
    "782624": "5223 Uniones de crédito e instituciones de ahorro",
    "782625": "5224 Otras instituciones de intermediación crediticia y financiera no bursátil",
    "782626": "5225 Servicios relacionados con la intermediación crediticia no bursátil",
    "782627": "523 Actividades bursátiles, cambiarias y de inversión financiera",
    "782628": "5231 Casas de bolsa, casas de cambio y centros cambiarios",
    "782629": "5232 Bolsa de valores",
    "782630": "5239 Asesoría en inversiones y otros servicios relacionados con la intermediación bursátil",
    "782631": "524 Compañías de seguros, fianzas, y administración de fondos para el retiro",
    "782632": "5241 Instituciones de seguros y fianzas",
    "782633": "5242 Servicios relacionados con los seguros y las fianzas, y administración de fondos para el retiro",
    "782634": "525 Sociedades de inversión especializadas en fondos para el retiro y fondos de inversión",
    "782635": "5251 Sociedades de inversión especializadas en fondos para el retiro",
    "782636": "5252 Fondos de inversión",
    "782637": "53 Servicios inmobiliarios y de alquiler de bienes muebles e intangibles",
    "782638": "531 Servicios inmobiliarios",
    "782639": "5311 Alquiler sin intermediación de bienes raíces",
    "782640": "5312 Inmobiliarias y corredores de bienes raíces",
    "782641": "5313 Servicios relacionados con los servicios inmobiliarios",
    "782642": "532 Servicios de alquiler de bienes muebles",
    "782643": "5321 Alquiler de automóviles, camiones y otros transportes terrestres",
    "782644": "5322 Alquiler de artículos para el hogar y personales",
    "782645": "5323 Centros generales de alquiler",
    "782646": "5324 Alquiler de maquinaria y equipo agropecuario, pesquero, industrial, comercial y de servicios",
    "782647": "533 Servicios de alquiler de marcas registradas, patentes y franquicias",
    "782648": "5331 Servicios de alquiler de marcas registradas, patentes y franquicias",
    "782649": "54 Servicios profesionales, científicos y técnicos",
    "782650": "541 Servicios profesionales, científicos y técnicos",
    "782651": "5411 Servicios legales",
    "782652": "5412 Servicios de contabilidad, auditoría y servicios relacionados",
    "782653": "5413 Servicios de arquitectura, ingeniería y actividades relacionadas",
    "782654": "5414 Diseño Especializado",
    "782655": "5415 Servicios de diseño de sistemas de cómputo y servicios relacionados",
    "782656": "5416 Servicios de consultoría administrativa, científica y técnica",
    "782657": "5417 Servicios de investigación científica y desarrollo",
    "782658": "5418 Servicios de publicidad y actividades relacionadas",
    "782659": "5419 Otros servicios profesionales, científicos y técnicos",
    "782660": "55 Corporativos",
    "782661": "551 Corporativos",
    "782662": "5511 Corporativos",
    "782663": "56 Servicios de apoyo a los negocios y manejo de residuos, y servicios de remediación",
    "782664": "561 Servicios de apoyo a los negocios",
    "782665": "5611 Servicios de administración de negocios",
    "782666": "5612 Servicios combinados de apoyo en instalaciones",
    "782667": "5613 Servicios de empleo",
    "782668": "5614 Servicio de apoyo secretarial, fotocopiado, cobranza, investigación crediticia y similares",
    "782669": "5615 Agencias de viajes y servicios de reservaciones",
    "782670": "5616 Servicios de investigación, protección y seguridad",
    "782671": "5617 Servicios de limpieza",
    "782672": "5619 Otros servicios de apoyo a los negocios",
    "782673": "562 Manejo de residuos y desechos, y servicios de remediación",
    "782674": "5621 Recolección de residuos",
    "782675": "5622 Tratamiento y disposición final de residuos",
    "782676": "5629 Servicios de remediación, recuperación, y otros servicios de manejo de residuos",
    "782677": "61 Servicios educativos",
    "782678": "611 Servicios educativos",
    "782679": "6111 Escuelas de educación básica, media y para necesidades especiales",
    "782680": "6112 Escuelas de educación técnica superior",
    "782681": "6113 Escuelas de educación superior",
    "782682": "6114 Escuelas comerciales, de computación y de capacitación para ejecutivos",
    "782683": "6115 Escuelas de oficios",
    "782684": "6116 Otros servicios educativos",
    "782685": "6117 Servicios de apoyo a la educación",
    "782686": "62 Servicios de salud y de asistencia social",
    "782687": "621 Servicios médicos de consulta externa y servicios relacionados",
    "782688": "6211 Consultorios médicos",
    "782689": "6212 Consultorios dentales",
    "782690": "6213 Otros consultorios para el cuidado de la salud",
    "782691": "6214 Centros para la atención de pacientes que no requieren hospitalización",
    "782692": "6215 Laboratorios médicos y de diagnóstico",
    "782693": "6216 Servicios de enfermería a domicilio",
    "782694": "6219 Servicios de ambulancias, de bancos de órganos y otros servicios auxiliares al tratamiento médico",
    "782695": "622 Hospitales",
    "782696": "6221 Hospitales generales",
    "782697": "6222 Hospitales psiquiátricos y para el tratamiento por adicción",
    "782698": "6223 Hospitales de otras especialidades médicas",
    "782699": "623 Residencias de asistencia social y para el cuidado de la salud",
    "782700": "6231 Residencias con cuidados de enfermeras para enfermos convalecientes, en rehabilitación, incurables y terminales",
    "782701": "6232 Residencias para el cuidado de personas con problemas de retardo mental, trastorno mental y adicciones",
    "782702": "6233 Asilos y otras residencias para el cuidado de ancianos",
    "782703": "6239 Orfanatos y otras residencias de asistencia social",
    "782704": "624 Otros servicios de asistencia social",
    "782705": "6241 Servicios de orientación y trabajo social",
    "782706": "6242 Servicios comunitarios de alimentación, refugio y emergencia",
    "782707": "6243 Servicios de capacitación para el trabajo para personas desempleadas, subempleadas o discapacitadas",
    "782708": "6244 Guarderías",
    "782709": "71 Servicios de esparcimiento culturales y deportivos, y otros servicios recreativos",
    "782710": "711 Servicios artísticos, culturales y deportivos, y otros servicios relacionados",
    "782711": "7111 Compañías y grupos de espectáculos artísticos y culturales",
    "782712": "7112 Deportistas y equipos deportivos profesionales",
    "782713": "7113 Promotores de espectáculos artísticos, culturales, deportivos y similares",
    "782714": "7114 Agentes y representantes de artistas, deportistas y similares",
    "782715": "7115 Artistas, escritores y técnicos independientes",
    "782716": "712 Museos, sitios históricos, zoológicos y similares",
    "782717": "7121 Museos, sitios históricos, zoológicos y similares",
    "782718": "713 Servicios de entretenimiento en instalaciones recreativas y otros servicios recreativos",
    "782719": "7131 Parques con instalaciones recreativas y casas de juegos electrónicos",
    "782720": "7132 Casinos, loterías y otros juegos de azar",
    "782721": "7139 Otros servicios recreativos",
    "782722": "72 Servicios de alojamiento temporal y de preparación de alimentos y bebidas",
    "782723": "721 Servicios de alojamiento temporal",
    "782724": "7211 Hoteles, moteles y similares",
    "782725": "7212 Campamentos y albergues recreativos",
    "782726": "7213 Pensiones y casas de huéspedes, y departamentos y casas amueblados con servicios de hotelería",
    "782727": "722 Servicios de preparación de alimentos y bebidas",
    "782728": "7223 Servicios de preparación de alimentos por encargo",
    "782729": "7224 Centros nocturnos, bares, cantinas y similares",
    "782730": "7225 Servicios de preparación de alimentos y bebidas alcohólicas y no alcohólicas",
    "782731": "81 Otros servicios excepto actividades gubernamentales",
    "782732": "811 Servicios de reparación y mantenimiento",
    "782733": "8111 Reparación y mantenimiento de automóviles y camiones",
    "782734": "8112 Reparación y mantenimiento de equipo electrónico y de equipo de precisión",
    "782735": "8113 Reparación y mantenimiento de maquinaria y equipo agropecuario, industrial, comercial y de servicios",
    "782736": "8114 Reparación y mantenimiento de artículos para el hogar y personales",
    "782737": "812 Servicios personales",
    "782738": "8121 Salones y clínicas de belleza, baños públicos y bolerías",
    "782739": "8122 Lavanderías y tintorerías",
    "782740": "8123 Servicios funerarios y administración de cementerios",
    "782741": "8124 Estacionamientos y pensiones para vehículos automotores",
    "782742": "8129 Servicios de revelado e impresión de fotografías y otros servicios personales",
    "782743": "813 Asociaciones y organizaciones",
    "782744": "8131 Asociaciones y organizaciones comerciales, laborales, profesionales y recreativas",
    "782745": "8132 Asociaciones y organizaciones religiosas, políticas y civiles",
    "782746": "814 Hogares con empleados domésticos",
    "782747": "8141 Hogares con empleados domésticos",
    "782748": "93 Actividades legislativas, gubernamentales, de impartición de justicia y de organismos internacionales y extraterritoriales",
    "782749": "931 Actividades legislativas, gubernamentales y de impartición de justicia",
    "782750": "9311 Órganos legislativos",
    "782751": "9312 Administración pública en general",
    "782752": "9313 Regulación y fomento del desarrollo económico",
    "782753": "9314 Impartición de justicia y mantenimiento de la seguridad y el order público",
    "782754": "9315 Regulación y fomento de actividades para mejorar y preservar el medio ambiente",
    "782755": "9316 Actividades administrativas de instituciones de bienestar social",
    "782756": "9317 Relaciones exteriores",
    "782757": "9318 Actividades de seguridad nacional",
    "782758": "932 Organismos internacionales y extraterritoriales",
    "782759": "9321 Organismos internacionales y extraterritoriales"
}

# ==========================================
# LÓGICA DE EXTRACCIÓN (PIB CBS ANUAL)
# ==========================================
def hacer_peticion(tarea):
    ind_clave, ind_nombre_raw, clave_estado = tarea
    token_actual = obtener_token()
    url = f"https://www.inegi.org.mx/app/api/indicadores/desarrolladores/jsonxml/INDICATOR/{ind_clave}/es/{clave_estado}/false/BIE-BISE/2.0/{token_actual}?type=json"
    
    ind_nombre = ind_nombre_raw.strip()
    codigo = ""
    
    # Expresión regular que detecta códigos con guion (ej. 31-33) o números puros (ej. 11, 1111)
    match = re.match(r'^(\d+-\d+|\d+)\s+(.*)', ind_nombre)
    
    if match:
        codigo = match.group(1)
        ind_nombre = match.group(2)
        # Si tiene guion (como 31-33 o 48-49) le asigna identación 2, en caso contrario la longitud del código
        identacion = 2 if '-' in codigo else len(codigo)
    else:
        # Para el "Producto Interno Bruto" (Total)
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
                                # Como es anual, esto guardará el año directamente como un número entero (ej. 2018)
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

def procesar_pib_cbs_nacional():
    print("⏳ [PIB CBS] Iniciando extracción del PIB (Cuentas de Bienes y Servicios) Anual Nacional...")
    
    resultados = []
    # Limitado explícitamente a "00" (Nacional)
    tareas = [(ind_clave, ind_nombre, "00") for ind_clave, ind_nombre in indicadores.items()]
    tareas_pendientes = tareas.copy()
    errores_totales = 0

    with concurrent.futures.ThreadPoolExecutor(max_workers=len(TOKENS_INEGI) * 2) as executor:
        barra_progreso = tqdm(
            total=len(tareas_pendientes), 
            desc="📊 PIB CBS Anual ", 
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
        ruta_directorio = os.path.join("data", "intermediatep")
        os.makedirs(ruta_directorio, exist_ok=True)
        ruta_salida = os.path.join(ruta_directorio, "pib_cbs.xlsx")
        
        df.to_excel(ruta_salida, index=False)
        print(f"✅ [PIB CBS] Completado ({len(df)} registros guardados en {ruta_salida}).")
    else:
        print("⚠️ [PIB CBS] No se obtuvieron datos.")

if __name__ == "__main__":
    procesar_pib_cbs_nacional()