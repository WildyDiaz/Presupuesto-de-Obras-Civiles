"""Base de precios de insumos, equipos y mano de obra (RD$, diciembre 2026).

Precios de materiales y equipos SIN ITBIS: el ITBIS (18 %) se transparenta
en cada análisis. Son precios de referencia de mercado (Santo Domingo) que
deben validarse con ConstruCosto del mes y con las cotizaciones de soporte.
"""

ITBIS = 0.18
CARGAS_SOCIALES = 0.20      # TSS, INFOTEP, vacaciones, regalía, preaviso
HERRAMIENTAS = 0.03         # % de la mano de obra

# código: (descripción, unidad, precio sin ITBIS)
MATERIALES = {
    # Cemento, agregados y hormigón
    "CEM": ("Cemento gris Portland tipo I (funda 42.5 kg)", "fda", 466.10),
    "ARE": ("Arena lavada de río", "m³", 1398.31),
    "ARF": ("Arena fina (pañete)", "m³", 1694.92),
    "GRA": ("Grava triturada 3/4\"", "m³", 1398.31),
    "CAL": ("Caliche (puesto en obra)", "m³", 381.36),
    "MIN": ("Material clasificado de mina", "m³", 805.08),
    "GRZ": ("Granzote", "m³", 1950.00),
    "ARR": ("Arena roja para terreno de juego", "m³", 1600.00),
    "TNE": ("Tierra negra", "m³", 1101.69),
    "GRM": ("Grama bermuda sembrada (suministro y siembra)", "m²", 322.03),
    "AGU": ("Agua", "gl", 1.27),
    "H140": ("Hormigón industrial f'c=140 kg/cm²", "m³", 7280.00),
    "H180": ("Hormigón industrial f'c=180 kg/cm²", "m³", 7571.61),
    "H210": ("Hormigón industrial f'c=210 kg/cm²", "m³", 7843.64),
    "H240": ("Hormigón industrial f'c=240 kg/cm²", "m³", 8115.68),
    "GROUT": ("Grout cementicio sin retracción (Sikagrout 212, saco 30 kg)", "saco", 1351.69),
    # Acero y encofrado
    "ACE": ("Acero corrugado grado 60 (varilla)", "lb", 30.10),
    "ALA": ("Alambre dulce #18", "lb", 67.80),
    "MAL": ("Malla electrosoldada D2.3 x D2.3 10x10", "m²", 192.05),
    "MAD": ("Madera de pino bruta", "p²", 161.02),
    "PLY": ("Plywood 3/4\" (4'x8')", "hoja", 2033.90),
    "CLA": ("Clavos corrientes", "lb", 67.80),
    # Mampostería y terminaciones
    "B4": ("Block de hormigón de 4\"", "ud", 40.68),
    "B6": ("Block de hormigón de 6\"", "ud", 44.07),
    "B8": ("Block de hormigón de 8\"", "ud", 52.54),
    "CERP": ("Cerámica de pared 30x60 blanca brillo", "m²", 690.00),
    "CERS": ("Cerámica de piso antideslizante", "m²", 620.00),
    "GRAN": ("Losa de granito gris 30x30", "m²", 635.59),
    "MESG": ("Meseta de granito natural (incluye corte y pulido)", "m²", 6200.00),
    "PEG": ("Pegamento para cerámica (saco 50 lb)", "saco", 385.59),
    "LEC": ("Lechada / boquilla", "lb", 45.00),
    "IMP": ("Impermeabilizante integral Sika-1 (cubeta 5 gl)", "cub", 3950.00),
    # Pinturas
    "PACR": ("Pintura acrílica (Tropical/Popular)", "gl", 1281.36),
    "PBAS": ("Pintura base / sellador", "gl", 760.00),
    "PDEP": ("Pintura acrílica deportiva para canchas", "gl", 2650.00),
    "PTRA": ("Pintura de tráfico para demarcación", "gl", 1588.98),
    "PANT": ("Pintura anticorrosiva", "gl", 855.93),
    "PESM": ("Pintura esmalte industrial", "gl", 1516.95),
    "THN": ("Thinner / diluyente", "gl", 611.02),
    "MAS": ("Masilla y lija", "gl", 650.00),
    # Acero estructural y cubierta
    "AEST": ("Acero estructural ASTM A36 (perfiles W, C, L)", "lb", 43.00),
    "AGAL": ("Perfil galvanizado (correas)", "lb", 48.00),
    "VARR": ("Barra roscada / tirante A36", "lb", 48.00),
    "ELE": ("Electrodo E-7018 / E-6011", "lb", 131.36),
    "PERN": ("Pernos, tuercas y arandelas grado 5", "lb", 165.00),
    "ALUZ": ("Aluzinc acanalado cal. 26 prepintado azul", "m²", 688.00),
    "TORA": ("Tornillo autorroscante con arandela de neopreno", "ud", 6.50),
    "TRAS": ("Plancha traslúcida poliacril acanalada 12'", "ud", 2450.00),
    "MONT": ("Montén galvanizado tipo C 6\"x2\" cal. 12", "pl", 318.00),
    "CANA": ("Canaleta aluzinc cal. 26 prepintada 24\"", "pl", 265.00),
    "TB15": ("Tubo acero SCH-40 Ø1-1/2\"", "m", 560.00),
    "TB2": ("Tubo acero SCH-40 Ø2\"", "m", 760.00),
    "TB25": ("Tubo acero SCH-40 Ø2-1/2\"", "m", 1180.00),
    "TB3": ("Tubo acero SCH-40 Ø3\"", "m", 1520.00),
    "TB10": ("Tubo acero STW Ø10\"", "m", 7350.00),
    "PL34": ("Plancha de acero 3/4\"", "lb", 45.00),
    "PL38": ("Plancha de acero 3/8\"", "lb", 45.00),
    "PL14": ("Plancha de acero 1/4\"", "lb", 45.00),
    "VAR12": ("Varilla lisa Ø1/2\" (tillas)", "lb", 32.00),
    "PERN34": ("Perno de anclaje Ø3/4\" x 0.75 m roscado", "ud", 485.00),
    "TUE34": ("Tuerca Ø3/4\" + arandela plana y de presión", "ud", 68.00),
    # Sanitarios
    "INO": ("Inodoro de tanque blanco con accesorios", "ud", 6616.95),
    "LAV": ("Lavamanos empotrable con mezcladora y accesorios", "ud", 4790.00),
    "LAVS": ("Lavamanos sencillo con mezcladora y accesorios", "ud", 3690.00),
    "ORI": ("Orinal de pared con fluxómetro/llave", "ud", 4600.00),
    "DUC": ("Ducha (mezcladora, brazo y regadera)", "ud", 3950.00),
    "DPI": ("Desagüe de piso 2\" con rejilla", "ud", 455.00),
    "ESP": ("Espejo biselado 0.60x0.90 m", "ud", 2600.00),
    "DJAB": ("Dispensador de jabón líquido", "ud", 1450.00),
    "DPAP": ("Dispensador de papel higiénico jumbo", "ud", 1650.00),
    "DTOA": ("Dispensador de papel toalla", "ud", 1950.00),
    "PAPE": ("Papelera de acero inoxidable", "ud", 2200.00),
    "VAL34": ("Válvula de paso Ø3/4\" bronce", "ud", 1043.22),
    "VAL112": ("Válvula de paso Ø1-1/2\" bronce", "ud", 1950.00),
    "P12": ("Tubo PVC SCH-40 Ø1/2\" (19')", "pl", 7.72),
    "P34": ("Tubo PVC SCH-40 Ø3/4\" (19')", "pl", 21.00),
    "P1": ("Tubo PVC SCH-40 Ø1\" (19')", "pl", 31.00),
    "P112": ("Tubo PVC SCH-40 Ø1-1/2\" (19')", "pl", 52.00),
    "D2": ("Tubo PVC SDR-41 Ø2\" (19')", "pl", 19.00),
    "D3": ("Tubo PVC SDR-41 Ø3\" (19')", "pl", 31.00),
    "D4": ("Tubo PVC SDR-41 Ø4\" (19')", "pl", 42.00),
    "D6": ("Tubo PVC SDR-26 Ø6\" (19')", "pl", 128.00),
    "ACCP": ("Accesorios y piezas PVC (codos, tee, cemento solvente)", "%", 1.0),
    "ASP": ("Aspersor emergente con accesorios", "ud", 2350.00),
    "BOMB5": ("Bomba centrífuga 5 HP con control de presión", "ud", 69500.00),
    "TQ132": ("Tanque hidroneumático presurizado 132 gl (fibra)", "ud", 43500.00),
    "TAPAG": ("Tapa galvanizada 0.60x0.60 m con marco", "ud", 3300.85),
    "REJ": ("Rejilla metálica para canaleta pluvial", "pl", 210.00),
    # Eléctricos
    "LEST": ("Luminaria LED tipo estadio 300 W IP65/66", "ud", 14800.00),
    "LCOB": ("Luminaria LED tipo cobra 150 W con brazo", "ud", 11200.00),
    "LP18": ("Panel LED 18 W", "ud", 980.00),
    "LP24": ("Panel LED circular 24 W", "ud", 1180.00),
    "LEST2": ("Luminaria estanca 2xT8 LED 2x18 W", "ud", 2650.00),
    "LV232": ("Luminaria 2x32 W hermética (vapor y polvo)", "ud", 2850.00),
    "EMT12": ("Tubo EMT 1/2\" x 10'", "ud", 85.87),
    "EMT34": ("Tubo EMT 3/4\" x 10'", "ud", 204.97),
    "EMT1": ("Tubo EMT 1\" x 10'", "ud", 185.19),
    "PVC12E": ("Tubo PVC eléctrico 1/2\" x 10'", "ud", 95.00),
    "PVC34E": ("Tubo PVC eléctrico 3/4\" x 10'", "ud", 135.00),
    "PVC2E": ("Tubo PVC eléctrico 2\" x 19'", "ud", 690.00),
    "IMC2": ("Tubo IMC 2\" x 10'", "ud", 3150.00),
    "TH14": ("Alambre THHN #14", "pie", 8.47),
    "TH12": ("Alambre THHN #12", "pie", 13.14),
    "TH10": ("Alambre THHN #10", "pie", 20.93),
    "TH8": ("Alambre THHN #8", "pie", 33.05),
    "TH6": ("Alambre THHN #6", "pie", 49.15),
    "THW4": ("Alambre THW #4", "pie", 74.58),
    "G123": ("Cable de goma 12/3", "pie", 72.00),
    "AAAC2": ("Cable AAAC #2", "pie", 58.00),
    "URD2": ("Cable URD #2 concéntrico con chaqueta", "pie", 175.00),
    "CAJO": ("Caja octagonal KO 1/2\"", "ud", 109.32),
    "CAJ24": ("Caja 2x4 KO 1/2\"", "ud", 38.00),
    "TCD": ("Tomacorriente doble 120 V polarizado", "ud", 165.00),
    "TCG": ("Tomacorriente GFCI 120 V", "ud", 1150.00),
    "TC240": ("Tomacorriente 240 V con placa", "ud", 520.00),
    "INT": ("Interruptor sencillo con placa", "ud", 145.00),
    "ROS": ("Roseta de porcelana", "ud", 55.00),
    "BOMBI": ("Bombillo LED/bajo consumo 25 W", "ud", 185.00),
    "MISCE": ("Conectores, abrazaderas, tape y misceláneos eléctricos", "ud", 1.0),
    "PB816": ("Panel de breakers 8-16 circuitos 125 A", "ud", 6850.00),
    "PB48": ("Panel de breakers 4-8 circuitos", "ud", 3650.00),
    "PB1224": ("Panel de breakers 12-24 circuitos", "ud", 9800.00),
    "PB1632": ("Panel de breakers 16-32 espacios con breakers", "ud", 16500.00),
    "BR1": ("Breaker 1 polo 20 A", "ud", 296.61),
    "BR2": ("Breaker 2 polos 20-40 A", "ud", 694.92),
    "VTIE": ("Varilla de tierra 5/8\" x 8' con conector", "ud", 1150.00),
    "CONT": ("Contactor magnético con push button y caja", "ud", 7800.00),
    "BMED": ("Base de medidor 100 A / 5 clips", "ud", 3650.00),
    "TRAF": ("Transformador pad mounted 15 kVA 7.2 kV 120/240 V", "ud", 192000.00),
    "POST": ("Poste de hormigón HAV-500-10", "ud", 36500.00),
    "ESTR": ("Estructura de media tensión con herrajes (PR/MT/SS)", "ud", 16500.00),
    "CONO": ("Cono de alivio exterior #2", "ud", 6400.00),
    "ELBO": ("Elbow conector tipo pistola", "ud", 8900.00),
    "REGH": ("Registro de hormigón con tapa", "ud", 9500.00),
    "REGM": ("Registro metálico", "ud", 1450.00),
    "CHAIN": ("Cadena de eslabones 3/8\"", "pie", 68.00),
    # Suministros especiales y deportivos
    "SINT": ("Piso deportivo sintético modular (polipropileno) con instalación", "m²", 2350.00),
    "TABV": ("Tablero de baloncesto vidrio templado con aro y red", "ud", 98000.00),
    "TABF": ("Tablero de baloncesto fibra de vidrio 1.05x1.80 con estructura H", "ud", 68000.00),
    "TABH": ("Estructura de baloncesto hidráulica de competición", "ud", 445000.00),
    "MALV": ("Malla de voleibol de competición", "ud", 6500.00),
    "PARV": ("Parales para voleibol con cajuela", "ud", 38000.00),
    "MALC": ("Malla ciclónica cal. 9 (rollo)", "m²", 296.00),
    "THG114": ("Tubo HG Ø1-1/4\"", "m", 420.00),
    "THG2": ("Tubo HG Ø2\"", "m", 590.00),
    "ZINC": ("Plancha de zinc cal. 34", "ud", 219.49),
    "PUEV": ("Puerta metálica tipo Everdoor 0.90x2.10 con cerradura", "ud", 11290.00),
    "PUEP": ("Puerta PVC para baño con cerradura", "ud", 9745.76),
    "VENT": ("Ventana salomónica aluminio con vidrio", "p²", 266.95),
    "CHAP": ("Lámina de acero perforada", "m²", 3900.00),
    "LETR": ("Letrero de obra en lona impresa con estructura", "ud", 18500.00),
    "ARB": ("Árbol de 6 pies con tierra y abono", "ud", 1650.00),
    "FOUL": ("Poste de foul metálico galvanizado pintado", "ud", 48000.00),
}

# código: (descripción, unidad, tarifa sin ITBIS)
EQUIPOS = {
    "RETRO": ("Retroexcavadora", "h", 2542.37),
    "CAMV": ("Camión volteo 6 m³ (viaje)", "viaje", 2542.37),
    "ROD": ("Rodillo compactador vibratorio", "h", 2542.37),
    "MOTO": ("Motoniveladora", "h", 3389.83),
    "CIST": ("Camión de agua 1,200 gl", "viaje", 2966.10),
    "PALA": ("Pala cargadora", "h", 2966.10),
    "PLAN": ("Compactador tipo plancha/brincón", "día", 2400.00),
    "LIGA": ("Ligadora de hormigón 2 fundas", "día", 3389.83),
    "VIB": ("Vibrador de hormigón", "día", 1250.00),
    "BOMBH": ("Bomba de hormigón", "m³", 650.00),
    "HELI": ("Allanadora mecánica (helicóptero)", "día", 2200.00),
    "COMP": ("Compresor con martillo demoledor", "día", 6200.00),
    "GRUA": ("Camión grúa 25 t", "h", 4237.29),
    "SOLD": ("Planta de soldar", "día", 1650.00),
    "ANDA": ("Andamio tubular (cuerpo)", "día", 120.00),
    "TOPO": ("Estación total y nivel", "día", 3200.00),
    "MSIE": ("Motosierra", "día", 1500.00),
    "CAMG": ("Camión grúa (transporte de estructura)", "viaje", 9500.00),
}

# oficio: jornal básico (8 h) según ConstruCosto nov-2026 (MA, T1, T2, T3, AY, PE)
MANO_OBRA = {
    "Maestro de obra": 3294.79,          # MA
    "Albañil": 2614.83,                  # T1
    "Ayudante": 1411.59,                 # AY
    "Varillero": 2614.83,                # T1
    "Carpintero": 2614.83,               # T1
    "Pintor": 2091.53,                   # T2
    "Plomero": 2614.83,                  # T1
    "Electricista": 2614.83,             # T1
    "Soldador estructurista": 2614.83,   # T1
    "Montador / techador": 2091.53,      # T2
    "Operador de equipo": 2614.83,       # T1
    "Topógrafo": 3294.79,                # MA
    "Cadenero": 1098.26,                 # PE
    "Jardinero": 1098.26,                # PE
    "Ceramista": 2614.83,                # T1
}


def precio_material(codigo: str) -> float:
    return MATERIALES[codigo][2]


def jornal_total(oficio: str) -> float:
    return round(MANO_OBRA[oficio] * (1 + CARGAS_SOCIALES), 2)

# Códigos de referencia ConstruCosto Santo Domingo, noviembre 2026
REF_CONSTRUCOSTO = {'CEM': 'M010101', 'ARE': 'M020101', 'ARF': 'M020103', 'GRA': 'M020201', 'CAL': 'M020301', 'MIN': 'M020305', 'TNE': 'M020307', 'AGU': 'M010401', 'H180': 'M040101', 'H210': 'M040102', 'H240': 'M040103', 'GROUT': 'M110202', 'ACE': 'M030005', 'ALA': 'M030301', 'MAL': 'M030201', 'MAD': 'M060101', 'PLY': 'M060203', 'CLA': 'M061001', 'B4': 'M050101', 'B6': 'M050103', 'B8': 'M050104', 'GRAN': 'M160301', 'PEG': 'M010203', 'PACR': 'M220102', 'PTRA': 'M220508', 'PANT': 'M220507', 'PESM': 'M220302', 'THN': 'M220601', 'ELE': 'M081104', 'AEST': 'M080101', 'ALUZ': 'M080501', 'INO': 'M250102', 'LAV': 'M250118', 'LAVS': 'M250111', 'ORI': 'M250136', 'DUC': 'M250202', 'DPI': 'M250316', 'VAL34': 'M260102', 'TAPAG': 'M260106', 'EMT12': 'M300315', 'EMT34': 'M300316', 'EMT1': 'M300317', 'TH14': 'M300111', 'TH12': 'M300110', 'TH10': 'M300109', 'TH8': 'M300108', 'TH6': 'M300107', 'THW4': 'M300106', 'CAJO': 'M300206', 'BR1': 'M300202', 'BR2': 'M300204', 'VENT': 'M200101', 'PUEP': 'M190201', 'PUEV': 'M190101', 'MALC': 'M420101', 'ZINC': 'M080502', 'GRM': 'M470101', 'P12': 'M240401', 'RETRO': 'E010103', 'MOTO': 'E010110', 'ROD': 'E010109', 'PALA': 'E010108', 'GRUA': 'E010113', 'CAMV': 'M380102', 'LIGA': 'E020101', 'CIST': 'M010402'}
