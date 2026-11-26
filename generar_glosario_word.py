#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Genera Glosario Técnico de Conceptos — PMVBike Auditoría"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT = "/home/leonidas/Documentos/auditoria_calidad/Glosario_Tecnico_Sustentacion.docx"

AZUL_DARK  = RGBColor(0x1A, 0x37, 0x6C)
AZUL_MED   = RGBColor(0x2E, 0x74, 0xB5)
AZUL_LIGHT = RGBColor(0xBD, 0xD7, 0xEE)
BLANCO     = RGBColor(0xFF, 0xFF, 0xFF)
VERDE      = RGBColor(0x37, 0x86, 0x37)
NARANJA    = RGBColor(0xFF, 0x6B, 0x00)
ROJO       = RGBColor(0xC0, 0x00, 0x00)

def shade_cell(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def header_row(table, cols, fill="1A376C"):
    row = table.rows[0]
    for i, txt in enumerate(cols):
        cell = row.cells[i]
        cell.text = ""
        shade_cell(cell, fill)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(txt)
        r.font.bold = True; r.font.size = Pt(10); r.font.color.rgb = BLANCO

def h1(doc, txt):
    p = doc.add_heading(txt, level=1)
    for run in p.runs:
        run.font.color.rgb = AZUL_DARK
    return p

def h2(doc, txt):
    p = doc.add_heading(txt, level=2)
    for run in p.runs:
        run.font.color.rgb = AZUL_MED
    return p

def h3(doc, txt):
    p = doc.add_heading(txt, level=3)
    for run in p.runs:
        run.font.color.rgb = AZUL_DARK
    return p

def para(doc, txt, bold=False, italic=False, size=11,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, color=None, indent=0, space_after=5):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    if indent: p.paragraph_format.left_indent = Cm(indent)
    r = p.add_run(txt)
    r.font.size = Pt(size); r.font.bold = bold; r.font.italic = italic
    if color: r.font.color.rgb = color
    return p

def bloque_azul(doc, txt, size=10):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(txt)
    r.font.size = Pt(size); r.font.italic = True
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'EBF3FB')
    pPr.append(shd)

def kv(doc, clave, valor, size=10.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.space_after = Pt(3)
    r1 = p.add_run(f"{clave}: ")
    r1.font.bold = True; r1.font.size = Pt(size); r1.font.color.rgb = AZUL_DARK
    r2 = p.add_run(valor)
    r2.font.size = Pt(size)

def separador(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(2)
    r = p.add_run("─" * 72)
    r.font.size = Pt(8); r.font.color.rgb = AZUL_LIGHT

# ══════════════════════════════════════════════════════════════════
doc = Document()
for sec in doc.sections:
    sec.top_margin = Cm(2.5); sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(3.0); sec.right_margin  = Cm(2.5)
doc.styles['Normal'].font.name = 'Calibri'
doc.styles['Normal'].font.size = Pt(11)

# ── PORTADA ────────────────────────────────────────────────────────
doc.add_paragraph()
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("GLOSARIO TÉCNICO DE CONCEPTOS"); r.font.size = Pt(18); r.font.bold = True; r.font.color.rgb = AZUL_DARK
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Auditoría de Calidad — PMVBike v1.2"); r.font.size = Pt(14); r.font.color.rgb = AZUL_MED
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Ingeniería de Software III — Universidad Libre"); r.font.size = Pt(12); r.font.italic = True
doc.add_paragraph()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("William Andrés Ortiz Estrada  |  ST. Juan Pablo Astudillo Ortiz"); r.font.size = Pt(11)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Referencia rápida para sustentación oral"); r.font.size = Pt(10); r.font.italic = True; r.font.color.rgb = AZUL_MED
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 1 — MÉTRICAS DE CÓDIGO
# ══════════════════════════════════════════════════════════════════
h1(doc, "1. Métricas de Código")

# LOC
h2(doc, "LOC — Lines of Code")
kv(doc, "Qué es", "Cuenta el total de líneas de un archivo, incluyendo comentarios y líneas en blanco.")
kv(doc, "Para qué sirve", "Medir el tamaño bruto del sistema.")
kv(doc, "Dato PMVBike", "7,846 LOC totales (backend Python + frontend React).")
bloque_azul(doc, '💬 Si te preguntan: "LOC cuenta TODO lo que hay en el archivo."')
doc.add_paragraph()

# SLOC
h2(doc, "SLOC — Source Lines of Code")
kv(doc, "Qué es", "Cuenta solo las líneas con código ejecutable real, excluyendo comentarios (// /* */ <!-- -->) y líneas en blanco.")
kv(doc, "Por qué importa", "Es más preciso para estimar esfuerzo. Los comentarios no cuestan tiempo de CPU.")
kv(doc, "Dato PMVBike", "6,614 SLOC totales. La diferencia de 1,232 líneas son comentarios → buena práctica.")
bloque_azul(doc, '💬 Si te preguntan: "LOC cuenta todo, SLOC cuenta solo lo que el procesador ejecuta."')
doc.add_paragraph()

# CC
h2(doc, "CC — Complejidad Ciclomática de McCabe")
kv(doc, "Qué es", "Mide cuántos caminos independientes puede tomar la ejecución dentro de una función. A más if/for/while/&&/||, más alta la CC.")
kv(doc, "Fórmula", "V(G) = E − N + 2P  ≈  1 + número de decisiones")
kv(doc, "Creador", "Thomas J. McCabe, 1976 — IEEE Transactions on Software Engineering.")
doc.add_paragraph()

t = doc.add_table(rows=6, cols=3); t.style = 'Table Grid'
header_row(t, ["Grado", "Rango CC", "Riesgo"])
for i, (g, r_, risk, fill) in enumerate([
    ("A", "1 – 5",   "Excelente — fácil de probar y mantener", "D5E8D4"),
    ("B", "6 – 10",  "Moderado — aceptable",                   "EBF3FB"),
    ("C", "11 – 15", "Riesgo — revisar",                       "FFF3CD"),
    ("D", "16 – 25", "Alto riesgo — refactoring recomendado",  "FFD0D0"),
    ("F", "> 25",    "Crítico — refactoring urgente",          "FFAAAA"),
], 1):
    row = t.rows[i]
    row.cells[0].text = g; row.cells[1].text = r_; row.cells[2].text = risk
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9.5)
        shade_cell(cell, fill)

doc.add_paragraph()
kv(doc, "Dato PMVBike", "Frontend CC promedio = 3.94 (Grado A). Backend = 4.59 (Grado A).")
kv(doc, "Excepción crítica", "UserProfilePage.jsx tiene CC=65 (Grado F) — concentra 6 responsabilidades en un solo archivo de 750+ líneas.")
bloque_azul(doc, '💬 Si preguntan por CC=65: "Viola el principio SRP (Single Responsibility Principle). '
                 'Hace autenticación, CRUD de bicicletas, reportes de robo, carga de fotos y modales, todo junto. '
                 'La solución es dividirlo en 5-6 componentes especializados."')
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 2 — PUNTOS DE FUNCIÓN IFPUG
# ══════════════════════════════════════════════════════════════════
h1(doc, "2. Puntos de Función IFPUG")
para(doc, "Los Puntos de Función miden el tamaño funcional del software desde el punto de vista del usuario, "
          "independiente del lenguaje de programación. Desarrollado en IBM (1979), estandarizado por IFPUG "
          "(International Function Point Users Group).")

h2(doc, "Los 5 Componentes IFPUG")
t2 = doc.add_table(rows=6, cols=4); t2.style = 'Table Grid'
header_row(t2, ["Sigla", "Nombre", "Qué detecta en PMVBike", "Peso s/m/c"])
comp_data = [
    ("EI",  "External Input\n(Entrada Externa)",
     "Formularios de registro, login, agregar bici,\nreportar robo (POST/PUT/DELETE)", "3 / 4 / 6"),
    ("EO",  "External Output\n(Salida Externa)",
     "Tablas de bicicletas, mapas Leaflet,\ndashboard admin, reportes", "4 / 5 / 7"),
    ("EQ",  "External Query\n(Consulta Externa)",
     "Búsquedas de bicicletas, consultas GPS,\nfiltros de registros (GET)", "3 / 4 / 6"),
    ("EIF", "External Interface File\n(Interfaz Externa)",
     "API REST backend, Socket.io GPS\ntiempo real, servicios HTTPS", "5 / 7 / 10"),
    ("ILF", "Internal Logical File\n(Archivo Lógico Interno)",
     "Entidades: usuarios, bicicletas, robos,\nrecuperaciones, sesiones GPS", "7 / 10 / 15"),
]
for i, (sig, nom, det, peso) in enumerate(comp_data, 1):
    row = t2.rows[i]
    row.cells[0].text = sig; row.cells[1].text = nom
    row.cells[2].text = det; row.cells[3].text = peso
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9)
    shade_cell(row.cells[0], "BDD7EE")
    if i == 5: shade_cell(row.cells[3], "D5E8D4")

doc.add_paragraph()
h2(doc, "UFP — Unadjusted Function Points")
kv(doc, "Qué es", "Suma de todos los componentes × sus pesos, ANTES de ajustar por características técnicas.")
kv(doc, "Dato PMVBike", "UFP = 623  (EI=47 + EO=93 + EQ=18 + EIF=35 + ILF=430)")
kv(doc, "Componente dominante", "ILF = 430 UFP (69% del total). Coherente: sistema de gestión de datos GPS necesita entidades sólidas.")
doc.add_paragraph()

h2(doc, "VAF — Value Adjustment Factor")
kv(doc, "Fórmula", "VAF = 0.65 + 0.01 × ΣGSCi   (rango: 0.65 – 1.35)")
kv(doc, "GSC", "14 Características Generales del Sistema, puntuadas 0–5 cada una.")
kv(doc, "Dato PMVBike", "ΣGSCi = 50  →  VAF = 0.65 + 0.01×50 = 1.15")
kv(doc, "Significado 1.15", "Las características técnicas agregan 15% de complejidad. (1.0 = neutral, 1.35 = máximo)")

t3 = doc.add_table(rows=5, cols=2); t3.style = 'Table Grid'
header_row(t3, ["GSC Relevante en PMVBike", "Puntuación"])
gsc_items = [
    ("Comunicación de datos (fetch/WebSocket/GPS)", "4/5"),
    ("Actualización en línea / tiempo real (Socket.io)", "4/5"),
    ("Tasa de transacciones (múltiples fetch calls)", "4/5"),
    ("Eficiencia del usuario final (Tailwind + accesibilidad)", "4/5"),
]
for i, (g, s) in enumerate(gsc_items, 1):
    row = t3.rows[i]
    row.cells[0].text = g; row.cells[1].text = s
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9.5)
    shade_cell(row.cells[1], "D5E8D4")
doc.add_paragraph()

h2(doc, "FP Ajustados")
kv(doc, "Fórmula", "FP = UFP × VAF  =  623 × 1.15  =  716.45")
kv(doc, "Clasificación IFPUG", "Pequeño < 100 FP  |  Mediano 100–1000 FP  |  Grande > 1000 FP")
kv(doc, "PMVBike", "716.45 FP → MEDIANO (sistema funcional completo, no trivial)")
bloque_azul(doc, '💬 Si te preguntan: "Los FP miden lo que el sistema HACE para el usuario, sin importar si '
                 'está hecho en Python, React o cualquier otro lenguaje. 716 FP es un sistema mediano completo."')
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 3 — ISO 25010
# ══════════════════════════════════════════════════════════════════
h1(doc, "3. ISO/IEC 25010 — Calidad del Producto")
para(doc, "Estándar internacional que define 8 características para evaluar la calidad de un producto de software. "
          "Reemplazó a ISO 9126. La evaluación se hace buscando evidencia directa en el código (escala 1–5).")

t4 = doc.add_table(rows=10, cols=5); t4.style = 'Table Grid'
header_row(t4, ["#", "Característica", "Cal.", "Sem.", "Evidencia en PMVBike"])
iso_data = [
    (1, "Adecuación Funcional",  5, "✅", "15 componentes, auth, GPS realtime, 12 RF implementados"),
    (2, "Eficiencia de Desempeño", 3, "⚠️", "Sin React.lazy / useMemo / code splitting"),
    (3, "Compatibilidad",        4, "✅", "HTTPS, diseño responsivo (Tailwind sm:/md:/lg:)"),
    (4, "Usabilidad",            5, "✅", "Tailwind + animaciones Framer + accesibilidad aria-"),
    (5, "Fiabilidad",            5, "✅", "26 bloques try/catch, validación, tests detectados"),
    (6, "Seguridad",             4, "✅", "HTTPS + validación; penalización: MD5 + localStorage token"),
    (7, "Mantenibilidad",        5, "✅", "CC promedio 3.94, 9 directorios, 15 componentes modulares"),
    (8, "Portabilidad",          3, "⚠️", "Dockerfile vacío, sin CI/CD, sin variables de entorno"),
]
FILL_ISO = {5:"D5E8D4", 4:"EBF3FB", 3:"FFF3CD", 2:"FFD0D0", 1:"FFAAAA"}
for i, (num, nom, cal, sem, ev) in enumerate(iso_data, 1):
    row = t4.rows[i]
    row.cells[0].text = str(num); row.cells[1].text = nom
    row.cells[2].text = f"{cal}/5"; row.cells[3].text = sem; row.cells[4].text = ev
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9)
        shade_cell(cell, FILL_ISO.get(cal, "FFFFFF"))

row_p = t4.rows[9]
row_p.cells[0].text = ""; row_p.cells[1].text = "PROMEDIO GENERAL"
row_p.cells[2].text = "4.25/5"; row_p.cells[3].text = "✅"; row_p.cells[4].text = "Nivel: BUENO"
shade_cell(row_p.cells[1], "1A376C")
shade_cell(row_p.cells[2], "D5E8D4"); shade_cell(row_p.cells[4], "D5E8D4")
for cell in row_p.cells:
    for run in cell.paragraphs[0].runs:
        run.font.bold = True; run.font.size = Pt(10)
for run in row_p.cells[1].paragraphs[0].runs: run.font.color.rgb = BLANCO

doc.add_paragraph()
h3(doc, "Debilidades y por qué:")
kv(doc, "Eficiencia de Desempeño (3)",
   "No usa React.lazy() ni useMemo/useCallback. Todo el bundle carga al inicio. "
   "Solución: añadir code splitting con React.lazy() en las páginas grandes.")
kv(doc, "Portabilidad (3)",
   "Dockerfile existe pero vacío. Sin CI/CD (.github/workflows, Jenkinsfile). "
   "Sin archivo .env de configuración por entorno.")
kv(doc, "Seguridad (4, no 5)",
   "MD5 para fingerprint GPS (debe ser SHA-256) + token JWT en localStorage (riesgo XSS). "
   "Son correcciones de 1-2 líneas de código.")
bloque_azul(doc, '💬 Si te preguntan por qué no es 5/5 en todo: "Las debilidades son alcanzables. '
                 'Portabilidad se resuelve completando el Dockerfile. Eficiencia con React.lazy(). '
                 'Seguridad cambiando MD5 por SHA-256 en una línea."')
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 4 — COCOMO 81
# ══════════════════════════════════════════════════════════════════
h1(doc, "4. COCOMO 81 — Estimación de Esfuerzo")
para(doc, "Constructive Cost Model (Barry Boehm, 1981). Modelo matemático para estimar esfuerzo "
          "(Person-Months), tiempo de desarrollo y personal necesario a partir del tamaño del software (KLOC).")

h2(doc, "Los 3 Modos COCOMO")
t5 = doc.add_table(rows=4, cols=4); t5.style = 'Table Grid'
header_row(t5, ["Modo", "Cuándo usar", "Parámetros", "Ejemplo"])
modos = [
    ("Orgánico",      "< 50 KLOC, equipo experimentado,\napp web estándar, pocos requisitos rígidos",
     "a=2.4  b=1.05\nc=2.5  d=0.38", "App web simple, CRUD básico"),
    ("Semiacoplado",  "50–300 KLOC, equipo mixto,\nalgunos requisitos rígidos",
     "a=3.0  b=1.12\nc=2.5  d=0.35", "Sistema empresarial, microservicios"),
    ("Empotrado ← PMVBike", "Hardware físico, GPS, tiempo real,\nrequisitos de ingeniería muy rígidos",
     "a=3.6  b=1.20\nc=2.5  d=0.32", "Arduino, firmware, sistema policial GPS"),
]
fills = ["EBF3FB", "EBF3FB", "FFF3CD"]
for i, (modo, cuando, params, ej) in enumerate(modos, 1):
    row = t5.rows[i]
    row.cells[0].text = modo; row.cells[1].text = cuando
    row.cells[2].text = params; row.cells[3].text = ej
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9)
    shade_cell(row.cells[0], "D5E8D4" if i==3 else "EBF3FB")
    if i==3: shade_cell(row.cells[2], "D5E8D4")
doc.add_paragraph()

h2(doc, "Fórmulas COCOMO 81")
for formula, nota in [
    ("E_nominal  = a × KLOC^b           = 3.6 × 4.704^1.20 = 23.08 PM",
     "Esfuerzo sin ajustar por factores del equipo"),
    ("E_ajustado = E_nominal × EAF      = 23.08 × 0.618    = 14.26 Person-Months",
     "Esfuerzo real incorporando los 15 factores EAF"),
    ("TDEV       = c × E_ajustado^d     = 2.5 × 14.26^0.32 = 5.85 meses",
     "Tiempo óptimo de desarrollo"),
    ("Personal   = E_ajustado / TDEV    = 14.26 / 5.85      = 2.44 personas",
     "Coherente con 2 desarrolladores dedicación parcial"),
]:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_after = Pt(1)
    r1 = p.add_run(formula)
    r1.font.name = "Courier New"; r1.font.size = Pt(9.5); r1.font.bold = True
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), 'F2F2F2')
    pPr.append(shd)
    p2 = doc.add_paragraph()
    p2.paragraph_format.left_indent = Cm(1.2)
    p2.paragraph_format.space_after = Pt(5)
    r2 = p2.add_run(f"↳ {nota}")
    r2.font.size = Pt(9); r2.font.italic = True; r2.font.color.rgb = AZUL_MED
doc.add_paragraph()

h2(doc, "EAF — Effort Adjustment Factor")
kv(doc, "Qué es", "Producto de 15 factores de costo que ajustan el esfuerzo nominal hacia arriba (>1.0 = más difícil) o hacia abajo (<1.0 = más fácil).")
kv(doc, "Dato PMVBike", "EAF = 0.618 → el proyecto es 38% más eficiente que el promedio.")

t6 = doc.add_table(rows=6, cols=4); t6.style = 'Table Grid'
header_row(t6, ["Factor EAF", "Nivel", "×", "Por qué en PMVBike"])
eaf_data = [
    ("CPLX — Complejidad producto", "Bajo",    "×0.85", "CC promedio 3.94 → código simple"),
    ("ACAP — Capacidad analistas",  "Alto",    "×0.86", "9 dirs, 15 componentes bien estructurados"),
    ("PCAP — Capacidad programadores","Alto",  "×0.86", "async/await, hooks modernos, CC bajo"),
    ("MODP — Prácticas modernas",   "Alto",    "×0.91", "Arquitectura modular por carpetas"),
    ("DATA — Tamaño base de datos", "Alto",    "×1.08", "Único factor >1: muchas entidades/endpoints"),
]
for i, (fac, niv, mult, razon) in enumerate(eaf_data, 1):
    row = t6.rows[i]
    row.cells[0].text = fac; row.cells[1].text = niv
    row.cells[2].text = mult; row.cells[3].text = razon
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9)
    fill = "D5E8D4" if "0.8" in mult else ("FFD0D0" if "1.0" in mult and "1" in mult[:3] else "EBF3FB")
    shade_cell(row.cells[2], "D5E8D4" if mult.startswith("×0") else "FFD0D0")

doc.add_paragraph()
kv(doc, "Productividad", "330 SLOC/Person-Month → rango NORMAL (benchmark: bajo <200, normal 300–800, alto >1000)")
bloque_azul(doc, '💬 Si te preguntan por qué Empotrado y no Orgánico: "Porque el sistema integra hardware '
                 'físico GPS Arduino. El Script 3 detecta automáticamente palabras clave como GPS, real-time '
                 'y hardware en el código, lo que activa el modo Empotrado, el más adecuado para sistemas '
                 'con requisitos de ingeniería rígidos como un rastreador policial."')
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 5 — HERRAMIENTAS DE IA
# ══════════════════════════════════════════════════════════════════
h1(doc, "5. Herramientas de Inteligencia Artificial")

h2(doc, "LLM — Large Language Model")
kv(doc, "Qué es", "Modelo de lenguaje entrenado con enormes cantidades de texto que genera respuestas, analiza información y responde preguntas.")
kv(doc, "Usados en proyecto", "Claude Sonnet 4.6 (Anthropic), Phi-3.5-mini (Microsoft), Gemma 4B (Google).")
bloque_azul(doc, '💬 "Un LLM es como un asistente que leyó millones de libros y puede responder preguntas '
                 'sobre casi cualquier tema, incluido análisis de métricas de software."')
doc.add_paragraph()

h2(doc, "LM Studio")
kv(doc, "Qué es", "Aplicación de escritorio que ejecuta modelos LLM localmente en la GPU/CPU del equipo, sin internet ni nube.")
kv(doc, "Por qué lo usamos", "El código de PMVBike no puede subirse a ningún servicio externo (protocolo ECSAN–Policía Nacional). LM Studio garantiza que todo queda en la máquina local.")
kv(doc, "Modelo usado", "microsoft/Phi-3.5-mini-instruct-Q4_K_M — 2.2GB VRAM en RTX 3050 4GB.")
kv(doc, "Config usada", "GPU Layers=28, Context=4096 tokens, Temperature=0.3, Flash Attention=ON.")
bloque_azul(doc, '💬 "LM Studio es como instalar ChatGPT en tu propia computadora. Nadie externo ve lo que procesas."')
doc.add_paragraph()

h2(doc, "RAG — Retrieval-Augmented Generation")
kv(doc, "Qué es", "Técnica que combina recuperación de información con generación de texto. Se inyectan datos relevantes en el contexto del modelo antes de hacer la pregunta.")
kv(doc, "Problema que resuelve", "El JSON de resultados tiene 44KB (~11,000 tokens). El modelo solo admite 4,096 tokens. Sin RAG: el modelo no puede procesar toda la información.")
kv(doc, "Solución RAG aplicada", "Se generaron 4 archivos de contexto compactos (~300-900 tokens c/u), uno por métrica. Cada conversación recibía solo los datos relevantes.")
kv(doc, "Archivos creados", "ctx1_loc_cc.txt | ctx2_fp.txt | ctx3_iso25010.txt | ctx4_cocomo.txt")
bloque_azul(doc, '💬 "RAG es darle al modelo una hoja de resumen con los datos específicos antes de '
                 'preguntarle, en lugar de esperar que lo recuerde solo. Usamos RAG manual: generamos '
                 'los contextos con scripts Python y se los pasamos al modelo en conversaciones independientes."')
doc.add_paragraph()

h2(doc, "GGUF / Q4_K_M — Cuantización de Modelos")
kv(doc, "Qué es", "Formato de compresión para modelos LLM. Q4_K_M comprime los pesos de 32 bits a 4 bits.")
kv(doc, "Resultado", "Reduce el tamaño de ~14GB a ~2.2GB con pérdida mínima de calidad.")
kv(doc, "Por qué importa", "Permite ejecutar modelos potentes en GPUs de consumo como RTX 3050 4GB.")
doc.add_paragraph()

h2(doc, "Flash Attention")
kv(doc, "Qué es", "Optimización del mecanismo de atención en transformers que reduce el uso de VRAM hasta 40% y acelera la inferencia.")
kv(doc, "Por qué lo activamos", "Sin Flash Attention, Phi-3.5-mini con 28 GPU layers no cabía en 4GB de VRAM.")
doc.add_paragraph()

h2(doc, "Context Window / Ventana de Contexto")
kv(doc, "Qué es", "La cantidad máxima de texto (en tokens) que un LLM puede procesar en una sola conversación. Incluye el historial completo + la pregunta + la respuesta.")
kv(doc, "Problema en el proyecto", "LM Studio limitado a 4,096 tokens. El chat_completo.md tiene ~6,749 tokens → crasheaba el modelo.")
kv(doc, "1 token ≈", "~4 caracteres en inglés / ~3 caracteres en español.")
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 6 — HERRAMIENTAS DE ANÁLISIS ESTÁTICO
# ══════════════════════════════════════════════════════════════════
h1(doc, "6. Herramientas de Análisis Estático")

h2(doc, "Radon")
kv(doc, "Qué es", "Librería Python para calcular métricas de código automáticamente: LOC, CC, Índice de Mantenibilidad, Halstead.")
kv(doc, "Uso en PMVBike", "Análisis del backend Python (app.py, app_from_linode.py). Detectó CC=4.59 promedio y 96 funciones.")
kv(doc, "Comando", "radon cc app.py -s  /  radon raw app.py")
doc.add_paragraph()

h2(doc, "Bandit — SAST")
kv(doc, "Qué es", "Static Application Security Testing. Analiza código Python buscando vulnerabilidades sin ejecutarlo.")
kv(doc, "Hallazgos en PMVBike", "10 issues: 3 High, 4 Medium, 3 Low.")

t7 = doc.add_table(rows=4, cols=3); t7.style = 'Table Grid'
header_row(t7, ["Hallazgo", "Severidad", "Solución"])
bandit = [
    ("H-01: hashlib.md5() en fingerprint GPS", "HIGH", "Cambiar a hashlib.sha256()"),
    ("H-03: app.run(debug=True, host='0.0.0.0') en Linode", "HIGH (Prod)", "Usar variable de entorno FLASK_DEBUG"),
    ("M-xx: Uso de subprocess sin validación", "MEDIUM", "Validar inputs antes de subprocess.run()"),
]
for i, (h, s, sol) in enumerate(bandit, 1):
    row = t7.rows[i]
    row.cells[0].text = h; row.cells[1].text = s; row.cells[2].text = sol
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9.5)
    shade_cell(row.cells[1], "FFD0D0" if "HIGH" in s else "FFF3CD")
doc.add_paragraph()

# ══════════════════════════════════════════════════════════════════
# BLOQUE 7 — CONCEPTOS DE DESARROLLO
# ══════════════════════════════════════════════════════════════════
h1(doc, "7. Conceptos de Desarrollo del Sistema")

h2(doc, "SRP — Single Responsibility Principle")
kv(doc, "Qué es", "Principio SOLID: cada clase/componente debe tener una sola razón para cambiar (hacer una sola cosa bien).")
kv(doc, "Violación en PMVBike", "UserProfilePage.jsx (CC=65): hace autenticación + CRUD bicicletas + reportes robo + fotos + modales → 6 responsabilidades.")
kv(doc, "Solución", "Dividir en: ProfileForm.jsx + BikeList.jsx + BikeCard.jsx + EditBikeModal.jsx + StolenReportForm.jsx")
doc.add_paragraph()

h2(doc, "JWT — JSON Web Token")
kv(doc, "Qué es", "Estándar para transmitir información de autenticación. Contiene: quién eres + cuándo expira, firmado con clave secreta.")
kv(doc, "Vulnerabilidad en PMVBike", "El JWT se guarda en localStorage → accesible por JavaScript → riesgo de robo si hay ataque XSS.")
kv(doc, "Solución correcta", "Guardar en httpOnly cookie (no accesible por JavaScript).")
doc.add_paragraph()

h2(doc, "WebSocket / Socket.io")
kv(doc, "Qué es", "Protocolo de comunicación bidireccional en tiempo real. HTTP: cliente pregunta → servidor responde. WebSocket: conexión permanente abierta.")
kv(doc, "Uso en PMVBike", "Recibir coordenadas GPS del Arduino NEO-6M en tiempo real en el mapa Leaflet sin recargar página.")
doc.add_paragraph()

h2(doc, "Docker / Dockerfile")
kv(doc, "Qué es", "Plataforma para empaquetar aplicaciones con todas sus dependencias en un 'contenedor' que funciona igual en cualquier máquina.")
kv(doc, "Estado en PMVBike", "Dockerfile existe pero está vacío → por eso Portabilidad = 3/5 en ISO 25010.")
kv(doc, "Impacto", "Sin Docker completo, desplegar en otro servidor requiere configuración manual de Flask + React + Nginx.")
doc.add_paragraph()

h2(doc, "REST API / Endpoints")
kv(doc, "Qué es", "Arquitectura de comunicación web donde cada función del servidor tiene una URL (endpoint) que responde a métodos HTTP (GET, POST, PUT, DELETE).")
kv(doc, "En PMVBike", "16 endpoints REST en Flask. Ejemplo: POST /api/bicicletas → registrar bici, GET /api/robos → listar robos.")
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════
# RESUMEN FINAL — TARJETA DE REFERENCIA RÁPIDA
# ══════════════════════════════════════════════════════════════════
h1(doc, "8. Tarjeta de Referencia Rápida — Sustentación")
para(doc, "Si no recuerdas el detalle técnico, usa estas frases. Funcionan para cualquier pregunta del docente:")

frases = [
    ("LOC / SLOC",     "LOC cuenta todo; SLOC cuenta solo el código ejecutable. PMVBike: 7,846 LOC / 6,614 SLOC."),
    ("CC McCabe",      "Mide cuántos caminos puede tomar el código. CC promedio = 3.94 frontend (Grado A). UserProfilePage CC=65 viola SRP."),
    ("FP IFPUG",       "Mide lo que el sistema hace para el usuario. 716.45 FP ajustados = sistema MEDIANO completo."),
    ("VAF",            "Factor técnico: VAF = 0.65 + 0.01×ΣGSCi. PMVBike: 1.15 (15% de complejidad técnica sobre la base)."),
    ("ISO 25010",      "8 características de calidad. PMVBike = 4.25/5.0 BUENO. Debilidades: Portabilidad y Eficiencia de Desempeño (3/5)."),
    ("COCOMO 81",      "Estima esfuerzo en Person-Months. Modo Empotrado por GPS hardware. E=14.26 PM, TDEV=5.85 meses, 2.44 personas."),
    ("EAF",            "15 factores que ajustan el esfuerzo. EAF=0.618 = equipo eficiente (CC bajo, buena modularización)."),
    ("LM Studio",      "Corre IA localmente en la GPU. Privacidad total: el código nunca salió de la máquina."),
    ("RAG",            "Darle al modelo solo los datos relevantes para cada análisis (4 contextos de ~900 tokens c/u)."),
    ("GGUF / Q4_K_M",  "Formato comprimido del modelo: de 14GB a 2.2GB manteniendo buena calidad de respuesta."),
    ("Bandit SAST",    "Analiza seguridad del código sin ejecutarlo. Halló MD5 y Flask debug=True como hallazgos críticos."),
    ("SRP",            "Principio: un componente = una responsabilidad. UserProfilePage lo viola con CC=65."),
]

t8 = doc.add_table(rows=len(frases)+1, cols=2); t8.style = 'Table Grid'
header_row(t8, ["Concepto", "Qué decir si te preguntan"])
for i, (concepto, frase) in enumerate(frases, 1):
    row = t8.rows[i]
    row.cells[0].text = concepto; row.cells[1].text = frase
    shade_cell(row.cells[0], "BDD7EE")
    fill = "EBF3FB" if i % 2 == 0 else "FFFFFF"
    shade_cell(row.cells[1], fill)
    for cell in row.cells:
        for run in cell.paragraphs[0].runs: run.font.size = Pt(9.5)

doc.add_paragraph()
p_final = doc.add_paragraph()
p_final.alignment = WD_ALIGN_PARAGRAPH.CENTER
r_f = p_final.add_run("Recuerda: los números son la evidencia. Los conceptos son el lenguaje para explicarlos.")
r_f.font.size = Pt(11); r_f.font.bold = True; r_f.font.italic = True; r_f.font.color.rgb = AZUL_DARK

# ── Guardar ────────────────────────────────────────────────────────
doc.save(OUT)
import os
print(f"\n{'='*60}")
print(f"  GLOSARIO GENERADO")
print(f"  Archivo : {OUT}")
print(f"  Tamaño  : {os.path.getsize(OUT)//1024} KB")
print(f"{'='*60}\n")
