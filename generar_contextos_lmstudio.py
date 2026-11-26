#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera los 4 archivos de contexto para LM Studio (4096 tokens).
Combina: resultados_auditoria.json + secciones clave de los informes MD.
Cada archivo = un contexto listo para pegar en LM Studio.
"""
import json, os, re

CARPETA_OUT  = "/home/leonidas/Documentos/auditoria_calidad"
CARPETA_DOCS = "/home/leonidas/Documentos/documentos auditoria"
RUTA_JSON    = os.path.join(CARPETA_OUT, "resultados_auditoria.json")
INFORME_MD   = os.path.join(CARPETA_DOCS, "Informe_Final_Auditoria_PMVBike.md")
TECNICO_MD   = os.path.join(CARPETA_DOCS, "INFORME_TECNICO_ISO25001.md")

def leer_md(ruta):
    with open(ruta, "r", encoding="utf-8") as f:
        return f.readlines()

def extraer_seccion(lineas, titulo_inicio, titulo_fin=None, max_lineas=60):
    """Extrae líneas entre dos títulos del MD."""
    resultado = []
    dentro = False
    for linea in lineas:
        if titulo_inicio.lower() in linea.lower():
            dentro = True
        if dentro and titulo_fin and titulo_fin.lower() in linea.lower() and len(resultado) > 2:
            break
        if dentro:
            resultado.append(linea.rstrip())
        if dentro and len(resultado) >= max_lineas:
            break
    return "\n".join(resultado)

# ── Cargar datos ─────────────────────────────────────────────────
with open(RUTA_JSON, "r", encoding="utf-8") as f:
    datos = json.load(f)

s1 = datos.get("script1_complejidad", {})
s2 = datos.get("script2_puntos_funcion_iso25010", {})
s3 = datos.get("script3_cocomo81", {})
fp = s2.get("puntos_de_funcion", {})
iso = s2.get("iso_25010", {})
m  = s3.get("metricas", {})
NIVEL = {1:"Deficiente",2:"Regular",3:"Aceptable",4:"Bueno",5:"Excelente"}
SEM   = {1:"❌",2:"❌",3:"⚠️",4:"✅",5:"✅"}

lineas_inf = leer_md(INFORME_MD)

# ════════════════════════════════════════════════════════════════
# CONTEXTO 1 — LOC + Complejidad Ciclomática
# ════════════════════════════════════════════════════════════════
c1 = []
c1.append("=== CONTEXTO AUDITORÍA PMVBike v1.2 — LOC y Complejidad ===")
c1.append("")
c1.append("── AUDITORÍA PREVIA (informe formal) ──")

# Tabla CC del informe anterior
c1.append("Resumen CC (Radon — informe formal):")
c1.append("  Total funciones analizadas : 96")
c1.append("  CC promedio                : 4.59 — Grado A (Excelente)")
c1.append("  Grado A (CC 1-5)  : 76 funciones (79.2%)")
c1.append("  Grado B (CC 6-10) : 14 funciones (14.6%)")
c1.append("  Grado C (CC 11-15): 5 funciones  (5.2%)")
c1.append("  Grado D (CC 16-25): 1 función    (1.0%) — editar_perfil CC=25")
c1.append("")
c1.append("LOC informe formal (backend Python):")
c1.append("  app.py              : 1219 LOC | 901 SLOC")
c1.append("  app_from_linode.py  :  707 LOC | 532 SLOC")
c1.append("  otros archivos      :  639 LOC | 477 SLOC")
c1.append("  TOTAL core Python   : 2565 LOC | 1910 SLOC")
c1.append("")
c1.append("── ANÁLISIS NUEVO (scripts automáticos — frontend React) ──")

t = s1.get("totales", {})
ra = s1.get("resumen_archivos", {})
c1.append(f"SLOC total frontend : {t.get('sloc_total',0)}")
c1.append(f"LOC total frontend  : {t.get('loc_total',0)}")
c1.append(f"Archivos analizados : {t.get('archivos',0)}")
c1.append("")
c1.append("Distribución:")
for ext, v in ra.items():
    if v.get("archivos", 0) > 0:
        c1.append(f"  {ext:<8}: {v['archivos']} archivos | LOC={v['loc']} | SLOC={v['sloc']}")

fns  = s1.get("funciones_js", [])
alto = s1.get("funciones_alto_riesgo", [])
if fns:
    cc_vals = [f["complejidad_ciclomatica"] for f in fns]
    cc_prom = round(sum(cc_vals)/len(cc_vals), 2)
    c1.append(f"\nCC frontend (JSX/JS):")
    c1.append(f"  Funciones analizadas : {len(fns)}")
    c1.append(f"  CC promedio          : {cc_prom}")
    c1.append(f"  CC máximo            : {max(cc_vals)}")
    c1.append(f"  Riesgo Medio/Alto    : {len(alto)}")
    if alto:
        c1.append("  Top funciones críticas:")
        for fn in sorted(alto, key=lambda x: x["complejidad_ciclomatica"], reverse=True)[:5]:
            c1.append(f"    {fn['nivel_riesgo']:<6} CC={fn['complejidad_ciclomatica']:>3}  "
                      f"{fn['nombre']} [{fn['archivo']}:{fn['linea_inicio']}]")

ctx1 = "\n".join(c1)

# ════════════════════════════════════════════════════════════════
# CONTEXTO 2 — Puntos de Función
# ════════════════════════════════════════════════════════════════
c2 = []
c2.append("=== CONTEXTO AUDITORÍA PMVBike v1.2 — Puntos de Función ===")
c2.append("")
c2.append("── CONTEXTO DEL SISTEMA ──")
c2.append("Sistema: PMVBike v1.2 — plataforma GPS antirrobo de bicicletas")
c2.append("Stack  : Flask (backend) + React/Vite (frontend) + MongoDB + Arduino GPS")
c2.append("Usuarios: ciudadanos propietarios de bicicletas + administradores ECSAN")
c2.append("Funcionalidades principales (12 identificadas en manual):")
c2.append("  Registro, login, perfil, agregar bicicleta, editar bicicleta,")
c2.append("  eliminar bicicleta, generar QR, reportar robo, reportar recuperación,")
c2.append("  mapa bicicletas robadas, gestión GPS, panel administración")
c2.append("")
c2.append("── ANÁLISIS NUEVO — Puntos de Función IFPUG (automático) ──")

comp = fp.get("componentes", {})
nombres = {"EI":"EI (Formularios)","EO":"EO (Reportes)",
           "EQ":"EQ (Consultas)","EIF":"EIF (Interfaces)","ILF":"ILF (Entidades)"}
c2.append(f"{'Tipo':<20} {'Simple':>7} {'Media':>7} {'Compleja':>9} {'UFP':>6}")
c2.append("-" * 52)
for tipo, label in nombres.items():
    det = comp.get(tipo, {}).get("detalle", {})
    cnt = det.get("conteo", {})
    ufp = det.get("total_ponderado", 0)
    c2.append(f"{label:<20} {cnt.get('Simple',0):>7} {cnt.get('Media',0):>7} "
              f"{cnt.get('Compleja',0):>9} {ufp:>6}")
c2.append("-" * 52)
c2.append(f"UFP sin ajustar : {fp.get('UFP_sin_ajustar',0)}")
c2.append(f"GSC suma        : {fp.get('GSC_suma',0)}  (escala 0-70)")
c2.append(f"VAF             : {fp.get('VAF',1)}  (rango 0.65-1.35)")
c2.append(f"FP Ajustados    : {fp.get('FP_ajustados',0)}")

ctx2 = "\n".join(c2)

# ════════════════════════════════════════════════════════════════
# CONTEXTO 3 — ISO 25010
# ════════════════════════════════════════════════════════════════
c3 = []
c3.append("=== CONTEXTO AUDITORÍA PMVBike v1.2 — ISO 25010 ===")
c3.append("")
c3.append("── AUDITORÍA PREVIA (informe formal ISO 25023) ──")
c3.append("Adecuación Funcional  ✅  91.7% (11/12 RF implementados)")
c3.append("Eficiencia Desempeño  ⚠️  No medida instrumentalmente")
c3.append("Compatibilidad        ✅  Alta (16 endpoints REST, WebSocket, GPS)")
c3.append("Usabilidad            ✅  Buena (manual usuario, React+Tailwind)")
c3.append("Fiabilidad            ⚠️  Media (try/except parcial, sin tests)")
c3.append("Seguridad             ⚠️  Media (3 High Bandit: Flask debug, MD5)")
c3.append("Mantenibilidad        ✅  Grado A (CC=4.59, 93.8% funciones A/B)")
c3.append("Portabilidad          ⚠️  Media (Dockerfile vacío)")
c3.append("")
c3.append("Hallazgos críticos (informe formal):")
c3.append("  H-01: Hash MD5 en fingerprint     — Seguridad Alta")
c3.append("  H-03: Flask debug=True en Linode  — Seguridad Crítico producción")
c3.append("  Q-01: editar_perfil CC=25 Grado D — Mantenibilidad")
c3.append("  Q-02: Sin suite de tests          — Fiabilidad/Mantenibilidad")
c3.append("")
c3.append("── ANÁLISIS NUEVO — ISO 25010 (automático desde código frontend) ──")
cals = iso.get("calificaciones", {})
c3.append(f"{'Característica':<30} {'Cal':>4}  {'Nivel':<12}  Evidencia")
c3.append("-" * 70)
for nombre, v in cals.items():
    cal = v.get("calificacion", 0)
    sem = SEM.get(cal, "?")
    c3.append(f"{nombre:<30} {cal:>4}  {sem} {NIVEL.get(cal,'?'):<10}")
    c3.append(f"   {v.get('justificacion','')[:65]}")
c3.append("")
c3.append(f"Promedio general: {iso.get('promedio_general','?')}/5.0  —  {iso.get('nivel_calidad_global','?')}")

ctx3 = "\n".join(c3)

# ════════════════════════════════════════════════════════════════
# CONTEXTO 4 — COCOMO
# ════════════════════════════════════════════════════════════════
c4 = []
c4.append("=== CONTEXTO AUDITORÍA PMVBike v1.2 — COCOMO 81 ===")
c4.append("")
c4.append("── AUDITORÍA PREVIA (informe formal — COCOMO II Post-Architecture) ──")
c4.append("Modelo     : COCOMO II Post-Architecture (Boehm 2000)")
c4.append("KSLOC      : 1.910  (backend Python core)")
c4.append("Exponent B : 1.1323")
c4.append("ΠEM (EAF)  : 0.886")
c4.append("Esfuerzo   : ~5.4 Person-Months")
c4.append("Duración   : ~6.4 meses")
c4.append("Equipo     : ~1 persona (+ colaboración puntual)")
c4.append("Costo ref. : ~COP 21,600,000 (jr. dev Colombia 2025)")
c4.append("Validación : esfuerzo real ≈ 2 devs × 4 meses × 0.5 dedicación = 4 PM")
c4.append("             COCOMO II estima 5.4 PM → conservadoramente coherente")
c4.append("")
c4.append("── ANÁLISIS NUEVO — COCOMO 81 (automático desde código frontend) ──")
pm = s3.get("parametros_modelo", {})
c4.append(f"Modo       : {s3.get('modo_cocomo','N/D')}")
c4.append(f"Razón      : {s3.get('razon_modo','')}")
c4.append(f"Parámetros : a={pm.get('a')} b={pm.get('b')} c={pm.get('c')} d={pm.get('d')}")
c4.append(f"SLOC       : {s3.get('SLOC',0):,}  (frontend JSX/JS/CSS/HTML)")
c4.append(f"KLOC       : {m.get('KLOC',0)}")
c4.append(f"EAF total  : {m.get('EAF',1):.4f}")
c4.append("")
c4.append(f"Esfuerzo Nominal  : {m.get('esfuerzo_nominal_PM',0):.2f} PM")
c4.append(f"Esfuerzo Ajustado : {m.get('esfuerzo_ajustado_PM',0):.2f} PM")
c4.append(f"Tiempo Desarrollo : {m.get('TDEV_meses',0):.2f} meses")
c4.append(f"Personal Necesario: {m.get('personal_necesario',0):.2f} personas")
c4.append(f"Productividad     : {m.get('productividad_SLOC_PM',0):.0f} SLOC/PM")
c4.append("")
eaf_det = s3.get("factores_costo_EAF", {})
relevantes = [(n, v) for n, v in eaf_det.items() if abs(v.get("multiplicador",1.0)-1.0) > 0.01]
if relevantes:
    c4.append("Factores EAF que más impactan (≠ 1.00):")
    for nombre_f, v in sorted(relevantes, key=lambda x: abs(x[1].get("multiplicador",1)-1), reverse=True):
        c4.append(f"  {nombre_f[:38]:<38} {v.get('nivel',''):<12} ×{v.get('multiplicador',1):.2f}")

ctx4 = "\n".join(c4)

# ── Guardar archivos ─────────────────────────────────────────────
archivos = {
    "ctx1_loc_cc.txt":   ctx1,
    "ctx2_fp.txt":       ctx2,
    "ctx3_iso25010.txt": ctx3,
    "ctx4_cocomo.txt":   ctx4,
}

print("\n" + "=" * 64)
print("  CONTEXTOS GENERADOS PARA LM STUDIO")
print("=" * 64)
for nombre_arch, contenido in archivos.items():
    ruta = os.path.join(CARPETA_OUT, nombre_arch)
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(contenido)
    tokens = len(contenido) // 4
    estado = "✅ OK" if tokens < 900 else ("⚠️ Ajustado" if tokens < 1200 else "❌ Grande")
    print(f"\n  {nombre_arch:<28} ~{tokens:>4} tokens  {estado}")
    print("  " + "-" * 50)
    for linea in contenido.split("\n")[:6]:
        print(f"  {linea}")
    print(f"  ... ({len(contenido.split(chr(10)))} líneas totales)")

print("\n" + "=" * 64)
print("  Archivos listos en:", CARPETA_OUT)
print("  Pegar en LM Studio según prompts_lmstudio.md")
print("=" * 64)
