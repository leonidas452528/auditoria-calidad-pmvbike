#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera bloques ultra-compactos para LM Studio con contexto de 4096 tokens.
Cada bloque cabe en una conversación fresca independiente.
"""
import json, os

RUTA_JSON   = "/home/leonidas/Documentos/auditoria_calidad/resultados_auditoria.json"
CARPETA     = "/home/leonidas/Documentos/auditoria_calidad"

with open(RUTA_JSON, "r", encoding="utf-8") as f:
    d = json.load(f)

s1 = d.get("script1_complejidad", {})
s2 = d.get("script2_puntos_funcion_iso25010", {})
s3 = d.get("script3_cocomo81", {})

# ── BLOQUE 1: LOC + CC ───────────────────────────────────────────
b1 = []
t  = s1.get("totales", {})
ra = s1.get("resumen_archivos", {})
b1.append("PROYECTO: PMVBike v1.2 — Sistema GPS bicicletas (ECSAN)")
b1.append(f"SLOC total: {t.get('sloc_total',0)} | LOC total: {t.get('loc_total',0)} | Archivos: {t.get('archivos',0)}")
b1.append("")
b1.append("Distribución por extensión:")
for ext, v in ra.items():
    if v.get("archivos", 0) > 0:
        b1.append(f"  {ext}: {v['archivos']} archivos | LOC={v['loc']} | SLOC={v['sloc']}")

fns  = s1.get("funciones_js", [])
alto = s1.get("funciones_alto_riesgo", [])
if fns:
    cc_vals = [f["complejidad_ciclomatica"] for f in fns]
    cc_prom = round(sum(cc_vals)/len(cc_vals), 2)
    cc_max  = max(cc_vals)
    b1.append("")
    b1.append(f"Complejidad Ciclomática (McCabe):")
    b1.append(f"  Funciones analizadas: {len(fns)}")
    b1.append(f"  CC promedio: {cc_prom} | CC máximo: {cc_max}")
    b1.append(f"  Funciones riesgo Medio/Alto: {len(alto)}")
    if alto:
        b1.append("")
        b1.append("  Top funciones críticas (CC más alto):")
        for fn in sorted(alto, key=lambda x: x["complejidad_ciclomatica"], reverse=True)[:6]:
            b1.append(f"    {fn['nivel_riesgo']:<6} CC={fn['complejidad_ciclomatica']:>3}  "
                      f"{fn['nombre']} [{fn['archivo']}:{fn['linea_inicio']}]")

bloque1 = "\n".join(b1)

# ── BLOQUE 2: FP ─────────────────────────────────────────────────
b2 = []
fp   = s2.get("puntos_de_funcion", {})
comp = fp.get("componentes", {})
b2.append("PROYECTO: PMVBike v1.2")
b2.append("")
b2.append("Puntos de Función IFPUG:")
b2.append(f"{'Tipo':<6} {'Simple':>7} {'Media':>7} {'Compleja':>9} {'UFP':>6}")
b2.append("-" * 38)
nombres = {"EI":"EI (Formularios)","EO":"EO (Reportes)",
           "EQ":"EQ (Consultas)","EIF":"EIF (Interfaces)","ILF":"ILF (Entidades)"}
for tipo, label in nombres.items():
    det = comp.get(tipo,{}).get("detalle",{})
    cnt = det.get("conteo",{})
    ufp = det.get("total_ponderado",0)
    b2.append(f"{label:<18} {cnt.get('Simple',0):>7} {cnt.get('Media',0):>7} "
              f"{cnt.get('Compleja',0):>9} {ufp:>6}")
b2.append("-" * 38)
b2.append(f"UFP sin ajustar : {fp.get('UFP_sin_ajustar',0)}")
b2.append(f"GSC suma (ΣGSCi): {fp.get('GSC_suma',0)}")
b2.append(f"VAF             : {fp.get('VAF',1)}")
b2.append(f"FP Ajustados    : {fp.get('FP_ajustados',0)}")
bloque2 = "\n".join(b2)

# ── BLOQUE 3: ISO 25010 ───────────────────────────────────────────
b3 = []
iso  = s2.get("iso_25010", {})
cals = iso.get("calificaciones", {})
NIVEL = {1:"Deficiente",2:"Regular",3:"Aceptable",4:"Bueno",5:"Excelente"}
b3.append("PROYECTO: PMVBike v1.2")
b3.append("")
b3.append("Evaluación ISO 25010 (escala 1-5):")
b3.append(f"{'Característica':<30} {'Cal':>4}  Nivel")
b3.append("-" * 48)
for nombre, v in cals.items():
    cal = v.get("calificacion", 0)
    b3.append(f"{nombre:<30} {cal:>4}  {NIVEL.get(cal,'?')}")
    b3.append(f"   Evidencia: {v.get('justificacion','')[:65]}")
b3.append("")
b3.append(f"Promedio general : {iso.get('promedio_general','?')}/5.0")
b3.append(f"Nivel global     : {iso.get('nivel_calidad_global','?')}")
bloque3 = "\n".join(b3)

# ── BLOQUE 4: COCOMO ─────────────────────────────────────────────
b4 = []
m   = s3.get("metricas", {})
eaf = s3.get("factores_costo_EAF", {})
b4.append("PROYECTO: PMVBike v1.2")
b4.append("")
b4.append(f"Modo COCOMO 81  : {s3.get('modo_cocomo','N/D')}")
b4.append(f"Razón del modo  : {s3.get('razon_modo','')}")
pm  = s3.get("parametros_modelo", {})
b4.append(f"Parámetros      : a={pm.get('a')} b={pm.get('b')} c={pm.get('c')} d={pm.get('d')}")
b4.append(f"SLOC            : {s3.get('SLOC',0):,}")
b4.append(f"KLOC            : {m.get('KLOC',0)}")
b4.append(f"EAF total       : {m.get('EAF',1)}")
b4.append("")
b4.append(f"Esfuerzo Nominal  : {m.get('esfuerzo_nominal_PM',0):.2f} Person-Months")
b4.append(f"Esfuerzo Ajustado : {m.get('esfuerzo_ajustado_PM',0):.2f} Person-Months")
b4.append(f"Tiempo Desarrollo : {m.get('TDEV_meses',0):.2f} meses")
b4.append(f"Personal Necesario: {m.get('personal_necesario',0):.2f} personas")
b4.append(f"Productividad     : {m.get('productividad_SLOC_PM',0):.0f} SLOC/Person-Month")
b4.append("")
b4.append("Factores EAF relevantes (multiplicador ≠ 1.00):")
for nombre_f, v in eaf.items():
    mult = v.get("multiplicador", 1.0)
    if abs(mult - 1.0) > 0.01:
        b4.append(f"  {nombre_f[:40]:<40} {v.get('nivel',''):<12} ×{mult:.2f}")
bloque4 = "\n".join(b4)

# ── GUARDAR ──────────────────────────────────────────────────────
bloques = {
    "bloque1_loc_cc.txt":    bloque1,
    "bloque2_fp.txt":        bloque2,
    "bloque3_iso25010.txt":  bloque3,
    "bloque4_cocomo.txt":    bloque4,
}

print("\n" + "=" * 60)
print("  BLOQUES GENERADOS PARA LM STUDIO (4096 tokens)")
print("=" * 60)

for nombre_archivo, contenido in bloques.items():
    ruta = os.path.join(CARPETA, nombre_archivo)
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(contenido)
    tokens_est = len(contenido) // 4
    print(f"\n[OK] {nombre_archivo}")
    print(f"     ~{tokens_est} tokens estimados")
    print("-" * 50)
    print(contenido)
    print()
