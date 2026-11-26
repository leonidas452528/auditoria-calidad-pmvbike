#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script 3: Estimador COCOMO 81 AUTOMÁTICO
Lee métricas de Scripts 1 y 2, analiza el código y calcula
Esfuerzo, Tiempo y Personal sin intervención manual.
"""

import os
import re
import json
import tkinter as tk
from tkinter import filedialog
from datetime import datetime

EXCLUIR_DIRS = {'node_modules', '.git', 'dist', 'build', '__pycache__',
                'venv', '.venv', 'coverage', '.next', 'out', '.cache'}
EXTENSIONES  = {'.js', '.jsx', '.ts', '.tsx', '.html', '.css', '.py'}

RUTA_JSON = "/home/leonidas/Documentos/auditoria_calidad/resultados_auditoria.json"

MODOS = {
    "Orgánico": {
        "descripcion": "< 50 KLOC, equipo experimentado, entorno conocido",
        "a": 2.4, "b": 1.05, "c": 2.5, "d": 0.38,
        "kloc_max": 50,
    },
    "Semiacoplado": {
        "descripcion": "50–300 KLOC, equipo mixto, algunos req. rígidos",
        "a": 3.0, "b": 1.12, "c": 2.5, "d": 0.35,
        "kloc_max": 300,
    },
    "Empotrado": {
        "descripcion": "> 300 KLOC o req. muy rígidos / hardware crítico",
        "a": 3.6, "b": 1.20, "c": 2.5, "d": 0.32,
        "kloc_max": float('inf'),
    },
}


def seleccionar_carpeta():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    carpeta = filedialog.askdirectory(title="Seleccione la carpeta del proyecto a auditar")
    root.destroy()
    return carpeta


# ─────────────────────────────────────────────────────────────────
#  FUENTES DE DATOS
# ─────────────────────────────────────────────────────────────────

def cargar_json():
    """Carga el JSON acumulado de Scripts 1 y 2."""
    if os.path.exists(RUTA_JSON):
        try:
            with open(RUTA_JSON, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def contar_sloc_directo(carpeta):
    """Cuenta SLOC directamente si no hay datos del Script 1."""
    sloc_total = 0
    en_bloque = False
    for raiz, dirs, files in os.walk(carpeta):
        dirs[:] = [d for d in dirs if d not in EXCLUIR_DIRS]
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            if ext not in EXTENSIONES:
                continue
            try:
                with open(os.path.join(raiz, f), 'r', encoding='utf-8', errors='ignore') as fh:
                    for line in fh:
                        s = line.strip()
                        if not s:
                            continue
                        if ext in ('.js', '.jsx', '.ts', '.tsx', '.css'):
                            if not en_bloque and '/*' in s:
                                en_bloque = True
                                continue
                            if en_bloque:
                                if '*/' in s:
                                    en_bloque = False
                                continue
                            if s.startswith('//'):
                                continue
                        sloc_total += 1
            except Exception:
                pass
    return sloc_total


def leer_archivos_fuente(carpeta):
    archivos = {}
    for raiz, dirs, files in os.walk(carpeta):
        dirs[:] = [d for d in dirs if d not in EXCLUIR_DIRS]
        for f in files:
            if os.path.splitext(f)[1].lower() in EXTENSIONES:
                ruta = os.path.join(raiz, f)
                try:
                    with open(ruta, 'r', encoding='utf-8', errors='ignore') as fh:
                        archivos[os.path.relpath(ruta, carpeta)] = fh.read()
                except Exception:
                    pass
    return archivos


# ─────────────────────────────────────────────────────────────────
#  DETECCIÓN AUTOMÁTICA DEL MODO COCOMO
# ─────────────────────────────────────────────────────────────────

def detectar_modo(kloc, archivos, carpeta):
    """
    Auto-detecta el modo COCOMO basado en KLOC, complejidad del proyecto
    y características del entorno de desarrollo.
    """
    todo = "\n".join(archivos.values())

    # Señales de requisitos rígidos (sugieren Empotrado)
    señales_embedded = bool(re.search(
        r'GPS|hardware|embedded|firmware|real.?time|crítico|seguridad\s+nacional',
        todo, re.IGNORECASE
    ))

    # Señales de equipo mixto o proyecto mediano (sugieren Semiacoplado)
    señales_semi = bool(re.search(
        r'microservice|kubernetes|docker-compose|CI/CD|pipeline',
        todo, re.IGNORECASE
    ))

    # Evaluar complejidad estructural
    n_dirs = len(set(os.path.dirname(f) for f in archivos))
    n_archivos = len(archivos)

    if kloc >= 300 or señales_embedded:
        modo = "Empotrado"
        razon = f"KLOC={kloc:.1f} ≥ 300 o señales de requisitos rígidos detectadas"
    elif kloc >= 50 or señales_semi or (n_dirs >= 8 and n_archivos >= 30):
        modo = "Semiacoplado"
        razon = f"KLOC={kloc:.1f} (rango 50-300) o proyecto con múltiples capas detectado"
    else:
        modo = "Orgánico"
        razon = f"KLOC={kloc:.1f} < 50, proyecto web estándar, entorno conocido"

    return modo, razon


# ─────────────────────────────────────────────────────────────────
#  CÁLCULO AUTOMÁTICO DEL EAF
# ─────────────────────────────────────────────────────────────────

def detectar_eaf(archivos, carpeta, datos_json):
    """
    Calcula el EAF (Factor de Ajuste de Esfuerzo) automáticamente
    a partir del análisis del código y métricas de Scripts 1 y 2.
    Deriva los 15 factores de costo COCOMO 81.
    """
    todo = "\n".join(archivos.values())
    s1 = datos_json.get("script1_complejidad", {})
    s2 = datos_json.get("script2_puntos_funcion_iso25010", {})

    # CC promedio desde Script 1
    fns = s1.get("funciones_js", [])
    cc_prom = (sum(f["complejidad_ciclomatica"] for f in fns) / len(fns)) if fns else 3.0

    # ISO scores desde Script 2
    iso = s2.get("iso_25010", {}).get("calificaciones", {})
    def iso_score(nombre, default=3):
        return iso.get(nombre, {}).get("calificacion", default)

    # Número de interfaces externas
    n_eif = sum(
        sum(d["conteo"].values())
        for d in s2.get("puntos_de_funcion", {}).get("componentes", {}).get("EIF", {}).values()
        if isinstance(d, dict) and "conteo" in d
    ) if s2 else len(re.findall(r'fetch\s*\(', todo)) // 3

    n_dirs = len(set(os.path.dirname(f) for f in archivos))
    n_comp = sum(1 for f in archivos if 'component' in f.lower())
    has_tests = bool(re.search(r'describe\s*\(|it\s*\(|test\s*\(|expect\s*\(', todo))

    detalle_eaf = {}

    def agregar(nombre, nivel, mult, justif):
        detalle_eaf[nombre] = {"nivel": nivel, "multiplicador": mult, "justificacion": justif}

    # RELY — Fiabilidad requerida
    try_catch = len(re.findall(r'\btry\s*\{', todo))
    err_ratio = try_catch / max(len(archivos), 1)
    if err_ratio >= 1.5:
        agregar("RELY", "Alto", 1.15, f"Alta densidad de manejo de errores ({try_catch} try/catch)")
    elif err_ratio >= 0.5:
        agregar("RELY", "Nominal", 1.00, f"Manejo de errores moderado ({try_catch} try/catch)")
    else:
        agregar("RELY", "Bajo", 0.88, f"Poco manejo de errores ({try_catch} try/catch)")

    # DATA — Tamaño de BD
    n_ilf = len(set(
        ep for rel, code in archivos.items()
        for ep in re.findall(r'/(?:api/)?([a-z][a-z_]{2,})(?:[/?`\'\"])', code)
        if ep not in {'api', 'auth', 'login', 'logout', 'src', 'assets'}
    ))
    if n_ilf >= 8:
        agregar("DATA", "Alto", 1.08, f"{n_ilf} entidades/endpoints detectados")
    elif n_ilf >= 4:
        agregar("DATA", "Nominal", 1.00, f"{n_ilf} entidades/endpoints detectados")
    else:
        agregar("DATA", "Bajo", 0.94, f"{n_ilf} entidades/endpoints detectados")

    # CPLX — Complejidad del producto
    if cc_prom > 15:
        agregar("CPLX", "Extra alto", 1.65, f"CC promedio = {cc_prom:.1f}")
    elif cc_prom > 10:
        agregar("CPLX", "Muy alto", 1.30, f"CC promedio = {cc_prom:.1f}")
    elif cc_prom > 7:
        agregar("CPLX", "Alto", 1.15, f"CC promedio = {cc_prom:.1f}")
    elif cc_prom > 4:
        agregar("CPLX", "Nominal", 1.00, f"CC promedio = {cc_prom:.1f}")
    else:
        agregar("CPLX", "Bajo", 0.85, f"CC promedio = {cc_prom:.1f}")

    # ACAP — Capacidad de analistas (inferida de estructura del proyecto)
    if n_dirs >= 6 and n_comp >= 8:
        agregar("ACAP", "Alto", 0.86, f"Estructura modular: {n_dirs} dirs, {n_comp} componentes")
    elif n_dirs >= 3:
        agregar("ACAP", "Nominal", 1.00, f"Estructura moderada: {n_dirs} dirs, {n_comp} componentes")
    else:
        agregar("ACAP", "Bajo", 1.19, f"Estructura plana: {n_dirs} dirs, {n_comp} componentes")

    # PCAP — Capacidad de programadores (inferida de CC y patrones modernos)
    has_modern = bool(re.search(r'useMemo|useCallback|async\s+\w+|Promise\.|\.then\(', todo))
    if cc_prom <= 4 and has_modern:
        agregar("PCAP", "Alto", 0.86, f"CC bajo ({cc_prom:.1f}) + patrones modernos detectados")
    elif cc_prom > 10:
        agregar("PCAP", "Bajo", 1.17, f"CC elevado ({cc_prom:.1f})")
    else:
        agregar("PCAP", "Nominal", 1.00, f"CC={cc_prom:.1f}, patrones_modernos={has_modern}")

    # MODP — Prácticas modernas de programación
    if n_dirs >= 5 and n_comp >= 5:
        agregar("MODP", "Alto", 0.91, f"Arquitectura modular ({n_dirs} dirs, {n_comp} componentes)")
    elif n_dirs >= 3:
        agregar("MODP", "Nominal", 1.00, f"{n_dirs} directorios detectados")
    else:
        agregar("MODP", "Bajo", 1.10, "Estructura poco modular")

    # TOOL — Herramientas de software
    tool_mult = 1.00
    tool_nivel = "Nominal"
    pkg_path = os.path.join(carpeta, 'package.json')
    if os.path.exists(pkg_path):
        try:
            with open(pkg_path, 'r', encoding='utf-8', errors='ignore') as fh:
                pkg = json.load(fh)
            dev_deps = list(pkg.get('devDependencies', {}).keys())
            tools_presentes = [t for t in dev_deps
                               if any(x in t for x in
                                      ['eslint', 'prettier', 'vite', 'webpack',
                                       'jest', 'vitest', 'typescript', 'babel'])]
            n_tools = len(tools_presentes)
            if n_tools >= 4:
                tool_mult, tool_nivel = 0.83, "Muy alto"
            elif n_tools >= 2:
                tool_mult, tool_nivel = 0.91, "Alto"
            agregar("TOOL", tool_nivel, tool_mult, f"Herramientas: {', '.join(tools_presentes[:4])}")
        except Exception:
            agregar("TOOL", "Nominal", 1.00, "package.json sin herramientas identificadas")
    else:
        agregar("TOOL", "Nominal", 1.00, "No se encontró package.json")

    # LEXP — Experiencia en lenguaje
    has_ts = bool(re.search(r'\.tsx?$', "\n".join(archivos.keys())))
    has_hooks = bool(re.search(r'useState|useEffect|useContext|useRef', todo))
    if has_ts and has_hooks:
        agregar("LEXP", "Alto", 0.95, "TypeScript + React Hooks detectados (stack moderno)")
    elif has_hooks:
        agregar("LEXP", "Nominal", 1.00, "React Hooks detectados")
    else:
        agregar("LEXP", "Bajo", 1.07, "Stack básico detectado")

    # AEXP — Experiencia en la aplicación (inferida del dominio)
    has_domain_logic = bool(re.search(
        r'bicicleta|robo|GPS|tracker|usuario|perfil|admin', todo, re.IGNORECASE
    ))
    agregar("AEXP", "Nominal" if has_domain_logic else "Bajo",
            1.00 if has_domain_logic else 1.13,
            "Dominio de aplicación detectado en el código" if has_domain_logic else "Dominio genérico")

    # VEXP — Experiencia en máquina virtual
    agregar("VEXP", "Nominal", 1.00, "Entorno web estándar (navegador)")

    # VIRT — Volatilidad de máquina virtual
    agregar("VIRT", "Nominal", 1.00, "Plataforma web estable")

    # TIME — Restricción de tiempo de ejecución
    agregar("TIME", "Nominal", 1.00, "Sin restricciones de tiempo de respuesta detectadas")

    # STOR — Restricción de almacenamiento
    agregar("STOR", "Nominal", 1.00, "Sin restricciones de almacenamiento detectadas")

    # TURN — Tiempo de respuesta del computador
    agregar("TURN", "Nominal", 1.00, "Entorno de desarrollo web estándar")

    # SCED — Restricción de agenda
    agregar("SCED", "Nominal", 1.00, "Sin restricciones de agenda detectadas en el código")

    # Calcular EAF total
    eaf_total = 1.0
    for v in detalle_eaf.values():
        eaf_total *= v["multiplicador"]

    return round(eaf_total, 6), detalle_eaf


# ─────────────────────────────────────────────────────────────────
#  CÁLCULO COCOMO 81
# ─────────────────────────────────────────────────────────────────

def calcular_cocomo(sloc, modo_nombre, eaf):
    m = MODOS[modo_nombre]
    kloc = sloc / 1000.0
    a, b, c, d = m["a"], m["b"], m["c"], m["d"]

    E_nominal  = round(a * (kloc ** b), 2)
    E_ajustado = round(E_nominal * eaf, 2)
    TDEV       = round(c * (E_ajustado ** d), 2)
    PN         = round(E_ajustado / TDEV, 2) if TDEV > 0 else 0
    PROD       = round(sloc / E_ajustado, 0) if E_ajustado > 0 else 0

    return {
        "KLOC": round(kloc, 4),
        "EAF": round(eaf, 6),
        "esfuerzo_nominal_PM": E_nominal,
        "esfuerzo_ajustado_PM": E_ajustado,
        "TDEV_meses": TDEV,
        "personal_necesario": PN,
        "productividad_SLOC_PM": PROD,
    }


# ─────────────────────────────────────────────────────────────────
#  IMPRIMIR REPORTE
# ─────────────────────────────────────────────────────────────────

def imprimir_reporte(sloc, modo_nombre, modo_razon, metricas, eaf_detalle):
    m = MODOS[modo_nombre]
    print("\n" + "=" * 64)
    print("  ESTIMACIÓN COCOMO 81  (Automático)")
    print("=" * 64)

    print(f"\n  Modo auto-detectado : {modo_nombre}")
    print(f"  Razón               : {modo_razon}")
    print(f"  Parámetros          : a={m['a']}  b={m['b']}  c={m['c']}  d={m['d']}")
    print(f"  SLOC                : {sloc:,}")
    print(f"  KLOC                : {metricas['KLOC']:.4f}")
    print(f"  EAF total           : {metricas['EAF']:.4f}")

    print(f"\n  ── FACTORES DE COSTO EAF (15 factores) ────────────")
    print(f"  {'Factor':<50} {'Nivel':<12} {'Mult':>6}")
    print("  " + "─" * 70)
    for nombre, d in eaf_detalle.items():
        print(f"  {nombre:<50} {d['nivel']:<12} {d['multiplicador']:>6.2f}")
        print(f"    ↳ {d['justificacion']}")

    print(f"\n  ── RESULTADOS ──────────────────────────────────────")
    print(f"  Esfuerzo Nominal  : {metricas['esfuerzo_nominal_PM']:>10.2f}  Person-Months")
    print(f"  Esfuerzo Ajustado : {metricas['esfuerzo_ajustado_PM']:>10.2f}  Person-Months (×EAF)")
    print(f"  Tiempo Desarrollo : {metricas['TDEV_meses']:>10.2f}  Meses")
    print(f"  Personal Necesario: {metricas['personal_necesario']:>10.2f}  Personas")
    print(f"  Productividad     : {metricas['productividad_SLOC_PM']:>10.0f}  SLOC/Person-Month")
    print("\n" + "=" * 64)


# ─────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────

def main():
    print("=" * 64)
    print("  SCRIPT 3 — ESTIMADOR COCOMO 81  (AUTOMÁTICO)")
    print("  Auditoría de Calidad Local")
    print("=" * 64)

    carpeta = seleccionar_carpeta()
    if not carpeta:
        print("\n[!] No se seleccionó carpeta. Saliendo...")
        return

    print(f"\n[OK] Proyecto: {carpeta}")

    # Cargar datos acumulados de Scripts 1 y 2
    datos_json = cargar_json()
    s1 = datos_json.get("script1_complejidad", {})

    # Obtener SLOC
    sloc = s1.get("totales", {}).get("sloc_total", 0)
    if sloc > 0:
        print(f"[OK] SLOC leído del Script 1: {sloc:,}")
    else:
        print("[i] Script 1 no encontrado. Contando SLOC directamente...")
        sloc = contar_sloc_directo(carpeta)
        print(f"[OK] SLOC contado: {sloc:,}")

    if sloc == 0:
        print("[!] No se encontraron líneas de código. Verifica la carpeta.")
        return

    print("\n  Leyendo archivos fuente para análisis EAF...")
    archivos = leer_archivos_fuente(carpeta)
    print(f"  {len(archivos)} archivos leídos")

    # Auto-detectar modo
    kloc = sloc / 1000.0
    modo_nombre, modo_razon = detectar_modo(kloc, archivos, carpeta)
    print(f"\n[OK] Modo COCOMO auto-detectado: {modo_nombre}")
    print(f"     {modo_razon}")

    # Auto-calcular EAF
    print("\n  Calculando factores de costo EAF desde el código...")
    eaf, eaf_detalle = detectar_eaf(archivos, carpeta, datos_json)
    print(f"[OK] EAF calculado: {eaf:.4f}")

    # Calcular COCOMO
    metricas = calcular_cocomo(sloc, modo_nombre, eaf)

    imprimir_reporte(sloc, modo_nombre, modo_razon, metricas, eaf_detalle)

    # Persistir
    os.makedirs("/home/leonidas/Documentos/auditoria_calidad", exist_ok=True)
    datos_json["script3_cocomo81"] = {
        "carpeta_proyecto": carpeta,
        "fecha_analisis": datetime.now().isoformat(),
        "modo_cocomo": modo_nombre,
        "razon_modo": modo_razon,
        "SLOC": sloc,
        "parametros_modelo": {
            "a": MODOS[modo_nombre]["a"], "b": MODOS[modo_nombre]["b"],
            "c": MODOS[modo_nombre]["c"], "d": MODOS[modo_nombre]["d"],
        },
        "factores_costo_EAF": eaf_detalle,
        "metricas": metricas,
    }

    with open(RUTA_JSON, 'w', encoding='utf-8') as fh:
        json.dump(datos_json, fh, ensure_ascii=False, indent=2)

    print(f"\n[OK] Resultados guardados en: {RUTA_JSON}")
    print("\nPresione ENTER para salir...")
    input()


if __name__ == "__main__":
    main()
