#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script 2: Calculadora AUTOMÁTICA de Puntos de Función (IFPUG) e ISO 25010
Analiza el código fuente y deriva todas las métricas sin intervención manual.
"""

import os
import re
import json
import tkinter as tk
from tkinter import filedialog
from datetime import datetime

EXTENSIONES = {'.js', '.jsx', '.ts', '.tsx', '.html', '.vue', '.py'}
EXCLUIR_DIRS = {'node_modules', '.git', 'dist', 'build', '__pycache__',
                'venv', '.venv', 'coverage', '.next', 'out', '.cache'}

PESOS = {
    "EI":  {"Simple": 3, "Media": 4, "Compleja": 6},
    "EO":  {"Simple": 4, "Media": 5, "Compleja": 7},
    "EQ":  {"Simple": 3, "Media": 4, "Compleja": 6},
    "EIF": {"Simple": 5, "Media": 7, "Compleja": 10},
    "ILF": {"Simple": 7, "Media": 10, "Compleja": 15},
}

ESCALA = {1: "Deficiente", 2: "Regular", 3: "Aceptable", 4: "Bueno", 5: "Excelente"}
BARRA  = {1: "█░░░░", 2: "██░░░", 3: "███░░", 4: "████░", 5: "█████"}


def seleccionar_carpeta():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    carpeta = filedialog.askdirectory(title="Seleccione la carpeta del proyecto a auditar")
    root.destroy()
    return carpeta


def leer_fuentes(carpeta):
    """Retorna {ruta_relativa: contenido} de todos los archivos fuente."""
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
#  DETECCIÓN DE COMPONENTES FUNCIONALES
# ─────────────────────────────────────────────────────────────────

def detectar_EI(archivos):
    """
    EI — Entradas Externas: formularios, submit handlers, mutaciones POST/PUT/DELETE.
    Complejidad por número de campos de entrada detectados en el mismo archivo.
    """
    eis = []
    for rel, code in archivos.items():
        nombre = os.path.basename(rel)

        # submit handlers (handleSubmit, onSubmit, handleLogin, etc.)
        handlers = re.findall(
            r'(?:const|function|async function)\s+(handle\w*[Ss]ubmit|on\w*[Ss]ubmit|submit\w*)\s*[=\(]',
            code
        )
        # <form ... onSubmit
        forms = re.findall(r'<form\b[^>]*onSubmit\s*=', code, re.IGNORECASE)
        # POST / PUT / PATCH / DELETE fetch
        mutaciones = re.findall(
            r"fetch\s*\([^,)]+,\s*\{[^{}]*method\s*:\s*['\"](?:POST|PUT|PATCH|DELETE)['\"]",
            code, re.IGNORECASE | re.DOTALL
        )

        n_ei = max(len(handlers), len(forms), len(mutaciones))
        if n_ei == 0:
            continue

        # Campos de entrada en el archivo
        n_inputs = len(re.findall(
            r'<(?:input|Input|textarea|Textarea|select|Select)\b(?![^>]*type\s*=\s*[\'"](?:hidden|submit|button|reset)[\'"])',
            code, re.IGNORECASE
        ))

        campos_por_ei = n_inputs / max(n_ei, 1)
        complejidad = "Compleja" if campos_por_ei > 8 else ("Media" if campos_por_ei > 3 else "Simple")

        for i in range(n_ei):
            nombre_ei = handlers[i] if i < len(handlers) else f"form_{i+1}"
            eis.append({"nombre": nombre_ei, "archivo": nombre,
                        "campos": n_inputs, "complejidad": complejidad})
    return eis


def detectar_EO(archivos):
    """
    EO — Salidas Externas: tablas, dashboards, listas renderizadas, gráficas, exportaciones.
    """
    eos = []
    for rel, code in archivos.items():
        nombre = os.path.basename(rel)

        tablas   = len(re.findall(r'<(?:Table|table)\b', code))
        maps_jsx = len(re.findall(r'\.\bmap\b\s*\(\s*(?:\(?[\w,\s]+\)?\s*=>)', code))
        es_dash  = bool(re.search(r'Dashboard|dashboard|Reporte|reporte|Panel\b|Report\b', code))
        es_chart = bool(re.search(r'Chart|Graph|recharts|d3\.|echarts|ApexChart', code, re.IGNORECASE))
        exporta  = bool(re.search(r'download|export|\.pdf|\.csv|\.xlsx', code, re.IGNORECASE))
        toast    = bool(re.search(r'useToast|toast\(|addToast|showToast', code, re.IGNORECASE))

        if tablas == 0 and maps_jsx < 2 and not es_dash and not es_chart:
            if toast:
                eos.append({"nombre": f"Notificaciones/{nombre}", "archivo": nombre,
                            "complejidad": "Simple"})
            continue

        complejidad = ("Compleja" if (tablas >= 2 or es_chart or (es_dash and maps_jsx >= 3))
                       else ("Media" if (tablas == 1 or maps_jsx >= 2 or es_dash)
                             else "Simple"))

        eos.append({"nombre": nombre, "archivo": nombre, "tablas": tablas,
                    "listas": maps_jsx, "dashboard": es_dash,
                    "chart": es_chart, "exporta": exporta,
                    "complejidad": complejidad})
    return eos


def detectar_EQ(archivos):
    """
    EQ — Consultas Externas: GET requests, useEffect con fetch, búsquedas/filtros.
    """
    eqs = []
    vistos = set()
    for rel, code in archivos.items():
        nombre = os.path.basename(rel)

        # fetch sin method explícito = GET implícito
        gets_impl = re.findall(
            r"fetch\s*\(`?\$?\{?(?:\w+)?\}?/?([^`'\"\s,)]{3,})`?(?:\s*\)|\s*,\s*\{[^}]*\bGET\b)",
            code
        )
        # useEffect que contiene fetch (carga inicial de datos)
        ue_fetch = len(re.findall(
            r'useEffect\s*\(.*?fetch\s*\(',
            code, re.DOTALL
        ))
        busqueda = bool(re.search(r'\b(?:search|buscar|filter|filtrar|query)\b\s*[=:(]',
                                  code, re.IGNORECASE))

        n = max(len(gets_impl), ue_fetch, 1 if busqueda else 0)
        if n == 0:
            continue

        nuevos = [ep for ep in gets_impl if ep not in vistos]
        vistos.update(gets_impl)

        complejidad = "Media" if (n > 2 or busqueda) else "Simple"
        for ep in (nuevos[:3] if nuevos else [f"query/{nombre}"]):
            eqs.append({"endpoint": ep, "archivo": nombre,
                        "busqueda": busqueda, "complejidad": complejidad})
    return eqs


def detectar_EIF(archivos, carpeta):
    """
    EIF — Interfaces Externas: APIs REST, WebSockets, servicios de terceros.
    """
    dominios = set()
    tiene_socket = False

    for rel, code in archivos.items():
        # URLs HTTP externas
        for dom in re.findall(r'https?://([a-zA-Z0-9._-]+\.[a-zA-Z]{2,})', code):
            if not any(x in dom for x in ['localhost', '127.0.0.1', 'fonts.goo',
                                           'fonts.gst', 'schema.org', 'w3.org', 'cdn.']):
                dominios.add(dom)
        # Socket.io o WebSocket
        if re.search(r'\bio\s*\([^)]+\)|new\s+WebSocket\s*\(', code):
            tiene_socket = True
        # Variable de entorno de API
        if re.search(r'(?:VITE_|REACT_APP_|NEXT_PUBLIC_)\w*(?:URL|API|HOST)', code):
            dominios.add('__API_REST_backend__')

    # Leer .env para URLs
    for env in ['.env', '.env.local', '.env.production']:
        path = os.path.join(carpeta, env)
        if os.path.exists(path):
            try:
                with open(path, 'r', errors='ignore') as fh:
                    for line in fh:
                        for dom in re.findall(r'https?://([a-zA-Z0-9._-]+)', line):
                            dominios.add(dom)
            except Exception:
                pass

    eifs = []
    for dom in dominios:
        label = "API Backend REST" if dom == '__API_REST_backend__' else dom
        eifs.append({"interfaz": label, "complejidad": "Media"})
    if tiene_socket:
        eifs.append({"interfaz": "Socket.io / WebSocket (tiempo real)", "complejidad": "Media"})
    return eifs


def detectar_ILF(archivos):
    """
    ILF — Archivos Lógicos Internos: React Contexts, estados de entidades, modelos de datos.
    """
    ilfs = []
    vistos = set()

    for rel, code in archivos.items():
        nombre = os.path.basename(rel)

        # createContext o XxxContext =
        for ctx in re.findall(r'createContext\s*\(|const\s+(\w+Context)\s*=', code):
            if ctx and ctx not in vistos:
                vistos.add(ctx)
                ilfs.append({"entidad": ctx, "archivo": nombre, "complejidad": "Media"})

        # useState con array vacío → lista de entidades
        for st in re.findall(
            r'const\s+\[(\w{3,}),\s*set\w+\]\s*=\s*useState\s*\(\s*\[\s*\]', code
        ):
            if st not in vistos:
                vistos.add(st)
                ilfs.append({"entidad": f"Lista:{st}", "archivo": nombre, "complejidad": "Simple"})

        # Endpoints de API revelan entidades (ej: /biciletas → entidad bicicletas)
        for ep in re.findall(r'/(?:api/)?([a-z][a-z_]{2,})(?:[/?`\'\"])', code):
            if ep not in {'api', 'auth', 'login', 'logout', 'register', 'src',
                          'assets', 'public', 'static'} and ep not in vistos:
                vistos.add(ep)
                ilfs.append({"entidad": f"Entidad:{ep}", "archivo": nombre, "complejidad": "Simple"})
    return ilfs


# ─────────────────────────────────────────────────────────────────
#  CÁLCULO UFP Y VAF
# ─────────────────────────────────────────────────────────────────

def calcular_UFP(eis, eos, eqs, eifs, ilfs):
    def sumar(items, tipo):
        cnt = {"Simple": 0, "Media": 0, "Compleja": 0}
        total = 0
        for item in items:
            c = item.get("complejidad", "Media")
            cnt[c] += 1
            total += PESOS[tipo][c]
        return total, cnt

    ei_t, ei_c = sumar(eis, "EI")
    eo_t, eo_c = sumar(eos, "EO")
    eq_t, eq_c = sumar(eqs, "EQ")
    eif_t, eif_c = sumar(eifs, "EIF")
    ilf_t, ilf_c = sumar(ilfs, "ILF")

    UFP = ei_t + eo_t + eq_t + eif_t + ilf_t
    detalle = {
        "EI":  {"conteo": ei_c,  "total_ponderado": ei_t},
        "EO":  {"conteo": eo_c,  "total_ponderado": eo_t},
        "EQ":  {"conteo": eq_c,  "total_ponderado": eq_t},
        "EIF": {"conteo": eif_c, "total_ponderado": eif_t},
        "ILF": {"conteo": ilf_c, "total_ponderado": ilf_t},
    }
    return UFP, detalle


def calcular_VAF(archivos, carpeta):
    """
    Calcula el VAF (Factor de Ajuste de Valor) de forma automática
    derivando las 14 características GSC del análisis del código.
    """
    todo = "\n".join(archivos.values())

    def raiz(nombre):
        return os.path.join(carpeta, nombre)

    gsc = {}

    # 1. Comunicación de datos
    gsc["Comunicación de datos"] = (
        4 if re.search(r'fetch\s*\(|axios\.|io\(|WebSocket', todo) else 1
    )

    # 2. Procesamiento distribuido
    gsc["Procesamiento distribuido"] = (
        3 if re.search(r'API_BASE_URL|API_URL|VITE_\w+URL|REACT_APP_\w+URL', todo) else 1
    )

    # 3. Rendimiento
    gsc["Rendimiento"] = (
        4 if re.search(r'useMemo|useCallback|React\.memo|lazy\(|Suspense', todo) else 2
    )

    # 4. Configuración del equipo
    gsc["Configuración del equipo"] = (
        3 if re.search(r'\bGPS\b|\bsensor\b|\bBluetooth\b|\bhardware\b', todo, re.IGNORECASE) else 2
    )

    # 5. Tasa de transacciones
    n_fetch = len(re.findall(r'\bfetch\s*\(', todo))
    gsc["Tasa de transacciones"] = min(5, max(1, n_fetch // 3 + 1))

    # 6. Entrada de datos en línea
    n_forms = len(re.findall(r'onSubmit|handleSubmit', todo))
    gsc["Entrada de datos en línea"] = min(5, max(2, n_forms))

    # 7. Eficiencia del usuario final
    ui_lib = bool(re.search(r'tailwind|framer-motion|shadcn|chakra|material', todo, re.IGNORECASE))
    accesib = bool(re.search(r'aria-|tabIndex|role=', todo))
    gsc["Eficiencia del usuario final"] = 4 if (ui_lib and accesib) else (3 if ui_lib else 2)

    # 8. Actualización en línea
    gsc["Actualización en línea"] = (
        4 if re.search(r'socket\.io|WebSocket|EventSource', todo, re.IGNORECASE) else 2
    )

    # 9. Procesamiento complejo
    gsc["Procesamiento complejo"] = (
        3 if re.search(r'encrypt|decrypt|hash\(|algoritm|transform\w*\(|calcul', todo, re.IGNORECASE) else 2
    )

    # 10. Reusabilidad
    n_comp = sum(1 for f in archivos if 'component' in f.lower())
    gsc["Reusabilidad"] = min(5, max(1, n_comp // 2 + 1))

    # 11. Facilidad de instalación
    tiene_pkg = os.path.exists(raiz('package.json')) or os.path.exists(raiz('requirements.txt'))
    gsc["Facilidad de instalación"] = 3 if tiene_pkg else 2

    # 12. Facilidad de operación
    gsc["Facilidad de operación"] = (
        3 if re.search(r'\bcatch\b|\bErrorBoundary\b|fallback', todo, re.IGNORECASE) else 2
    )

    # 13. Múltiples sitios
    gsc["Múltiples sitios"] = (
        3 if re.search(r'i18n|locale|translate|process\.env|VITE_', todo, re.IGNORECASE) else 2
    )

    # 14. Facilidad de cambios
    n_dirs = len(set(os.path.dirname(f) for f in archivos))
    gsc["Facilidad de cambios"] = min(5, max(1, n_dirs // 2))

    suma = sum(gsc.values())
    vaf = round(0.65 + 0.01 * suma, 4)
    return vaf, suma, gsc


# ─────────────────────────────────────────────────────────────────
#  ISO 25010 AUTOMÁTICO
# ─────────────────────────────────────────────────────────────────

def evaluar_iso25010(archivos, carpeta, metricas_s1=None):
    """
    Evalúa los 8 atributos ISO 25010 derivando puntuaciones
    directamente del análisis del código fuente y métricas del Script 1.
    """
    todo = "\n".join(archivos.values())

    # ── Indicadores ─────────────────────────────────────────────
    n_paginas    = sum(1 for f in archivos if re.search(r'[Pp]age[./]', f))
    n_componentes = sum(1 for f in archivos if 'component' in f.lower())
    n_dirs       = len(set(os.path.dirname(f) for f in archivos))

    try_catch    = len(re.findall(r'\btry\s*\{', todo))
    err_handlers = len(re.findall(r'\.catch\s*\(|onError\s*=|ErrorBoundary', todo))

    has_auth     = bool(re.search(r'AuthContext|useAuth|jwt|bearer', todo, re.IGNORECASE))
    has_ls_auth  = bool(re.search(r"localStorage\.\w+\(['\"][^'\"]*(?:token|user|auth)", todo, re.IGNORECASE))
    has_https    = bool(re.search(r'https://', todo))
    has_valid    = bool(re.search(r'required|minLength|maxLength|pattern=|validate|zod|yup', todo, re.IGNORECASE))
    has_csrf     = bool(re.search(r'csrf|xsrf|_token', todo, re.IGNORECASE))

    has_resp     = bool(re.search(r'sm:|md:|lg:|@media|responsive', todo))
    has_anim     = bool(re.search(r'motion\.|framer|transition:|animate', todo, re.IGNORECASE))
    has_ui       = bool(re.search(r'tailwind|shadcn|chakra|material|antd|bootstrap', todo, re.IGNORECASE))
    has_a11y     = bool(re.search(r'aria-|role=|tabIndex', todo))

    has_lazy     = bool(re.search(r'React\.lazy|lazy\(|Suspense', todo))
    has_memo     = bool(re.search(r'useMemo|useCallback|React\.memo', todo))
    has_ws       = bool(re.search(r'socket\.io|WebSocket|io\(', todo))
    has_async    = bool(re.search(r'async\s+\w+|await\s+\w+', todo))

    has_tests    = bool(re.search(r'describe\s*\(|it\s*\(|test\s*\(|expect\s*\(', todo))
    has_docker   = (os.path.exists(os.path.join(carpeta, 'Dockerfile')) or
                    os.path.exists(os.path.join(carpeta, 'docker-compose.yml')))
    has_env      = os.path.exists(os.path.join(carpeta, '.env'))
    has_ci       = any(os.path.exists(os.path.join(carpeta, f))
                       for f in ['.github', '.gitlab-ci.yml', 'Jenkinsfile'])

    cc_prom = 3.0
    if metricas_s1:
        fns = metricas_s1.get("funciones_js", [])
        if fns:
            cc_prom = sum(f["complejidad_ciclomatica"] for f in fns) / len(fns)

    scores = {}
    just   = {}

    # 1. Adecuación Funcional
    feat = n_paginas + sum([has_auth, has_ws, has_valid, bool(n_componentes >= 5)])
    s = 1 if feat < 2 else (2 if feat < 3 else (3 if feat < 5 else (4 if feat < 8 else 5)))
    scores["Adecuación Funcional"] = s
    just["Adecuación Funcional"] = (
        f"{n_paginas} páginas, {n_componentes} componentes, auth={has_auth}, "
        f"realtime={has_ws}, validación={has_valid}"
    )

    # 2. Eficiencia de Desempeño
    s = 3
    if has_lazy: s = min(5, s + 1)
    if has_memo: s = min(5, s + 1)
    if not has_async: s = max(1, s - 1)
    scores["Eficiencia de Desempeño"] = s
    just["Eficiencia de Desempeño"] = (
        f"lazy={has_lazy}, memoización={has_memo}, async/await={has_async}, websocket={has_ws}"
    )

    # 3. Compatibilidad
    s = 2 + (1 if has_https else 0) + (1 if has_resp else 0)
    scores["Compatibilidad"] = min(5, s)
    just["Compatibilidad"] = f"HTTPS={has_https}, diseño_responsive={has_resp}"

    # 4. Usabilidad
    s = 2 + (1 if has_ui else 0) + (1 if has_resp else 0)
    if has_anim: s = min(5, s + 1)
    if has_a11y: s = min(5, s + 1)
    scores["Usabilidad"] = min(5, s)
    just["Usabilidad"] = (
        f"UI_library={has_ui}, responsive={has_resp}, "
        f"animaciones={has_anim}, accesibilidad={has_a11y}"
    )

    # 5. Fiabilidad
    total_err = try_catch + err_handlers
    s = 1 if total_err == 0 else (2 if total_err < 3 else (3 if total_err < 6 else 4))
    if has_valid: s = min(5, s + 1)
    if has_tests: s = min(5, s + 1)
    scores["Fiabilidad"] = s
    just["Fiabilidad"] = (
        f"try/catch={try_catch}, error_handlers={err_handlers}, "
        f"validación={has_valid}, tests={has_tests}"
    )

    # 6. Seguridad
    s = 3
    if has_https: s = min(5, s + 1)
    if has_valid: s = min(5, s + 0.5)
    if has_csrf:  s = min(5, s + 0.5)
    if has_ls_auth: s = max(1, s - 1)   # localStorage para auth = penalización
    scores["Seguridad"] = round(s)
    just["Seguridad"] = (
        f"HTTPS={has_https}, localStorage_auth={has_ls_auth}, "
        f"validación_entrada={has_valid}, CSRF={has_csrf}"
    )

    # 7. Mantenibilidad
    s = 2
    if n_dirs >= 4:     s = min(5, s + 1)
    if n_componentes >= 5: s = min(5, s + 1)
    if cc_prom <= 5:    s = min(5, s + 1)
    elif cc_prom > 10:  s = max(1, s - 1)
    if has_tests:       s = min(5, s + 1)
    scores["Mantenibilidad"] = min(5, s)
    just["Mantenibilidad"] = (
        f"directorios={n_dirs}, componentes={n_componentes}, "
        f"CC_promedio={cc_prom:.1f}, tests={has_tests}"
    )

    # 8. Portabilidad
    s = 2 + (1 if has_resp else 0) + (1 if has_docker else 0)
    if has_env: s = min(5, s + 0.5)
    if has_ci:  s = min(5, s + 0.5)
    scores["Portabilidad"] = min(5, round(s))
    just["Portabilidad"] = (
        f"responsive={has_resp}, Docker={has_docker}, "
        f"env_config={has_env}, CI/CD={has_ci}"
    )

    promedio = round(sum(scores.values()) / len(scores), 2)
    nivel = ("EXCELENTE" if promedio >= 4.5 else
             "BUENO"     if promedio >= 3.5 else
             "ACEPTABLE" if promedio >= 2.5 else
             "REGULAR"   if promedio >= 1.5 else "DEFICIENTE")

    return scores, just, promedio, nivel


# ─────────────────────────────────────────────────────────────────
#  IMPRIMIR REPORTE
# ─────────────────────────────────────────────────────────────────

def imprimir_reporte(eis, eos, eqs, eifs, ilfs,
                     UFP, detalle, VAF, gsc_suma, FP_adj,
                     iso_scores, iso_just, iso_prom, iso_nivel):

    def mostrar_componente(etiqueta, items, tipo):
        d = detalle[tipo]
        cnt = d["conteo"]
        print(f"\n  {etiqueta}")
        print(f"    Simple={cnt['Simple']}  Media={cnt['Media']}  Compleja={cnt['Compleja']}"
              f"  →  {d['total_ponderado']} UFP")
        for item in items[:4]:
            n = (item.get("nombre") or item.get("interfaz") or
                 item.get("entidad") or item.get("endpoint") or "?")
            print(f"      • {n[:52]:<52} [{item.get('complejidad','?')}]")
        if len(items) > 4:
            print(f"      ... +{len(items)-4} más")

    print("\n" + "=" * 64)
    print("  REPORTE — PUNTOS DE FUNCIÓN e ISO 25010  (Automático)")
    print("=" * 64)

    print("\n  ── PUNTOS DE FUNCIÓN IFPUG ─────────────────────────")
    mostrar_componente("EI  — Entradas Externas  (Formularios/POST)", eis,  "EI")
    mostrar_componente("EO  — Salidas Externas   (Tablas/Dashboards)", eos, "EO")
    mostrar_componente("EQ  — Consultas Externas (GET/Búsquedas)",    eqs,  "EQ")
    mostrar_componente("EIF — Interfaces Externas (APIs/WebSockets)", eifs, "EIF")
    mostrar_componente("ILF — Archivos Lógicos Internos",            ilfs,  "ILF")

    print(f"\n  {'─'*46}")
    print(f"  {'UFP (sin ajustar)':<40} {UFP:>6}")
    print(f"  {'VAF  (ΣGSCi=' + str(gsc_suma) + ', rango 0.65–1.35)':<40} {VAF:>6.4f}")
    print(f"  {'FP Ajustados':<40} {FP_adj:>6.2f}")

    print(f"\n  ── ISO 25010 ────────────────────────────────────────")
    print(f"  {'Característica':<30} {'Barra':>7}  {'Cal':>3}  Nivel  /  Evidencia del código")
    print("  " + "─" * 62)
    for nombre, sc in iso_scores.items():
        print(f"  {nombre:<30} {BARRA[sc]:>7}  {sc:>3}  {ESCALA[sc]}")
        print(f"    ↳ {iso_just[nombre]}")
    print("  " + "─" * 62)
    print(f"  {'Promedio  /  Nivel Global':<30} {'':>7}  {iso_prom:>3.2f}  {iso_nivel}")
    print("\n" + "=" * 64)


# ─────────────────────────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────────────────────────

def main():
    print("=" * 64)
    print("  SCRIPT 2 — PUNTOS DE FUNCIÓN e ISO 25010  (AUTOMÁTICO)")
    print("  Auditoría de Calidad Local")
    print("=" * 64)

    carpeta = seleccionar_carpeta()
    if not carpeta:
        print("\n[!] No se seleccionó carpeta. Saliendo...")
        return

    print(f"\n[OK] Proyecto: {carpeta}")

    # Leer datos del Script 1 si existen
    metricas_s1 = None
    ruta_json = "/home/leonidas/Documentos/auditoria_calidad/resultados_auditoria.json"
    if os.path.exists(ruta_json):
        try:
            with open(ruta_json, 'r', encoding='utf-8') as fh:
                metricas_s1 = json.load(fh).get("script1_complejidad")
            if metricas_s1:
                print("[OK] Datos del Script 1 cargados (usados en ISO 25010)")
        except Exception:
            pass

    print("\n  Leyendo archivos fuente...")
    archivos = leer_fuentes(carpeta)
    print(f"  {len(archivos)} archivos analizados\n")

    print("  Detectando componentes funcionales (FP)...")
    eis  = detectar_EI(archivos)
    eos  = detectar_EO(archivos)
    eqs  = detectar_EQ(archivos)
    eifs = detectar_EIF(archivos, carpeta)
    ilfs = detectar_ILF(archivos)

    UFP, detalle = calcular_UFP(eis, eos, eqs, eifs, ilfs)
    VAF, gsc_suma, gsc_vals = calcular_VAF(archivos, carpeta)
    FP_adj = round(UFP * VAF, 2)

    print("  Evaluando ISO 25010 desde el código...")
    iso_scores, iso_just, iso_prom, iso_nivel = evaluar_iso25010(archivos, carpeta, metricas_s1)

    imprimir_reporte(eis, eos, eqs, eifs, ilfs,
                     UFP, detalle, VAF, gsc_suma, FP_adj,
                     iso_scores, iso_just, iso_prom, iso_nivel)

    # ── Persistir ──────────────────────────────────────────────
    os.makedirs("/home/leonidas/Documentos/auditoria_calidad", exist_ok=True)
    datos = {}
    if os.path.exists(ruta_json):
        try:
            with open(ruta_json, 'r', encoding='utf-8') as fh:
                datos = json.load(fh)
        except Exception:
            pass

    datos["script2_puntos_funcion_iso25010"] = {
        "carpeta_proyecto": carpeta,
        "fecha_analisis": datetime.now().isoformat(),
        "archivos_analizados": len(archivos),
        "puntos_de_funcion": {
            "componentes": {
                t: {"items": lst, "detalle": detalle[t]}
                for t, lst in [("EI", eis), ("EO", eos), ("EQ", eqs),
                               ("EIF", eifs), ("ILF", ilfs)]
            },
            "UFP_sin_ajustar": UFP,
            "GSC_suma": gsc_suma,
            "GSC_valores": gsc_vals,
            "VAF": VAF,
            "FP_ajustados": FP_adj,
        },
        "iso_25010": {
            "calificaciones": {
                k: {"calificacion": v, "nivel": ESCALA[v], "justificacion": iso_just[k]}
                for k, v in iso_scores.items()
            },
            "promedio_general": iso_prom,
            "nivel_calidad_global": iso_nivel,
        },
    }

    with open(ruta_json, 'w', encoding='utf-8') as fh:
        json.dump(datos, fh, ensure_ascii=False, indent=2)

    print(f"\n[OK] Resultados guardados en: {ruta_json}")
    print("\nPresione ENTER para salir...")
    input()


if __name__ == "__main__":
    main()
