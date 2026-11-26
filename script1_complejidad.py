#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script 1: Extractor de Tamaño y Complejidad (HTML, CSS, JS, JSX, TS, TSX)
Auditoría de Calidad Local — Análisis estático automático
"""

import os
import re
import json
import tkinter as tk
from tkinter import filedialog
from datetime import datetime

EXTENSIONES = {'.html', '.css', '.js', '.jsx', '.ts', '.tsx'}
EXCLUIR_DIRS = {'node_modules', '.git', 'dist', 'build', '__pycache__',
                '.venv', 'venv', 'coverage', '.next', 'out', '.cache'}


def seleccionar_carpeta():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    carpeta = filedialog.askdirectory(title="Seleccione la carpeta del proyecto a auditar")
    root.destroy()
    return carpeta


def contar_loc_sloc(filepath, ext):
    loc = 0
    sloc = 0
    en_bloque = False
    try:
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            lines = f.readlines()
        loc = len(lines)

        for line in lines:
            s = line.strip()
            if not s:
                continue

            if ext in ('.js', '.jsx', '.ts', '.tsx'):
                if not en_bloque and '/*' in s and '*/' in s:
                    clean = re.sub(r'/\*.*?\*/', '', s).strip()
                    if clean and not clean.startswith('//'):
                        sloc += 1
                    continue
                if not en_bloque and '/*' in s:
                    en_bloque = True
                    pre = s[:s.index('/*')].strip()
                    if pre and not pre.startswith('//'):
                        sloc += 1
                    continue
                if en_bloque:
                    if '*/' in s:
                        en_bloque = False
                    continue
                if s.startswith('//'):
                    continue
                sloc += 1

            elif ext == '.css':
                if not en_bloque and '/*' in s and '*/' in s:
                    clean = re.sub(r'/\*.*?\*/', '', s).strip()
                    if clean:
                        sloc += 1
                    continue
                if not en_bloque and '/*' in s:
                    en_bloque = True
                    continue
                if en_bloque:
                    if '*/' in s:
                        en_bloque = False
                    continue
                sloc += 1

            elif ext == '.html':
                if not en_bloque and '<!--' in s and '-->' in s:
                    clean = re.sub(r'<!--.*?-->', '', s, flags=re.DOTALL).strip()
                    if clean:
                        sloc += 1
                    continue
                if not en_bloque and '<!--' in s:
                    en_bloque = True
                    pre = s[:s.index('<!--')].strip()
                    if pre:
                        sloc += 1
                    continue
                if en_bloque:
                    if '-->' in s:
                        en_bloque = False
                    continue
                sloc += 1

    except Exception:
        pass
    return loc, sloc


def calcular_cc(filepath):
    """Complejidad Ciclomática por función en archivos JS/JSX/TS/TSX."""
    funciones = []
    try:
        with open(filepath, 'r', encoding='utf-8', errors='ignore') as f:
            contenido = f.read()

        patron = re.compile(
            r'(?:export\s+)?(?:async\s+)?function\s+(\w+)\s*\([^)]*\)'
            r'|(?:const|let|var)\s+(\w+)\s*=\s*(?:async\s+)?(?:function\s*\([^)]*\)|\([^)]*\)\s*=>)'
            r'|(\w+)\s*:\s*(?:async\s+)?function\s*\([^)]*\)',
            re.MULTILINE,
        )
        decisiones = [
            r'\bif\b', r'\belse\s+if\b', r'\bfor\b', r'\bwhile\b',
            r'\bdo\b', r'\bcase\b', r'\bcatch\b', r'\?\s', r'&&', r'\|\|',
        ]

        for m in patron.finditer(contenido):
            nombre = m.group(1) or m.group(2) or m.group(3) or 'anónima'
            pos = m.start()
            llave = contenido.find('{', m.end() - 1)
            if llave == -1:
                continue
            nivel = 0
            fin = llave
            for i, ch in enumerate(contenido[llave:], llave):
                if ch == '{':
                    nivel += 1
                elif ch == '}':
                    nivel -= 1
                    if nivel == 0:
                        fin = i
                        break
            cuerpo = contenido[llave:fin + 1]
            linea = contenido[:pos].count('\n') + 1
            cc = 1 + sum(len(re.findall(p, cuerpo)) for p in decisiones)
            riesgo = "Alto" if cc > 10 else ("Medio" if cc > 5 else "Bajo")
            funciones.append({
                "nombre": nombre,
                "archivo": os.path.basename(filepath),
                "linea_inicio": linea,
                "complejidad_ciclomatica": cc,
                "nivel_riesgo": riesgo,
            })
    except Exception:
        pass
    return funciones


def analizar_proyecto(carpeta):
    resultado = {
        "carpeta_analizada": carpeta,
        "fecha_analisis": datetime.now().isoformat(),
        "resumen_archivos": {ext: {"archivos": 0, "loc": 0, "sloc": 0} for ext in EXTENSIONES},
        "totales": {"archivos": 0, "loc_total": 0, "sloc_total": 0},
        "funciones_js": [],
        "funciones_alto_riesgo": [],
    }

    print("\n" + "=" * 64)
    print("   ANALIZANDO PROYECTO...")
    print("=" * 64)

    for raiz, dirs, archivos in os.walk(carpeta):
        dirs[:] = [d for d in dirs if d not in EXCLUIR_DIRS]
        for archivo in archivos:
            ext = os.path.splitext(archivo)[1].lower()
            if ext not in EXTENSIONES:
                continue
            ruta = os.path.join(raiz, archivo)
            loc, sloc = contar_loc_sloc(ruta, ext)
            resultado["resumen_archivos"][ext]["archivos"] += 1
            resultado["resumen_archivos"][ext]["loc"] += loc
            resultado["resumen_archivos"][ext]["sloc"] += sloc
            print(f"  + {os.path.relpath(ruta, carpeta)}")
            if ext in ('.js', '.jsx', '.ts', '.tsx'):
                resultado["funciones_js"].extend(calcular_cc(ruta))

    for ext, d in resultado["resumen_archivos"].items():
        resultado["totales"]["archivos"] += d["archivos"]
        resultado["totales"]["loc_total"] += d["loc"]
        resultado["totales"]["sloc_total"] += d["sloc"]

    resultado["funciones_alto_riesgo"] = [
        f for f in resultado["funciones_js"] if f["nivel_riesgo"] in ("Alto", "Medio")
    ]
    return resultado


def imprimir_reporte(r):
    print("\n" + "=" * 64)
    print("   REPORTE — TAMAÑO Y COMPLEJIDAD CICLOMÁTICA")
    print("=" * 64)
    print(f"\n  Proyecto : {r['carpeta_analizada']}")
    print(f"  Fecha    : {r['fecha_analisis'][:19]}\n")

    print(f"  {'Ext':<8} {'Archivos':>8} {'LOC':>8} {'SLOC':>8}")
    print("  " + "-" * 36)
    for ext, d in r["resumen_archivos"].items():
        if d["archivos"] > 0:
            print(f"  {ext:<8} {d['archivos']:>8} {d['loc']:>8} {d['sloc']:>8}")
    t = r["totales"]
    print("  " + "-" * 36)
    print(f"  {'TOTAL':<8} {t['archivos']:>8} {t['loc_total']:>8} {t['sloc_total']:>8}")

    if r["funciones_js"]:
        print(f"\n  COMPLEJIDAD CICLOMÁTICA (JS/JSX/TS/TSX)")
        print(f"  Funciones totales analizadas: {len(r['funciones_js'])}")
        altas = r["funciones_alto_riesgo"]
        if altas:
            print(f"\n  Top funciones de mayor riesgo (CC):")
            print(f"  {'Riesgo':<8} {'CC':>4}  {'Función':<30} Archivo:Línea")
            print("  " + "-" * 62)
            for fn in sorted(altas, key=lambda x: x["complejidad_ciclomatica"], reverse=True)[:15]:
                print(f"  {fn['nivel_riesgo']:<8} {fn['complejidad_ciclomatica']:>4}  "
                      f"{fn['nombre']:<30} {fn['archivo']}:{fn['linea_inicio']}")
        else:
            print("  No se encontraron funciones de riesgo medio o alto.")
    print("\n" + "=" * 64)


def main():
    print("=" * 64)
    print("  SCRIPT 1 — EXTRACTOR DE TAMAÑO Y COMPLEJIDAD")
    print("  Auditoría de Calidad Local")
    print("=" * 64)

    carpeta = seleccionar_carpeta()
    if not carpeta:
        print("\n[!] No se seleccionó carpeta. Saliendo...")
        return

    print(f"\n[OK] Carpeta seleccionada: {carpeta}")
    resultado = analizar_proyecto(carpeta)
    imprimir_reporte(resultado)

    carpeta_salida = "/home/leonidas/Documentos/auditoria_calidad"
    os.makedirs(carpeta_salida, exist_ok=True)
    ruta_json = os.path.join(carpeta_salida, "resultados_auditoria.json")

    datos = {}
    if os.path.exists(ruta_json):
        try:
            with open(ruta_json, 'r', encoding='utf-8') as f:
                datos = json.load(f)
        except Exception:
            pass

    datos["script1_complejidad"] = resultado
    with open(ruta_json, 'w', encoding='utf-8') as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)

    print(f"\n[OK] Resultados guardados en: {ruta_json}")
    print("\nPresione ENTER para salir...")
    input()


if __name__ == "__main__":
    main()
