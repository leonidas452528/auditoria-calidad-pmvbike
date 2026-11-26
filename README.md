# Auditoría de calidad de software: PMVBike v1.2

Auditoría cuantitativa del código de [SafeBike / PMVBike](https://github.com/leonidas452528/safebike-pmvbike) con scripts propios en Python. El informe final en Word se genera automáticamente.

## Qué mide
| Script | Métrica |
|---|---|
| `script1_complejidad.py` | Líneas de código (LOC) y **complejidad ciclomática** por función y archivo |
| `script2_puntos_funcion_iso25010.py` | **Puntos de función** y evaluación de características **ISO/IEC 25010** |
| `script3_cocomo81.py` | Estimación de esfuerzo, tiempo y costo con **COCOMO 81** |
| `generar_informe_word.py` / `generar_glosario_word.py` | Informe y glosario técnico en `.docx` (python-docx) |
| `generar_resumen_lmstudio.py` | Resumen ejecutivo con un LLM local (LM Studio, opcional) |

Resultados: `resultados_auditoria.json` e `Informe_Auditoria_PMVBike_v1.2_FINAL.docx`.

## Cómo correrlo
```bash
pip install -r requirements.txt
python script1_complejidad.py
python script2_puntos_funcion_iso25010.py
python script3_cocomo81.py
python generar_informe_word.py
```

**Tecnologías:** Python, análisis estático con expresiones regulares (Python, JS/JSX, HTML), python-docx, ISO/IEC 25010, COCOMO 81, LLM local con LM Studio.
