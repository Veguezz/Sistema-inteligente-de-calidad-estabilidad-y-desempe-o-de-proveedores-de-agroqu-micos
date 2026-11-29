# SIGCA-IA
## Sistema inteligente de calidad, estabilidad y desempeño de proveedores de agroquímicos

Proyecto final del Diplomado en Inteligencia Artificial · Khipus AI Hackathon
Autora: Valeria Eguez Limpias
Tema: Business Productivity and Automation

🎥 Video demo: https://drive.google.com/drive/folders/1LmU5KB3eZqd8eOeANahrETWISiymYfte?usp=sharing 

## De qué se trata

SIGCA-IA convierte los registros de control de calidad de agroquímicos en decisiones concretas sobre lotes y proveedores. Parte de la plantilla SIGCA del laboratorio (COA del proveedor, análisis en origen, check list y seguimientos de estabilidad a 9, 15 y 21 meses, con ensayos de envejecimiento acelerado) y la procesa en seis etapas.

1. Validación y limpieza de los datos.
2. Análisis estadístico (cumplimiento, capacidad Cpk y Ppk, derivas en el tiempo).
3. Detección de lotes anómalos con Isolation Forest.
4. Predicción del riesgo de falla de los lotes en almacén.
5. Scorecard de proveedores con pesos AHP y clasificación A, B y C.
6. Agente de IA (GPT-4.1-mini en Azure OpenAI con tool calling) que responde preguntas en lenguaje natural y redacta informes por proveedor usando solo datos verificables.

Los datos son sintéticos (440 lotes, 5 productos y 5 proveedores codificados) porque los datos reales de la empresa son confidenciales.

## Resultados principales

| Etapa | Resultado |
|---|---|
| Detección de anomalías | Reglas + Isolation Forest detectan el 91 % de las anomalías simuladas (reglas solas, 70 %) |
| Predicción de estabilidad | La regresión logística identifica el 76 % de los lotes que fallan (regla actual, 28 %), AUC 0,92 |
| Scorecard | PROV-A 88,0 (A) · PROV-B 78,1 (B) · PROV-C 74,1 (B) · PROV-E 71,9 (B) · PROV-D 48,6 (C) |
| Agente de IA | 12 de 12 respuestas correctas en la evaluación, 2,1 s y unos 2.457 tokens por pregunta |

## Estructura del repositorio

```
├── data/
│   ├── raw/                 Excel SIGCA con los datos sintéticos
│   └── processed/           Resultados intermedios que conectan los notebooks
├── models/                  Modelos entrenados (Isolation Forest y estabilidad)
├── notebooks/               Notebooks 01 a 06 (también en .py y .html)
├── outputs/                 Gráficos, informes y registro del agente
├── generar_datos_sinteticos.py
├── requirements.txt
└── .env.example             Plantilla de la configuración de Azure OpenAI
```

## Cómo ejecutarlo

1. Crear el entorno e instalar las librerías (Python 3.12).

```
py -3.12 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

2. Copiar `.env.example` como `.env` y completar la clave de Azure OpenAI. Este archivo no se sube al repositorio.
3. Correr los notebooks en orden, del 01 al 06. Cada uno guarda sus resultados en `data/processed`, que usa el siguiente.
4. Para regenerar los datos sintéticos, correr `python generar_datos_sinteticos.py`.

Si se agregan lotes nuevos al Excel, basta con volver a correr los notebooks para actualizar todo el análisis.

## IA responsable

- Datos sintéticos y proveedores codificados.
- El agente recibe solo los datos necesarios para cada pregunta y sus herramientas son de solo lectura.
- La clave de acceso se guarda en `.env`, fuera del código.
- Cada conversación queda registrada para auditoría.
- Las recomendaciones son un apoyo. La decisión final la toma siempre una persona del área de calidad.
