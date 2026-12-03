# 🍔 Green Burger - Plan de Acción de Campaña en Redes Sociales

![Green Burger](https://img.shields.io/badge/Proyecto-Marketing%20Digital-green)
![Herramienta](https://img.shields.io/badge/Herramientas-IA%20%7C%20Canva%20%7C%20Python-orange)
![Estado](https://img.shields.io/badge/Estado-Completado-brightgreen)

## 📝 Descripción del Reto

Este proyecto consiste en el diseño y desarrollo de una **campaña de estrategia en redes sociales** para **Green Burger**, una empresa ficticia de hamburguesas veganas comprometida con la alimentación saludable, la sostenibilidad y el respeto animal.

El objetivo principal del reto es **fidelizar a la audiencia y promover la interacción con contenido original**, aplicando conocimientos teóricos de marketing digital en un escenario práctico y realista. El proyecto abarca desde la definición estratégica hasta la creación de contenido visual y la medición de resultados.

### 🎯 Objetivos Específicos
*   Desarrollar una estrategia digital adaptada a una marca sostenible y vegana.
*   Seleccionar la red social principal y definir métricas de éxito claras.
*   Crear 5 publicaciones (posts) originales y atractivas para Instagram.
*   Aplicar tácticas de participación y fidelización de la comunidad.
*   Documentar todo el proceso en una presentación profesional.

---

## 🛠️ ¿Qué hemos implementado?

El proyecto se ha desarrollado en varias fases, combinando estrategia de marketing, diseño gráfico y automatización con Python.

### 1. Estrategia y Definición
*   **Plataforma principal:** Instagram (ideal para el contenido visual de hamburguesas veganas).
*   **Público objetivo:** Personas que buscan alternativas saludables, curiosos gastronómicos y amantes del veganismo.
*   **Pilares de contenido:** Contenido de valor (educación sobre ingredientes), comunidad (UGC con `#MiGreenBurger`), interacción activa (encuestas y retos) y transparencia (prácticas sostenibles).

### 2. Definición de Métricas (KPIs)
Se establecieron objetivos medibles para evaluar el éxito de la campaña de 1 mes:
*   **Interacción:** +20% en likes y comentarios.
*   **Historias:** +15% en respuestas y votos.
*   **Crecimiento:** +10% de nuevos seguidores.
*   **Tráfico Web:** +25% de visitas desde redes sociales.
*   **Conversión:** +15% en pedidos en línea (con código de descuento).

### 3. Creación de Contenidos (5 Posts)
Se diseñaron 5 publicaciones utilizando herramientas de IA generativa (Google Gemini) y se maquetaron para formato Instagram:
1.  **Carrusel Educativo:** "El Viaje de tu Burger" (mostrando ingredientes locales).
2.  **Reel:** "Detrás de Cámaras" (conexión emocional con el chef).
3.  **Historia con Encuesta:** "¿Cuál es tu favorita?" (interacción directa).
4.  **Concurso:** "Comparte tu Momento Green" (fomento del UGC).
5.  **Publicación Informativa:** "Compromiso Sostenible" (envases compostables).

### 4. Automatización con Python
Para garantizar la entrega del documento final en el formato solicitado, se implementó un script en Python (`convertir.py`) que automatiza la conversión de la presentación de PowerPoint (`.pptx`) a PDF (`.pdf`), utilizando la librería `comtypes` para interactuar con Microsoft PowerPoint.

```python
# Fragmento del script de conversión
import comtypes.client
presentation.SaveAs(ruta_pdf, FileFormat=32) # 32 = PDF

```


📊 Resultados Obtenidos
Documento Final: Se generó una presentación profesional de 9 diapositivas en formato PDF (Plan_de_Acción_Green_Burger.pdf) que cumple con todos los requisitos del reto.

Campaña Coherente: Se logró una alineación total entre los valores de la marca (veganismo, sostenibilidad) y el contenido propuesto.

Contenido Original: Los 5 posts incluyen textos creativos, hashtags relevantes y tácticas de fidelización claras.

Automatización Exitosa: El script de Python permitió una conversión limpia y sin pérdida de calidad del archivo PowerPoint a PDF.

## 📂 Estructura del Proyecto

```text
📁 CursoMarketingyEstrategiaDigital6/
│
├── 📄 Plan_de_Acción_Green_Burger.pptx   # Presentación original (editable)
├── 📄 Plan_de_Acción_Green_Burger.pdf    # Documento final para portfolio
├── 🐍 convertir.py                        # Script de Python para la conversión
└── 📄 README.md                           # Este archivo

```
🧰 Herramientas Utilizadas

Google Gemini: Generación de textos, prompts y estructura de la campaña.

Canva / PowerPoint: Maquetación de las diapositivas y diseño visual.

Python 3.13: Automatización de la conversión de formatos.

Librerías Python: comtypes, os, sys.

👤 Autor
Jdthg (Curso de Marketing y Estrategia Digital)

Proyecto realizado como parte del reto práctico de marketing en redes sociales.

📝 Nota Legal
Este trabajo es ficticio, utilizado únicamente como ejemplo para fines educativos y de portfolio.