# 🚀 ExcelAgent.ai — El Agente de IA para Microsoft Excel Más Potente y Rápido del Mundo

**ExcelAgent.ai** es el copiloto autónomo de Inteligencia Artificial definitivo integrado nativamente en Microsoft Excel (Web, Windows y Mac). Diseñado con arquitectura **Multi-LLM de última generación**, dictado por voz, auto-corrección autónoma (self-healing), sistema de deshacer en 1 clic y manipulación total sin limitaciones de hojas de cálculo a través de la API oficial de **OfficeJS**.

---

## ⚡ Novedades & Capacidades Sin Límites (Versión 2.0 Ultra)

### 🧠 1. Soporte Universal Multi-Proveedor (Última Tecnología)
- **Google Gemini**: `Gemini 2.5 Flash` (ultra-rápido con razonamiento integrado), `Gemini 2.5 Pro`, `Gemini 2.0 Flash`.
- **OpenAI**: `GPT-4o`, `GPT-4o Mini`, `o3-mini`, `o1`.
- **DeepSeek**: `DeepSeek-V3` (`deepseek-chat`) y `DeepSeek-R1` (`deepseek-reasoner`).
- **Groq (Inferencia Ultra-Rápida > 500 tokens/s)**: `Llama 3.3 70B`, `Qwen 2.5 Coder 32B`, `DeepSeek R1 Distill 70B`.
- **Anthropic Claude**: `Claude 3.7 Sonnet`, `Claude 3.5 Sonnet`, `Claude 3.5 Haiku`.
- **Ollama / Servidores Locales (100% Privado y Offline)**: `Qwen 2.5 Coder`, `Llama 3.2`, `DeepSeek R1`, `Mistral`.
- **Cascada Inteligente de Fallback**: Si la API principal se queda sin cuota o créditos, el agente conmuta de forma automática e instantánea a Ollama local para que tu flujo de trabajo nunca se detenga.

---

### 🛠️ 2. Capacidades de Excel Ilimitadas (OfficeJS Mastery)
* **Fórmulas Dinámicas Modernas**: Soporte integral para `=BUSCARX / =XLOOKUP`, `=FILTRAR / =FILTER`, `=UNICOS / =UNIQUE`, `=ORDENAR / =SORT`, `=LET`, `=LAMBDA`, `=SUMIFS`, `=CONTAR.SI.CONJUNTO`, `=DIVIDIRTEXTO / =TEXTSPLIT` y cálculos matriciales.
* **Batch Matrix 2D (Velocidad Extrema)**: Operaciones de escritura masiva en bloques 2D (`range.values = matrix`) que procesan miles de celdas en milisegundos.
* **Tablas Inteligentes & Formato Pro**: Conversión a tablas oficiales de Excel con estilos automáticos, filas de totales con agregaciones matemáticas, autofiltros y columnas calculadas.
* **Visualizaciones & Dashboards Ejecutivos**: Creación de más de 12 tipos de gráficos (Columnas, Barras, Líneas de tendencia, Donut/Circular, Áreas, Dispersión, Histograma, Cascada/Waterfall) con posicionamiento automático, títulos y formatos personalizados.
* **Scorecards & Tarjetas KPI**: Generación de paneles ejecutivos con métricas clave (Total, Promedio, Máximo, Variación %) en la misma hoja.
* **Limpieza y Transformación Masiva**: Eliminación de duplicados, limpieza de espacios (TRIM), normalización de mayúsculas/minúsculas (Title Case), estandarización de fechas al formato ISO `YYYY-MM-DD`, y llenado de vacíos (Forward-Fill).
* **Formato Condicional Avanzado**: Escalas de color (Heatmaps), Barras de Datos, Conjuntos de Iconos (semáforos y flechas), resaltado de duplicados y reglas con fórmulas lógicas.
* **Enriquecimiento de Datos con IA**: Autocompletado de categorías, traducciones, generación de datos sintéticos, cálculo de márgenes, análisis de sentimiento y extracción de patrones.

---

### 🛡️ 3. Resiliencia & Seguridad
* **Deshacer en 1 Clic (Instant Undo / Snapshot)**: Toma una instantánea en memoria de las celdas antes de cada modificación. Si algo no te gusta, haz clic en **"Deshacer"** y tus datos vuelven inmediatamente al estado original.
* **Auto-Corrección Autónoma (Self-Healing Loop)**: Si Excel reporta un error de sintaxis o de contexto, el agente captura el diagnóstico, corrige el código y lo re-ejecuta de forma transparente (hasta 3 intentos de recuperación).
* **Sanitizador Pre-Ejecución**: Valida y optimiza el script antes de pasarlo al motor de ejecución de Excel.

---

### 🎤 4. Control por Voz & Experiencia Cyber-Executive
* **Dictado por Voz en Español / Inglés**: Haz clic en el micrófono y pídele a tu Excel lo que necesites hablando naturalmente.
* **Super Acciones Organizadas**: Catálogo categorizado con herramientas directas de 1 clic (Limpieza, Finanzas, Gráficos, Fórmulas y Diseño).
* **Historial & Exportador**: Registro de todas las acciones con opción de re-ejecutar, copiar código o exportar la solución a **VBA Macro** o **Office Scripts**.

---

## 🚀 Inicio Rápido

### 1. Iniciar Servidor Local de Desarrollo
```bash
npm install
npm run dev
```
*El servidor levantará en `https://localhost:3000` con certificados HTTPS automáticos.*

### 2. Cargar en Excel Web (Recomendado)
1. Abre un libro en [Excel Web (office.com)](https://office.com).
2. Ve a la pestaña **Insertar** -> **Complementos** -> **Mis complementos**.
3. Selecciona **Cargar mi complemento** y sube el archivo **`manifest.xml`**.
4. ¡El panel de **ExcelAgent.ai** aparecerá a la derecha!

### 3. Cargar en Producción Global (GitHub Pages)
El archivo **`manifest.production.xml`** ya está configurado para conectarse directamente a tu despliegue en GitHub Pages (`https://jhondaniel84.github.io/AGENTE-PARA-EXCEL/index.html`).

---

## ⚙️ Configuración de Proveedores de IA

1. Abre la pestaña **Ajustes** (⚙) en el panel del agente.
2. Selecciona tu proveedor preferido:
   - **Gemini**: Ingresa tu API Key de [Google AI Studio](https://aistudio.google.com/).
   - **OpenAI**: Ingresa tu API Key de [OpenAI Platform](https://platform.openai.com/).
   - **DeepSeek**: Ingresa tu API Key de [DeepSeek Platform](https://platform.deepseek.com/).
   - **Groq**: Ingresa tu API Key de [Groq Console](https://console.groq.com/).
   - **Ollama**: No requiere API Key. Solo asegúrate de tener [Ollama](https://ollama.com) corriendo en tu PC.
3. Haz clic en **Guardar Configuración**.
