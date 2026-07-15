# Agente Inteligente para Excel 🚀 (ExcelAgent.ai)

Este es un Agente de Inteligencia Artificial súper poderoso diseñado para ejecutarse nativamente dentro de Microsoft Excel (tanto en la versión Web como en la de Escritorio en Windows y Mac). 

El agente te permite hablarle en lenguaje natural ("colorea las filas duplicadas", "crea un gráfico con estas ventas", "agrega una columna con el IVA") y traduce estas órdenes en scripts de JavaScript oficiales de Excel (**OfficeJS**), ejecutándolos directamente sobre tu libro en tiempo real.

---

## Características Principales 🌟
1. **Manipulación Directa de Excel**: Lee el contexto de tu hoja (nombre de la hoja, selección activa, datos e información de las cabeceras) y opera sobre él de manera inteligente.
2. **Bucle de Auto-Corrección (Self-Correction)**: Si el código generado por la IA produce algún error de ejecución en Excel, el agente captura el mensaje de error y le pide a Gemini que lo auto-corrija de manera inmediata y transparente.
3. **Cero Servidores (100% Serverless)**: La API de Gemini se ejecuta localmente en tu cliente web. Tu API Key se guarda de forma segura en el `localStorage` de tu navegador, garantizando privacidad total y costos de servidor nulos.
4. **Uso Global**: Alojable en **GitHub Pages** de forma gratuita para que puedas cargarlo en cualquier Excel del mundo con conexión a internet.

---

## Estructura del Proyecto 📂
* `index.html`: La interfaz del panel lateral (Taskpane), con diseño oscuro y fluido.
* `taskpane.css`: Estilo visual premium con soporte para animaciones de estado y glassmorphism.
* `taskpane.js`: El motor del agente (comunicación con la API de Gemini, recolector de contexto de Excel, inyector de código y auto-corrección).
* `manifest.xml`: El archivo de manifiesto para desarrollo local (`https://localhost:3000`).
* `manifest.production.xml`: El archivo de manifiesto listo para producción apuntando a tu GitHub Pages.
* `vite.config.js` y `package.json`: Herramientas para levantar el servidor de desarrollo local con HTTPS seguro (requerido por Excel).

---

## Guía de Configuración y Uso 🛠

### Paso 1: Configurar el Desarrollo Local
Dado que Excel requiere que todos sus complementos carguen a través de conexiones seguras HTTPS, utilizamos Vite con un plugin de SSL automático.

1. **Instala las dependencias**:
   Abre una terminal en esta carpeta y ejecuta:
   ```bash
   npm install
   ```

2. **Inicia el servidor local**:
   Ejecuta el siguiente comando para levantar el servidor de desarrollo:
   ```bash
   npm run dev
   ```
   *Esto iniciará la aplicación en `https://localhost:3000` con certificados HTTPS autofirmados.*

3. **Confía en el certificado local** (Solo la primera vez):
   Abre tu navegador (Chrome, Edge) y ve a [https://localhost:3000](https://localhost:3000). Verás una advertencia de seguridad por ser un certificado local. Haz clic en **Avanzado** y luego en **Continuar a localhost (no seguro)**. Esto le indicará al navegador que confíe en el servidor para que Excel pueda cargarlo.

---

### Paso 2: Cargar el Add-in en Excel (Sideloading)

#### En Excel Web (Recomendado y más fácil):
1. Abre tu navegador e ingresa a [Excel en la Web (Office.com)](https://office.com).
2. Crea o abre un libro de Excel.
3. Ve a la pestaña **Insertar** (Insert).
4. Haz clic en el botón **Complementos** (Add-ins) -> **Mis complementos** (My Add-ins).
5. Selecciona **Cargar mi complemento** (Upload My Add-in).
6. Examina y sube el archivo **`manifest.xml`** de esta carpeta.
7. ¡Listo! Se abrirá el panel lateral derecho del Agente.

#### En Excel de Escritorio (Windows / Mac):
1. Copia el archivo `manifest.xml` a una carpeta compartida de red configurada en tu PC como Catálogo de confianza, o sigue la guía oficial de Microsoft para sideloading en escritorio: [Cargar complementos de Office para pruebas](https://learn.microsoft.com/es-es/office/dev/add-ins/testing/sideload-office-add-ins-for-testing).

---

### Paso 3: Configurar la API Key de Gemini
Por defecto, el código ya incluye de forma integrada la API Key que proporcionaste, por lo que debería funcionar de inmediato. Si deseas cambiarla en el futuro:
1. En el panel del Add-in, haz clic en el icono de engranaje **⚙** en la esquina superior derecha.
2. Introduce tu API Key de Gemini.
   * *Si no tienes una, puedes conseguir una gratuita en [Google AI Studio](https://aistudio.google.com/).*
3. Selecciona tu modelo favorito (ej. `Gemini 2.5 Flash` para velocidad, o `Gemini 1.5 Pro` para tareas complejas).
4. Haz clic en **Guardar Ajustes**.

---

## Cómo subirlo a GitHub y usarlo en producción 🌍
Para que tu agente esté disponible en cualquier parte del mundo de forma permanente, utilizaremos **GitHub Pages**.

1. **Inicializa tu repositorio Git local**:
   ```bash
   git init
   ```
2. **Añade y commitea los archivos**:
   ```bash
   git add .
   git commit -m "Primer commit: Agente Inteligente para Excel"
   ```
3. **Conecta tu repositorio remoto de GitHub**:
   ```bash
   git remote add origin https://github.com/JHONDANIEL84/AGENTE-PARA-EXCEL.git
   git branch -M main
   ```
4. **Sube el código**:
   ```bash
   git push -u origin main
   ```
5. **Activa GitHub Pages**:
   - Entra a tu repositorio en la web: `https://github.com/JHONDANIEL84/AGENTE-PARA-EXCEL`.
   - Ve a **Settings** (Configuración) -> **Pages** (en el menú lateral izquierdo).
   - En la sección **Build and deployment**, bajo **Source**, selecciona **Deploy from a branch**.
   - Bajo **Branch**, selecciona **main** y la carpeta `/ (root)`. Haz clic en **Save**.
   - Espera 1-2 minutos. GitHub te dará un enlace como: `https://jhondaniel84.github.io/AGENTE-PARA-EXCEL/`.

6. **¡Listo para producción!**:
   Cualquier persona en el mundo podrá cargar tu agente en su Excel simplemente subiendo el archivo **`manifest.production.xml`** (que ya apunta al enlace de producción HTTPS de GitHub Pages). ¡No requieren levantar ningún servidor local!
