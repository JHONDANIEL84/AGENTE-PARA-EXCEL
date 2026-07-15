/* ==========================================================================
   LÓGICA DEL AGENTE INTELIGENTE DE EXCEL
   ========================================================================== */

// Configuración por defecto (ingresa tu API key en la sección de configuración)
const DEFAULT_API_KEY = "";
const DEFAULT_MODEL = "gemini-2.5-flash";
const DEFAULT_ENDPOINT = "https://generativelanguage.googleapis.com";

let isExcelReady = false;

// Al cargar el documento, inicializamos el Add-in
Office.onReady((info) => {
    const statusBadge = document.getElementById("excel-status");
    const statusText = statusBadge.querySelector(".status-text");

    if (info.host === Office.HostType.Excel) {
        isExcelReady = true;
        statusBadge.className = "status-badge status-ready";
        statusText.textContent = "Excel Conectado";
        addLog("Conexión con Excel establecida correctamente.", "success");
    } else {
        isExcelReady = false;
        statusBadge.className = "status-badge status-offline";
        statusText.textContent = "Vista Previa (Fuera de Excel)";
        addLog("Ejecutando en navegador web (modo simulación).", "warning");
        
        // Simular que el usuario tiene celdas seleccionadas para pruebas locales
        window.mockSelection = {
            address: "Sheet1!A1:D10",
            columnCount: 4,
            rowCount: 10,
            values: [
                ["ID", "Nombre", "Ventas", "Mes"],
                [101, "Carlos", 1500, "Enero"],
                [102, "Ana", 2800, "Enero"],
                [103, "Luis", 950, "Febrero"],
                [104, "Marta", 3100, "Febrero"]
            ]
        };
    }
    
    // Cargar configuraciones guardadas
    initSettings();
});

// --- MANEJO DE CONFIGURACIÓN Y SETTINGS ---

function initSettings() {
    const savedKey = localStorage.getItem("excel-agent-key") || DEFAULT_API_KEY;
    const savedModel = localStorage.getItem("excel-agent-model") || DEFAULT_MODEL;
    const savedEndpoint = localStorage.getItem("excel-agent-endpoint") || DEFAULT_ENDPOINT;

    document.getElementById("api-key-input").value = savedKey;
    document.getElementById("model-select").value = savedModel;
    document.getElementById("endpoint-input").value = savedEndpoint;
}

// Panel de configuración deslizante
const settingsPanel = document.getElementById("settings-panel");
const toggleSettingsBtn = document.getElementById("toggle-settings-btn");
const closeSettingsBtn = document.getElementById("close-settings-btn");
const saveSettingsBtn = document.getElementById("save-settings-btn");
const togglePasswordBtn = document.getElementById("toggle-password-btn");
const apiKeyInput = document.getElementById("api-key-input");

toggleSettingsBtn.addEventListener("click", () => {
    settingsPanel.classList.toggle("hidden");
});

closeSettingsBtn.addEventListener("click", () => {
    settingsPanel.classList.add("hidden");
});

togglePasswordBtn.addEventListener("click", () => {
    const type = apiKeyInput.type === "password" ? "text" : "password";
    apiKeyInput.type = type;
    const icon = togglePasswordBtn.querySelector("i");
    if (type === "text") {
        icon.className = "fa-solid fa-eye-slash";
    } else {
        icon.className = "fa-solid fa-eye";
    }
});

saveSettingsBtn.addEventListener("click", () => {
    const key = apiKeyInput.value.trim();
    const model = document.getElementById("model-select").value;
    const endpoint = document.getElementById("endpoint-input").value.trim() || DEFAULT_ENDPOINT;

    localStorage.setItem("excel-agent-key", key);
    localStorage.setItem("excel-agent-model", model);
    localStorage.setItem("excel-agent-endpoint", endpoint);

    addLog("Configuración guardada correctamente.", "success");
    settingsPanel.classList.add("hidden");
});

// --- ACCIONES RÁPIDAS Y PROMPT INPUT ---

const promptInput = document.getElementById("prompt-input");
const sendBtn = document.getElementById("send-btn");
const chatMessages = document.getElementById("chat-messages");

// Tarjetas de plantillas
document.querySelectorAll(".template-card").forEach(card => {
    card.addEventListener("click", () => {
        const prompt = card.getAttribute("data-prompt");
        promptInput.value = prompt;
        promptInput.focus();
    });
});

sendBtn.addEventListener("click", handleUserPrompt);
promptInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        handleUserPrompt();
    }
});

// --- NÚCLEO DE EJECUCIÓN DEL AGENTE ---

async function handleUserPrompt() {
    const prompt = promptInput.value.trim();
    if (!prompt) return;

    // Deshabilitar UI
    promptInput.value = "";
    promptInput.disabled = true;
    sendBtn.disabled = true;

    // Agregar mensaje del usuario en el chat
    appendChatMessage(prompt, "user-message");

    // Limpiar y mostrar el panel de ejecución
    const executionPanel = document.getElementById("execution-panel");
    const executionConsole = document.getElementById("execution-console");
    const codeContainer = document.getElementById("code-container");
    executionPanel.classList.remove("hidden");
    executionConsole.innerHTML = "";
    codeContainer.classList.add("hidden");

    let apiKey = localStorage.getItem("excel-agent-key") || DEFAULT_API_KEY;
    if (!apiKey) {
        addLog("Error: No se ha configurado ninguna API Key. Abre Ajustes ⚙ e ingresa una.", "error");
        appendChatMessage("Error: No se configuró ninguna API Key. Configúrala en el icono ⚙ del encabezado.", "error-message");
        enableUI();
        return;
    }

    try {
        // 1. Obtener contexto de Excel
        addLog("1. Obteniendo información de la hoja actual...");
        const contextData = await getExcelContext();
        addLog(`Contexto obtenido. Hoja activa: "${contextData.activeSheet}". Rango seleccionado: "${contextData.selectionAddress}".`, "success");

        // 2. Llamar al Agente de IA para generar el código
        addLog("2. Generando código OfficeJS con la IA de Gemini...");
        let code = await callGeminiAgent(prompt, contextData, apiKey);
        
        // Mostrar código en consola de desarrollo
        document.getElementById("generated-code-display").textContent = code;
        addLog("Código generado correctamente por Gemini.", "success");

        // 3. Ejecutar y Auto-corregir si falla
        let executionSuccess = false;
        let attempts = 0;
        const maxAttempts = 3; // Intento 1 + 2 auto-correcciones

        while (!executionSuccess && attempts < maxAttempts) {
            attempts++;
            if (attempts > 1) {
                addLog(`Intentando auto-corrección (${attempts - 1}/${maxAttempts - 1})...`, "warning");
            }

            try {
                addLog(`Ejecutando script en Excel...`);
                await executeOfficeJSCode(code);
                executionSuccess = true;
                addLog("¡Acción ejecutada con éxito en Excel!", "success");
                appendChatMessage(`He completado tu solicitud: "${prompt}".`, "agent-message");
            } catch (execError) {
                addLog(`Error en el intento ${attempts}: ${execError.message}`, "error");
                
                if (attempts < maxAttempts) {
                    addLog("Enviando reporte de error a Gemini para auto-corrección...", "warning");
                    code = await callGeminiForCorrection(prompt, code, execError.message, contextData, apiKey);
                    document.getElementById("generated-code-display").textContent = code;
                } else {
                    throw new Error(`Fallo tras ${maxAttempts} intentos. Error final: ${execError.message}`);
                }
            }
        }

    } catch (error) {
        addLog(`Fallo total del Agente: ${error.message}`, "error");
        appendChatMessage(`Lo siento, no pude completar tu solicitud. Error: ${error.message}`, "error-message");
    } finally {
        enableUI();
    }
}

function enableUI() {
    promptInput.disabled = false;
    sendBtn.disabled = false;
    promptInput.focus();
}

// --- CONTEXTO DE EXCEL ---

async function getExcelContext() {
    if (!isExcelReady) {
        // En simulación fuera de Excel devolvemos datos mock
        return window.mockSelection;
    }

    try {
        let contextData = {};
        await Excel.run(async (context) => {
            const sheets = context.workbook.worksheets;
            sheets.load("items/name");
            const activeSheet = context.workbook.worksheets.getActiveWorksheet();
            activeSheet.load("name");
            const selection = context.workbook.getSelectedRange();
            selection.load(["address", "columnCount", "rowCount"]);
            
            await context.sync();
            
            contextData.activeSheet = activeSheet.name;
            contextData.sheets = sheets.items.map(s => s.name);
            contextData.selectionAddress = selection.address;
            contextData.selectionColumns = selection.columnCount;
            contextData.selectionRows = selection.rowCount;
            
            // Cargar una vista previa de los datos de la selección
            const cellCount = selection.columnCount * selection.rowCount;
            if (cellCount > 0 && cellCount <= 200) {
                selection.load("values");
                await context.sync();
                contextData.selectionValues = selection.values;
            } else if (cellCount > 200) {
                // Si es un rango muy grande, cargamos las primeras filas de datos para no saturar tokens
                const previewRange = selection.getRow(0); // Primera fila (encabezados)
                previewRange.load("values");
                await context.sync();
                contextData.selectionHeaders = previewRange.values[0];
                contextData.largeDataset = true;
            }
        });
        return contextData;
    } catch (error) {
        console.error("Error al leer contexto de Excel:", error);
        return {
            activeSheet: "Hoja1",
            selectionAddress: "A1",
            error: error.message
        };
    }
}

// --- LLAMADA A LA API DE GEMINI ---

async function callGeminiAgent(userPrompt, contextData, apiKey) {
    const model = localStorage.getItem("excel-agent-model") || DEFAULT_MODEL;
    const endpoint = localStorage.getItem("excel-agent-endpoint") || DEFAULT_ENDPOINT;
    
    // Configurar el System Prompt
    const systemPrompt = `Eres un agente de Inteligencia Artificial experto en Microsoft Excel y programación con la API de OfficeJS (JavaScript).
Tu único trabajo es recibir las instrucciones en lenguaje natural del usuario, evaluar la estructura de su hoja de cálculo y retornar una función de JavaScript válida que realice la tarea solicitada en Excel.

La función DEBE tener la siguiente firma exacta:
async function runAgent(context) {
    // Tu código aquí
}

REGLAS DE ORO DEL CÓDIGO GENERADO:
1. Retorna ÚNICAMENTE código JavaScript en texto plano.
2. NO envuelvas la respuesta en bloques de código markdown como \`\`\`javascript ... \`\`\`. Tampoco uses explicaciones en texto plano. Devuelve SOLO la función.
3. Para modificar valores, formatos, fórmulas, crear tablas, gráficos o modificar propiedades de las celdas, debes usar la API de OfficeJS sobre 'context'.
4. Usa siempre 'await context.sync()' después de realizar modificaciones sobre propiedades para que estas se reflejen físicamente en la hoja de cálculo.
5. Para trabajar sobre la hoja actual usa:
   let sheet = context.workbook.worksheets.getActiveWorksheet();
6. Para trabajar sobre la selección activa del usuario (la celda o rango que tiene marcado en este momento) usa:
   let selection = context.workbook.getSelectedRange();
7. No uses funciones bloqueantes del navegador como 'alert()', 'prompt()' o 'confirm()'.
8. Si necesitas buscar una hoja por nombre, usa:
   let sheet = context.workbook.worksheets.getItem("NombreDeLaHoja");
9. Para crear un gráfico sobre un rango de datos usa la colección de gráficos de la hoja:
   let chart = sheet.charts.add(Excel.ChartType.columnClustered, dataRange, Excel.ChartSeriesBy.columns);
   chart.title.text = "Título del Gráfico";
   chart.top = 100; // Define la posición
   chart.left = 400;
10. Usa variables locales declaradas con 'let' o 'const'.`;

    // Configurar el Prompt del usuario con el contexto
    const userMessageContent = `
Estructura actual del Excel del usuario:
- Hojas disponibles en el libro: ${JSON.stringify(contextData.sheets || [contextData.activeSheet])}
- Hoja activa en uso: "${contextData.activeSheet}"
- Celdas seleccionadas por el usuario: "${contextData.selectionAddress}" (Filas: ${contextData.selectionRows || 1}, Columnas: ${contextData.selectionColumns || 1})
${contextData.selectionValues ? `- Vista previa de datos en la selección (formato JSON): ${JSON.stringify(contextData.selectionValues)}` : ""}
${contextData.selectionHeaders ? `- Encabezados de columnas de la selección: ${JSON.stringify(contextData.selectionHeaders)}` : ""}
${contextData.largeDataset ? `- Nota: El set de datos es muy grande, opera de manera óptima basándote en la selección.` : ""}

Instrucción del usuario en lenguaje natural:
"${userPrompt}"

Por favor, genera la función 'runAgent(context)' para llevar a cabo la tarea:`;

    const requestBody = {
        contents: [{
            parts: [{
                text: `${systemPrompt}\n\n---\n\n${userMessageContent}`
            }]
        }]
    };

    const url = `${endpoint}/v1beta/models/${model}:generateContent?key=${apiKey}`;

    const response = await fetch(url, {
        method: "POST",
        headers: {
            "Content-Type": "application/json"
        },
        body: JSON.stringify(requestBody)
    });

    if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`API de Gemini falló con código ${response.status}: ${errorText}`);
    }

    const data = await response.json();
    let code = data.candidates[0].content.parts[0].text;
    
    return cleanCodeResponse(code);
}

// --- LLAMADA A LA API PARA AUTO-CORRECCIÓN ---

async function callGeminiForCorrection(originalPrompt, badCode, errorMessage, contextData, apiKey) {
    const model = localStorage.getItem("excel-agent-model") || DEFAULT_MODEL;
    const endpoint = localStorage.getItem("excel-agent-endpoint") || DEFAULT_ENDPOINT;

    const correctionPrompt = `El código generado anteriormente falló con un error al ejecutarse en Excel.
Por favor, analiza el error, corrige el código y devuelve la función corregida.

Código anterior que falló:
\`\`\`javascript
${badCode}
\`\`\`

Mensaje de error recibido de Excel/OfficeJS:
"${errorMessage}"

Instrucción original del usuario:
"${originalPrompt}"

Estructura de la selección actual del Excel:
- Rango seleccionado: "${contextData.selectionAddress}"

REGLAS:
1. Corrige el error asegurando el uso de nombres correctos de propiedades, métodos de OfficeJS y sincronizaciones 'context.sync()'.
2. Devuelve ÚNICAMENTE la función 'async function runAgent(context) { ... }' corregida en texto plano.
3. NO incluyas bloques de código markdown ni explicaciones de texto.`;

    const requestBody = {
        contents: [{
            parts: [{
                text: correctionPrompt
            }]
        }]
    };

    const url = `${endpoint}/v1beta/models/${model}:generateContent?key=${apiKey}`;

    const response = await fetch(url, {
        method: "POST",
        headers: {
            "Content-Type": "application/json"
        },
        body: JSON.stringify(requestBody)
    });

    if (!response.ok) {
        throw new Error(`La auto-corrección de Gemini falló con código ${response.status}`);
    }

    const data = await response.json();
    let code = data.candidates[0].content.parts[0].text;
    
    return cleanCodeResponse(code);
}

// --- UTILERÍAS ---

// Limpia el código recibido de la API eliminando envoltorios markdown
function cleanCodeResponse(codeText) {
    let clean = codeText.trim();
    // Elimina ```javascript al inicio y ``` al final si existen
    if (clean.startsWith("```javascript")) {
        clean = clean.substring("```javascript".length);
    } else if (clean.startsWith("```js")) {
        clean = clean.substring("```js".length);
    } else if (clean.startsWith("```")) {
        clean = clean.substring("```".length);
    }
    
    if (clean.endsWith("```")) {
        clean = clean.substring(0, clean.length - 3);
    }
    return clean.trim();
}

// Ejecuta dinámicamente el script OfficeJS
async function executeOfficeJSCode(codeString) {
    if (!isExcelReady) {
        // Modo simulación en navegador web ordinario
        console.log("Simulando ejecución del código:");
        console.log(codeString);
        
        // Intentar parsear el código solo para verificar sintaxis JavaScript básica
        try {
            new Function('context', `${codeString}\nreturn true;`);
        } catch (e) {
            throw new Error(`Sintaxis inválida en el script generado: ${e.message}`);
        }
        
        // Simular retardo de red/procesamiento
        await new Promise(resolve => setTimeout(resolve, 1500));
        return;
    }

    // Ejecución física dentro de Microsoft Excel
    await Excel.run(async (context) => {
        // Compilamos dinámicamente la función con los parámetros correspondientes
        const runner = new Function('context', `
            ${codeString}
            if (typeof runAgent === 'function') {
                return runAgent(context);
            } else {
                throw new Error("No se detectó la declaración de la función 'runAgent(context)' en el código.");
            }
        `);
        
        // Ejecutamos la función pasando el contexto y sincronizamos los cambios
        await runner(context);
        await context.sync();
    });
}

// Agregar mensajes de log en el panel de ejecución en pantalla
function addLog(message, type = "") {
    const consoleDiv = document.getElementById("execution-console");
    const logElement = document.createElement("div");
    logElement.className = `console-log ${type}`;
    
    let iconClass = "fa-solid fa-chevron-right";
    if (type === "success") iconClass = "fa-solid fa-circle-check";
    if (type === "error") iconClass = "fa-solid fa-triangle-exclamation";
    if (type === "warning") iconClass = "fa-solid fa-circle-info";

    logElement.innerHTML = `<i class="${iconClass}"></i><span>${escapeHTML(message)}</span>`;
    consoleDiv.appendChild(logElement);
    consoleDiv.scrollTop = consoleDiv.scrollHeight;
}

// Agregar mensajes tipo burbuja en el chat
function appendChatMessage(text, className) {
    const chatContainer = document.getElementById("chat-messages");
    const messageDiv = document.createElement("div");
    messageDiv.className = `message ${className}`;
    
    // Reemplazar saltos de línea para formato en chat
    const formattedText = escapeHTML(text).replace(/\n/g, "<br>");
    messageDiv.innerHTML = `<div class="message-content">${formattedText}</div>`;
    
    chatContainer.appendChild(messageDiv);
    chatContainer.scrollTop = chatContainer.scrollHeight;
}

function escapeHTML(str) {
    return str
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");
}

// Mostrar/Ocultar visualizador de código generado
const toggleCodeBtn = document.getElementById("toggle-code-btn");
const codeContainer = document.getElementById("code-container");

toggleCodeBtn.addEventListener("click", () => {
    if (codeContainer.classList.contains("hidden")) {
        codeContainer.classList.remove("hidden");
        toggleCodeBtn.textContent = "Ocultar código";
    } else {
        codeContainer.classList.add("hidden");
        toggleCodeBtn.textContent = "Ver código";
    }
});
