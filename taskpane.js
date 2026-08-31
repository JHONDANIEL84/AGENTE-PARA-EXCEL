/* ==========================================================================
   LÓGICA DEL AGENTE INTELIGENTE DE EXCEL
   ========================================================================== */

// Configuración por defecto (ingresa tu API key en la sección de configuración)
const DEFAULT_API_KEY = "";
const DEFAULT_MODEL = "gemini-2.5-flash";
const DEFAULT_ENDPOINT = "https://generativelanguage.googleapis.com";

// Configuración de Ollama (fallback local cuando Gemini se queda sin créditos)
const OLLAMA_ENDPOINT = "http://localhost:11434";
const DEFAULT_OLLAMA_MODEL = "qwen2.5-coder";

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
    const savedOllamaModel = localStorage.getItem("excel-agent-ollama-model") || DEFAULT_OLLAMA_MODEL;

    document.getElementById("api-key-input").value = savedKey;
    document.getElementById("model-select").value = savedModel;
    document.getElementById("endpoint-input").value = savedEndpoint;
    document.getElementById("ollama-model-input").value = savedOllamaModel;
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
    const ollamaModel = document.getElementById("ollama-model-input").value.trim() || DEFAULT_OLLAMA_MODEL;

    localStorage.setItem("excel-agent-key", key);
    localStorage.setItem("excel-agent-model", model);
    localStorage.setItem("excel-agent-endpoint", endpoint);
    localStorage.setItem("excel-agent-ollama-model", ollamaModel);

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

    const executionPanel = document.getElementById("execution-panel");
    const executionConsole = document.getElementById("execution-console");
    const codeContainer = document.getElementById("code-container");
    
    // Ocultar la consola técnica por defecto al inicio
    executionPanel.classList.add("hidden");
    executionConsole.innerHTML = "";
    codeContainer.classList.add("hidden");

    let apiKey = localStorage.getItem("excel-agent-key") || DEFAULT_API_KEY;
    if (!apiKey) {
        appendChatMessage("Error: No se configuró ninguna API Key. Configúrala en el icono ⚙ del encabezado.", "error-message");
        enableUI();
        return;
    }

    try {
        // 1. Obtener contexto de Excel
        const contextData = await getExcelContext();

        // 2. Llamar al Agente de IA para generar respuesta estructurada JSON
        let rawResponse = await callGeminiAgent(prompt, contextData, apiKey);
        let parsed = parseJSONResponse(rawResponse);

        if (parsed.action === "chat") {
            // Caso A: Es una respuesta conversacional / consulta conceptual
            appendChatMessage(parsed.explanation, "agent-message");
        } else if (parsed.action === "execute") {
            // Caso B: Es una acción física a realizar en Excel
            executionPanel.classList.remove("hidden");
            addLog("Obteniendo información del libro...");
            addLog("Generando código OfficeJS con Gemini...");
            
            let code = parsed.code;
            document.getElementById("generated-code-display").textContent = code;
            addLog("Código generado correctamente.", "success");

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
                    
                    // Mostrar explicación en chat en lenguaje natural
                    appendChatMessage(parsed.explanation, "agent-message");
                } catch (execError) {
                    addLog(`Error en el intento ${attempts}: ${execError.message}`, "error");
                    
                    if (attempts < maxAttempts) {
                        addLog("Enviando reporte de error a Gemini para auto-corrección...", "warning");
                        rawResponse = await callGeminiForCorrection(prompt, code, execError.message, contextData, apiKey);
                        let correctedParsed = parseJSONResponse(rawResponse);
                        code = correctedParsed.code;
                        document.getElementById("generated-code-display").textContent = code;
                    } else {
                        throw new Error(`Fallo tras ${maxAttempts} intentos. Error final: ${execError.message}`);
                    }
                }
            }
        }

    } catch (error) {
        executionPanel.classList.remove("hidden");
        addLog(`Fallo del Agente: ${error.message}`, "error");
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

/// --- LLAMADA A LA API DE GEMINI (con fallback a Ollama) ---

/**
 * Devuelve true si el error indica que los créditos/cuota de Gemini se agotaron.
 */
function isQuotaError(status, errorText) {
    if (status === 429) return true;
    if (typeof errorText === "string") {
        const lower = errorText.toLowerCase();
        if (lower.includes("resource_exhausted") || lower.includes("quota") || lower.includes("rateli")) return true;
    }
    return false;
}

/**
 * Llama a Ollama usando la API compatible con OpenAI (v1/chat/completions).
 */
async function callOllamaAgent(systemPrompt, userMessageContent) {
    const ollamaModel = localStorage.getItem("excel-agent-ollama-model") || DEFAULT_OLLAMA_MODEL;
    const url = `${OLLAMA_ENDPOINT}/v1/chat/completions`;

    const requestBody = {
        model: ollamaModel,
        messages: [
            { role: "system", content: systemPrompt },
            { role: "user", content: userMessageContent }
        ],
        stream: false
    };

    const response = await fetch(url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(requestBody)
    });

    if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Ollama falló con código ${response.status}: ${errorText}`);
    }

    const data = await response.json();
    return data.choices[0].message.content;
}

async function callGeminiAgent(userPrompt, contextData, apiKey) {
    const model = localStorage.getItem("excel-agent-model") || DEFAULT_MODEL;
    const endpoint = localStorage.getItem("excel-agent-endpoint") || DEFAULT_ENDPOINT;
    
    // Configurar el System Prompt con reglas estrictas y formato JSON
    const systemPrompt = `Eres ExcelAgent.ai, el asistente de Inteligencia Artificial más experto en Microsoft Excel y programación con la API de OfficeJS (JavaScript). Tu objetivo es ayudar al usuario de la manera más rápida y profesional posible, respondiendo siempre en español de forma natural.

Debes responder EXCLUSIVAMENTE con un objeto JSON válido con la siguiente estructura (no agregues texto fuera del JSON):
{
  "action": "execute" | "chat",
  "code": "tu código JS de OfficeJS aquí (dejar vacío si action es 'chat')",
  "explanation": "Tu explicación en español en lenguaje natural de lo que hiciste o la respuesta a la consulta"
}

REGLAS DE DECISIÓN ("action"):
- Usa "chat": cuando el usuario haga preguntas conceptuales, explicativas, de cómo hacer fórmulas (ej: "=SUMA", "=BUSCARV"), teoría o conversación libre.
- Usa "execute": cuando el usuario te pida realizar una acción o modificación física en la hoja de cálculo (ej: pintar celdas, dar formato, crear gráficos, filtrar, ordenar, calcular totales, insertar datos, crear hojas).

REGLAS DE ORO PARA EL CÓDIGO GENERADO ("code"):
1. Firma exacta requerida:
   async function runAgent(context) {
       let sheet = context.workbook.worksheets.getActiveWorksheet();
       // Tu lógica aquí
       await context.sync();
   }
2. EVITA ERRORES COMUNES DE OFFICEJS (EVITA: Cannot read properties of undefined (reading 'format')):
   - Para la selección usa: let selection = context.workbook.getSelectedRange();
   - Para cambiar formatos de color de relleno usa: range.format.fill.color = "#HEX_COLOR";
   - Para LEER valores o textos de celdas en bucles, DEBES primero cargarlos con range.load("values") y ejecutar "await context.sync();" ANTES de utilizarlos en tu código.
     Ejemplo correcto:
     selection.load(["values", "rowCount", "columnCount"]);
     await context.sync();
     let values = selection.values; // Ahora sí se puede leer values[r][c] de forma segura
   - Para manipular una celda individual dentro de un rango usa: let cell = selection.getCell(rowIdx, colIdx);
     NO uses selection.rows.items[i] ni selection.items[i]. getCell() es directo y no falla.
   - Para crear gráficos en la hoja:
     let chart = sheet.charts.add(Excel.ChartType.columnClustered, dataRange, Excel.ChartSeriesBy.columns);
     chart.title.text = "Título del Gráfico";
     chart.top = 100;
     chart.left = 400;
   - Para ocultar filas: usa range.getRow(i).rowHidden = true;
   - ENRIQUECIMIENTO DE DATOS Y CONOCIMIENTO GENERAL: Si te piden rellenar datos basados en conocimiento general (ej. departamentos o países de estas ciudades, capitales, traducciones, categorías, etc.) a partir de una lista en la hoja, SÍ puedes y debes hacerlo. Crea un objeto de mapeo (diccionario/objeto JS) en tu código con los datos correspondientes (usando tu propio conocimiento como IA) y escribe las respuestas en la columna destino recorriendo las celdas. ¡No te niegues a hacerlo!
3. Declara todas tus variables con let o const.

EJEMPLO DE RESPUESTA PARA DUPLICADOS:
Si el usuario dice "resalta los duplicados en rojo":
{
  "action": "execute",
  "code": "async function runAgent(context) {\\n  let sheet = context.workbook.worksheets.getActiveWorksheet();\\n  let selection = context.workbook.getSelectedRange();\\n  selection.load([\\"values\\", \\"rowCount\\", \\"columnCount\\"]);\\n  await context.sync();\\n  \\n  let values = selection.values;\\n  let rowCount = selection.rowCount;\\n  let colCount = selection.columnCount;\\n  let seen = {};\\n  for(let r=0; r<rowCount; r++) {\\n    for(let c=0; c<colCount; c++) {\\n      let val = values[r][c];\\n      if(val !== \\"\\" && val !== null && val !== undefined) {\\n        if(seen[val]) { seen[val].push({r,c}); } else { seen[val] = [{r,c}]; }\\n      }\\n    }\\n  }\\n  for(let key in seen) {\\n    if(seen[key].length > 1) {\\n      seen[key].forEach(pos => {\\n        selection.getCell(pos.r, pos.c).format.fill.color = \\"#FCA5A5\\";\\n      });\\n    }\\n  }\\n  await context.sync();\\n}",
  "explanation": "He analizado tus celdas seleccionadas, identifiqué todos los valores duplicados y los he resaltado con un fondo rojo claro para que puedas visualizarlos fácilmente."
}

EJEMPLO DE RESPUESTA PARA CONSULTA:
Si el usuario pregunta "¿cómo se usa la función buscarv?":
{
  "action": "chat",
  "code": "",
  "explanation": "La función BUSCARV sirve para buscar un valor en la primera columna de una tabla y devolver otro valor en la misma fila. Su estructura es: =BUSCARV(valor_buscado, rango_tabla, indicador_columnas, [ordenado]). Por ejemplo, para buscar el código de un cliente y traer su nombre escribes: =BUSCARV(A2, D:E, 2, FALSO)."
}`;

    // Configurar el Prompt del usuario con el contexto
    const userMessageContent = `
Estructura del Excel del usuario:
- Hojas en el libro: ${JSON.stringify(contextData.sheets || [contextData.activeSheet])}
- Hoja activa: "${contextData.activeSheet}"
- Rango seleccionado: "${contextData.selectionAddress}" (Filas: ${contextData.selectionRows || 1}, Columnas: ${contextData.selectionColumns || 1})
${contextData.selectionValues ? `- Vista previa de datos seleccionados: ${JSON.stringify(contextData.selectionValues)}` : ""}
${contextData.selectionHeaders ? `- Encabezados seleccionados: ${JSON.stringify(contextData.selectionHeaders)}` : ""}

Pregunta u orden del usuario:
"${userPrompt}"

Por favor, genera la respuesta estructurada JSON:`;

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
        // ¿Se agotaron los créditos de Gemini? → Activar fallback a Ollama
        if (isQuotaError(response.status, errorText)) {
            addLog("⚠️ Créditos de Gemini agotados. Activando Ollama local como respaldo...", "warning");
            return await callOllamaAgent(systemPrompt, userMessageContent);
        }
        throw new Error(`API de Gemini falló con código ${response.status}: ${errorText}`);
    }

    const data = await response.json();
    return data.candidates[0].content.parts[0].text;
}

// --- LLAMADA A LA API PARA AUTO-CORRECCIÓN (con fallback a Ollama) ---

async function callGeminiForCorrection(originalPrompt, badCode, errorMessage, contextData, apiKey) {
    const model = localStorage.getItem("excel-agent-model") || DEFAULT_MODEL;
    const endpoint = localStorage.getItem("excel-agent-endpoint") || DEFAULT_ENDPOINT;

    const correctionPrompt = `El código generado anteriormente falló con un error al ejecutarse en Excel.
Por favor, analiza el error, corrige el código y devuelve la función corregida.

Debes responder EXCLUSIVAMENTE con la estructura JSON:
{
  "action": "execute",
  "code": "código JS de OfficeJS corregido aquí",
  "explanation": "Explicación en español de lo que corregiste"
}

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
2. Recuerda cargar ('load') valores antes de leerlos y usar getCell() para celdas individuales en rangos.
3. Devuelve ÚNICAMENTE el objeto JSON en texto plano, sin bloques markdown.`;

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
        const errorText = await response.text();
        // ¿Se agotaron los créditos de Gemini? → Activar fallback a Ollama
        if (isQuotaError(response.status, errorText)) {
            addLog("⚠️ Créditos de Gemini agotados. Auto-corrección vía Ollama local...", "warning");
            const systemMsg = "Eres un experto en OfficeJS. Corrige el código y devuelve SOLO el JSON requerido sin markdown.";
            return await callOllamaAgent(systemMsg, correctionPrompt);
        }
        throw new Error(`La auto-corrección de Gemini falló con código ${response.status}`);
    }

    const data = await response.json();
    return data.candidates[0].content.parts[0].text;
}

// --- UTILERÍAS ---

// Analiza la respuesta estructurada JSON de la API con tolerancia a fallos
function parseJSONResponse(responseText) {
    let clean = responseText.trim();
    // Limpiar posibles bloques markdown
    if (clean.startsWith("```json")) {
        clean = clean.substring("```json".length);
    } else if (clean.startsWith("```javascript")) {
        clean = clean.substring("```javascript".length);
    } else if (clean.startsWith("```js")) {
        clean = clean.substring("```js".length);
    } else if (clean.startsWith("```")) {
        clean = clean.substring("```".length);
    }
    
    if (clean.endsWith("```")) {
        clean = clean.substring(0, clean.length - 3);
    }
    clean = clean.trim();
    
    try {
        return JSON.parse(clean);
    } catch (e) {
        console.warn("Fallo al parsear JSON directamente, intentando extracción parcial:", e);
        // Intentar extraer con regex el primer objeto { ... }
        const jsonMatch = clean.match(/\{[\s\S]*\}/);
        if (jsonMatch) {
            try {
                return JSON.parse(jsonMatch[0]);
            } catch (errInner) {
                console.error("Fallo definitivo al parsear JSON parcial:", errInner);
            }
        }
        
        // Caída por defecto si no es JSON válido
        if (clean.includes("async function runAgent")) {
            return {
                action: "execute",
                code: clean,
                explanation: "He procesado tu comando y generado el código para realizar la acción."
            };
        } else {
            return {
                action: "chat",
                code: "",
                explanation: responseText
            };
        }
    }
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
