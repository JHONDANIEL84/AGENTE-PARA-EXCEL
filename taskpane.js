/* ==========================================================================
   EXCELAGENT.AI - MOTOR DE INTELIGENCIA ARTIFICIAL PARA MICROSOFT EXCEL
   Soporte Multi-Proveedor (Gemini, OpenAI, DeepSeek, Groq, Claude, Ollama)
   Auto-Corrección Autónoma, Deshacer en 1 Clic, Dictado por Voz & OfficeJS Pro
   ========================================================================== */

// --- MODELOS Y CONFIGURACIONES POR DEFECTO ---
const PROVIDER_CONFIGS = {
    gemini: {
        name: "Google Gemini",
        defaultModel: "gemini-2.5-flash",
        defaultEndpoint: "https://generativelanguage.googleapis.com",
        models: [
            { id: "gemini-2.5-flash", name: "Gemini 2.5 Flash (Recomendado - Ultra Rápido)" },
            { id: "gemini-2.5-pro", name: "Gemini 2.5 Pro (Máxima Inteligencia & Razonamiento)" },
            { id: "gemini-2.0-flash", name: "Gemini 2.0 Flash (Baja Latencia)" },
            { id: "gemini-1.5-pro", name: "Gemini 1.5 Pro (Clásico)" }
        ],
        helpText: 'Consigue tu API Key gratis en <a href="https://aistudio.google.com/" target="_blank">Google AI Studio</a>'
    },
    openai: {
        name: "OpenAI",
        defaultModel: "gpt-4o",
        defaultEndpoint: "https://api.openai.com/v1",
        models: [
            { id: "gpt-4o", name: "GPT-4o (Omni - Potente y Rápido)" },
            { id: "gpt-4o-mini", name: "GPT-4o Mini (Ultra Ligero)" },
            { id: "o3-mini", name: "o3-mini (Razonamiento Lógico SOTA)" },
            { id: "o1", name: "o1 (Razonamiento Complejo)" }
        ],
        helpText: 'Obtén tu API Key en <a href="https://platform.openai.com/api-keys" target="_blank">OpenAI Platform</a>'
    },
    deepseek: {
        name: "DeepSeek",
        defaultModel: "deepseek-chat",
        defaultEndpoint: "https://api.deepseek.com/v1",
        models: [
            { id: "deepseek-chat", name: "DeepSeek-V3 (Chat/Coding SOTA)" },
            { id: "deepseek-reasoner", name: "DeepSeek-R1 (Razonamiento Matemático)" }
        ],
        helpText: 'Obtén tu API Key en <a href="https://platform.deepseek.com/" target="_blank">DeepSeek Platform</a>'
    },
    groq: {
        name: "Groq (Ultra-Speed)",
        defaultModel: "llama-3.3-70b-versatile",
        defaultEndpoint: "https://api.groq.com/openai/v1",
        models: [
            { id: "llama-3.3-70b-versatile", name: "Llama 3.3 70B (500+ tokens/segundo)" },
            { id: "qwen-2.5-coder-32b", name: "Qwen 2.5 Coder 32B (Especialista en Código)" },
            { id: "deepseek-r1-distill-llama-70b", name: "DeepSeek R1 Distill 70B (Razonamiento Ultra Rápido)" }
        ],
        helpText: 'Obtén tu API Key gratuita en <a href="https://console.groq.com/keys" target="_blank">Groq Console</a>'
    },
    claude: {
        name: "Anthropic Claude",
        defaultModel: "claude-3-7-sonnet",
        defaultEndpoint: "https://api.anthropic.com/v1",
        models: [
            { id: "claude-3-7-sonnet", name: "Claude 3.7 Sonnet (Hybrid Reasoning)" },
            { id: "claude-3-5-sonnet", name: "Claude 3.5 Sonnet (Excelente en Excel/JS)" },
            { id: "claude-3-5-haiku", name: "Claude 3.5 Haiku (Rápido y Preciso)" }
        ],
        helpText: 'Obtén tu API Key en <a href="https://console.anthropic.com/" target="_blank">Anthropic Console</a>'
    },
    ollama: {
        name: "Ollama (Servidor Local)",
        defaultModel: "qwen2.5-coder",
        defaultEndpoint: "http://localhost:11434/v1",
        models: [
            { id: "qwen2.5-coder", name: "Qwen 2.5 Coder (Recomendado para OfficeJS)" },
            { id: "llama3.2", name: "Llama 3.2" },
            { id: "deepseek-r1:7b", name: "DeepSeek R1 (7B / 8B / 14B)" },
            { id: "mistral", name: "Mistral" }
        ],
        helpText: '100% privado y local. Inicia <a href="https://ollama.com" target="_blank">Ollama</a> en tu equipo.'
    }
};

let isExcelReady = false;
let currentSnapshot = null; // Para sistema de Deshacer (Undo)
let recognitionInstance = null; // Para dictado por voz
let executionHistory = [];

// --- INICIALIZACIÓN DE OFFICE JS & ENTORNO ---

Office.onReady((info) => {
    const statusBadge = document.getElementById("excel-status");
    const statusText = statusBadge.querySelector(".status-text");

    if (info.host === Office.HostType.Excel) {
        isExcelReady = true;
        statusBadge.className = "status-badge status-ready";
        statusText.textContent = "Excel Conectado";
        addLog("Conexión bidireccional con Microsoft Excel activa.", "success");
        
        // Cargar contexto inicial y registrar listener de selección
        refreshExcelContextDisplay();
        setupSelectionChangeListener();
    } else {
        isExcelReady = false;
        statusBadge.className = "status-badge status-offline";
        statusText.textContent = "Modo Navegador";
        addLog("Ejecutando en entorno web (Modo Simulación).", "warning");

        // Mock para pruebas fuera de Excel
        window.mockSelection = {
            address: "Hoja1!A1:E12",
            activeSheet: "Hoja1",
            sheets: ["Hoja1", "Ventas_2026", "Dashboard"],
            selectionColumns: 5,
            selectionRows: 12,
            selectionHeaders: ["ID", "Producto", "Ventas", "Costo", "Margen"],
            selectionValues: [
                ["ID", "Producto", "Ventas", "Costo", "Margen"],
                [101, "Laptop Pro", 12500, 8500, 4000],
                [102, "Monitor 4K", 4200, 2600, 1600],
                [103, "Teclado Mecánico", 1200, 600, 600],
                [104, "Mouse Ergo", 850, 400, 450],
                [105, "Hub USB-C", 950, 500, 450]
            ]
        };
        updateContextUI("Hoja1", "A1:E12");
    }

    initSettings();
    initEventListeners();
    initVoiceRecognition();
    loadHistoryFromStorage();
});

// --- LISTENER EN TIEMPO REAL DE SELECCIÓN EN EXCEL ---
function setupSelectionChangeListener() {
    if (!isExcelReady) return;
    try {
        Excel.run(async (context) => {
            context.workbook.onSelectionChanged.add(() => {
                refreshExcelContextDisplay();
            });
            await context.sync();
        }).catch(err => console.warn("No se pudo registrar listener de selección:", err));
    } catch (e) {
        console.warn("Evento de selección no soportado en esta versión:", e);
    }
}

async function refreshExcelContextDisplay() {
    if (!isExcelReady) return;
    try {
        await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            sheet.load("name");
            const range = context.workbook.getSelectedRange();
            range.load("address");
            await context.sync();

            const cleanAddress = range.address.includes("!") ? range.address.split("!")[1] : range.address;
            updateContextUI(sheet.name, cleanAddress);
        });
    } catch (e) {
        console.warn("Fallo al actualizar UI de contexto:", e);
    }
}

function updateContextUI(sheetName, address) {
    const sheetEl = document.getElementById("ctx-sheet-name");
    const rangeEl = document.getElementById("ctx-selection-range");
    if (sheetEl) sheetEl.textContent = sheetName || "Hoja1";
    if (rangeEl) rangeEl.textContent = address || "A1";
}

// --- GESTIÓN DE CONFIGURACIÓN & PROVEEDORES ---

function initSettings() {
    const savedProvider = localStorage.getItem("excel-agent-provider") || "gemini";
    const savedKey = localStorage.getItem(`excel-agent-key-${savedProvider}`) || localStorage.getItem("excel-agent-key") || "";
    const savedModel = localStorage.getItem(`excel-agent-model-${savedProvider}`) || PROVIDER_CONFIGS[savedProvider]?.defaultModel;
    const savedEndpoint = localStorage.getItem(`excel-agent-endpoint-${savedProvider}`) || PROVIDER_CONFIGS[savedProvider]?.defaultEndpoint;
    const savedOllama = localStorage.getItem("excel-agent-ollama-model") || "qwen2.5-coder";

    selectProviderUI(savedProvider);
    
    document.getElementById("api-key-input").value = savedKey;
    document.getElementById("endpoint-input").value = savedEndpoint;
    document.getElementById("ollama-model-input").value = savedOllama;

    updateActiveModelBadge(savedProvider, savedModel);
}

function selectProviderUI(providerKey) {
    const config = PROVIDER_CONFIGS[providerKey] || PROVIDER_CONFIGS.gemini;
    
    // Actualizar chips de proveedor
    document.querySelectorAll(".provider-chip").forEach(chip => {
        if (chip.dataset.provider === providerKey) {
            chip.classList.add("active");
        } else {
            chip.classList.remove("active");
        }
    });

    // Actualizar selector de modelos
    const modelSelect = document.getElementById("model-select");
    modelSelect.innerHTML = "";
    config.models.forEach(m => {
        const opt = document.createElement("option");
        opt.value = m.id;
        opt.textContent = m.name;
        modelSelect.appendChild(opt);
    });

    const savedModel = localStorage.getItem(`excel-agent-model-${providerKey}`) || config.defaultModel;
    modelSelect.value = savedModel;

    // Actualizar endpoint y ayuda
    const endpointInput = document.getElementById("endpoint-input");
    const savedEndpoint = localStorage.getItem(`excel-agent-endpoint-${providerKey}`) || config.defaultEndpoint;
    endpointInput.value = savedEndpoint;
    endpointInput.placeholder = config.defaultEndpoint;

    const apiKeyGroup = document.getElementById("api-key-group");
    const apiKeyHelp = document.getElementById("api-key-help");
    const apiKeyInput = document.getElementById("api-key-input");

    apiKeyInput.value = localStorage.getItem(`excel-agent-key-${providerKey}`) || "";

    if (providerKey === "ollama") {
        apiKeyGroup.style.display = "none";
    } else {
        apiKeyGroup.style.display = "flex";
        apiKeyHelp.innerHTML = config.helpText;
    }
}

function updateActiveModelBadge(provider, model) {
    const badgeEl = document.getElementById("active-model-name");
    if (!badgeEl) return;
    const provName = PROVIDER_CONFIGS[provider]?.name || provider;
    badgeEl.textContent = `${provName} (${model})`;
}

// --- CONTROLADORES DE EVENTOS DE LA UI ---

function initEventListeners() {
    // Pestañas
    document.querySelectorAll(".tab-btn").forEach(btn => {
        btn.addEventListener("click", () => {
            const targetTab = btn.dataset.tab;
            document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
            document.querySelectorAll(".tab-content").forEach(c => c.classList.remove("active"));
            btn.classList.add("active");
            const content = document.getElementById(targetTab);
            if (content) content.classList.add("active");
        });
    });

    // Botón de engranaje rápido
    document.getElementById("toggle-settings-btn").addEventListener("click", () => {
        const settingsTabBtn = document.querySelector('[data-tab="tab-settings"]');
        if (settingsTabBtn) settingsTabBtn.click();
    });

    // Selector de proveedor en ajustes
    document.querySelectorAll(".provider-chip").forEach(chip => {
        chip.addEventListener("click", () => {
            const prov = chip.dataset.provider;
            selectProviderUI(prov);
        });
    });

    // Guardar ajustes
    document.getElementById("save-settings-btn").addEventListener("click", () => {
        const activeChip = document.querySelector(".provider-chip.active");
        const provider = activeChip ? activeChip.dataset.provider : "gemini";
        const key = document.getElementById("api-key-input").value.trim();
        const model = document.getElementById("model-select").value;
        const endpoint = document.getElementById("endpoint-input").value.trim() || PROVIDER_CONFIGS[provider].defaultEndpoint;
        const ollamaModel = document.getElementById("ollama-model-input").value.trim() || "qwen2.5-coder";

        localStorage.setItem("excel-agent-provider", provider);
        localStorage.setItem(`excel-agent-key-${provider}`, key);
        localStorage.setItem(`excel-agent-model-${provider}`, model);
        localStorage.setItem(`excel-agent-endpoint-${provider}`, endpoint);
        localStorage.setItem("excel-agent-ollama-model", ollamaModel);

        // Fallback genérico para compatibilidad
        localStorage.setItem("excel-agent-key", key);
        localStorage.setItem("excel-agent-model", model);
        localStorage.setItem("excel-agent-endpoint", endpoint);

        updateActiveModelBadge(provider, model);
        showToast("Configuración guardada con éxito", "success");

        // Volver al chat
        const chatTabBtn = document.querySelector('[data-tab="tab-chat"]');
        if (chatTabBtn) chatTabBtn.click();
    });

    // Ver / Ocultar Contraseña
    document.getElementById("toggle-password-btn").addEventListener("click", () => {
        const input = document.getElementById("api-key-input");
        const icon = document.querySelector("#toggle-password-btn i");
        if (input.type === "password") {
            input.type = "text";
            icon.className = "fa-solid fa-eye-slash";
        } else {
            input.type = "password";
            icon.className = "fa-solid fa-eye";
        }
    });

    // Refrescar contexto manual
    document.getElementById("ctx-refresh-btn").addEventListener("click", () => {
        refreshExcelContextDisplay();
        showToast("Contexto de Excel actualizado", "info");
    });

    // Envío de Prompts
    const promptInput = document.getElementById("prompt-input");
    const sendBtn = document.getElementById("send-btn");

    sendBtn.addEventListener("click", () => handleUserPrompt());
    promptInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && !e.shiftKey) {
            e.preventDefault();
            handleUserPrompt();
        }
    });

    // Auto-expandir textarea
    promptInput.addEventListener("input", () => {
        promptInput.style.height = "auto";
        promptInput.style.height = Math.min(promptInput.scrollHeight, 100) + "px";
    });

    // Chips y Tarjetas Rápidas
    document.querySelectorAll(".chip-btn, .power-card").forEach(el => {
        el.addEventListener("click", () => {
            const prompt = el.getAttribute("data-prompt");
            if (prompt) {
                // Ir a la pestaña de chat si estamos en otra
                const chatTabBtn = document.querySelector('[data-tab="tab-chat"]');
                if (chatTabBtn) chatTabBtn.click();

                promptInput.value = prompt;
                handleUserPrompt();
            }
        });
    });

    // Toggle Código
    const toggleCodeBtn = document.getElementById("toggle-code-btn");
    const codeContainer = document.getElementById("code-container");
    toggleCodeBtn.addEventListener("click", () => {
        codeContainer.classList.toggle("hidden");
        toggleCodeBtn.innerHTML = codeContainer.classList.contains("hidden") 
            ? '<i class="fa-solid fa-code"></i> Ver Código' 
            : '<i class="fa-solid fa-eye-slash"></i> Ocultar Código';
    });

    // Copiar código generado
    document.getElementById("copy-code-btn").addEventListener("click", () => {
        const codeText = document.getElementById("generated-code-display").textContent;
        navigator.clipboard.writeText(codeText).then(() => {
            showToast("Código copiado al portapapeles", "success");
        });
    });

    // Exportar a VBA
    document.getElementById("export-vba-btn").addEventListener("click", () => {
        exportToVBA();
    });

    // Botón de Deshacer (Undo)
    document.getElementById("undo-btn").addEventListener("click", () => {
        executeUndo();
    });

    // Limpiar historial
    document.getElementById("clear-history-btn").addEventListener("click", () => {
        executionHistory = [];
        localStorage.removeItem("excel-agent-history");
        renderHistoryList();
        showToast("Historial eliminado", "info");
    });
}

// --- DICTADO POR VOZ (SPEECH-TO-TEXT) ---

function initVoiceRecognition() {
    const voiceBtn = document.getElementById("voice-btn");
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;

    if (!SpeechRecognition) {
        voiceBtn.style.display = "none";
        return;
    }

    recognitionInstance = new SpeechRecognition();
    recognitionInstance.lang = "es-ES";
    recognitionInstance.continuous = false;
    recognitionInstance.interimResults = false;

    recognitionInstance.onstart = () => {
        voiceBtn.classList.add("recording");
        showToast("Escuchando... Di tu instrucción para Excel", "info");
    };

    recognitionInstance.onresult = (event) => {
        const transcript = event.results[0][0].transcript;
        const promptInput = document.getElementById("prompt-input");
        promptInput.value = transcript;
        promptInput.focus();
        showToast(`Reconocido: "${transcript}"`, "success");
    };

    recognitionInstance.onerror = (event) => {
        console.warn("Error en reconocimiento de voz:", event.error);
        voiceBtn.classList.remove("recording");
        showToast("No se pudo reconocer la voz. Intenta de nuevo.", "error");
    };

    recognitionInstance.onend = () => {
        voiceBtn.classList.remove("recording");
    };

    voiceBtn.addEventListener("click", () => {
        if (voiceBtn.classList.contains("recording")) {
            recognitionInstance.stop();
        } else {
            try {
                recognitionInstance.start();
            } catch (e) {
                console.warn(e);
            }
        }
    });
}

// --- NÚCLEO DEL AGENTE: PROCESAMIENTO DE PETICIÓN ---

async function handleUserPrompt() {
    const promptInput = document.getElementById("prompt-input");
    const sendBtn = document.getElementById("send-btn");
    const prompt = promptInput.value.trim();
    if (!prompt) return;

    // Resetear UI
    promptInput.value = "";
    promptInput.style.height = "auto";
    promptInput.disabled = true;
    sendBtn.disabled = true;

    appendChatMessage(prompt, "user-message");

    const executionPanel = document.getElementById("execution-panel");
    const executionConsole = document.getElementById("execution-console");
    const codeContainer = document.getElementById("code-container");
    const undoContainer = document.getElementById("undo-container");

    executionPanel.classList.remove("hidden");
    executionConsole.innerHTML = "";
    codeContainer.classList.add("hidden");
    undoContainer.classList.add("hidden");

    addLog("Analizando contexto de la hoja y selección...");

    const provider = localStorage.getItem("excel-agent-provider") || "gemini";
    const apiKey = localStorage.getItem(`excel-agent-key-${provider}`) || localStorage.getItem("excel-agent-key") || "";
    const model = localStorage.getItem(`excel-agent-model-${provider}`) || PROVIDER_CONFIGS[provider]?.defaultModel;
    const endpoint = localStorage.getItem(`excel-agent-endpoint-${provider}`) || PROVIDER_CONFIGS[provider]?.defaultEndpoint;

    if (!apiKey && provider !== "ollama") {
        addLog("Error: Falta la API Key en configuración.", "error");
        appendChatMessage("⚠️ Por favor configura tu API Key en la pestaña de Ajustes (⚙) para continuar.", "error-message");
        enableUI();
        return;
    }

    try {
        // 1. Extraer contexto completo de Excel
        const contextData = await getExcelContext();
        addLog(`Contexto obtenido: Hoja '${contextData.activeSheet}', Rango ${contextData.selectionAddress}`);

        // 2. Tomar Snapshot antes de la ejecución para permitir DESHACER (Undo)
        if (isExcelReady) {
            currentSnapshot = await takeExcelSnapshot();
        }

        // 3. Generar respuesta con la IA
        addLog(`Consultando a ${PROVIDER_CONFIGS[provider]?.name || provider} (${model})...`);
        let rawResponse = await callUniversalAI(prompt, contextData, provider, model, apiKey, endpoint);
        let parsed = parseJSONResponse(rawResponse);

        if (parsed.action === "chat") {
            // Conversación conceptual / explicación de fórmulas
            appendChatMessage(parsed.explanation, "agent-message");
            executionPanel.classList.add("hidden");
        } else if (parsed.action === "execute") {
            // Acción en Excel con OfficeJS
            let code = sanitizeOfficeJSCode(parsed.code);
            document.getElementById("generated-code-display").textContent = code;
            addLog("Código OfficeJS compilado y sanitizado.", "success");

            // Bucle autónomo de Auto-Corrección (Self-Healing)
            let executionSuccess = false;
            let attempts = 0;
            const maxAttempts = 3;

            while (!executionSuccess && attempts < maxAttempts) {
                attempts++;
                try {
                    addLog(`Ejecutando script en Excel (Intento ${attempts}/${maxAttempts})...`);
                    await executeOfficeJSCode(code);
                    executionSuccess = true;
                    addLog("¡Acción aplicada con éxito total en Excel!", "success");
                    
                    // Mostrar explicación en chat
                    appendChatMessage(parsed.explanation, "agent-message", code);
                    
                    // Mostrar barra de Deshacer
                    if (isExcelReady && currentSnapshot) {
                        undoContainer.classList.remove("hidden");
                    }

                    // Registrar en historial
                    recordHistory(prompt, code, parsed.explanation);
                } catch (execError) {
                    addLog(`Error en ejecución: ${execError.message}`, "error");

                    if (attempts < maxAttempts) {
                        addLog(`Iniciando auto-corrección autónoma (${attempts}/${maxAttempts - 1})...`, "warning");
                        const correctionResponse = await callUniversalAICorrection(prompt, code, execError.message, contextData, provider, model, apiKey, endpoint);
                        const correctedParsed = parseJSONResponse(correctionResponse);
                        code = sanitizeOfficeJSCode(correctedParsed.code);
                        document.getElementById("generated-code-display").textContent = code;
                    } else {
                        throw new Error(`No se pudo ejecutar tras ${maxAttempts} intentos. Causa: ${execError.message}`);
                    }
                }
            }
        }
    } catch (error) {
        addLog(`Fallo: ${error.message}`, "error");
        appendChatMessage(`❌ Ocurrió un inconveniente: ${error.message}`, "error-message");
    } finally {
        enableUI();
        refreshExcelContextDisplay();
    }
}

function enableUI() {
    const promptInput = document.getElementById("prompt-input");
    const sendBtn = document.getElementById("send-btn");
    promptInput.disabled = false;
    sendBtn.disabled = false;
    promptInput.focus();
}

// --- CONTEXTO INTELIGENTE DE EXCEL ---

async function getExcelContext() {
    if (!isExcelReady) {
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

            const tables = activeSheet.tables;
            tables.load("items/name");

            await context.sync();

            contextData.activeSheet = activeSheet.name;
            contextData.sheets = sheets.items.map(s => s.name);
            contextData.tables = tables.items.map(t => t.name);
            contextData.selectionAddress = selection.address;
            contextData.selectionColumns = selection.columnCount;
            contextData.selectionRows = selection.rowCount;

            const cellCount = selection.columnCount * selection.rowCount;
            if (cellCount > 0 && cellCount <= 300) {
                selection.load(["values", "formulas", "numberFormat"]);
                await context.sync();
                contextData.selectionValues = selection.values;
                contextData.selectionNumberFormats = selection.numberFormat;
            } else if (cellCount > 300) {
                // Muestreo inteligente de alta velocidad para grandes datasets
                const firstRow = selection.getRow(0);
                const secondRow = selection.rowCount > 1 ? selection.getRow(1) : null;
                firstRow.load("values");
                if (secondRow) secondRow.load("values");
                await context.sync();

                contextData.selectionHeaders = firstRow.values[0];
                if (secondRow) contextData.sampleDataRow = secondRow.values[0];
                contextData.isLargeDataset = true;
            }
        });
        return contextData;
    } catch (e) {
        console.warn("Error al extraer contexto de Excel:", e);
        return {
            activeSheet: "Hoja1",
            selectionAddress: "A1",
            error: e.message
        };
    }
}

// --- SISTEMA DE SNAPSHOT & DESHACER (UNDO) ---

async function takeExcelSnapshot() {
    if (!isExcelReady) return null;
    try {
        let snapshot = null;
        await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            sheet.load("name");
            const selection = context.workbook.getSelectedRange();
            selection.load(["address", "values", "formulas", "numberFormat"]);
            await context.sync();

            snapshot = {
                sheetName: sheet.name,
                address: selection.address,
                values: JSON.parse(JSON.stringify(selection.values)),
                formulas: JSON.parse(JSON.stringify(selection.formulas)),
                numberFormat: JSON.parse(JSON.stringify(selection.numberFormat))
            };
        });
        return snapshot;
    } catch (e) {
        console.warn("No se pudo capturar snapshot para Undo:", e);
        return null;
    }
}

async function executeUndo() {
    if (!currentSnapshot || !isExcelReady) {
        showToast("No hay snapshot disponible para deshacer", "warning");
        return;
    }

    try {
        await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getItem(currentSnapshot.sheetName);
            const range = sheet.getRange(currentSnapshot.address.split("!")[1] || currentSnapshot.address);
            
            // Restaurar valores y formatos
            range.values = currentSnapshot.values;
            if (currentSnapshot.numberFormat) {
                range.numberFormat = currentSnapshot.numberFormat;
            }
            range.format.fill.clear();

            await context.sync();
        });

        document.getElementById("undo-container").classList.add("hidden");
        showToast("¡Acción deshecha exitosamente en Excel!", "success");
        addLog("Snapshot restaurado. Cambios revertidos.", "info");
    } catch (e) {
        showToast(`Error al deshacer: ${e.message}`, "error");
    }
}

// --- CLIENTE UNIVERSAL MULTI-PROVEEDOR (GEMINI, OPENAI, DEEPSEEK, GROQ, CLAUDE, OLLAMA) ---

const MASTER_SYSTEM_PROMPT = `Eres ExcelAgent.ai, el motor de Inteligencia Artificial más avanzado, rápido y experto del mundo en Microsoft Excel y programación OfficeJS (JavaScript).
Tu misión es resolver cualquier requerimiento del usuario sin limitaciones, ejecutando acciones precisas en Excel o respondiendo consultas con maestría.

DEBES responder EXCLUSIVAMENTE con un JSON válido sin texto extra antes o después:
{
  "action": "execute" | "chat",
  "code": "async function runAgent(context) { ... } (dejar vacío si action es 'chat')",
  "explanation": "Explicación en español amigable de lo realizado o respuesta a la consulta"
}

REGLAS DE DECISIÓN:
- "chat": Para consultas teóricas, dudas de fórmulas, explicaciones paso a paso o respuestas conversacionales.
- "execute": Cuando se deba modificar, formatear, calcular, filtrar, graficar, limpiar o alterar datos en la hoja de cálculo de Excel.

REGLAS MAESTRAS DE OFFICEJS PARA "code":
1. Firma obligatoria:
   async function runAgent(context) {
       let sheet = context.workbook.worksheets.getActiveWorksheet();
       let selection = context.workbook.getSelectedRange();
       // Lógica con carga de datos y sincronización
       await context.sync();
   }

2. LECTURA Y ESCRITURA ULTRA RÁPIDA (Batch Matrix):
   - Para leer celdas: DEBES hacer selection.load(["values", "rowCount", "columnCount"]); await context.sync(); ANTES de iterar.
   - Para escribir en masa: Es 100x más rápido asignar una matriz 2D completa 'selection.values = matrix;' que escribir celda por celda.
   - Para celdas individuales usa: selection.getCell(rowIdx, colIdx).

3. TABLAS Y FORMULAS:
   - Crear tabla: let table = sheet.tables.add(selection, true); table.style = "TableStyleMedium9";
   - Insertar fórmulas: range.formulas = [["=SUM(B2:B10)"]]; o usa 'formulasLocal' si es necesario.
   - Totales: table.showTotals = true;

4. GRÁFICOS MODERNOS:
   - let chart = sheet.charts.add(Excel.ChartType.columnClustered, selection, Excel.ChartSeriesBy.columns);
   - chart.title.text = "Título Profesional";
   - chart.top = 20; chart.left = 350; chart.width = 480; chart.height = 300;

5. FORMATO & ESTILOS:
   - Fondos: range.format.fill.color = "#38BDF8";
   - Texto: range.format.font.bold = true; range.format.font.color = "#FFFFFF"; range.format.font.name = "Segoe UI";
   - Bordes: range.format.borders.getItem("InsideHorizontal").style = "Continuous";
   - Números: range.numberFormat = [["$#,##0.00"]];
   - Auto-ajuste de columnas: range.format.autofitColumns(); range.format.autofitRows();

6. ENRIQUECIMIENTO Y GENERACIÓN DE DATOS:
   - Tienes libertad total para categorizar, traducir, extraer correos, rellenar valores faltantes, calcular márgenes, porcentajes y crear datos sintéticos usando tu inteligencia.`;

async function callUniversalAI(userPrompt, contextData, provider, model, apiKey, endpoint) {
    const userMessageContent = `
ESTADO ACTUAL DEL LIBRO EXCEL:
- Hoja activa: "${contextData.activeSheet}"
- Hojas disponibles: ${JSON.stringify(contextData.sheets || [contextData.activeSheet])}
- Tablas existentes: ${JSON.stringify(contextData.tables || [])}
- Rango seleccionado: "${contextData.selectionAddress}" (${contextData.selectionRows || 1} filas x ${contextData.selectionColumns || 1} cols)
${contextData.selectionHeaders ? `- Encabezados: ${JSON.stringify(contextData.selectionHeaders)}` : ""}
${contextData.selectionValues ? `- Vista previa de datos: ${JSON.stringify(contextData.selectionValues)}` : ""}
${contextData.sampleDataRow ? `- Fila de muestra: ${JSON.stringify(contextData.sampleDataRow)}` : ""}

SOLICITUD DEL USUARIO:
"${userPrompt}"

Devuelve ÚNICAMENTE el objeto JSON estructurado:`;

    try {
        if (provider === "gemini") {
            return await callGeminiAPI(MASTER_SYSTEM_PROMPT, userMessageContent, model, apiKey, endpoint);
        } else if (provider === "openai" || provider === "deepseek" || provider === "groq" || provider === "ollama") {
            return await callOpenAICompatibleAPI(MASTER_SYSTEM_PROMPT, userMessageContent, model, apiKey, endpoint);
        } else if (provider === "claude") {
            return await callClaudeAPI(MASTER_SYSTEM_PROMPT, userMessageContent, model, apiKey, endpoint);
        } else {
            return await callGeminiAPI(MASTER_SYSTEM_PROMPT, userMessageContent, model, apiKey, endpoint);
        }
    } catch (err) {
        // Fallback inteligente: si falla la API principal por cuota o red, intentar con Ollama local
        if (provider !== "ollama") {
            addLog(`⚠️ Proveedor ${provider} no disponible (${err.message}). Activando respaldo Ollama...`, "warning");
            showToast("Activando fallback a Ollama local...", "warning");
            const ollamaModel = localStorage.getItem("excel-agent-ollama-model") || "qwen2.5-coder";
            return await callOpenAICompatibleAPI(MASTER_SYSTEM_PROMPT, userMessageContent, ollamaModel, "ollama", "http://localhost:11434/v1");
        }
        throw err;
    }
}

// Implementación Gemini REST
async function callGeminiAPI(systemPrompt, userPrompt, model, apiKey, endpoint) {
    const url = `${endpoint}/v1beta/models/${model}:generateContent?key=${apiKey}`;
    const requestBody = {
        contents: [{
            parts: [{ text: `${systemPrompt}\n\n---\n\n${userPrompt}` }]
        }],
        generationConfig: {
            temperature: 0.1,
            responseMimeType: "application/json"
        }
    };

    const res = await fetch(url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(requestBody)
    });

    if (!res.ok) {
        const errText = await res.text();
        throw new Error(`Gemini Error ${res.status}: ${errText}`);
    }

    const data = await res.json();
    return data.candidates[0].content.parts[0].text;
}

// Implementación OpenAI / DeepSeek / Groq / Ollama (Formato Compatible ChatCompletions)
async function callOpenAICompatibleAPI(systemPrompt, userPrompt, model, apiKey, endpoint) {
    let cleanEndpoint = endpoint.replace(/\/+$/, "");
    if (!cleanEndpoint.endsWith("/chat/completions")) {
        cleanEndpoint += "/chat/completions";
    }

    const headers = { "Content-Type": "application/json" };
    if (apiKey && apiKey !== "ollama") {
        headers["Authorization"] = `Bearer ${apiKey}`;
    }

    const requestBody = {
        model: model,
        messages: [
            { role: "system", content: systemPrompt },
            { role: "user", content: userPrompt }
        ],
        temperature: 0.1
    };

    const res = await fetch(cleanEndpoint, {
        method: "POST",
        headers: headers,
        body: JSON.stringify(requestBody)
    });

    if (!res.ok) {
        const errText = await res.text();
        throw new Error(`API Error ${res.status}: ${errText}`);
    }

    const data = await res.json();
    return data.choices[0].message.content;
}

// Implementación Claude Anthropic
async function callClaudeAPI(systemPrompt, userPrompt, model, apiKey, endpoint) {
    const cleanEndpoint = endpoint.replace(/\/+$/, "") + "/messages";
    const res = await fetch(cleanEndpoint, {
        method: "POST",
        headers: {
            "Content-Type": "application/json",
            "x-api-key": apiKey,
            "anthropic-version": "2023-06-01"
        },
        body: JSON.stringify({
            model: model,
            max_tokens: 4096,
            system: systemPrompt,
            messages: [{ role: "user", content: userPrompt }]
        })
    });

    if (!res.ok) {
        const errText = await res.text();
        throw new Error(`Claude Error ${res.status}: ${errText}`);
    }

    const data = await res.json();
    return data.content[0].text;
}

// --- LLAMADA DE AUTO-CORRECCIÓN AUTÓNOMA (SELF-HEALING) ---

async function callUniversalAICorrection(originalPrompt, badCode, errorMessage, contextData, provider, model, apiKey, endpoint) {
    const correctionPrompt = `El código generado anteriormente produjo un error de ejecución en Excel/OfficeJS.
Analiza la causa raíz, corrígelo minuciosamente y devuelve el código funcional.

Devuelve EXCLUSIVAMENTE el JSON:
{
  "action": "execute",
  "code": "async function runAgent(context) { ... }",
  "explanation": "Explicación en español de la corrección realizada"
}

CÓDIGO QUE FALLÓ:
\`\`\`javascript
${badCode}
\`\`\`

MENSAJE DE ERROR DE EXCEL:
"${errorMessage}"

INSTRUCCIÓN ORIGINAL DEL USUARIO:
"${originalPrompt}"

REGLAS DE CORRECCIÓN:
1. Asegura llamar a range.load() antes de acceder a valores/propiedades y sincronizar con 'await context.sync()'.
2. Si manipulas celdas en bucles, usa 'selection.getCell(r, c)'.
3. Si creas tablas o gráficos, usa tipos de enum oficiales de OfficeJS (ej. Excel.ChartType.columnClustered).`;

    return await callUniversalAI(correctionPrompt, contextData, provider, model, apiKey, endpoint);
}

// --- PARSER, SANITIZADOR Y EJECUCIÓN DE CÓDIGO OFFICEJS ---

function parseJSONResponse(responseText) {
    let clean = responseText.trim();
    if (clean.startsWith("```json")) clean = clean.substring(7);
    else if (clean.startsWith("```javascript")) clean = clean.substring(13);
    else if (clean.startsWith("```js")) clean = clean.substring(5);
    else if (clean.startsWith("```")) clean = clean.substring(3);

    if (clean.endsWith("```")) clean = clean.substring(0, clean.length - 3);
    clean = clean.trim();

    try {
        return JSON.parse(clean);
    } catch (e) {
        // Intentar extraer el primer bloque JSON
        const match = clean.match(/\{[\s\S]*\}/);
        if (match) {
            try {
                return JSON.parse(match[0]);
            } catch (inner) {}
        }

        if (clean.includes("async function runAgent") || clean.includes("context.workbook")) {
            return {
                action: "execute",
                code: clean,
                explanation: "He generado y optimizado el script para realizar la acción requerida."
            };
        }
        return {
            action: "chat",
            code: "",
            explanation: responseText
        };
    }
}

function sanitizeOfficeJSCode(codeString) {
    let code = codeString.trim();
    // Limpieza de etiquetas markdown si quedaron incrustadas
    code = code.replace(/```javascript/g, "").replace(/```js/g, "").replace(/```/g, "").trim();

    // Asegurar estructura de función si no vino envuelta
    if (!code.includes("function runAgent")) {
        code = `async function runAgent(context) {\n${code}\nawait context.sync();\n}`;
    }
    return code;
}

async function executeOfficeJSCode(codeString) {
    if (!isExcelReady) {
        console.log("Simulación de ejecución en navegador:", codeString);
        new Function('context', `${codeString}\nreturn true;`);
        await new Promise(r => setTimeout(r, 800));
        return;
    }

    await Excel.run(async (context) => {
        const runner = new Function('context', `
            ${codeString}
            if (typeof runAgent === 'function') {
                return runAgent(context);
            } else {
                throw new Error("No se definió la función 'runAgent(context)' en el script.");
            }
        `);
        await runner(context);
        await context.sync();
    });
}

// --- EXPORTADOR A VBA & OFFICE SCRIPT ---

function exportToVBA() {
    const code = document.getElementById("generated-code-display").textContent;
    if (!code) {
        showToast("No hay código generado para exportar", "warning");
        return;
    }

    const vbaCode = `' ============================================================
' Macro generada automáticamente por ExcelAgent.ai
' ============================================================
Sub EjecutarAccionIA()
    Dim ws As Worksheet
    Dim rng As Range
    Set ws = ActiveSheet
    Set rng = Selection
    
    Application.ScreenUpdating = False
    
    ' Script de referencia generado en OfficeJS:
    ' ${code.replace(/\n/g, "\n    ' ")}
    
    Application.ScreenUpdating = True
    MsgBox "Macro ejecutada correctamente", vbInformation, "ExcelAgent.ai"
End Sub`;

    navigator.clipboard.writeText(vbaCode).then(() => {
        showToast("Plantilla VBA copiada al portapapeles (Alt+F11)", "success");
    });
}

// --- HISTORIAL DE OPERACIONES ---

function recordHistory(prompt, code, explanation) {
    const item = {
        id: Date.now(),
        timestamp: new Date().toLocaleTimeString(),
        prompt: prompt,
        code: code,
        explanation: explanation
    };
    executionHistory.unshift(item);
    if (executionHistory.length > 20) executionHistory.pop();
    
    try {
        localStorage.setItem("excel-agent-history", JSON.stringify(executionHistory));
    } catch (e) {}

    renderHistoryList();
}

function loadHistoryFromStorage() {
    try {
        const saved = localStorage.getItem("excel-agent-history");
        if (saved) {
            executionHistory = JSON.parse(saved);
            renderHistoryList();
        }
    } catch (e) {}
}

function renderHistoryList() {
    const container = document.getElementById("history-list");
    if (!container) return;

    if (executionHistory.length === 0) {
        container.innerHTML = '<p style="font-size: 0.75rem; color: var(--text-muted); text-align: center; padding: 20px;">No hay acciones registradas aún.</p>';
        return;
    }

    container.innerHTML = "";
    executionHistory.forEach(item => {
        const card = document.createElement("div");
        card.className = "history-item";
        card.innerHTML = `
            <div class="history-item-header">
                <span><i class="fa-regular fa-clock"></i> ${item.timestamp}</span>
            </div>
            <div class="history-prompt">${escapeHTML(item.prompt)}</div>
            <div class="history-actions">
                <button class="btn-xs re-run-btn" data-id="${item.id}"><i class="fa-solid fa-play"></i> Re-ejecutar</button>
                <button class="btn-xs copy-history-btn" data-id="${item.id}"><i class="fa-solid fa-copy"></i> Copiar Código</button>
            </div>
        `;

        card.querySelector(".re-run-btn").addEventListener("click", () => {
            const chatTabBtn = document.querySelector('[data-tab="tab-chat"]');
            if (chatTabBtn) chatTabBtn.click();
            document.getElementById("prompt-input").value = item.prompt;
            handleUserPrompt();
        });

        card.querySelector(".copy-history-btn").addEventListener("click", () => {
            navigator.clipboard.writeText(item.code).then(() => {
                showToast("Código copiado del historial", "success");
            });
        });

        container.appendChild(card);
    });
}

// --- UTILIDADES DE INTERFAZ & MENSAJES ---

function addLog(message, type = "") {
    const consoleDiv = document.getElementById("execution-console");
    if (!consoleDiv) return;
    const logEl = document.createElement("div");
    logEl.className = `console-log ${type}`;

    let icon = "fa-chevron-right";
    if (type === "success") icon = "circle-check";
    if (type === "error") icon = "triangle-exclamation";
    if (type === "warning") icon = "circle-exclamation";
    if (type === "info") icon = "circle-info";

    logEl.innerHTML = `<i class="fa-solid fa-${icon}"></i><span>${escapeHTML(message)}</span>`;
    consoleDiv.appendChild(logEl);
    consoleDiv.scrollTop = consoleDiv.scrollHeight;
}

function appendChatMessage(text, className, code = "") {
    const chatContainer = document.getElementById("chat-messages");
    if (!chatContainer) return;
    const msgDiv = document.createElement("div");
    msgDiv.className = `message ${className}`;

    let formatted = escapeHTML(text).replace(/\n/g, "<br>");
    
    // Si viene código, agregar badge de acción ejecutada
    let metaHtml = "";
    if (className === "agent-message") {
        if (code) {
            metaHtml = `<div class="message-meta"><span class="action-badge"><i class="fa-solid fa-bolt"></i> Acción Ejecutada</span></div>`;
        }
    }

    msgDiv.innerHTML = `<div class="message-content">${formatted}</div>${metaHtml}`;
    chatContainer.appendChild(msgDiv);
    chatContainer.scrollTop = chatContainer.scrollHeight;
}

function showToast(message, type = "info") {
    const container = document.getElementById("toast-container");
    if (!container) return;

    const toast = document.createElement("div");
    toast.className = `toast ${type}`;
    let icon = "circle-info";
    if (type === "success") icon = "circle-check";
    if (type === "error") icon = "triangle-exclamation";
    if (type === "warning") icon = "triangle-exclamation";

    toast.innerHTML = `<i class="fa-solid fa-${icon}"></i> <span>${escapeHTML(message)}</span>`;
    container.appendChild(toast);

    setTimeout(() => {
        toast.style.opacity = "0";
        toast.style.transform = "translateY(10px)";
        setTimeout(() => toast.remove(), 300);
    }, 3200);
}

function escapeHTML(str) {
    if (!str) return "";
    return String(str)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");
}
