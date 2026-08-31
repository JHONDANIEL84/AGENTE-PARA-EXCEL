@echo off
echo =======================================================
echo  Configurando Antigravity para usar OLLAMA (Local)     
echo =======================================================
echo.
echo Activando variables de entorno...
set GOOGLE_GEMINI_BASE_URL=http://localhost:11434/v1
set GEMINI_API_KEY=ollama
set GEMINI_MODEL=qwen2.5-coder

echo.
echo Iniciando Antigravity IDE...
start "" "code" .
echo Listo. Puedes cerrar esta ventana.
