Attribute VB_Name = "AgenteLocal"
Option Explicit

' ============================================================
'  AGENTE LOCAL PARA EXCEL - 100% tuyo, sin API keys, sin nube
'  Requiere: Ollama instalado y corriendo en tu PC (localhost)
'  Descarga: https://ollama.com
' ============================================================

Const OLLAMA_URL As String = "http://localhost:11434/api/chat"
Const OLLAMA_MODEL As String = "llama3.2:3b"   ' cambia a "qwen2.5:7b" si quieres mas capacidad (mas lento)

' ---- Llama al modelo local y devuelve su respuesta ----
Function PreguntarAgenteLocal(promptText As String) As String
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Timeouts largos porque en CPU una respuesta puede tardar bastante
    ' (resolve, connect, send, receive) en milisegundos
    http.SetTimeouts 5000, 5000, 10000, 300000

    Dim body As String
    body = "{""model"":""" & OLLAMA_MODEL & """,""messages"":[{""role"":""user"",""content"":" & _
           JsonEscape(promptText) & "}],""stream"":false}"

    On Error GoTo ErrHandler
    http.Open "POST", OLLAMA_URL, False
    http.setRequestHeader "content-type", "application/json"
    http.Send body

    If http.Status <> 200 Then
        PreguntarAgenteLocal = "ERROR " & http.Status & ": " & http.responseText & _
            vbCrLf & vbCrLf & "Verifica que Ollama este corriendo (abre una terminal y ejecuta: ollama serve)"
        Exit Function
    End If

    PreguntarAgenteLocal = ExtractContent(http.responseText)
    Exit Function

ErrHandler:
    PreguntarAgenteLocal = "ERROR de conexion: " & Err.Description & vbCrLf & _
        "Revisa que Ollama este instalado y corriendo en este PC (http://localhost:11434)."
End Function

' ---- Escapa un string para incluirlo como valor JSON ----
Function JsonEscape(s As String) As String
    Dim r As String
    r = s
    r = Replace(r, "\", "\\")
    r = Replace(r, """", "\""")
    r = Replace(r, vbCrLf, "\n")
    r = Replace(r, vbLf, "\n")
    r = Replace(r, vbCr, "\n")
    r = Replace(r, vbTab, "\t")
    JsonEscape = """" & r & """"
End Function

' ---- Extrae message.content de la respuesta JSON de Ollama sin librerias externas ----
Function ExtractContent(jsonResp As String) As String
    Dim marker As String
    marker = """content"":"""
    Dim startPos As Long
    startPos = InStr(jsonResp, marker)
    If startPos = 0 Then
        ExtractContent = "No se pudo leer la respuesta: " & jsonResp
        Exit Function
    End If
    startPos = startPos + Len(marker)

    Dim i As Long, ch As String, nextCh As String, result As String
    i = startPos
    Do While i <= Len(jsonResp)
        ch = Mid(jsonResp, i, 1)
        If ch = "\" Then
            nextCh = Mid(jsonResp, i + 1, 1)
            Select Case nextCh
                Case "n": result = result & vbLf
                Case "t": result = result & vbTab
                Case "\": result = result & "\"
                Case """": result = result & """"
                Case Else: result = result & nextCh
            End Select
            i = i + 2
        ElseIf ch = """" Then
            Exit Do
        Else
            result = result & ch
            i = i + 1
        End If
    Loop
    ExtractContent = result
End Function

' ---- Convierte un rango de celdas a texto plano (tabulado) para dar contexto ----
Function RangeToText(rng As Range) As String
    Dim r As Range, c As Range
    Dim rowText As String, result As String
    For Each r In rng.Rows
        rowText = ""
        For Each c In r.Cells
            rowText = rowText & CStr(c.Value) & vbTab
        Next c
        result = result & rowText & vbCrLf
    Next r
    RangeToText = result
End Function

' ============================================================
'  COMANDOS LISTOS PARA USAR (Alt+F8 y ejecutar, o asignar a un boton)
' ============================================================

' 1) Selecciona un rango, ejecuta esto, escribe tu instruccion -> respuesta en ventana emergente
Sub PreguntarSobreSeleccion()
    Dim instruccion As String
    instruccion = InputBox("Que quieres que el agente haga con la seleccion?", "Agente Local")
    If instruccion = "" Then Exit Sub

    Dim contexto As String
    contexto = "Estos son datos de una hoja de Excel:" & vbCrLf & RangeToText(Selection) & _
               vbCrLf & "Instruccion: " & instruccion

    Application.StatusBar = "Pensando... (puede tardar en CPU)"
    Dim respuesta As String
    respuesta = PreguntarAgenteLocal(contexto)
    Application.StatusBar = False

    MsgBox respuesta, vbInformation, "Respuesta del agente local"
End Sub

' 2) Escribe una instruccion en una celda, selecciona esa celda, ejecuta
'    -> la respuesta se escribe en la celda de al lado
Sub EscribirRespuestaEnCeldaVecina()
    Dim celdaOrigen As Range
    Set celdaOrigen = Selection.Cells(1, 1)

    Dim instruccion As String
    instruccion = CStr(celdaOrigen.Value)
    If instruccion = "" Then
        MsgBox "La celda seleccionada esta vacia. Escribe una instruccion primero.", vbExclamation
        Exit Sub
    End If

    Application.StatusBar = "Pensando... (puede tardar en CPU)"
    Dim respuesta As String
    respuesta = PreguntarAgenteLocal(instruccion)
    Application.StatusBar = False

    celdaOrigen.Offset(0, 1).Value = respuesta
End Sub

' 3) Pide al agente que analice TODA la hoja activa
Sub AnalizarHojaActiva()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    Dim usado As Range
    Set usado = ws.UsedRange

    Dim instruccion As String
    instruccion = InputBox("Que analisis quieres sobre la hoja '" & ws.Name & "'?", "Agente Local")
    If instruccion = "" Then Exit Sub

    Dim contexto As String
    contexto = "Datos de la hoja '" & ws.Name & "':" & vbCrLf & RangeToText(usado) & _
               vbCrLf & "Instruccion: " & instruccion

    Application.StatusBar = "Analizando hoja completa... (puede tardar en CPU)"
    Dim respuesta As String
    respuesta = PreguntarAgenteLocal(contexto)
    Application.StatusBar = False

    MsgBox respuesta, vbInformation, "Analisis del agente local - " & ws.Name
End Sub

' 4) Prueba rapida de conexion (usalo primero para confirmar que todo funciona)
Sub ProbarConexion()
    Dim respuesta As String
    respuesta = PreguntarAgenteLocal("Responde solo con: 'Conexion exitosa, agente local funcionando.'")
    MsgBox respuesta, vbInformation, "Prueba de conexion"
End Sub
