Attribute VB_Name = "modProyectos"
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function lstrcpyW Lib "kernel32" (ByVal lpString1 As LongPtr, ByVal lpString2 As LongPtr) As LongPtr
#Else
    Private Declare Function OpenClipboard Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function EmptyClipboard Lib "user32" () As Long
    Private Declare Function CloseClipboard Lib "user32" () As Long
    Private Declare Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As Long) As Long
    Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
    Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function lstrcpyW Lib "kernel32" (ByVal lpString1 As Long, ByVal lpString2 As Long) As Long
#End If

'==============================================================================
'  GESTIÓN DE PROYECTOS DE PROVISIÓN
'  Carga por copiar y pegar, clasificación por fase, bandejas, asignación,
'  seguimiento, resumen e historial.
'
'  Macros principales (Alt+F8):
'    InstalarLibro      Crea o repara todas las hojas del sistema.
'    CrearFormularios   (Opcional) Crea los 5 formularios automáticamente.
'    AbrirCargar        Ventana para pegar proyectos.
'    AbrirAsignar       Ventana de asignación de recursos.
'    AbrirTablero       Tablero de bandejas (arrastrar y soltar).
'
'  Todas las bandejas se generan desde la hoja BD_Proyectos.
'  En las hojas de bandeja se editan Encargado, CPE cotizado, Observaciones y Comentarios.
'==============================================================================

' ---------------------------------------------------------------- Hojas
Public Const HOJA_INICIO As String = "Inicio"
Private Const HOJA_PEGAR_ANTIGUA As String = "Pegar aquí"   ' Ya no se usa: se elimina al instalar
Public Const HOJA_BD As String = "BD_Proyectos"
Public Const HOJA_CONFIG As String = "Config"
Public Const HOJA_HIST As String = "Bitacora_Eventos"
Public Const HOJA_RESUMEN As String = "Dashboard"
Public Const HOJA_CONCILIACION As String = "Conciliación"
Public Const HOJA_HIST_MES As String = "Historial_Mensual"
Public Const HOJA_HISTORICO As String = "HistoricoProvisiones"
Public Const HOJA_ABIERTOS As String = "Casos Abiertos"
Public Const HOJA_APROV As String = "Aprovisionamientos realizados"
Public Const HOJA_AVANZAR As String = "Avanzar fase"
Public Const HOJA_ESPERA As String = "En espera"   ' Nombre heredado (consolidado en Casos Abiertos)
Public Const HOJA_MANUAL As String = "Carga manual"
Public Const HOJA_CERT As String = "Carga certificación"
Public Const HOJA_ACT_MAN As String = "Actividades Manuales"

' ---------------------------------------------------------------- Bandejas
Public Const B_POR_ASIGNAR As String = "Por asignar"
Public Const B_EN_PROCESO As String = "Asignados / En proceso"
Public Const B_AVANZAR As String = "Avanzar fase"
Public Const B_RESUELTOS As String = "Aprovisionados del día"
Public Const B_REVISADOS As String = "Revisados"
Public Const B_ESPERA As String = "Casos en espera"
Public Const B_ESPERA_CPE As String = "Requiere seg. CPE?"
Public Const B_CERRADO_SIP As String = "Cerrado en SIP+"
Public Const B_REVISAR As String = "REVISAR"   ' Ya no se usa: solo para migrar casos de versiones anteriores

' ---------------------------------------------------------------- Orden de lo copiado
' Posición de cada campo en lo que se copia de la página (0 = primera columna).
' Si la página cambia el orden de las columnas, ajuste SOLO estos números.
Private Const E_PROYECTO As Long = 0
Private Const E_TAREA As Long = 1
Private Const E_SERVICIO As Long = 2
Private Const E_CLIENTE As Long = 3
Private Const E_TIPO As Long = 4
Private Const E_REGION As Long = 5
Private Const E_INICIO As Long = 6          ' Inicio fase (solo Modo 1 copia web SIP+ o Modo 3 lista rápida)
Private Const E_PROGRESO As Long = 7        ' Posición heredada en copia web SIP+ (ignorado en V46)
Private Const E_OBS As Long = 8
Private Const E_ENCARGADO As Long = 9
Private Const E_ID_SIP As Long = 10         ' ID numérico del proyecto en SIP+ (PROYECTO_ID)
Private Const E_INI_PROY As Long = 11       ' Inicio proyecto (FECHA_INICIO de Modo 2 fases_sip, para A y C)
Private Const E_ESTATUS_TAREA As Long = 12  ' ESTATUS_TAREA de la BDD SIP+ (A=Abierta, C=Cerrada; X/N=descartadas)
Private Const E_FIN_PROY As Long = 13       ' Fin proyecto (FECHA_FIN de Modo 2 fases_sip, solo si Estatus_Tarea = C)
Private Const E_DIAS_ESPERA As Long = 14    ' DIAS_EN_ESPERA de Modo 2 fases_sip (índice 10)
Private Const E_FIN_FASE As Long = 15       ' Fin fase (opcional, solo Modo 1 / Modo 3)
Private Const E_ORIGEN_MODO As Long = 16    ' "BDD" para Modo 2 (fases_sip), vacío / "RAP" para Modo 1 / Modo 3
Private Const E_STATUS_PROY As Long = 17    ' STATUS comercial del proyecto en SIP+ (A=Abierto, C=Cerrado, E=En espera, X=Cancelado)
Private Const E_FECHA_CIERRE_ING As Long = 18 ' FECHA_CIERRE_ING (Activación Comercial)
Private Const E_MES_CIERRE_ING As Long = 19   ' MES_CIERRE_ING (MM/YYYY Activación Comercial)
Private Const E_MAX_CAMPO As Long = 19
' (En copia web de SIP+, el texto de botones "ManejarAsignar Encargado Tarea" se descarta en AlinearCampos.)

' ---------------------------------------------------------------- Columnas de BD_Proyectos (V46)
Public Const C_CLAVE As Long = 1            ' Clave única inmutable (ID|tarea o Proyecto|tarea, oculta)
' ---- Bloque visible limpio de BD_Proyectos (27 columnas: B..AB) ----
Public Const C_ID_SIP As Long = 2           ' NO editable: ID numérico SIP+ (se llena automáticamente)
Public Const C_PROYECTO As Long = 3         ' Editable: Código/nombre completo del proyecto
Public Const C_TAREA As Long = 4            ' NO editable: Fase / tarea (se llena automáticamente)
Public Const C_ESTATUS_TAREA As Long = 5    ' Editable: Estatus_Tarea desde fases_sip (A / C)
Public Const C_SERVICIO As Long = 6         ' Editable
Public Const C_CLIENTE As Long = 7          ' Editable
Public Const C_TIPO As Long = 8             ' Editable
Public Const C_REGION As Long = 9           ' Editable
Public Const C_ENCARGADO As Long = 10       ' Editable
Public Const C_INI_PROY As Long = 11        ' Editable: Inicio proyecto (FECHA_INICIO Modo 2, base de TTM 15d)
Public Const C_FIN_PROY As Long = 12        ' Editable: Fin proyecto (FECHA_FIN Modo 2 solo si Estatus_Tarea = C)
Public Const C_INICIO As Long = 13          ' Editable: Inicio fase (solo Modo 1 / Modo 3)
Public Const C_RESOLUCION As Long = 14      ' Editable: Fin fase (solo Modo 1 / Modo 3 o cierre manual en Provisión)
Public Const C_BANDEJA As Long = 15         ' Editable
Public Const C_TIPO_CIERRE As Long = 16     ' Auto/Editable: Aprovisionamiento / Seguridad CPE / Abierta / No aplica
Public Const C_TTM15 As Long = 17           ' Auto: TTM 15d global del proyecto (Inicio proyecto -> cierre/hoy)
Public Const C_TARGET As Long = 18          ' Auto: Target por fase de ejecución (desde caída en Provisión)
Public Const C_DIAS_ESPERA As Long = 19     ' Auto/Editable: dias_en_espera (DIAS_EN_ESPERA, actualiza diario en En espera)
Public Const C_DIAS_ATENC As Long = 20      ' Auto: Días hábiles reales de atención de la fase
Public Const C_DIAS_PAUSA As Long = 21      ' Editable: Días hábiles acumulados pausados en "En espera"
Public Const C_PROX_SEG As Long = 22        ' Editable: Próximo seguimiento hábil
Public Const C_COMENT As Long = 23          ' Editable: Comentarios propios
Public Const C_CPE As Long = 24             ' Editable: CPE cotizado (Sí/No)
Public Const C_CERT_OK As Long = 25         ' Editable: Certificado (Sí/No)
Public Const C_REVISADO_SN As Long = 26     ' Editable: Revisado (Sí/No)
Public Const C_ATP As Long = 27             ' Editable: ATP realizado (Sí/No; obligatorio Sí al Revisar)
Public Const C_MOTIVO_ESPERA As Long = 28   ' Editable: Motivo espera (Cliente/TX/Contratista/FoA/Lider GDP)
' ---- Bloque técnico oculto al final de BD_Proyectos (10 columnas: AC..AL) ----
Public Const C_OBS As Long = 29             ' Observaciones originales de SIP+ (oculta en BD)
Public Const C_BANDEJA_PREV As Long = 30    ' Copia de control de la bandeja (oculta)
Public Const C_INGRESO As Long = 31         ' Fecha de ingreso a la bandeja (oculta)
Public Const C_ULT_SEG As Long = 32         ' Último seguimiento (oculta)
Public Const C_CARGA As Long = 33           ' Fecha de carga en Excel (oculta)
Public Const C_ACTUALIZ As Long = 34        ' Última actualización (oculta)
Public Const C_CERT As Long = 35            ' Fecha planificación certificación (oculta)
Public Const C_SEGCPE As Long = 36          ' Fecha configuración Seg. CPE (oculta)
Public Const C_REVISION As Long = 37        ' Fecha revisión (oculta)
Public Const C_FECHA_ESPERA_ACT As Long = 38 ' Fecha de última actualización diaria de dias_en_espera (oculta)
Public Const C_STATUS_PROY As Long = 39      ' Status comercial del proyecto SIP+ (A/C/E/X, oculta)
Public Const C_FECHA_CIERRE_ING As Long = 40 ' Fecha cierre comercial / Activación (FECHA_CIERRE_ING, oculta)
Public Const C_MES_CIERRE_ING As Long = 41   ' Mes cierre comercial / Activación (MES_CIERRE_ING, oculta)
Public Const N_COLS_BD As Long = 41
Public Const FIRST_HIDDEN_BD As Long = 29   ' Primera columna del bloque técnico oculto en BD_Proyectos
Public Const TTM_DIAS_HABILES As Long = 15
Public Const MES_INICIO_TTM As String = "2026-11"   ' Mes oficial de inicio de planificación/control TTM
Private Const CLAVE_ELIMINAR As String = "Octubre2026++"

' ---------------------------------------------------------------- Filas y columnas auxiliares
Private Const FILA_DATOS_VISTA As Long = 4   ' Primera fila de datos en las hojas de bandeja
Private Const FILA_MANUAL As Long = 4        ' Primera fila de datos en la hoja Carga manual
Private Const FILA_ACT_MAN As Long = 4       ' Primera fila de datos en la hoja Actividades Manuales
Private Const N_COLS_ACT_MAN As Long = 16    ' A..N visibles (14 cols numeradas) | O:ID_Manual y P:Ultima_Actualizacion (ocultas)
Private Const CM_PROY As Long = 1            ' 1 Proyecto
Private Const CM_TAREA As Long = 2           ' 2 Tarea
Private Const CM_SERVICIO As Long = 3        ' 3 Servicio
Private Const CM_CLIENTE As Long = 4         ' 4 Cliente
Private Const CM_TIPO As Long = 5            ' 5 Tipo
Private Const CM_REGION As Long = 6          ' 6 Región
Private Const CM_ASIG As Long = 7            ' 7 Asignado
Private Const CM_FECHA As Long = 8           ' 8 Fecha de registro
Private Const CM_COBRO As Long = 9           ' 9 Tipo de cobro
Private Const CM_ESTADO As Long = 10         ' 10 Estado
Private Const CM_FACTIB As Long = 11         ' 11 ¿Factibilidad?
Private Const CM_CARGA_PROY As Long = 12     ' 12 ¿Se carga proyecto?
Private Const CM_PROY_ASOC As Long = 13      ' 13 Proyecto asociado
Private Const CM_COMENT As Long = 14         ' 14 Comentarios
Private Const CM_ID As Long = 15             ' ID_Manual (oculta)
Private Const CM_ACTUALIZ As Long = 16       ' Ultima_Actualizacion (oculta)
Private Const COL_ESTADO_1 As Long = 26      ' Columna Z (oculta): subvista en "Casos Abiertos" (TODOS/PROC/CPE/CLI/AVZ)
Private Const COL_ESTADO_2 As Long = 27      ' Columna AA (oculta): filtro de período en las vistas (DIA/MES/ANIO/TODO)
Private Const COL_AUX As Long = 27           ' Columna AA: datos de los gráficos del Dashboard (ocultas)
Private Const COL_MARCA_RES As Long = 65     ' Columna BM: marca de versión del diseño del Dashboard
Private Const RES_MARCA As String = "DASHBOARD_V21"
Private Const N_COLS_HM As Long = 19         ' Columnas de Historial_Mensual

Private mEventos As clsEventos
Private mInstalando As Boolean
Private mUltimaBusqueda As String
Private mFeriados As Object
Private mRecMapa As Object
Private mFerArr() As Long
Private mFerCount As Long
Private mTargetSlaLoaded As Boolean
Private mTargetSla(0 To 5) As Long
Private mSincronizandoWeb As Boolean
Private mUltModSync As Date
Private mProxSyncWeb As Date
Private mReintentosSync As Long
Private mUltStampNube As String
Private mUltCheckNube As Date
Private mActManPrevIds As Object
Private mDeletedManualIds As Object
Private mDeletedRecordKeys As Object
Private mDashboardSucio As Boolean
Private mCambiosNube As Boolean
Private Const TAREA_ANALISIS_OFICIAL As String = "Analisis Provision Acceso"
Private Const TAREA_EJECUCION_OFICIAL As String = "Ejecucion Provision"
Private Const TAREA_CONFIG_CPE_OFICIAL As String = "Configura CPE"
Private Const TAREA_CONFIG_ROUTER_OFICIAL As String = "Configurar Router CP"
Private Const TAREA_DESINC_OFICIAL As String = "Desinscorporacion de los Recursos Anteriores"
Private Const TAREA_ACT_BDD_OFICIAL As String = "Actualizar BDD, Plantilla Flotante y Diagrama del Servicio"
Private Const TAREA_CPE_OFICIAL As String = "Requiere configurar CPE?"
Private Const TAREA_ROUTER_CP_OFICIAL As String = "Requiere configurar router CP?"
Private Const TAREA_PROV_OFICIAL As String = "Requiere Provision?"
Private Const TAREA_PREG_DESINC_OFICIAL As String = "Requiere Desincorporacion de los Recursos Anteriores?"
Private Const URL_PROYECTOS As String = "https://10.161.22.42/site/wfe/proyecto/manage/proyectoId/"
Private Const URL_FIREBASE_DEFAULT As String = "https://provision-b2b-default-rtdb.firebaseio.com/provision_b2b.json"
' Versión del diseño de las hojas. Si el libro tiene otra, se actualiza solo al primer uso.
Public Const ARCHIVO_SYNC_WEB As String = "BD_Provision_Sync.xlsx"
Private Const SYNC_WEB_DEMORA_SEG As Long = 90
Private Const VERSION_LIBRO As String = "V61"
Private Const MES_INICIO_ATP As String = "2026-12"


'==============================================================================
'  UTILIDADES GENERALES
'==============================================================================

Private Function Hoja(ByVal nombre As String) As Worksheet
    Set Hoja = ThisWorkbook.Worksheets(nombre)
End Function

Private Function HojaBD() As Worksheet
    Set HojaBD = ThisWorkbook.Worksheets(HOJA_BD)
End Function

Private Function ExisteHoja(ByVal nombre As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nombre)
    ExisteHoja = Not ws Is Nothing
End Function

' Apaga los eventos y devuelve el estado anterior para restaurarlo después.
Private Function EventosOff() As Boolean
    EventosOff = Application.EnableEvents
    Application.EnableEvents = False
End Function

' Convierte cualquier valor de celda en texto sin provocar errores.
Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbDate Then
        Txt = Format$(v, "dd/mm/yyyy")
    Else
        Txt = CStr(v)
    End If
End Function

Private Function EsHoy(ByVal v As Variant) As Boolean
    If VarType(v) = vbDate Then EsHoy = (Int(v) = Date)
End Function

Private Function NuevoDic() As Object
    Set NuevoDic = CreateObject("Scripting.Dictionary")
    NuevoDic.CompareMode = 1   ' Sin distinguir mayúsculas
End Function

Private Function Tiene(ByVal flags As String, ByVal f As String) As Boolean
    Tiene = InStr(1, "," & flags & ",", "," & f & ",", vbTextCompare) > 0
End Function

Private Function EsATPSi(ByVal v As Variant) As Boolean
    EsATPSi = (SinAcentos(LCase$(Trim$(Txt(v)))) = "si")
End Function

' Los ATP comenzaron a registrarse a partir de diciembre 2026 (01/12/2026).
Private Function FechaAplicaATP(ByVal dt As Variant) As Boolean
    If VarType(dt) = vbDate Then
        FechaAplicaATP = (Int(dt) >= DateSerial(2026, 12, 1))
    Else
        FechaAplicaATP = True
    End If
End Function

Private Function FilaAplicaATPBD(ByVal ws As Worksheet, ByVal f As Long) As Boolean
    Dim b As String, estU As String, vDt As Variant
    b = Txt(ws.Cells(f, C_BANDEJA).Value)
    estU = UCase$(Trim$(Txt(ws.Cells(f, C_ESTATUS_TAREA).Value)))
    vDt = Empty
    If (estU = "C" Or b = B_CERRADO_SIP) And VarType(ws.Cells(f, C_FIN_PROY).Value) = vbDate Then
        vDt = ws.Cells(f, C_FIN_PROY).Value
    ElseIf VarType(ws.Cells(f, C_RESOLUCION).Value) = vbDate Then
        vDt = ws.Cells(f, C_RESOLUCION).Value
    ElseIf VarType(ws.Cells(f, C_FIN_PROY).Value) = vbDate Then
        vDt = ws.Cells(f, C_FIN_PROY).Value
    ElseIf VarType(ws.Cells(f, C_REVISION).Value) = vbDate Then
        vDt = ws.Cells(f, C_REVISION).Value
    End If
    FilaAplicaATPBD = FechaAplicaATP(vDt)
End Function

Private Function DatosAplicaATP(ByRef datos As Variant, ByVal i As Long) As Boolean
    DatosAplicaATP = FechaAplicaATP(FechaCierreUnificada(datos, i))
End Function

Private Function FilaTieneATPEfectivo(ByRef datos As Variant, ByVal i As Long) As Boolean
    If Not DatosAplicaATP(datos, i) Then Exit Function
    FilaTieneATPEfectivo = (Txt(datos(i, C_BANDEJA)) = B_REVISADOS Or EsATPSi(datos(i, C_ATP)))
End Function

Private Function NormalizarMotivoEspera(ByVal v As Variant) As String
    Dim s As String
    s = SinAcentos(LCase$(Trim$(Replace(Txt(v), ChrW(160), " "))))
    If Len(s) = 0 Then Exit Function
    If InStr(1, s, "tx", vbBinaryCompare) > 0 Or InStr(1, s, "transm", vbBinaryCompare) > 0 Then
        NormalizarMotivoEspera = "TX"
    ElseIf InStr(1, s, "contrat", vbBinaryCompare) > 0 Then
        NormalizarMotivoEspera = "Contratista"
    ElseIf InStr(1, s, "foa", vbBinaryCompare) > 0 Or InStr(1, s, "fibra", vbBinaryCompare) > 0 Then
        NormalizarMotivoEspera = "FoA"
    ElseIf InStr(1, s, "lider", vbBinaryCompare) > 0 Or InStr(1, s, "gdp", vbBinaryCompare) > 0 Then
        NormalizarMotivoEspera = "Lider GDP"
    ElseIf InStr(1, s, "client", vbBinaryCompare) > 0 Then
        NormalizarMotivoEspera = "Cliente"
    Else
        NormalizarMotivoEspera = "Cliente"
    End If
End Function

Private Function NormalizarHoraTxt(ByVal v As Variant) As String
    Dim s As String, dNum As Double, dt As Date, pDos As Long, hh As Long, mm As Long
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Or IsNumeric(v) Then
        On Error Resume Next
        dNum = CDbl(v)
        If Err.Number = 0 Then
            dNum = dNum - Int(dNum)
            If dNum > 0 And dNum < 1 Then
                NormalizarHoraTxt = Format$(CDate(dNum), "hh:nn")
                On Error GoTo 0
                Exit Function
            End If
        End If
        Err.Clear
        On Error GoTo 0
    End If
    s = Trim$(Replace(Replace(Txt(v), ChrW(160), " "), ".", ":"))
    If Len(s) = 0 Then Exit Function
    pDos = InStr(1, s, ":", vbBinaryCompare)
    If pDos > 0 And InStr(1, LCase$(s), "m", vbBinaryCompare) = 0 Then
        hh = CLng(Val(Left$(s, pDos - 1)))
        mm = CLng(Val(Mid$(s, pDos + 1, 2)))
        If hh >= 0 And hh <= 23 And mm >= 0 And mm <= 59 Then
            NormalizarHoraTxt = Format$(hh, "00") & ":" & Format$(mm, "00")
            Exit Function
        End If
    End If
    On Error Resume Next
    If IsDate(s) Then
        dt = TimeValue(s)
        If Err.Number = 0 Then NormalizarHoraTxt = Format$(dt, "hh:nn")
    End If
    On Error GoTo 0
End Function

Private Function DuracionMinutos(ByVal vIni As Variant, ByVal vFin As Variant) As Long
    Dim h1 As String, h2 As String, m1 As Long, m2 As Long, dif As Long
    DuracionMinutos = -1
    h1 = NormalizarHoraTxt(vIni)
    h2 = NormalizarHoraTxt(vFin)
    If Len(h1) <> 5 Or Len(h2) <> 5 Then Exit Function
    m1 = CLng(Left$(h1, 2)) * 60 + CLng(Right$(h1, 2))
    m2 = CLng(Left$(h2, 2)) * 60 + CLng(Right$(h2, 2))
    dif = m2 - m1
    If dif > 0 And dif <= 840 Then DuracionMinutos = dif
End Function

Private Function FormatearDuracion(ByVal mins As Double) As String
    Dim totM As Long, h As Long, m As Long
    If mins <= 0 Then
        FormatearDuracion = "—"
        Exit Function
    End If
    totM = CLng(Round(mins, 0))
    If totM < 60 Then
        FormatearDuracion = totM & " min"
    Else
        h = totM \ 60
        m = totM Mod 60
        FormatearDuracion = h & "h " & Format$(m, "00") & "m"
    End If
End Function

Private Function ExtraerDiasTarget(ByVal targetTxt As String) As Long
    Dim p1 As Long, p2 As Long, subTxt As String
    ExtraerDiasTarget = -1
    p1 = InStr(1, targetTxt, "(", vbBinaryCompare)
    If p1 = 0 Then Exit Function
    p2 = InStr(p1 + 1, targetTxt, " ", vbBinaryCompare)
    If p2 > p1 + 1 Then
        subTxt = Mid$(targetTxt, p1 + 1, p2 - p1 - 1)
        If IsNumeric(subTxt) Then ExtraerDiasTarget = CLng(Val(subTxt))
    End If
End Function

Private Function EsColFecha(ByVal colBD As Long) As Boolean
    Select Case colBD
        Case C_INI_PROY, C_FIN_PROY, C_INICIO, C_RESOLUCION, C_DIAS_ESPERA, C_DIAS_ATENC, C_DIAS_PAUSA, _
             C_PROX_SEG, C_INGRESO, C_ULT_SEG, C_CARGA, C_ACTUALIZ, C_CERT, C_SEGCPE, C_REVISION, C_FECHA_ESPERA_ACT, C_FECHA_CIERRE_ING
            EsColFecha = True
    End Select
End Function

Private Function ParseDiasEspera(ByVal s As String) As Variant
    Dim t As String, vNum As Double
    t = Trim$(Replace(s, ChrW(160), " "))
    If Len(t) = 0 Then Exit Function
    Select Case LCase$(t)
        Case "null", "(null)", "none", "n/a", "-", "--", "na"
            Exit Function
    End Select
    t = Replace(t, ",", ".")
    If IsNumeric(t) Then
        vNum = CDbl(Val(t))
        If vNum >= 0 Then ParseDiasEspera = CLng(Fix(vNum))
    End If
End Function

' Elimina filas en lotes de 50 usando Union para máximo rendimiento en BD_Proyectos.
Private Sub EliminarFilasEnLote(ByVal ws As Worksheet, ByRef filas() As Long, ByVal nDel As Long)
    Dim i As Long, j As Long, tmp As Long, rngBatch As Range, cnt As Long, incluir As Boolean
    If nDel <= 0 Then Exit Sub
    For i = 1 To nDel - 1
        For j = i + 1 To nDel
            If filas(j) > filas(i) Then
                tmp = filas(i): filas(i) = filas(j): filas(j) = tmp
            End If
        Next
    Next
    For i = 1 To nDel
        If i = 1 Then
            incluir = (filas(i) >= 2)
        Else
            incluir = (filas(i) >= 2 And filas(i) <> filas(i - 1))
        End If
        If incluir Then
            If rngBatch Is Nothing Then
                Set rngBatch = ws.Rows(filas(i))
            Else
                Set rngBatch = Union(rngBatch, ws.Rows(filas(i)))
            End If
            cnt = cnt + 1
            If cnt >= 50 Then
                rngBatch.Delete
                Set rngBatch = Nothing
                cnt = 0
            End If
        End If
    Next
    If Not rngBatch Is Nothing Then rngBatch.Delete
End Sub


'==============================================================================
'  ARRANQUE Y EVENTOS
'==============================================================================

' Activa la detección de cambios en las hojas (columnas Bandeja, Encargado, CPE).
Public Sub IniciarEventos()
    mTargetSlaLoaded = False
    If mEventos Is Nothing Then
        Set mEventos = New clsEventos
        Set mEventos.App = Application
    End If
    ActivarAtajos
End Sub

' Vincula Ctrl+B al buscador global en todas las hojas (solo cuando este libro está activo).
Public Sub ActivarAtajos()
    On Error Resume Next
    If ActiveWorkbook Is ThisWorkbook Then
        Application.OnKey "^b", "BuscarEnLibro"
    End If
    On Error GoTo 0
End Sub

' Restaura el Ctrl+B estándar de Excel al cambiar a otro libro o cerrar este archivo.
Public Sub DesactivarAtajos()
    On Error Resume Next
    Application.OnKey "^b"
    On Error GoTo 0
End Sub

' Se ejecuta sola al abrir el archivo.
Public Sub Auto_Open()
    Dim paraHoy As Long, vencidos As Long, msgUpd As String
    On Error Resume Next
    If Not ExisteHoja(HOJA_BD) Then Exit Sub
    IniciarEventos
    ' 1) Si el módulo cambió de versión, actualizar primero la estructura de hojas ANTES de importar desde Web
    If ExisteHoja(HOJA_INICIO) Then
        If Txt(Hoja(HOJA_INICIO).Cells(1, COL_MARCA_RES).Value) <> VERSION_LIBRO Then
            InstalarNucleo msgUpd
        End If
    End If
    ' 2) Traer cambios pendientes del Dashboard Web / Firebase antes de avanzar fechas TTM
    ImportarCambiosWebSilencioso
    ' 3) Refrescar bandejas y cálculos TTM
    RefrescarTodo
    ' 4) Publicar cambios actualizados y cancelar temporizador inicial
    CancelarSyncWebAuto
    SyncWebSilencioso
    ContarSeguimientos paraHoy, vencidos
    If paraHoy + vencidos > 0 Then
        MsgBox "Seguimientos pendientes:" & vbCrLf & _
               "• Vencen hoy: " & paraHoy & vbCrLf & _
               "• Vencidos: " & vencidos & vbCrLf & vbCrLf & _
               "Revise la hoja '" & HOJA_ABIERTOS & "' (Requiere seg. CPE? / En espera por Cliente).", vbInformation, "Seguimientos"
    End If
End Sub

' Se ejecuta sola al cerrar el archivo para no afectar otros libros de Excel.
Public Sub Auto_Close()
    CancelarSyncWebAuto
    DesactivarAtajos
End Sub


'==============================================================================
'  BOTONES Y NAVEGACIÓN
'==============================================================================

Public Sub AbrirCargar()
    MostrarFormulario "frmCargar"
End Sub

Public Sub AbrirAsignar()
    MostrarFormulario "frmAsignar"
End Sub

Public Sub AbrirTablero()
    MostrarFormulario "frmTablero"
End Sub

Public Sub AbrirCargaManual()
    MostrarFormulario "frmCargaManual"
End Sub

Public Sub AbrirCargaCertificacion()
    MostrarFormulario "frmCargaCert"
End Sub

Private Function BuscarCarpetaCodigoVBA() As String
    Dim carpeta As String, pos As Long, padre As String, cands As Variant, c As Variant, cand As String
    carpeta = Trim$(RutaCarpetaLocal())
    If Len(carpeta) = 0 Or LCase$(Left$(carpeta, 4)) = "http" Then Exit Function
    Do While Len(carpeta) > 3 And Right$(carpeta, 1) = "\"
        carpeta = Left$(carpeta, Len(carpeta) - 1)
    Loop
    pos = InStrRev(carpeta, "\")
    If pos > 2 Then padre = Left$(carpeta, pos - 1)
    cands = Array(carpeta, padre, carpeta & "\vba", IIf(Len(padre) > 0, padre & "\vba", ""))
    For Each c In cands
        cand = Trim$(CStr(c))
        If Len(cand) > 0 Then
            If ArchivoExiste(cand & "\frmCargar.txt") And ArchivoExiste(cand & "\frmTablero.txt") Then
                BuscarCarpetaCodigoVBA = cand
                Exit Function
            End If
        End If
    Next
End Function

Private Function RepararFormularioDesdeArchivo(ByVal nombreForm As String) As Boolean
    Dim proy As Object, comp As Object, carpeta As String, ruta As String, nP As Long
    carpeta = BuscarCarpetaCodigoVBA()
    If Len(carpeta) = 0 Then Exit Function
    ruta = carpeta & "\" & nombreForm & ".txt"
    If Not ArchivoExiste(ruta) Then Exit Function
    On Error GoTo SinAcc
    Set proy = ThisWorkbook.VBProject
    nP = proy.VBComponents.Count
    Set comp = Nothing
    On Error Resume Next
    Set comp = proy.VBComponents(nombreForm)
    On Error GoTo SinAcc
    If comp Is Nothing Then
        Set comp = proy.VBComponents.Add(3)
        comp.Name = nombreForm
    End If
    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromFile ruta
    End With
    RepararFormularioDesdeArchivo = True
    Exit Function
SinAcc:
    RepararFormularioDesdeArchivo = False
End Function

Private Sub MostrarFormulario(ByVal nombre As String)
    Dim f As Object, cap As String
    IniciarEventos
    If ExisteHoja(HOJA_INICIO) Then
        If Txt(Hoja(HOJA_INICIO).Cells(1, COL_MARCA_RES).Value) <> VERSION_LIBRO Then RefrescarTodo
    End If
    On Error Resume Next
    Set f = VBA.UserForms.Add(nombre)
    If f Is Nothing Then
        MsgBox "No se pudo abrir el formulario '" & nombre & "'." & vbCrLf & _
               "Verifique que exista (paso 3 del archivo LEEME.txt)." & vbCrLf & vbCrLf & _
               "Detalle: " & Err.Description, vbExclamation
        Exit Sub
    End If
    cap = CStr(f.Caption)
    On Error GoTo 0
    If LCase$(nombre) = "frmtablero" And InStr(1, cap, "Cargar proyectos", vbTextCompare) > 0 Then
        On Error Resume Next
        Unload f
        Set f = Nothing
        On Error GoTo 0
        If RepararFormularioDesdeArchivo("frmTablero") Then
            On Error Resume Next
            Set f = VBA.UserForms.Add("frmTablero")
            On Error GoTo 0
            If f Is Nothing Then
                MsgBox "Se actualizó 'frmTablero', pero no se pudo reabrir automáticamente. Vuelva a pulsar 'Tablero operativo'.", vbInformation
                Exit Sub
            End If
        Else
            MsgBox "El formulario 'frmTablero' dentro de este libro contiene por error el código de 'frmCargar.txt' (Cargar proyectos)." & vbCrLf & vbCrLf & _
                   "Ejecute la macro 'CrearFormularios' (Alt+F8) o pegue el contenido de 'frmTablero.txt' dentro de frmTablero en el editor VBA (Alt+F11).", _
                   vbExclamation, "Tablero operativo"
            Exit Sub
        End If
    End If
    f.Show
End Sub

Public Sub BotonActualizar()
    Dim nRep As Long, verCur As String, hayMig As Boolean, msgMig As String
    IniciarEventos
    If ExisteHoja(HOJA_INICIO) Then verCur = Txt(Hoja(HOJA_INICIO).Cells(1, COL_MARCA_RES).Value)
    If verCur <> VERSION_LIBRO Then
        hayMig = True
        If Not InstalarNucleo(msgMig) Then Exit Sub
        MsgBox "Actualización " & VERSION_LIBRO & " completada (encabezados y esquema reconstruidos):" & vbCrLf & vbCrLf & _
               msgMig & vbCrLf & vbCrLf & _
               "• Pulse 'Sincronizar con Web' para publicar los cambios limpios en el Dashboard Web.", _
               vbInformation, "Actualizar " & VERSION_LIBRO
        Exit Sub
    End If
    VerificarEstructuraBD
    If ExisteHoja(HOJA_BD) Then
        nRep = RepararBD()
        If nRep > 0 Then mCambiosNube = True
    End If
    RefrescarTodo True
    If nRep > 0 Then
        MsgBox "Actualización " & VERSION_LIBRO & " completada:" & vbCrLf & vbCrLf & _
               "• Registros depurados/reclasificados en BD_Proyectos: " & nRep & vbCrLf & _
               "• Pulse 'Sincronizar con Web' para publicar los cambios limpios en el Dashboard Web.", _
               vbInformation, "Actualizar"
    End If
End Sub

' Llamado desde clsEventos al cambiar de pestaña: actualiza Dashboard/Conciliación solo cuando realmente los ves.
Public Sub AlActivarHoja(ByVal sh As Object)
    Dim nm As String
    If TypeName(sh) <> "Worksheet" Then Exit Sub
    If mInstalando Or mSincronizandoWeb Then Exit Sub
    nm = sh.Name
    If mDashboardSucio And (nm = HOJA_RESUMEN Or nm = HOJA_CONCILIACION) Then
        RefrescarDashboardSolo
    End If
End Sub

Private Sub RefrescarDashboardSolo()
    Dim datos As Variant, n As Long, ev As Boolean, su As Boolean, calcPrev As XlCalculation
    If Not ExisteHoja(HOJA_BD) Then Exit Sub
    ev = EventosOff()
    su = Application.ScreenUpdating
    calcPrev = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo SalirD
    datos = LeerBD(n)
    ActualizarResumen datos, n
    mDashboardSucio = False
SalirD:
    On Error Resume Next
    If Not mInstalando Then
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    Else
        Application.Calculation = calcPrev
        Application.ScreenUpdating = su
        Application.EnableEvents = ev
    End If
    On Error GoTo 0
End Sub

Public Sub IrAInicio()
    Hoja(HOJA_INICIO).Activate
End Sub

Public Sub IrAResumen()
    Hoja(HOJA_RESUMEN).Activate
End Sub

Public Sub IrADashboard()
    Hoja(HOJA_RESUMEN).Activate
End Sub

Public Sub IrAConciliacion()
    If Not ExisteHoja(HOJA_CONCILIACION) Then RefrescarTodo
    If ExisteHoja(HOJA_CONCILIACION) Then Hoja(HOJA_CONCILIACION).Activate
End Sub

Public Sub IrAResultados()
    IrAConciliacion
End Sub

Public Sub IrABD()
    Hoja(HOJA_BD).Activate
End Sub

Public Sub IrAConfig()
    Hoja(HOJA_CONFIG).Activate
End Sub

Public Sub IrACargaManual()
    AbrirCargaManual
End Sub

Public Sub IrACargaCertificacion()
    AbrirCargaCertificacion
End Sub

Public Sub IrAActividadesManuales()
    Dim ws As Worksheet, f As Long
    If Not ExisteHoja(HOJA_ACT_MAN) Then
        RefrescarTodo
    End If
    If Not ExisteHoja(HOJA_ACT_MAN) Then Exit Sub
    Set ws = Hoja(HOJA_ACT_MAN)
    ws.Activate
    f = UltimaFilaActManual(ws) + 1
    If f < FILA_ACT_MAN Then f = FILA_ACT_MAN
    ws.Cells(f, CM_PROY).Select
End Sub

 ' (La hoja Actividades Manuales se llena directamente en la tabla y sincroniza automáticamente)

' ---- Enlace a la página web del proyecto ----
' PEPSI_CCS_792768 -> https://10.161.22.42/site/wfe/proyecto/manage/proyectoId/792768
' La dirección base se puede cambiar en Config (celda J4).
Public Function EsSoloDigitos(ByVal s As String) As Boolean
    s = Trim$(s)
    If Len(s) < 4 Or Len(s) > 12 Then Exit Function
    EsSoloDigitos = Not (s Like "*[!0-9]*")
End Function

' Extrae el ID numérico de SIP+ ya sea de un ID puro ("781625") o de un código ("PEPSI_CCS_792768" -> "792768").
Public Function ExtraerIdSip(ByVal codigo As String) As String
    Dim s As String, partes() As String, ult As String, i As Long, ch As String, digs As String
    s = Trim$(Replace(Replace(codigo, "! ", ""), ChrW(160), ""))
    If Len(s) = 0 Then Exit Function
    If EsSoloDigitos(s) Then
        ExtraerIdSip = s
        Exit Function
    End If
    If InStr(s, "_") > 0 Then
        partes = Split(s, "_")
        ult = Trim$(partes(UBound(partes)))
        If EsSoloDigitos(ult) Then
            ExtraerIdSip = ult
            Exit Function
        End If
    End If
    For i = Len(s) To 1 Step -1
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digs = ch & digs
        Else
            Exit For
        End If
    Next
    If Len(digs) >= 5 And Len(digs) <= 12 Then ExtraerIdSip = digs
End Function

' Clave única de proyecto (agrupa fases por ID numérico SIP+ cuando existe, o por código de proyecto).
Private Function ClaveProyecto(ByVal idSip As Variant, ByVal proyecto As Variant) As String
    Dim idS As String, pS As String
    idS = ExtraerIdSip(Txt(idSip))
    pS = UCase$(Trim$(Txt(proyecto)))
    If Len(idS) = 0 And Len(pS) > 0 Then idS = ExtraerIdSip(pS)
    If Len(idS) > 0 Then
        ClaveProyecto = idS
    Else
        ClaveProyecto = pS
    End If
End Function

' Etiqueta visible segura: usa Proyecto si existe; si solo se cargó por ID SIP+, muestra el ID.
Private Function EtiquetaProyecto(ByVal idSip As Variant, ByVal proyecto As Variant) As String
    Dim pS As String, idS As String
    pS = Trim$(Txt(proyecto))
    If Len(pS) > 0 Then
        EtiquetaProyecto = pS
    Else
        idS = Trim$(Txt(idSip))
        If Len(idS) > 0 Then EtiquetaProyecto = idS
    End If
End Function

Public Function UrlProyecto(ByVal codigo As String) As String
    Dim idNum As String, base As String
    idNum = ExtraerIdSip(codigo)
    If Len(idNum) = 0 Then Exit Function
    base = URL_PROYECTOS
    If ExisteHoja(HOJA_CONFIG) Then
        If Len(Trim$(Txt(Hoja(HOJA_CONFIG).Range("J4").Value))) > 0 Then base = Trim$(Txt(Hoja(HOJA_CONFIG).Range("J4").Value))
    End If
    If Right$(base, 1) <> "/" Then base = base & "/"
    UrlProyecto = base & idNum
End Function

Public Function AbrirProyectoWeb(ByVal codigo As String) As Boolean
    Dim url As String
    url = UrlProyecto(codigo)
    If Len(url) = 0 Then Exit Function
    On Error GoTo NoAbre
    ThisWorkbook.FollowHyperlink Address:=url, NewWindow:=True
    AbrirProyectoWeb = True
    Exit Function
NoAbre:
    MsgBox "No se pudo abrir la página del proyecto:" & vbCrLf & url & vbCrLf & vbCrLf & Err.Description, vbExclamation
    AbrirProyectoWeb = True
End Function

' Doble clic sobre un código de proyecto (bandejas o BD_Proyectos): abre su página.
' No se aplica en las hojas donde se escriben datos (Config, Actividades Manuales).
Public Function AbrirProyectoDesdeCelda(ByVal sh As Object, ByVal Target As Range) As Boolean
    Dim valCel As String, flags As String, idxV As Long, esColLink As Boolean
    If TypeName(sh) <> "Worksheet" Then Exit Function
    Select Case sh.Name
        Case HOJA_CONFIG, HOJA_ACT_MAN: Exit Function
    End Select
    If Target.Cells.CountLarge <> 1 Then Exit Function
    If sh.Name = HOJA_BD Then
        If Target.Row < 2 Then Exit Function
        esColLink = (Target.Column = C_ID_SIP Or Target.Column = C_PROYECTO)
    Else
        idxV = IndiceVista(sh.Name)
        If idxV < 0 Or Target.Row < FILA_DATOS_VISTA Then Exit Function
        flags = CStr(DefBandejas()(idxV)(4))
        esColLink = (Target.Column = PosVista(C_ID_SIP, flags) Or Target.Column = PosVista(C_PROYECTO, flags))
    End If
    If Not esColLink Then Exit Function
    valCel = Trim$(Replace(Txt(Target.Value), "! ", ""))
    If Len(ExtraerIdSip(valCel)) = 0 Then Exit Function
    AbrirProyectoDesdeCelda = AbrirProyectoWeb(valCel)
End Function

' Botón "Eliminar (selección)" de las hojas de bandeja.
Public Sub BotonEliminar()
    Dim claves As Collection, n As Long
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation
        Exit Sub
    End If
    If Not ConfirmarEliminacion(claves) Then Exit Sub
    n = EliminarClaves(claves)
    mCambiosNube = True
    RefrescarTodo False
    CancelarSyncWebAuto
    SyncWebSilencioso True
    MsgBox n & " proyecto(s) eliminado(s) de la base de datos.", vbInformation
End Sub

' Pide confirmación mostrando los proyectos que se van a eliminar.
Public Function ConfirmarEliminacion(ByVal claves As Collection) As Boolean
    Dim c As Variant, f As Long, lista As String, i As Long, claveIng As String
    For Each c In claves
        i = i + 1
        If i <= 10 Then
            f = FilaDeClave(CStr(c))
            If f > 0 Then lista = lista & "• " & EtiquetaProyecto(HojaBD.Cells(f, C_ID_SIP).Value, HojaBD.Cells(f, C_PROYECTO).Value) & _
                                  "  –  " & Txt(HojaBD.Cells(f, C_TAREA).Value) & vbCrLf
        End If
    Next
    If claves.Count > 10 Then lista = lista & "… y " & (claves.Count - 10) & " más" & vbCrLf
    claveIng = InputBox("¿Eliminar definitivamente " & claves.Count & " proyecto(s) de la base de datos?" & _
        vbCrLf & vbCrLf & lista & vbCrLf & _
        "Esta acción borra el registro completo y NO se puede deshacer." & vbCrLf & _
        "Ingrese la clave de autorización para confirmar:", _
        "Confirmar eliminación (clave requerida)")
    If StrPtr(claveIng) = 0 Then Exit Function
    If StrComp(claveIng, CLAVE_ELIMINAR, vbBinaryCompare) <> 0 Then
        MsgBox "Clave incorrecta. Eliminación cancelada.", vbCritical, "Acceso denegado"
        Exit Function
    End If
    ConfirmarEliminacion = True
End Function

' Claves de los proyectos de las filas seleccionadas en una bandeja o en BD_Proyectos.
Private Function ClavesSeleccionadas() As Collection
    Dim res As New Collection, ws As Worksheet, filaMin As Long, ar As Range
    Dim r As Long, ultima As Long, d As Object, clave As String
    Set ClavesSeleccionadas = res
    If TypeName(Selection) <> "Range" Then Exit Function
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
    Set ws = ActiveSheet
    If ws.Name = HOJA_BD Then
        filaMin = 2
    ElseIf IndiceVista(ws.Name) >= 0 Then
        filaMin = FILA_DATOS_VISTA
    Else
        Exit Function
    End If
    ultima = UltimaFila(ws, 1)
    Set d = NuevoDic()
    For Each ar In Selection.Areas
        For r = Application.Max(ar.Row, filaMin) To Application.Min(ar.Row + ar.Rows.Count - 1, ultima)
            clave = ""
            If Not ws.Rows(r).Hidden Then clave = Txt(ws.Cells(r, 1).Value)   ' Las filas filtradas no cuentan
            If Len(clave) > 0 And Not d.Exists(clave) Then
                d.Add clave, True
                res.Add clave
            End If
        Next
    Next
End Function

Public Sub BotonProvisionado()
    Dim claves As Collection, sinEnc As New Collection, c As Variant, f As Long, nNrp As Long
    Dim rec As Variant, i As Long, listaSin As String, listaRec As String, resp As String, idxRec As Long, elegido As String
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation
        Exit Sub
    End If

    ' Validación de Encargado antes de provisionar (evita actividades sin responsable en Resumen/Dashboard)
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 0 Then
            If Not NoRequiereSegCPE(f) And Txt(HojaBD.Cells(f, C_BANDEJA).Value) <> B_AVANZAR And _
               Len(Trim$(Txt(HojaBD.Cells(f, C_ENCARGADO).Value))) = 0 Then
                sinEnc.Add CStr(c)
                If sinEnc.Count <= 8 Then
                    listaSin = listaSin & "• " & Txt(HojaBD.Cells(f, C_PROYECTO).Value) & "  (" & Txt(HojaBD.Cells(f, C_TAREA).Value) & ")" & vbCrLf
                End If
            End If
        End If
    Next
    If sinEnc.Count > 0 Then
        If sinEnc.Count > 8 Then listaSin = listaSin & "… y " & (sinEnc.Count - 8) & " más" & vbCrLf
        rec = LeerRecursos()
        If Not IsArray(rec) Then
            MsgBox "Hay " & sinEnc.Count & " proyecto(s) sin Encargado asignado." & vbCrLf & _
                   "Asigne primero un Encargado en la columna verde antes de provisionar.", vbExclamation, "Validar Encargado"
            Exit Sub
        End If
        For i = LBound(rec) To UBound(rec)
            listaRec = listaRec & (i - LBound(rec) + 1) & ") " & rec(i) & vbCrLf
        Next
        resp = InputBox("Los siguientes proyectos no tienen Encargado asignado:" & vbCrLf & listaSin & vbCrLf & _
                        "Escriba el número del especialista para asignarlos antes de provisionar (o Cancelar):" & vbCrLf & vbCrLf & _
                        listaRec, "Validar Encargado", "1")
        If Len(Trim$(resp)) = 0 Or Not IsNumeric(resp) Then Exit Sub
        idxRec = CLng(resp)
        If idxRec < 1 Or idxRec > (UBound(rec) - LBound(rec) + 1) Then
            MsgBox "Número de especialista no válido. Operación cancelada.", vbExclamation, "Validar Encargado"
            Exit Sub
        End If
        elegido = rec(LBound(rec) + idxRec - 1)
        For Each c In sinEnc
            AsignarClave CStr(c), elegido, False
        Next
    End If

    Dim fechaCierre As Variant
    If Not PedirFechaCierre(claves.Count, fechaCierre) Then Exit Sub
    For Each c In claves
        If ProvisionarClave(CStr(c), False, fechaCierre) = B_AVANZAR Then nNrp = nNrp + 1
    Next
    RefrescarTodo
    If nNrp > 0 Then MsgBox nNrp & " caso(s) con CPE cotizado = No se enviaron a '" & B_AVANZAR & "'.", vbInformation
End Sub

' Permite confirmar cierre hoy (Enter/Aceptar) o ingresar una fecha anterior (dd/mm/aaaa) para cierres rezagados.
Public Function PedirFechaCierre(ByVal cant As Long, ByRef fechaOut As Variant) As Boolean
    Dim resp As String, fConv As Variant
    resp = InputBox("¿Marcar " & cant & " proyecto(s) como provisionado(s)?" & vbCrLf & _
                    "Pasarán a '" & HOJA_APROV & "' (los de CPE cotizado = No van a '" & B_AVANZAR & "')." & vbCrLf & vbCrLf & _
                    "Fecha de cierre (dd/mm/aaaa):" & vbCrLf & _
                    "• Presione Aceptar para registrar con fecha de HOY." & vbCrLf & _
                    "• O escriba una fecha anterior si es un cierre rezagado.", _
                    "Confirmar aprovisionamiento", Format$(Date, "dd/mm/yyyy"))
    If StrPtr(resp) = 0 Then Exit Function
    resp = Trim$(resp)
    If Len(resp) = 0 Then
        fechaOut = Now
        PedirFechaCierre = True
        Exit Function
    End If
    fConv = ConvertirFecha(resp)
    If VarType(fConv) <> vbDate Then
        MsgBox "Fecha no válida. Use el formato dd/mm/aaaa (por ejemplo " & Format$(Date, "dd/mm/yyyy") & ").", _
               vbExclamation, "Fecha de cierre"
        Exit Function
    End If
    If Int(fConv) > Date Then
        MsgBox "La fecha de cierre no puede ser posterior a hoy (" & Format$(Date, "dd/mm/yyyy") & ").", _
               vbExclamation, "Fecha de cierre"
        Exit Function
    End If
    If Int(fConv) = Date Then
        fechaOut = Now
    Else
        fechaOut = Int(fConv) + TimeSerial(12, 0, 0)
    End If
    PedirFechaCierre = True
End Function

' Botón "Revisado" exclusivo de la hoja "Aprovisionamientos realizados".
' Marca los proyectos seleccionados como revisados (Sí), los pinta en verde y los ordena abajo.
Public Sub BotonRevisado()
    Dim claves As Collection, c As Variant, cOk As Long, cNo As Long, msg As String
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation
        Exit Sub
    End If
    For Each c In claves
        If RevisarClave(CStr(c), False) Then
            cOk = cOk + 1
        Else
            cNo = cNo + 1
        End If
    Next
    RefrescarTodo
    msg = cOk & " caso(s) marcados como revisados (en verde, ATP = Sí)."
    If cNo > 0 Then msg = msg & vbCrLf & cNo & " caso(s) ya estaban revisados o no correspondían."
    MsgBox msg, vbInformation
End Sub

' Botón "Avanzar fase" en "Casos Abiertos": mueve los proyectos seleccionados a "Avanzar fase" (sin borrar Estatus_Tarea).
Public Sub BotonEnviarAAvanzarFase()
    Dim claves As Collection, c As Variant, f As Long, cOk As Long, cYa As Long, cAvzEjec As Long, ev As Boolean, msg As String
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation, "Avanzar fase"
        Exit Sub
    End If
    If MsgBox("¿Enviar " & claves.Count & " caso(s) seleccionado(s) a '" & B_AVANZAR & "'?" & vbCrLf & _
              "(Nota: los casos abiertos en 'Analisis Provision Acceso' pasarán a 'Aprovisionamientos realizados' y abrirán su 2.ª fase '" & TAREA_EJECUCION_OFICIAL & "' en En proceso.)", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Avanzar fase") = vbNo Then Exit Sub
    ev = EventosOff()
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 0 Then
            If EsFaseAnalisisAcceso(Txt(HojaBD.Cells(f, C_TAREA).Value)) And _
               EsBandejaAbierta(Txt(HojaBD.Cells(f, C_BANDEJA).Value)) And _
               Not EsSoloRevisarYAvanzar(Txt(HojaBD.Cells(f, C_TAREA).Value), Txt(HojaBD.Cells(f, C_OBS).Value), _
                                         Txt(HojaBD.Cells(f, C_TIPO).Value), Txt(HojaBD.Cells(f, C_SERVICIO).Value)) Then
                MoverProyecto f, B_RESUELTOS, "Analisis Provision Acceso completado -> abre Ejecucion Provision"
                AsegurarParEjecucionProvision f, B_EN_PROCESO, Empty, "Avance de fase: Analisis Provision Acceso -> Ejecucion Provision"
                cAvzEjec = cAvzEjec + 1
            ElseIf Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_AVANZAR Then
                cYa = cYa + 1
            Else
                If EsFaseCPE(Txt(HojaBD.Cells(f, C_TAREA).Value)) And _
                   Len(Trim$(Txt(HojaBD.Cells(f, C_CPE).Value))) = 0 Then
                    HojaBD.Cells(f, C_CPE).Value = "No"
                End If
                MoverProyecto f, B_AVANZAR, "Movido manualmente a Avanzar fase"
                HojaBD.Cells(f, C_ESTATUS_TAREA).Value = "C"
                HojaBD.Cells(f, C_TIPO_CIERRE).Value = "Avanzada manualmente"
                If VarType(HojaBD.Cells(f, C_FIN_PROY).Value) <> vbDate Then
                    HojaBD.Cells(f, C_FIN_PROY).Value = Date
                    HojaBD.Cells(f, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                End If
                cOk = cOk + 1
            End If
        End If
    Next
    Application.EnableEvents = ev
    If cOk > 0 Or cAvzEjec > 0 Then
        mCambiosNube = True
        RefrescarTodo
    End If
    msg = cOk & " caso(s) enviados a '" & B_AVANZAR & "'."
    If cAvzEjec > 0 Then msg = msg & vbCrLf & "• Analisis Provision Acceso completados con '" & TAREA_EJECUCION_OFICIAL & "' abierta en En proceso: " & cAvzEjec
    If cYa > 0 Then msg = msg & vbCrLf & cYa & " caso(s) ya estaban en '" & B_AVANZAR & "'."
    MsgBox msg, vbInformation, "Avanzar fase"
End Sub

Public Sub BotonNoRequiereProvision()
    BotonEnviarAAvanzarFase
End Sub

' Botón "Devolver a Abiertos" en la hoja "Avanzar fase": regresa los casos seleccionados a su bandeja abierta.
Public Sub BotonDevolverDeAvanzar()
    Dim claves As Collection, c As Variant, f As Long, cOk As Long, dest As String, ev As Boolean
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en '" & HOJA_AVANZAR & "'.", vbExclamation, "Devolver a Abiertos"
        Exit Sub
    End If
    If MsgBox("¿Devolver " & claves.Count & " caso(s) a '" & HOJA_ABIERTOS & "'?", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Devolver a Abiertos") = vbNo Then Exit Sub
    ev = EventosOff()
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 0 Then
            If Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_AVANZAR Then
                If EsFaseCPE(Txt(HojaBD.Cells(f, C_TAREA).Value)) Then
                    If SinAcentos(LCase$(Trim$(Txt(HojaBD.Cells(f, C_CPE).Value)))) = "no" Then
                        HojaBD.Cells(f, C_CPE).ClearContents
                    End If
                    dest = B_ESPERA_CPE
                Else
                    dest = B_EN_PROCESO
                End If
                MoverProyecto f, dest, "Devuelto desde Avanzar fase"
                HojaBD.Cells(f, C_ESTATUS_TAREA).Value = "A"
                HojaBD.Cells(f, C_FIN_PROY).ClearContents
                HojaBD.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                cOk = cOk + 1
            End If
        End If
    Next
    Application.EnableEvents = ev
    If cOk > 0 Then
        mCambiosNube = True
        RefrescarTodo
    End If
    MsgBox cOk & " caso(s) devueltos a '" & HOJA_ABIERTOS & "'.", vbInformation, "Devolver a Abiertos"
End Sub

Public Sub BotonDevolverDeNRP()
    BotonDevolverDeAvanzar
End Sub

Public Sub BotonAvanzarTodos(): CambiarVistaAvanzar "TODOS": End Sub
Public Sub BotonAvanzarA(): CambiarVistaAvanzar "A": End Sub
Public Sub BotonAvanzarC(): CambiarVistaAvanzar "C": End Sub

Private Sub CambiarVistaAvanzar(ByVal modo As String)
    Dim ev As Boolean
    IniciarEventos
    If Not ExisteHoja(HOJA_AVANZAR) Then Exit Sub
    ev = EventosOff()
    Hoja(HOJA_AVANZAR).Cells(1, COL_ESTADO_1).Value = modo
    Application.EnableEvents = ev
    RefrescarVistaUnica HOJA_AVANZAR
End Sub

' ---- Botones universales de período (filtran la tabla activa por Día / Mes / Año / Todo) ----
Public Sub BotonPeriodoDia(): CambiarPeriodoActivo "DIA": End Sub
Public Sub BotonPeriodoMes(): CambiarPeriodoActivo "MES": End Sub
Public Sub BotonPeriodoAnio(): CambiarPeriodoActivo "ANIO": End Sub
Public Sub BotonPeriodoTodo(): CambiarPeriodoActivo "TODO": End Sub

Private Sub CambiarPeriodoActivo(ByVal modo As String)
    Dim ev As Boolean, nomHoja As String
    IniciarEventos
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    nomHoja = ActiveSheet.Name
    If IndiceVista(nomHoja) < 0 Then Exit Sub
    ev = EventosOff()
    ActiveSheet.Cells(1, COL_ESTADO_2).Value = modo
    Application.EnableEvents = ev
    RefrescarVistaUnica nomHoja
End Sub

' Wrappers de compatibilidad
Public Sub BotonAprovDia(): CambiarPeriodoHoja HOJA_APROV, "DIA": End Sub
Public Sub BotonAprovMes(): CambiarPeriodoHoja HOJA_APROV, "MES": End Sub
Public Sub BotonAprovAnio(): CambiarPeriodoHoja HOJA_APROV, "ANIO": End Sub
Public Sub BotonAprovTodo(): CambiarPeriodoHoja HOJA_APROV, "TODO": End Sub

Public Sub BotonAbiertosTodos(): CambiarVistaAbiertos "TODOS": End Sub
Public Sub BotonAbiertosProc(): CambiarVistaAbiertos "PROC": End Sub
Public Sub BotonAbiertosMon(): CambiarVistaAbiertos "MON": End Sub
Public Sub BotonAbiertosCPE(): CambiarVistaAbiertos "CPE": End Sub
Public Sub BotonAbiertosCli(): CambiarVistaAbiertos "CLI": End Sub
Public Sub BotonAbiertosAvz()
    If ExisteHoja(HOJA_AVANZAR) Then Hoja(HOJA_AVANZAR).Activate
End Sub

' Wrappers de compatibilidad con botones heredados
Public Sub BotonEsperaCPE(): CambiarVistaAbiertos "CPE": End Sub
Public Sub BotonEsperaCliente(): CambiarVistaAbiertos "CLI": End Sub
Public Sub BotonEsperaDia(): CambiarPeriodoHoja HOJA_ABIERTOS, "DIA": End Sub
Public Sub BotonEsperaMes(): CambiarPeriodoHoja HOJA_ABIERTOS, "MES": End Sub
Public Sub BotonEsperaAnio(): CambiarPeriodoHoja HOJA_ABIERTOS, "ANIO": End Sub
Public Sub BotonEsperaTodo(): CambiarPeriodoHoja HOJA_ABIERTOS, "TODO": End Sub

Private Sub CambiarPeriodoHoja(ByVal nombreHoja As String, ByVal modo As String)
    Dim ev As Boolean
    IniciarEventos
    If Not ExisteHoja(nombreHoja) Then Exit Sub
    ev = EventosOff()
    Hoja(nombreHoja).Cells(1, COL_ESTADO_2).Value = modo
    Application.EnableEvents = ev
    RefrescarVistaUnica nombreHoja
End Sub

' Cambia la subvista en "Casos Abiertos" en modo instantáneo (solo redibuja esa hoja)
' y limpia SOLO el autofiltro de la columna Bandeja para evitar colisiones.
Private Sub CambiarVistaAbiertos(ByVal subVista As String)
    Dim ws As Worksheet, ev As Boolean, pBand As Long, flags As String
    IniciarEventos
    If Not ExisteHoja(HOJA_ABIERTOS) Then Exit Sub
    Set ws = Hoja(HOJA_ABIERTOS)
    ev = EventosOff()
    ws.Cells(1, COL_ESTADO_1).Value = subVista
    If ws.AutoFilterMode Then
        flags = CStr(DefBandejas()(0)(4))
        pBand = PosVista(C_BANDEJA, flags)
        If pBand > 0 Then
            On Error Resume Next
            If pBand <= ws.AutoFilter.Filters.Count Then
                If ws.AutoFilter.Filters(pBand).On Then
                    ws.AutoFilter.Range.AutoFilter Field:=pBand
                End If
            End If
            On Error GoTo 0
        End If
    End If
    Application.EnableEvents = ev
    RefrescarVistaUnica HOJA_ABIERTOS
End Sub

' Macro pública de recuperación rápida (Alt+F8 -> DestrabarVista) si Excel queda congelado o sin scroll.
Public Sub DestrabarVista()
    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If TypeName(ActiveSheet) = "Worksheet" Then
        ActiveSheet.ScrollArea = ""
        If IndiceVista(ActiveSheet.Name) >= 0 Then
            RestaurarScrollVista ActiveSheet
        End If
    End If
    On Error GoTo 0
End Sub

' ---- Botón "Aplica Seg. CPE" en "Casos Abiertos": asigna CPE cotizado = "Sí" en un clic ----
Public Sub BotonAplicaSegCPE()
    Dim claves As Collection, c As Variant, f As Long, n As Long, ev As Boolean, ws As Worksheet, b As String
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation, "Aplica Seg. CPE"
        Exit Sub
    End If
    Set ws = HojaBD
    ev = EventosOff()
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 0 Then
            b = Txt(ws.Cells(f, C_BANDEJA).Value)
            ws.Cells(f, C_CPE).Value = "Sí"
            ActualizarEstadoCPE f
            If b = B_RESUELTOS Or b = B_REVISADOS Or b = B_CERRADO_SIP Then MarcarSegCPE f
            n = n + 1
        End If
    Next
    Application.EnableEvents = ev
    If n > 0 Then
        mCambiosNube = True
        RefrescarTodo
    End If
End Sub

' ---- Botón "Comentarios" en "Casos Abiertos": edita o agrega comentario casado con C_COMENT ----
Public Sub BotonComentarios()
    Dim claves As Collection, c As Variant, f As Long, nOk As Long, ev As Boolean, ws As Worksheet
    Dim comCur As String, nuevoCom As String, b As String
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation, "Comentarios"
        Exit Sub
    End If
    Set ws = HojaBD
    If claves.Count = 1 Then
        f = FilaDeClave(CStr(claves(1)))
        If f > 0 Then comCur = Txt(ws.Cells(f, C_COMENT).Value)
    End If
    nuevoCom = InputBox("Escriba el comentario (motivo de espera o por qué no se aprovisionó en el día):", _
                        "Comentarios (" & claves.Count & " seleccionado(s))", comCur)
    If StrPtr(nuevoCom) = 0 Then Exit Sub
    nuevoCom = Trim$(nuevoCom)
    ev = EventosOff()
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 0 Then
            b = Txt(ws.Cells(f, C_BANDEJA).Value)
            ws.Cells(f, C_COMENT).Value = nuevoCom
            ws.Cells(f, C_ACTUALIZ).Value = Now
            RegistrarHistorial EtiquetaProyecto(ws.Cells(f, C_ID_SIP).Value, ws.Cells(f, C_PROYECTO).Value), _
                               ws.Cells(f, C_TAREA).Value, "Comentario", b, b, ws.Cells(f, C_ENCARGADO).Value, nuevoCom
            nOk = nOk + 1
        End If
    Next
    Application.EnableEvents = ev
    If nOk > 0 Then
        mCambiosNube = True
        RefrescarTodo
    End If
End Sub

' ---- Exportar BD_Proyectos limpia (.xlsx) con contrato completo para Dashboard Web ----
' Genera 3 hojas listas para cargar en el Dashboard Web:
'   1) BD_Proyectos      (34 columnas base + 5 columnas web precalculadas)
'   2) Bitacora_Eventos  (registro cronológico de transiciones)
'   3) Meta_Config       (especialistas oficiales, parámetros, feriados y fecha de corte)
Public Sub BotonExportarBD()
    Dim datos As Variant, n As Long, ruta As Variant, sugerido As String, carp As String, errMsg As String
    IniciarEventos
    If Not ExisteHoja(HOJA_BD) Then Exit Sub
    RefrescarTodo
    datos = LeerBD(n)
    If n = 0 Then
        MsgBox "No hay registros en BD_Proyectos para exportar.", vbExclamation, "Exportar BD_Proyectos"
        Exit Sub
    End If

    carp = RutaCarpetaLocal()
    If Len(carp) > 0 Then
        If Right$(carp, 1) <> "\" Then carp = carp & "\"
    End If
    sugerido = carp & "BD_Proyectos_Export_" & Format$(Date, "yyyy-mm-dd") & ".xlsx"
    ruta = Application.GetSaveAsFilename(InitialFileName:=sugerido, _
                                         FileFilter:="Libro de Excel (*.xlsx), *.xlsx", _
                                         Title:="Exportar BD_Proyectos para Dashboard Web")
    If VarType(ruta) = vbBoolean Then Exit Sub

    If EscribirArchivoWeb(CStr(ruta), datos, n, errMsg) Then
        MsgBox "Exportación lista para el Dashboard Web (" & n & " registros + Bitácora + Meta_Config):" & vbCrLf & CStr(ruta), _
               vbInformation, "Exportar BD_Proyectos"
    Else
        MsgBox "No se pudo exportar BD_Proyectos: " & errMsg, vbExclamation, "Exportar BD_Proyectos"
    End If
End Sub

' ---- Sincronización bidireccional en 1 clic con el Dashboard Web (BD_Provision_Sync.xlsx) ----
' - Si BD_Provision_Sync.xlsx no existe aún en la carpeta de OneDrive, lo crea automáticamente.
' - Si ya existe, importa primero cualquier cambio más reciente hecho en el Dashboard Web
'   (Provisionado, Seg. CPE, Seguimiento hecho, Certificado, Revisado, Inicio proyecto y Bitácora),
'   recalcula todo el libro y vuelve a escribir el archivo puente actualizado.
Public Sub BotonSincronizarWeb()
    IniciarEventos
    SincronizarConWeb False
End Sub

Private Sub SincronizarConWeb(ByVal silencioso As Boolean)
    Dim rutaSync As String, urlCloud As String, nImport As Long, nEvImport As Long, nCloudImp As Long
    Dim datos As Variant, n As Long, hayManuales As Boolean
    Dim existia As Boolean, errMsg As String, errCloud As String, msgRes As String
    Dim necesitaReintento As Boolean, okLocal As Boolean, okCloud As Boolean, okGetCloud As Boolean
    If mSincronizandoWeb Then Exit Sub
    If Not ExisteHoja(HOJA_BD) Then Exit Sub

    mSincronizandoWeb = True
    CancelarSyncWebAuto
    On Error GoTo FinSync

    urlCloud = UrlFirebaseSync()
    rutaSync = RutaArchivoSync(False)
    If Len(rutaSync) = 0 And Len(urlCloud) = 0 And Not silencioso Then
        rutaSync = RutaArchivoSync(True)
    End If
    If Len(rutaSync) = 0 And Len(urlCloud) = 0 Then GoTo FinSync

    ' Detectar eliminaciones manuales hechas en Excel (p. ej. clic derecho -> Eliminar fila) antes de fusionar
    DetectarEliminacionesActManual

    ' 1A) Importar cambios más recientes desde la Nube (GitHub Pages / Firebase)
    okGetCloud = True
    If Len(urlCloud) > 0 Then
        okGetCloud = ImportarDesdeFirebase(urlCloud, nCloudImp, nEvImport, errCloud)
        If okGetCloud Then
            nImport = nImport + nCloudImp
        End If
    End If

    ' 1B) Archivo puente local BD_Provision_Sync.xlsx: SOLO en sincronización manual o si no hay Firebase
    If (Not silencioso Or Len(urlCloud) = 0) And Len(rutaSync) > 0 And Not EstaLibroAbierto(ARCHIVO_SYNC_WEB) Then
        existia = ArchivoExiste(rutaSync)
        If existia Then
            If Not ImportarCambiosDesdeWeb(rutaSync, nImport, nEvImport, errMsg) Then
                If Not silencioso And Len(urlCloud) = 0 Then
                    MsgBox "No se pudieron leer los cambios del archivo puente:" & vbCrLf & errMsg, _
                           vbExclamation, "Sincronizar con Web"
                ElseIf mReintentosSync < 2 Then
                    mReintentosSync = mReintentosSync + 1
                    necesitaReintento = True
                End If
            End If
        End If
    End If

    If Not silencioso Or nImport > 0 Then RefrescarTodo (Not silencioso)
    datos = LeerBD(n)
    If ExisteHoja(HOJA_ACT_MAN) Then hayManuales = (UltimaFilaActManual(Hoja(HOJA_ACT_MAN)) >= FILA_ACT_MAN)
    If n = 0 And Not hayManuales Then
        If Not silencioso Then MsgBox "No hay registros en BD_Proyectos ni en Actividades Manuales para sincronizar.", vbExclamation, "Sincronizar con Web"
        GoTo FinSync
    End If

    ' 2A) Publicar en la Nube Firebase SOLO si GET inicial funcionó y es sync manual, hubo cambios locales o cambios importados
    If Len(urlCloud) > 0 And Not okGetCloud Then
        okCloud = False
        If silencioso And mReintentosSync < 2 Then
            mReintentosSync = mReintentosSync + 1
            necesitaReintento = True
        End If
    ElseIf Len(urlCloud) > 0 And (Not silencioso Or mCambiosNube Or nImport > 0) Then
        okCloud = PublicarEnFirebase(urlCloud, datos, n, errCloud)
        If Not okCloud And silencioso And mReintentosSync < 2 Then
            mReintentosSync = mReintentosSync + 1
            necesitaReintento = True
        End If
    ElseIf Len(urlCloud) > 0 Then
        okCloud = True
    End If

    ' 2B) Archivo puente local BD_Provision_Sync.xlsx: SOLO en sync manual o sin Firebase (nunca en background)
    If (Not silencioso Or Len(urlCloud) = 0) And Len(rutaSync) > 0 And Not EstaLibroAbierto(ARCHIVO_SYNC_WEB) Then
        okLocal = EscribirArchivoWeb(rutaSync, datos, n, errMsg)
        If okLocal Then
            On Error Resume Next
            mUltModSync = FileDateTime(rutaSync)
            On Error GoTo FinSync
        ElseIf silencioso And Not okCloud And mReintentosSync < 2 Then
            mReintentosSync = mReintentosSync + 1
            necesitaReintento = True
        End If
    End If

    If okCloud Or okLocal Then
        mReintentosSync = 0
        mCambiosNube = False
        ActualizarSnapshotActManual
    End If

    If Not silencioso Then
        msgRes = "Sincronización bidireccional completada:" & vbCrLf & vbCrLf & _
                 "• Cambios traídos desde la Web: " & nImport & " registro(s)" & _
                 IIf(nEvImport > 0, " y " & nEvImport & " evento(s) de bitácora", "") & vbCrLf & _
                 "• Registros publicados: " & n & vbCrLf & _
                 "• Nube en vivo (GitHub Pages / Firebase): " & IIf(okCloud, "Actualizada correctamente", "No disponible (" & errCloud & ")") & vbCrLf & _
                 "• Archivo puente local: " & IIf(okLocal, rutaSync, IIf(Len(rutaSync) = 0, "No requerido", "Omitido (" & errMsg & ")"))
        MsgBox msgRes, vbInformation, "Sincronizar con Web"
    End If

FinSync:
    mSincronizandoWeb = False
    If necesitaReintento Then ProgramarSyncWebAuto
End Sub

Private Function NombreMacroSyncAuto() As String
    NombreMacroSyncAuto = "'" & ThisWorkbook.Name & "'!modProyectos.EjecutarSyncWebAutomatico"
End Function

' Importa cambios de la Nube (Firebase) y del archivo puente local antes de RefrescarTodo.
Private Sub ImportarCambiosWebSilencioso()
    Dim rSync As String, uCloud As String, nImp As Long, nEvImp As Long, errMsg As String
    If mSincronizandoWeb Then Exit Sub
    mSincronizandoWeb = True
    On Error Resume Next
    uCloud = UrlFirebaseSync()
    If Len(uCloud) > 0 Then
        ImportarDesdeFirebase uCloud, nImp, nEvImp, errMsg
    Else
        rSync = RutaArchivoSync(False)
        If Len(rSync) > 0 And ArchivoExiste(rSync) And Not EstaLibroAbierto(ARCHIVO_SYNC_WEB) Then
            ImportarCambiosDesdeWeb rSync, nImp, nEvImp, errMsg
        End If
    End If
    ActualizarSnapshotActManual
    On Error GoTo 0
    mSincronizandoWeb = False
End Sub

' Sincronización silenciosa ligera (solo Firebase y únicamente si hay cambios pendientes).
Public Sub SyncWebSilencioso(Optional ByVal forzar As Boolean = False)
    If mSincronizandoWeb Or mInstalando Then Exit Sub
    If Not forzar And Not mCambiosNube Then Exit Sub
    If Len(UrlFirebaseSync()) = 0 And Len(RutaArchivoSync(False)) = 0 Then Exit Sub
    SincronizarConWeb True
End Sub

' Al volver a Excel desde el navegador: verifica si cambió Firebase (throttle 120 s para no congelar Alt+Tab).
Public Sub VerificarCambiosWebAlActivar()
    Dim uCloud As String, remStamp As String
    If mSincronizandoWeb Or mInstalando Then Exit Sub
    uCloud = UrlFirebaseSync()
    If Len(uCloud) = 0 Then Exit Sub
    If mUltCheckNube = 0 Or (Now - mUltCheckNube) > TimeSerial(0, 2, 0) Then
        mUltCheckNube = Now
        remStamp = ObtenerStampFirebase(uCloud)
        If Len(remStamp) > 0 And remStamp <> mUltStampNube Then
            SincronizarConWeb True
        End If
    End If
End Sub

' Programa publicación diferida a Firebase (90 s tras el último cambio: cero congelamientos mientras editas).
Public Sub ProgramarSyncWebAuto()
    mCambiosNube = True
    If mSincronizandoWeb Or mInstalando Then Exit Sub
    If Len(UrlFirebaseSync()) = 0 Then Exit Sub
    CancelarSyncWebAuto
    mProxSyncWeb = Now + TimeSerial(0, 0, SYNC_WEB_DEMORA_SEG)
    On Error Resume Next
    Application.OnTime EarliestTime:=mProxSyncWeb, Procedure:=NombreMacroSyncAuto(), Schedule:=True
    On Error GoTo 0
End Sub

Public Sub CancelarSyncWebAuto()
    If mProxSyncWeb > 0 Then
        On Error Resume Next
        Application.OnTime EarliestTime:=mProxSyncWeb, Procedure:=NombreMacroSyncAuto(), Schedule:=False
        On Error GoTo 0
        mProxSyncWeb = 0
    End If
End Sub

Public Sub EjecutarSyncWebAutomatico()
    mProxSyncWeb = 0
    If mCambiosNube Then SyncWebSilencioso
End Sub

' Escribe el contrato completo de 3 hojas (.xlsx) en la ruta indicada.
Private Function EscribirArchivoWeb(ByVal ruta As String, ByRef datos As Variant, ByVal n As Long, ByRef errMsg As String) As Boolean
    Dim wbNew As Workbook, wsDst As Worksheet, wsLog As Worksheet, wsMeta As Worksheet
    Dim i As Long, su As Boolean, ev As Boolean, dProy As Object, kProy As Variant, pKey As String, pInfo As Variant
    Dim extras() As Variant, b As String, vFin As Variant, vIng As Variant
    Dim dIniP As Variant, dFinP As Variant, pausaP As Long, dNetP As Long, estadoTTM As String
    Dim mesCierre As String, dEspera As Variant, e2eVal As Variant
    Dim dE2EProyecto As Object, wsH As Worksheet, ultH As Long, rec As Variant, wsCfg As Worksheet, r As Long, rOut As Long

    su = Application.ScreenUpdating
    ev = EventosOff()
    Application.ScreenUpdating = False
    On Error GoTo Fallo

    ' Acumulación por proyecto único para E2E real y Target por fase consistentes con Resumen
    Dim dProyTipoW As Object, fasesW As Variant
    Set dProyTipoW = ConstruirMapaTipoProyecto(datos, n)
    fasesW = LeerFases()
    Set dProy = NuevoDic()
    Set dE2EProyecto = NuevoDic()
    For i = 1 To n
        pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
        b = Txt(datos(i, C_BANDEJA))
        If Len(pKey) > 0 And b <> B_AVANZAR Then
            If Not dProy.Exists(pKey) Then dProy(pKey) = Array(Empty, 0&, False, False, False, Empty)
            pInfo = dProy(pKey)
            If VarType(datos(i, C_INI_PROY)) = vbDate Then
                If VarType(pInfo(0)) <> vbDate Then
                    pInfo(0) = Int(datos(i, C_INI_PROY))
                ElseIf Int(datos(i, C_INI_PROY)) < pInfo(0) Then
                    pInfo(0) = Int(datos(i, C_INI_PROY))
                End If
            End If
            pInfo(1) = CLng(pInfo(1)) + CLng(Val(Txt(datos(i, C_DIAS_PAUSA))))
            If EsFaseAbiertaTTM(b) Then pInfo(2) = True
            If b = B_ESPERA Then pInfo(3) = True
            If EsCerradaDash(datos, i, dProyTipoW, fasesW) Then
                pInfo(4) = True
                vFin = FechaCierreUnificada(datos, i)
                If VarType(vFin) = vbDate Then
                    If VarType(pInfo(5)) <> vbDate Then
                        pInfo(5) = Int(vFin)
                    ElseIf Int(vFin) > pInfo(5) Then
                        pInfo(5) = Int(vFin)
                    End If
                End If
            End If
            dProy(pKey) = pInfo
        End If
    Next

    For Each kProy In dProy.Keys
        pInfo = dProy(kProy)
        If VarType(pInfo(0)) = vbDate And Not CBool(pInfo(2)) And Not CBool(pInfo(3)) And CBool(pInfo(4)) Then
            dFinP = pInfo(5)
            If VarType(dFinP) <> vbDate Then dFinP = Date
            dNetP = DiasHabilesEntre(Int(pInfo(0)), Int(dFinP)) - CLng(pInfo(1))
            If dNetP < 0 Then dNetP = 0
            dE2EProyecto(CStr(kProy)) = dNetP
        End If
    Next

    Set wbNew = Workbooks.Add(xlWBATWorksheet)
    Set wsDst = wbNew.Worksheets(1)
    wsDst.Name = HOJA_BD

    ' 1) Hoja BD_Proyectos: 40 columnas base + 5 columnas web (TTM 15d global)
    wsDst.Range("A1").Resize(1, N_COLS_BD).Value = EncabezadosBD()
    wsDst.Cells(1, N_COLS_BD + 1).Resize(1, 5).Value = Array( _
        "Mes_Cierre", "Dias_Hab_Netos_TTM", "Estado_TTM_15d", "Dias_Espera_Hab", "Dias_E2E_Real")

    If n > 0 Then
    wsDst.Range("A2").Resize(n, N_COLS_BD).Value = datos
    ReDim extras(1 To n, 1 To 5)
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))

        ' Mes_Cierre (YYYY-MM)
        mesCierre = ""
        If EsCerradaDash(datos, i, dProyTipoW, fasesW) Then
            vFin = FechaCierreUnificada(datos, i)
            If VarType(vFin) = vbDate Then mesCierre = Format$(vFin, "yyyy-mm")
        End If

        ' Dias_Hab_Netos_TTM y Estado_TTM_15d (TTM 15d global desde Inicio proyecto)
        dNetP = -1
        estadoTTM = "No aplica"
        If b <> B_AVANZAR Then
            dIniP = datos(i, C_INI_PROY)
            pausaP = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
            If VarType(dIniP) <> vbDate Then
                estadoTTM = "Sin fecha"
            ElseIf b = B_ESPERA Then
                estadoTTM = "En espera (" & IIf(Len(NormalizarMotivoEspera(datos(i, C_MOTIVO_ESPERA))) > 0, NormalizarMotivoEspera(datos(i, C_MOTIVO_ESPERA)), "Cliente") & ")"
                dNetP = DiasHabilesEntre(Int(dIniP), Date) - pausaP
                If dNetP < 0 Then dNetP = 0
            ElseIf EsCerradaDash(datos, i, dProyTipoW, fasesW) Then
                vFin = FechaCierreUnificada(datos, i)
                If VarType(vFin) <> vbDate Then vFin = Date
                dNetP = DiasHabilesEntre(Int(dIniP), Int(vFin)) - pausaP
                If dNetP < 0 Then dNetP = 0
                estadoTTM = IIf(dNetP >= TTM_DIAS_HABILES, "Fuera de tiempo (>=15d)", "En tiempo (<15d)")
            Else
                dNetP = DiasHabilesEntre(Int(dIniP), Date) - pausaP
                If dNetP < 0 Then dNetP = 0
                If dNetP >= TTM_DIAS_HABILES Then
                    estadoTTM = "Fuera de tiempo (>=15d)"
                ElseIf dNetP >= TTM_DIAS_HABILES - 3 Then
                    estadoTTM = "En tiempo · Riesgo (12-14d)"
                Else
                    estadoTTM = "En tiempo (<12d)"
                End If
            End If
        End If

        ' Dias_Espera_Hab
        dEspera = ""
        If b = B_ESPERA Or b = B_ESPERA_CPE Then
            vIng = datos(i, C_INGRESO)
            If VarType(vIng) = vbDate Then dEspera = DiasHabilesEntre(Int(vIng), Date)
        End If

        ' Dias_E2E_Real (solo proyectos cerrados con Inicio proyecto)
        If dE2EProyecto.Exists(pKey) Then e2eVal = dE2EProyecto(pKey) Else e2eVal = ""

        extras(i, 1) = mesCierre
        extras(i, 2) = IIf(dNetP >= 0, dNetP, "")
        extras(i, 3) = estadoTTM
        extras(i, 4) = dEspera
        extras(i, 5) = e2eVal
    Next
    wsDst.Cells(2, N_COLS_BD + 1).Resize(n, 5).Value = extras
    End If

    ' Formatos limpios
    wsDst.Columns(C_INI_PROY).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_INICIO).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_RESOLUCION).NumberFormat = "dd/mm/yyyy hh:mm"
    wsDst.Columns(C_DIAS_ESPERA).NumberFormat = "0"
    wsDst.Columns(C_INGRESO).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_ULT_SEG).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_PROX_SEG).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_CARGA).NumberFormat = "dd/mm/yyyy hh:mm"
    wsDst.Columns(C_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
    wsDst.Columns(C_CERT).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_SEGCPE).NumberFormat = "dd/mm/yyyy hh:mm"
    wsDst.Columns(C_REVISION).NumberFormat = "dd/mm/yyyy hh:mm"
    wsDst.Columns(C_FECHA_ESPERA_ACT).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_STATUS_PROY).NumberFormat = "@"
    wsDst.Columns(C_FECHA_CIERRE_ING).NumberFormat = "dd/mm/yyyy"
    wsDst.Columns(C_MES_CIERRE_ING).NumberFormat = "@"
    wsDst.Columns(C_DIAS_ATENC).NumberFormat = "0"
    wsDst.Columns(C_DIAS_PAUSA).NumberFormat = "0"
    wsDst.Columns(N_COLS_BD + 1).NumberFormat = "@"
    wsDst.Rows(1).Font.Bold = True
    wsDst.Columns.AutoFit

    ' 2) Hoja Bitacora_Eventos
    Set wsLog = wbNew.Worksheets.Add(After:=wsDst)
    wsLog.Name = HOJA_HIST
    wsLog.Range("A1:H1").Value = Array("Fecha_Hora", "Proyecto", "Tarea", "Acción", "Bandeja_Anterior", "Bandeja_Nueva", "Encargado", "Detalle")
    wsLog.Rows(1).Font.Bold = True
    If ExisteHoja(HOJA_HIST) Then
        Set wsH = Hoja(HOJA_HIST)
        ultH = UltimaFila(wsH, 1)
        If ultH >= 2 Then
            wsLog.Range("A2").Resize(ultH - 1, 8).Value = wsH.Range("A2").Resize(ultH - 1, 8).Value
            wsLog.Columns(1).NumberFormat = "dd/mm/yyyy hh:mm"
        End If
    End If
    wsLog.Columns.AutoFit

    ' 3) Hoja Meta_Config
    Set wsMeta = wbNew.Worksheets.Add(After:=wsLog)
    wsMeta.Name = "Meta_Config"
    wsMeta.Range("A1").Value = "Especialistas"
    rec = LeerRecursos()
    If IsArray(rec) Then
        For i = LBound(rec) To UBound(rec)
            wsMeta.Cells(2 + i - LBound(rec), 1).Value = rec(i)
        Next
    End If
    wsMeta.Range("C1:D1").Value = Array("Parámetro", "Valor")
    wsMeta.Cells(2, 3).Value = "TTM_Dias_Habiles": wsMeta.Cells(2, 4).Value = TTM_DIAS_HABILES
    wsMeta.Cells(3, 3).Value = "Dias_Seguimiento": wsMeta.Cells(3, 4).Value = Val(Txt(Hoja(HOJA_CONFIG).Range("J2").Value))
    wsMeta.Cells(4, 3).Value = "URL_Base_SIP": wsMeta.Cells(4, 4).Value = Txt(Hoja(HOJA_CONFIG).Range("J4").Value)
    wsMeta.Cells(5, 3).Value = "Fecha_Corte": wsMeta.Cells(5, 4).Value = Format$(Now, "yyyy-mm-dd hh:nn")
    wsMeta.Cells(6, 3).Value = "Version_Excel": wsMeta.Cells(6, 4).Value = VERSION_LIBRO
    wsMeta.Cells(7, 3).Value = "Mes_Inicio_TTM": wsMeta.Cells(7, 4).Value = MES_INICIO_TTM
    wsMeta.Cells(8, 3).Value = "Target_Analisis": wsMeta.Cells(8, 4).Value = TargetDiasFase(TAREA_ANALISIS_OFICIAL)
    wsMeta.Cells(9, 3).Value = "Target_Ejecucion": wsMeta.Cells(9, 4).Value = TargetDiasFase(TAREA_EJECUCION_OFICIAL)
    wsMeta.Cells(10, 3).Value = "Target_ConfigCpe": wsMeta.Cells(10, 4).Value = TargetDiasFase(TAREA_CONFIG_CPE_OFICIAL)
    wsMeta.Cells(11, 3).Value = "Target_RouterCp": wsMeta.Cells(11, 4).Value = TargetDiasFase(TAREA_CONFIG_ROUTER_OFICIAL)
    wsMeta.Cells(12, 3).Value = "Target_Desinc": wsMeta.Cells(12, 4).Value = TargetDiasFase(TAREA_DESINC_OFICIAL)
    wsMeta.Cells(13, 3).Value = "Target_ActBdd": wsMeta.Cells(13, 4).Value = TargetDiasFase(TAREA_ACT_BDD_OFICIAL)
    wsMeta.Cells(14, 3).Value = "Peso_Analisis": wsMeta.Cells(14, 4).Value = ValorActividadConciliacion(TAREA_ANALISIS_OFICIAL)
    wsMeta.Cells(15, 3).Value = "Peso_Ejecucion": wsMeta.Cells(15, 4).Value = ValorActividadConciliacion(TAREA_EJECUCION_OFICIAL)
    wsMeta.Cells(16, 3).Value = "Peso_ConfigCpe": wsMeta.Cells(16, 4).Value = ValorActividadConciliacion(TAREA_CONFIG_CPE_OFICIAL)
    wsMeta.Cells(17, 3).Value = "Peso_RouterCp": wsMeta.Cells(17, 4).Value = ValorActividadConciliacion(TAREA_CONFIG_ROUTER_OFICIAL)
    wsMeta.Cells(18, 3).Value = "Peso_Desinc": wsMeta.Cells(18, 4).Value = ValorActividadConciliacion(TAREA_DESINC_OFICIAL)
    wsMeta.Cells(19, 3).Value = "Peso_ActBdd": wsMeta.Cells(19, 4).Value = ValorActividadConciliacion(TAREA_ACT_BDD_OFICIAL)
    wsMeta.Cells(20, 3).Value = "Peso_ATP": wsMeta.Cells(20, 4).Value = ValorATPConciliacion()
    wsMeta.Cells(21, 3).Value = "Peso_ManualOtra": wsMeta.Cells(21, 4).Value = ValorManualOtraConciliacion()
    wsMeta.Range("F1:G1").Value = Array("Fecha_Feriado", "Descripción")
    If ExisteHoja(HOJA_CONFIG) Then
        Set wsCfg = Hoja(HOJA_CONFIG)
        rOut = 2
        For r = 7 To 100
            If VarType(wsCfg.Cells(r, 9).Value) = vbDate Then
                wsMeta.Cells(rOut, 6).Value = Int(wsCfg.Cells(r, 9).Value)
                wsMeta.Cells(rOut, 6).NumberFormat = "dd/mm/yyyy"
                wsMeta.Cells(rOut, 7).Value = Txt(wsCfg.Cells(r, 10).Value)
                rOut = rOut + 1
            End If
        Next
    End If
    wsMeta.Rows(1).Font.Bold = True
    wsMeta.Columns.AutoFit

    ' 4) Hoja Actividades Manuales (independiente de BD_Proyectos: no entra en TTM ni gráficas)
    Dim wsManSrc As Worksheet, wsManDst As Worksheet, ultMan As Long, rM As Long, rOutM As Long
    Set wsManDst = wbNew.Worksheets.Add(After:=wsMeta)
    wsManDst.Name = HOJA_ACT_MAN
    wsManDst.Range("A1").Resize(1, N_COLS_ACT_MAN).Value = EncabezadosActManuales()
    If ExisteHoja(HOJA_ACT_MAN) Then
        Set wsManSrc = Hoja(HOJA_ACT_MAN)
        ultMan = UltimaFilaActManual(wsManSrc)
        rOutM = 2
        For rM = FILA_ACT_MAN To ultMan
            If FilaActManualConDatos(wsManSrc, rM) Then
                AsegurarMetadatosFilaActManual wsManSrc, rM
                wsManDst.Cells(rOutM, 1).Resize(1, N_COLS_ACT_MAN).Value = wsManSrc.Cells(rM, 1).Resize(1, N_COLS_ACT_MAN).Value
                rOutM = rOutM + 1
            End If
        Next
    End If
    wsManDst.Columns(CM_FECHA).NumberFormat = "dd/mm/yyyy"
    wsManDst.Columns(CM_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
    wsManDst.Rows(1).Font.Bold = True
    wsManDst.Columns.AutoFit

    ' 5) Hoja Historial_Mensual (snapshots de resultados mensuales y control TTM para Dashboard Web)
    Dim wsHmSrc As Worksheet, wsHmDst As Worksheet, ultHm As Long
    Set wsHmDst = wbNew.Worksheets.Add(After:=wsManDst)
    wsHmDst.Name = HOJA_HIST_MES
    wsHmDst.Range("A1").Resize(1, N_COLS_HM).Value = EncabezadosHistorialMensual()
    If ExisteHoja(HOJA_HIST_MES) Then
        Set wsHmSrc = Hoja(HOJA_HIST_MES)
        ultHm = UltimaFila(wsHmSrc, 1)
        If ultHm >= 2 Then
            wsHmDst.Range("A2").Resize(ultHm - 1, N_COLS_HM).Value = wsHmSrc.Range("A2").Resize(ultHm - 1, N_COLS_HM).Value
            wsHmDst.Columns(1).NumberFormat = "@"
            wsHmDst.Columns(N_COLS_HM).NumberFormat = "dd/mm/yyyy hh:mm"
        End If
    End If
    wsHmDst.Rows(1).Font.Bold = True
    wsHmDst.Columns.AutoFit

    wsDst.Activate
    Application.DisplayAlerts = False
    wbNew.SaveAs Filename:=ruta, FileFormat:=xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=False
    Application.DisplayAlerts = True

    Application.ScreenUpdating = su
    Application.EnableEvents = ev
    EscribirArchivoWeb = True
    Exit Function
Fallo:
    errMsg = Err.Description
    On Error Resume Next
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    On Error GoTo 0
    Application.DisplayAlerts = True
    Application.ScreenUpdating = su
    Application.EnableEvents = ev
End Function

' Importa desde BD_Provision_Sync.xlsx solo las filas con cambios más recientes hechos en el Dashboard Web
' y agrega los eventos nuevos a Bitacora_Eventos sin duplicarlos.
Private Function ImportarCambiosDesdeWeb(ByVal rutaSync As String, ByRef nImport As Long, _
                                         ByRef nEvImport As Long, ByRef errMsg As String) As Boolean
    Dim wbSync As Workbook, wsWeb As Worksheet, wsBD As Worksheet, wsH As Worksheet, wsWebH As Worksheet
    Dim su As Boolean, ev As Boolean, ultColW As Long, ultFilaW As Long, ultBD As Long, r As Long, c As Long, f As Long
    Dim dColW As Object, dLocal As Object, hdr As String, clave As String
    Dim webVals As Variant, bdVals As Variant, tsWeb As Variant, tsLoc As Variant
    Dim esMasReciente As Boolean, vIniWeb As Variant, vIniLoc As Variant, vSegWeb As Variant, vSegLoc As Variant
    Dim dEv As Object, ultH As Long, ultHW As Long, evWeb As Variant, fp As String, dtEv As Variant, fOut As Long

    su = Application.ScreenUpdating
    ev = EventosOff()
    Application.ScreenUpdating = False
    On Error GoTo Fallo

    Set wbSync = Workbooks.Open(Filename:=rutaSync, UpdateLinks:=0, ReadOnly:=True)
    On Error Resume Next
    Set wsWeb = wbSync.Worksheets(HOJA_BD)
    On Error GoTo Fallo
    If wsWeb Is Nothing Then
        errMsg = "El archivo puente no contiene la hoja " & HOJA_BD & "."
        GoTo Salir
    End If

    ultColW = wsWeb.Cells(1, wsWeb.Columns.Count).End(xlToLeft).Column
    ultFilaW = UltimaFila(wsWeb, 1)
    Set dColW = NuevoDic()
    For c = 1 To ultColW
        hdr = SinAcentos(LCase$(Trim$(Txt(wsWeb.Cells(1, c).Value))))
        If Len(hdr) > 0 Then dColW(hdr) = c
    Next

    AsegurarDicEliminadosBD
    Set wsBD = HojaBD
    ultBD = UltimaFila(wsBD, C_CLAVE)
    Dim idLocW As String, idWebW As String, clvAltW As String, tWebW As String
    Dim pKeyLocW As String, pKeyWebW As String, proyWebW As String, dProyLoc As Object, esNuevoW As Boolean
    Set dLocal = NuevoDic()
    Set dProyLoc = NuevoDic()
    If ultBD >= 2 Then
        bdVals = wsBD.Range(wsBD.Cells(2, 1), wsBD.Cells(ultBD, N_COLS_BD)).Value
        For r = 1 To UBound(bdVals, 1)
            clave = UCase$(Trim$(Txt(bdVals(r, C_CLAVE))))
            If Len(clave) > 0 Then
                dLocal(clave) = r + 1
                idLocW = ExtraerIdSip(Txt(bdVals(r, C_ID_SIP)))
                If Len(idLocW) = 0 Then idLocW = ExtraerIdSip(Txt(bdVals(r, C_PROYECTO)))
                pKeyLocW = ClaveProyecto(idLocW, bdVals(r, C_PROYECTO))
                If Len(pKeyLocW) > 0 Then dProyLoc(pKeyLocW) = True
                If Len(idLocW) > 0 Then
                    clvAltW = UCase$(idLocW & "|" & Esqueleto(NormalizarTareaOficial(Txt(bdVals(r, C_TAREA)))))
                    If Not dLocal.Exists(clvAltW) Then dLocal(clvAltW) = r + 1
                End If
            End If
        Next
    End If

    If ultFilaW >= 2 And dColW.Exists("clave") Then
        webVals = wsWeb.Range(wsWeb.Cells(2, 1), wsWeb.Cells(ultFilaW, ultColW)).Value
        If IsArray(webVals) Then
        For r = 1 To UBound(webVals, 1)
            clave = UCase$(Trim$(Txt(webVals(r, CLng(dColW("clave"))))))
            tWebW = ""
            If dColW.Exists("tarea") Then tWebW = NormalizarTareaOficial(Txt(webVals(r, CLng(dColW("tarea")))))
            idWebW = ""
            If dColW.Exists("id") Then idWebW = ExtraerIdSip(Txt(webVals(r, CLng(dColW("id")))))
            proyWebW = ""
            If dColW.Exists("proyecto") Then proyWebW = Trim$(Txt(webVals(r, CLng(dColW("proyecto")))))
            If Len(idWebW) = 0 Then idWebW = ExtraerIdSip(proyWebW)
            pKeyWebW = ClaveProyecto(idWebW, proyWebW)
            clvAltW = IIf(Len(idWebW) > 0 And Len(tWebW) > 0, UCase$(idWebW & "|" & Esqueleto(tWebW)), "")
            f = 0
            If Len(clave) > 0 And dLocal.Exists(clave) Then
                f = CLng(dLocal(clave))
            ElseIf Len(clvAltW) > 0 And dLocal.Exists(clvAltW) Then
                f = CLng(dLocal(clvAltW))
            End If
            esNuevoW = False
            If f = 0 And Len(clave) > 0 And (EsFaseCoreProvision(tWebW) Or EsFasePreguntaCore(tWebW)) And Len(pKeyWebW) > 0 Then
                If dProyLoc.Exists(pKeyWebW) And Not mDeletedRecordKeys.Exists(clave) And _
                   (Len(clvAltW) = 0 Or Not mDeletedRecordKeys.Exists(clvAltW)) Then
                    f = UltimaFila(wsBD, C_CLAVE) + 1
                    If f < 2 Then f = 2
                    wsBD.Cells(f, C_CLAVE).Value = clave
                    If Len(idWebW) > 0 Then wsBD.Cells(f, C_ID_SIP).Value = idWebW
                    wsBD.Cells(f, C_CARGA).Value = Now
                    wsBD.Cells(f, C_CARGA).NumberFormat = "dd/mm/yyyy hh:mm"
                    wsBD.Cells(f, C_DIAS_PAUSA).Value = 0
                    dLocal(clave) = f
                    If Len(clvAltW) > 0 Then dLocal(clvAltW) = f
                    esNuevoW = True
                End If
            End If
            AsegurarDicEliminadosBD
            If f > 0 And (mDeletedRecordKeys.Exists(clave) Or (Len(clvAltW) > 0 And mDeletedRecordKeys.Exists(clvAltW))) Then f = 0
            If f > 0 Then
                tsWeb = Empty
                If dColW.Exists("ultima actualizacion") Then tsWeb = LeerFechaHoraCelda(webVals(r, CLng(dColW("ultima actualizacion"))))
                If esNuevoW And VarType(tsWeb) <> vbDate Then tsWeb = Now
                tsLoc = LeerFechaHoraCelda(wsBD.Cells(f, C_ACTUALIZ).Value)

                esMasReciente = esNuevoW
                If Not esMasReciente And VarType(tsWeb) = vbDate Then
                    If VarType(tsLoc) <> vbDate Then
                        esMasReciente = True
                    ElseIf CDbl(tsWeb) > CDbl(tsLoc) + (1# / 86400#) Then
                        esMasReciente = True
                    End If
                End If

                If esMasReciente Then
                    If Len(idWebW) > 0 And Len(Trim$(Txt(wsBD.Cells(f, C_ID_SIP).Value))) = 0 Then wsBD.Cells(f, C_ID_SIP).Value = idWebW
                    AplicarCampoTextoWeb wsBD, f, C_PROYECTO, webVals, r, dColW, "proyecto"
                    AplicarCampoTextoWeb wsBD, f, C_SERVICIO, webVals, r, dColW, "servicio"
                    AplicarCampoTextoWeb wsBD, f, C_CLIENTE, webVals, r, dColW, "cliente"
                    AplicarCampoTextoWeb wsBD, f, C_TIPO, webVals, r, dColW, "tipo"
                    AplicarCampoTextoWeb wsBD, f, C_REGION, webVals, r, dColW, "region"
                    If Len(Trim$(Txt(wsBD.Cells(f, C_REGION).Value))) > 0 Then wsBD.Cells(f, C_REGION).Value = NormalizarRegion(wsBD.Cells(f, C_REGION).Value)
                    AplicarCampoTextoWeb wsBD, f, C_ESTATUS_TAREA, webVals, r, dColW, "estatus_tarea"
                    If Len(Trim$(Txt(wsBD.Cells(f, C_ESTATUS_TAREA).Value))) > 0 Then wsBD.Cells(f, C_ESTATUS_TAREA).Value = UCase$(Trim$(Txt(wsBD.Cells(f, C_ESTATUS_TAREA).Value)))
                    If dColW.Exists("status proyecto") Then AplicarCampoTextoWeb wsBD, f, C_STATUS_PROY, webVals, r, dColW, "status proyecto"
                    If dColW.Exists("fecha cierre ing") Then AplicarCampoFechaWeb wsBD, f, C_FECHA_CIERRE_ING, webVals, r, dColW, "fecha cierre ing", True
                    If dColW.Exists("mes cierre ing") Then AplicarCampoTextoWeb wsBD, f, C_MES_CIERRE_ING, webVals, r, dColW, "mes cierre ing"
                    AplicarCampoTextoWeb wsBD, f, C_OBS, webVals, r, dColW, "observaciones"
                    AplicarCampoFechaWeb wsBD, f, C_CERT, webVals, r, dColW, "plan certificacion", True
                    AplicarCampoTextoWeb wsBD, f, C_TIPO_CIERRE, webVals, r, dColW, "tipo cierre"
                    AplicarCampoFechaWeb wsBD, f, C_INICIO, webVals, r, dColW, "inicio fase", True
                    AplicarCampoTextoWeb wsBD, f, C_TAREA, webVals, r, dColW, "tarea"
                    wsBD.Cells(f, C_TAREA).Value = NormalizarTareaOficial(Txt(wsBD.Cells(f, C_TAREA).Value))
                    AplicarCampoTextoWeb wsBD, f, C_ENCARGADO, webVals, r, dColW, "encargado"
                    AplicarCampoTextoWeb wsBD, f, C_BANDEJA, webVals, r, dColW, "bandeja"
                    If Txt(wsBD.Cells(f, C_BANDEJA).Value) = "NO REQUIERE PROVISIÓN" Or _
                       Txt(wsBD.Cells(f, C_BANDEJA).Value) = "Solo avanzar fase" Then
                        wsBD.Cells(f, C_BANDEJA).Value = B_AVANZAR
                    End If
                    wsBD.Cells(f, C_BANDEJA_PREV).Value = wsBD.Cells(f, C_BANDEJA).Value
                    AplicarCampoTextoWeb wsBD, f, C_CPE, webVals, r, dColW, "cpe cotizado"
                    AplicarCampoTextoWeb wsBD, f, C_CERT_OK, webVals, r, dColW, "certificado"
                    AplicarCampoTextoWeb wsBD, f, C_REVISADO_SN, webVals, r, dColW, "revisado"
                    If dColW.Exists("atp") Then
                        AplicarCampoTextoWeb wsBD, f, C_ATP, webVals, r, dColW, "atp"
                        wsBD.Cells(f, C_ATP).Value = IIf(EsATPSi(wsBD.Cells(f, C_ATP).Value), "Sí", "No")
                    End If
                    If Txt(wsBD.Cells(f, C_BANDEJA).Value) = B_REVISADOS Or _
                       SinAcentos(LCase$(Trim$(Txt(wsBD.Cells(f, C_REVISADO_SN).Value)))) = "si" Then
                        wsBD.Cells(f, C_ATP).Value = "Sí"
                    ElseIf Len(Trim$(Txt(wsBD.Cells(f, C_ATP).Value))) = 0 Then
                        wsBD.Cells(f, C_ATP).Value = "No"
                    End If
                    If dColW.Exists("motivo espera") Then
                        AplicarCampoTextoWeb wsBD, f, C_MOTIVO_ESPERA, webVals, r, dColW, "motivo espera"
                        wsBD.Cells(f, C_MOTIVO_ESPERA).Value = NormalizarMotivoEspera(wsBD.Cells(f, C_MOTIVO_ESPERA).Value)
                    End If
                    AplicarCampoFechaWeb wsBD, f, C_INI_PROY, webVals, r, dColW, "inicio proyecto", True
                    AplicarCampoFechaWeb wsBD, f, C_FIN_PROY, webVals, r, dColW, "fin proyecto", True
                    If UCase$(Trim$(Txt(wsBD.Cells(f, C_ESTATUS_TAREA).Value))) = "A" Or UCase$(Trim$(Txt(wsBD.Cells(f, C_ESTATUS_TAREA).Value))) = "D" Then wsBD.Cells(f, C_FIN_PROY).ClearContents
                    If dColW.Exists("fin fase") Then
                        AplicarCampoFechaWeb wsBD, f, C_RESOLUCION, webVals, r, dColW, "fin fase", False
                    ElseIf dColW.Exists("fecha cierre") Then
                        AplicarCampoFechaWeb wsBD, f, C_RESOLUCION, webVals, r, dColW, "fecha cierre", False
                    Else
                        AplicarCampoFechaWeb wsBD, f, C_RESOLUCION, webVals, r, dColW, "fecha resolucion", False
                    End If
                    If Not FilaAplicaATPBD(wsBD, f) Then wsBD.Cells(f, C_ATP).Value = "No"
                    If dColW.Exists("dias_en_espera") Then
                        Dim vDEW As Variant
                        vDEW = ParseDiasEspera(Txt(webVals(r, CLng(dColW("dias_en_espera")))))
                        If IsEmpty(vDEW) Then wsBD.Cells(f, C_DIAS_ESPERA).ClearContents Else wsBD.Cells(f, C_DIAS_ESPERA).Value = CLng(vDEW)
                    End If
                    AplicarCampoFechaWeb wsBD, f, C_FECHA_ESPERA_ACT, webVals, r, dColW, "fecha act. espera", True
                    If dColW.Exists("dias pausados") Then
                        wsBD.Cells(f, C_DIAS_PAUSA).Value = CLng(Val(Txt(webVals(r, CLng(dColW("dias pausados"))))))
                    ElseIf dColW.Exists("dias pausados cliente") Then
                        wsBD.Cells(f, C_DIAS_PAUSA).Value = CLng(Val(Txt(webVals(r, CLng(dColW("dias pausados cliente"))))))
                    End If
                    AplicarCampoFechaWeb wsBD, f, C_PROX_SEG, webVals, r, dColW, "proximo seguimiento", True
                    AplicarCampoFechaWeb wsBD, f, C_ULT_SEG, webVals, r, dColW, "ultimo seguimiento", True
                    AplicarCampoTextoWeb wsBD, f, C_COMENT, webVals, r, dColW, "comentarios"
                    AplicarCampoFechaWeb wsBD, f, C_INGRESO, webVals, r, dColW, "ingreso a bandeja", True
                    wsBD.Cells(f, C_ACTUALIZ).Value = tsWeb
                    AplicarCampoFechaWeb wsBD, f, C_SEGCPE, webVals, r, dColW, "seg. cpe configurada", False
                    AplicarCampoFechaWeb wsBD, f, C_REVISION, webVals, r, dColW, "fecha revision", False
                    nImport = nImport + 1
                Else
                    ' Respaldo para ediciones rápidas en web donde aún no se actualizó el sello Última actualización
                    If dColW.Exists("inicio proyecto") Then
                        vIniWeb = LeerFechaHoraCelda(webVals(r, CLng(dColW("inicio proyecto"))))
                        vIniLoc = LeerFechaHoraCelda(wsBD.Cells(f, C_INI_PROY).Value)
                        If VarType(vIniWeb) = vbDate And VarType(vIniLoc) <> vbDate Then
                            wsBD.Cells(f, C_INI_PROY).Value = Int(vIniWeb)
                            nImport = nImport + 1
                        End If
                    End If
                    If dColW.Exists("ultimo seguimiento") Then
                        vSegWeb = LeerFechaHoraCelda(webVals(r, CLng(dColW("ultimo seguimiento"))))
                        vSegLoc = LeerFechaHoraCelda(wsBD.Cells(f, C_ULT_SEG).Value)
                        If VarType(vSegWeb) = vbDate Then
                            Dim actSegW As Boolean
                            If VarType(vSegLoc) <> vbDate Then
                                actSegW = True
                            Else
                                actSegW = (Int(vSegWeb) > Int(vSegLoc))
                            End If
                            If actSegW Then
                                wsBD.Cells(f, C_ULT_SEG).Value = Int(vSegWeb)
                                AplicarCampoFechaWeb wsBD, f, C_PROX_SEG, webVals, r, dColW, "proximo seguimiento", True
                                nImport = nImport + 1
                            End If
                        End If
                    End If
                End If
            End If
        Next
        End If
    End If

    ' Fusionar eventos nuevos de Bitacora_Eventos (sin duplicar)
    On Error Resume Next
    Set wsWebH = wbSync.Worksheets(HOJA_HIST)
    On Error GoTo Fallo
    If Not wsWebH Is Nothing And ExisteHoja(HOJA_HIST) Then
        Set wsH = Hoja(HOJA_HIST)
        ultH = UltimaFila(wsH, 1)
        ultHW = UltimaFila(wsWebH, 1)
        Set dEv = NuevoDic()
        If ultH >= 2 Then
            evWeb = wsH.Range(wsH.Cells(2, 1), wsH.Cells(ultH, 8)).Value
            For r = 1 To UBound(evWeb, 1)
                dtEv = LeerFechaHoraCelda(evWeb(r, 1))
                fp = IIf(VarType(dtEv) = vbDate, Format$(dtEv, "yyyy-mm-dd hh:nn"), Txt(evWeb(r, 1))) & "|" & _
                     UCase$(Trim$(Txt(evWeb(r, 2)))) & "|" & LCase$(Trim$(Txt(evWeb(r, 4)))) & "|" & LCase$(Trim$(Txt(evWeb(r, 6))))
                dEv(fp) = True
            Next
        End If
        If ultHW >= 2 Then
            evWeb = wsWebH.Range(wsWebH.Cells(2, 1), wsWebH.Cells(ultHW, 8)).Value
            fOut = ultH + 1
            For r = 1 To UBound(evWeb, 1)
                If Len(Trim$(Txt(evWeb(r, 2)))) > 0 Then
                    dtEv = LeerFechaHoraCelda(evWeb(r, 1))
                    fp = IIf(VarType(dtEv) = vbDate, Format$(dtEv, "yyyy-mm-dd hh:nn"), Txt(evWeb(r, 1))) & "|" & _
                         UCase$(Trim$(Txt(evWeb(r, 2)))) & "|" & LCase$(Trim$(Txt(evWeb(r, 4)))) & "|" & LCase$(Trim$(Txt(evWeb(r, 6))))
                    If Not dEv.Exists(fp) Then
                        wsH.Cells(fOut, 1).Value = IIf(VarType(dtEv) = vbDate, dtEv, evWeb(r, 1))
                        wsH.Cells(fOut, 1).NumberFormat = "dd/mm/yyyy hh:mm"
                        For c = 2 To 8
                            wsH.Cells(fOut, c).Value = Txt(evWeb(r, c))
                        Next
                        dEv(fp) = True
                        fOut = fOut + 1
                        nEvImport = nEvImport + 1
                    End If
                End If
            Next
        End If
    End If

    ' Fusionar hoja Actividades Manuales desde Web (si existe en el archivo puente)
    Dim wsWebM As Worksheet, wsLocM As Worksheet, ultWM As Long, ultLM As Long, rTmpM As Long
    Dim dColM As Object, dLocM As Object, mVals As Variant, lVals As Variant
    Dim idM As String, tsWebM As Variant, tsLocM As Variant, fM As Long, esNuevoM As Boolean, actualizarM As Boolean
    On Error Resume Next
    Set wsWebM = wbSync.Worksheets(HOJA_ACT_MAN)
    If wsWebM Is Nothing Then Set wsWebM = wbSync.Worksheets("Actividades_Manuales")
    On Error GoTo Fallo
    If Not wsWebM Is Nothing And ExisteHoja(HOJA_ACT_MAN) Then
        Dim fltLocM As Variant, hayDatosW As Boolean
        Set wsLocM = Hoja(HOJA_ACT_MAN)
        If Txt(wsLocM.Cells(3, CM_ASIG).Value) = "7 Asignado" Then
        fltLocM = GuardarYQuitarFiltros(wsLocM)
        ultColW = wsWebM.Cells(1, wsWebM.Columns.Count).End(xlToLeft).Column
        If ultColW >= 2 Then
            Set dColM = NuevoDic()
            For c = 1 To ultColW
                hdr = NormalizarHdrActManual(Txt(wsWebM.Cells(1, c).Value))
                If Len(hdr) > 0 Then dColM(hdr) = c
            Next
            ultLM = UltimaFilaActManual(wsLocM)
            Set dLocM = NuevoDic()
            If ultLM >= FILA_ACT_MAN Then
                lVals = wsLocM.Range(wsLocM.Cells(FILA_ACT_MAN, 1), wsLocM.Cells(ultLM, N_COLS_ACT_MAN)).Value
                For r = 1 To UBound(lVals, 1)
                    idM = Trim$(Txt(lVals(r, CM_ID)))
                    If Len(idM) > 0 Then dLocM(UCase$(idM)) = r + FILA_ACT_MAN - 1
                Next
            End If
            ultWM = 1
            For c = 1 To ultColW
                rTmpM = UltimaFila(wsWebM, c)
                If rTmpM > ultWM Then ultWM = rTmpM
            Next
            If ultWM >= 2 And dColM.Exists("id_manual") Then
                mVals = wsWebM.Range(wsWebM.Cells(2, 1), wsWebM.Cells(ultWM, ultColW)).Value
                For r = 1 To UBound(mVals, 1)
                    idM = Trim$(Txt(mVals(r, CLng(dColM("id_manual")))))
                    If Len(idM) > 0 Then
                        tsWebM = Empty
                        If dColM.Exists("ultima_actualizacion") Then
                            tsWebM = LeerFechaHoraCelda(mVals(r, CLng(dColM("ultima_actualizacion"))))
                        ElseIf dColM.Exists("ultima actualizacion") Then
                            tsWebM = LeerFechaHoraCelda(mVals(r, CLng(dColM("ultima actualizacion"))))
                        End If
                        esNuevoM = Not dLocM.Exists(UCase$(idM))
                        actualizarM = esNuevoM
                        If Not esNuevoM Then
                            fM = CLng(dLocM(UCase$(idM)))
                            tsLocM = LeerFechaHoraCelda(wsLocM.Cells(fM, CM_ACTUALIZ).Value)
                            If VarType(tsWebM) = vbDate Then
                                If VarType(tsLocM) <> vbDate Then
                                    actualizarM = True
                                ElseIf CDbl(tsWebM) > CDbl(tsLocM) + (1# / 86400#) Then
                                    actualizarM = True
                                End If
                            End If
                        End If
                        hayDatosW = False
                        If dColM.Exists("proyecto") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("proyecto")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("tarea") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("tarea")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("servicio") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("servicio")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("cliente") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("cliente")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("tipo") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("tipo")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("region") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("region")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("asignado") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("asignado")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("proyecto asociado") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("proyecto asociado")))))) > 0 Then hayDatosW = True
                        If Not hayDatosW And dColM.Exists("comentarios") Then If Len(Trim$(Txt(mVals(r, CLng(dColM("comentarios")))))) > 0 Then hayDatosW = True
                        If actualizarM And hayDatosW Then
                            If esNuevoM Then
                                ultLM = UltimaFilaActManual(wsLocM) + 1
                                If ultLM < FILA_ACT_MAN Then ultLM = FILA_ACT_MAN
                                fM = ultLM
                                dLocM(UCase$(idM)) = fM
                            End If
                            wsLocM.Cells(fM, CM_ID).Value = idM
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_PROY, mVals, r, dColM, Array("proyecto", "referencia / codigo")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_TAREA, mVals, r, dColM, Array("tarea", "actividad / descripcion")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_SERVICIO, mVals, r, dColM, Array("servicio")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_CLIENTE, mVals, r, dColM, Array("cliente")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_TIPO, mVals, r, dColM, Array("tipo")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_REGION, mVals, r, dColM, Array("region")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_ASIG, mVals, r, dColM, Array("asignado", "asignando", "especialista", "encargado")
                            If dColM.Exists("fecha de registro") Then
                                AplicarCampoFechaWeb wsLocM, fM, CM_FECHA, mVals, r, dColM, "fecha de registro", True
                            Else
                                AplicarCampoFechaWeb wsLocM, fM, CM_FECHA, mVals, r, dColM, "fecha registro", True
                            End If
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_COBRO, mVals, r, dColM, Array("tipo de cobro", "cobro")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_ESTADO, mVals, r, dColM, Array("estado")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_FACTIB, mVals, r, dColM, Array("factibilidad")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_CARGA_PROY, mVals, r, dColM, Array("se carga proyecto")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_PROY_ASOC, mVals, r, dColM, Array("proyecto asociado", "justificacion / proyecto asociado")
                            AplicarCampoTextoWebMulti wsLocM, fM, CM_COMENT, mVals, r, dColM, Array("comentarios")
                            If VarType(tsWebM) = vbDate Then
                                wsLocM.Cells(fM, CM_ACTUALIZ).Value = tsWebM
                            Else
                                wsLocM.Cells(fM, CM_ACTUALIZ).Value = Now
                            End If
                            wsLocM.Cells(fM, CM_FECHA).NumberFormat = "dd/mm/yyyy"
                            wsLocM.Cells(fM, CM_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
                            nImport = nImport + 1
                        End If
                    End If
                Next
            End If
        End If
        RestaurarFiltros wsLocM, wsLocM.Range("A3:N3"), fltLocM
        End If
    End If

    ' Fusionar Historial_Mensual desde archivo puente (preserva snapshots históricos de meses pasados)
    Dim wsWebHM As Worksheet, wsLocHM As Worksheet, ultWHM As Long, ultLHM As Long
    Dim dLocHM As Object, hmVals As Variant, ymW As String, rHM As Long, fHM As Long
    On Error Resume Next
    Set wsWebHM = wbSync.Worksheets(HOJA_HIST_MES)
    On Error GoTo Fallo
    If Not wsWebHM Is Nothing And ExisteHoja(HOJA_HIST_MES) Then
        Set wsLocHM = Hoja(HOJA_HIST_MES)
        ultLHM = UltimaFila(wsLocHM, 1)
        Set dLocHM = NuevoDic()
        For rHM = 2 To ultLHM
            ymW = Trim$(Txt(wsLocHM.Cells(rHM, 1).Value))
            If Len(ymW) = 7 Then dLocHM(ymW) = rHM
        Next
        ultWHM = UltimaFila(wsWebHM, 1)
        If ultWHM >= 2 Then
            hmVals = wsWebHM.Range(wsWebHM.Cells(2, 1), wsWebHM.Cells(ultWHM, N_COLS_HM)).Value
            For rHM = 1 To UBound(hmVals, 1)
                ymW = Trim$(Txt(hmVals(rHM, 1)))
                If Len(ymW) = 7 And ymW < Format$(Date, "yyyy-mm") And Not dLocHM.Exists(ymW) Then
                    fHM = UltimaFila(wsLocHM, 1) + 1
                    wsLocHM.Cells(fHM, 1).NumberFormat = "@"
                    For c = 1 To N_COLS_HM
                        wsLocHM.Cells(fHM, c).Value = hmVals(rHM, c)
                    Next
                    dLocHM(ymW) = fHM
                End If
            Next
        End If
    End If

    ImportarCambiosDesdeWeb = True
Salir:
    On Error Resume Next
    If Not wbSync Is Nothing Then wbSync.Close SaveChanges:=False
    On Error GoTo 0
    Application.ScreenUpdating = su
    Application.EnableEvents = ev
    Exit Function
Fallo:
    errMsg = Err.Description
    Resume Salir
End Function

Private Sub AplicarCampoTextoWeb(ByVal wsBD As Worksheet, ByVal f As Long, ByVal colBD As Long, _
                                 ByRef webVals As Variant, ByVal r As Long, ByVal dColW As Object, ByVal claveHdr As String)
    If Not dColW.Exists(claveHdr) Then Exit Sub
    wsBD.Cells(f, colBD).Value = Trim$(Txt(webVals(r, CLng(dColW(claveHdr)))))
End Sub

Private Sub AplicarCampoFechaWeb(ByVal wsBD As Worksheet, ByVal f As Long, ByVal colBD As Long, _
                                 ByRef webVals As Variant, ByVal r As Long, ByVal dColW As Object, _
                                 ByVal claveHdr As String, ByVal soloFecha As Boolean)
    Dim v As Variant
    If Not dColW.Exists(claveHdr) Then Exit Sub
    v = LeerFechaHoraCelda(webVals(r, CLng(dColW(claveHdr))))
    If VarType(v) = vbDate Then
        If soloFecha Then
            wsBD.Cells(f, colBD).Value = Int(v)
        Else
            wsBD.Cells(f, colBD).Value = v
        End If
    Else
        wsBD.Cells(f, colBD).ClearContents
    End If
End Sub

' Convierte fechas/horas provenientes de Excel o ISO ("yyyy-mm-dd" / "yyyy-mm-dd hh:mm") en vbDate real.
Private Function LeerFechaHoraCelda(ByVal v As Variant) As Variant
    Dim s As String, p() As String, dPart As Variant, tPart() As String, hh As Long, mm As Long, ss As Long
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        LeerFechaHoraCelda = CDate(v)
        Exit Function
    End If
    If IsNumeric(v) Then
        If CDbl(v) > 20000# And CDbl(v) < 80000# Then
            LeerFechaHoraCelda = CDate(CDbl(v))
            Exit Function
        End If
    End If
    s = Trim$(CStr(v))
    If Len(s) < 8 Then Exit Function
    s = Replace(Replace(Replace(s, "T", " "), "t", " "), "Z", "")
    s = Trim$(s)
    If InStr(s, ".") > 0 And InStr(s, ":") > 0 Then s = Left$(s, InStr(s, ".") - 1)
    p = Split(s, " ")
    dPart = ConvertirFecha(p(0))
    If VarType(dPart) <> vbDate Then Exit Function
    If UBound(p) >= 1 Then
        If InStr(p(1), ":") > 0 Then
            tPart = Split(p(1), ":")
            hh = CLng(Val(tPart(0)))
            If UBound(tPart) >= 1 Then mm = CLng(Val(tPart(1)))
            If UBound(tPart) >= 2 Then ss = CLng(Val(tPart(2)))
            If hh >= 0 And hh <= 23 And mm >= 0 And mm <= 59 And ss >= 0 And ss <= 59 Then
                LeerFechaHoraCelda = CDate(Int(dPart) + TimeSerial(hh, mm, ss))
                Exit Function
            End If
        End If
    End If
    LeerFechaHoraCelda = Int(dPart)
End Function

' Resuelve la ruta local en disco de ThisWorkbook.Path incluso si Excel devolvió una URL HTTPS de OneDrive.
Private Function RutaCarpetaLocal() As String
    Dim p As String, cand As String, rel As String, idx As Long, roots As Variant, rt As Variant
    p = Trim$(ThisWorkbook.Path)
    If Len(p) > 0 And LCase$(Left$(p, 4)) <> "http" Then
        RutaCarpetaLocal = p
        Exit Function
    End If

    ' Si el libro está en OneDrive (URL https://d.docs.live.net/<cid>/...), convertir a ruta local sincronizada
    If LCase$(Left$(p, 4)) = "http" Then
        rel = Replace(p, "https://", "", 1, 1, vbTextCompare)
        rel = Replace(rel, "http://", "", 1, 1, vbTextCompare)
        idx = InStr(1, rel, "/")
        If idx > 0 Then rel = Mid$(rel, idx + 1)
        ' En d.docs.live.net el primer segmento es el ID de cuenta (<cid>), se omite para unir con OneDrive local
        If InStr(1, p, "d.docs.live.net", vbTextCompare) > 0 Then
            idx = InStr(1, rel, "/")
            If idx > 0 Then rel = Mid$(rel, idx + 1) Else rel = ""
        End If
        rel = Replace(DecodificarURLBasica(rel), "/", "\")
        roots = Array(Environ$("OneDriveConsumer"), Environ$("OneDrive"), Environ$("OneDriveCommercial"))
        For Each rt In roots
            If Len(Trim$(CStr(rt))) > 0 Then
                cand = CStr(rt)
                If Right$(cand, 1) = "\" Then cand = Left$(cand, Len(cand) - 1)
                If Len(rel) > 0 Then cand = cand & "\" & rel
                On Error Resume Next
                If Len(Dir$(cand, vbDirectory)) > 0 Then
                    RutaCarpetaLocal = cand
                    On Error GoTo 0
                    Exit Function
                End If
                On Error GoTo 0
            End If
        Next
    End If

    ' Respaldo: carpeta configurada manualmente en Config!J5
    If ExisteHoja(HOJA_CONFIG) Then
        cand = Trim$(Txt(Hoja(HOJA_CONFIG).Range("J5").Value))
        If Len(cand) > 0 Then
            On Error Resume Next
            If Len(Dir$(cand, vbDirectory)) > 0 Then RutaCarpetaLocal = cand
            On Error GoTo 0
        End If
    End If
End Function

' Devuelve la ruta completa a BD_Provision_Sync.xlsx (carpeta local o selector de carpeta si no se pudo inferir).
Private Function RutaArchivoSync(ByVal permitirElegir As Boolean) As String
    Dim carp As String, fd As Object, ev As Boolean
    carp = RutaCarpetaLocal()
    If Len(carp) = 0 And permitirElegir Then
        MsgBox "Seleccione su carpeta local de OneDrive donde se guardará el archivo puente '" & ARCHIVO_SYNC_WEB & "'.", _
               vbInformation, "Configurar carpeta de sincronización"
        Set fd = Application.FileDialog(4)   ' 4 = msoFileDialogFolderPicker
        fd.Title = "Seleccione la carpeta de OneDrive para " & ARCHIVO_SYNC_WEB
        If fd.Show = -1 Then
            carp = CStr(fd.SelectedItems(1))
            If ExisteHoja(HOJA_CONFIG) Then
                ev = EventosOff()
                Hoja(HOJA_CONFIG).Range("I5").Value = "Carpeta Sync Web (OneDrive)"
                Hoja(HOJA_CONFIG).Range("J5").Value = carp
                Application.EnableEvents = ev
            End If
        End If
    End If
    If Len(carp) = 0 Then Exit Function
    If Right$(carp, 1) <> "\" Then carp = carp & "\"
    RutaArchivoSync = carp & ARCHIVO_SYNC_WEB
End Function

Private Function DecodificarURLBasica(ByVal s As String) As String
    Dim res As String
    res = Replace(s, "%20", " ")
    res = Replace(res, "%C3%A1", "á", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%A9", "é", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%AD", "í", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%B3", "ó", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%BA", "ú", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%B1", "ñ", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%81", "Á", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%89", "É", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%8D", "Í", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%93", "Ó", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%9A", "Ú", 1, -1, vbTextCompare)
    res = Replace(res, "%C3%91", "Ñ", 1, -1, vbTextCompare)
    DecodificarURLBasica = res
End Function

Private Function ArchivoExiste(ByVal ruta As String) As Boolean
    Dim r As String
    r = Trim$(ruta)
    If Len(r) = 0 Or LCase$(Left$(r, 4)) = "http" Then Exit Function
    On Error Resume Next
    ArchivoExiste = (Len(Dir$(r)) > 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function EstaLibroAbierto(ByVal nombreArchivo As String) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, nombreArchivo, vbTextCompare) = 0 Then
            EstaLibroAbierto = True
            Exit Function
        End If
    Next
End Function

' ---- Exportación rápida: Copiar resumen ejecutivo orientado al cliente ----
Public Sub BotonCopiarResumen()
    Dim datos As Variant, n As Long, i As Long, b As String, v As Variant, esSeg As Boolean
    Dim enc As String, pKey As String, hoy As Date, iniMes As Date, diasHab As Long
    Dim aprovHoy As Long, segHoy As Long, mesTot As Long, segMes As Long, totProvHist As Long
    Dim kEnProc As Long, kEspCli As Long, kEspCpe As Long, kPend As Long
    Dim dRec As Object, dIniProv As Object, dMotEsp As Object, a As Variant, k As Variant
    Dim recs() As Variant, nRec As Long, p As Long, q As Long, tmp As Variant, txtEsp As String
    Dim cerrEnTgt As Long, cerrFuTgt As Long, abEnTgt As Long, abFuTgt As Long
    Dim dIniP As Variant, dFinP As Variant, pausaP As Long, dNetP As Long
    Dim provSuma As Long, provTot As Long, dIniFaseProv As Variant, dFinE As Variant, dAt As Long
    Dim modo As String, txtMot As String, cumNum As Long, cumDen As Long
    Dim concPts As Double, wAtp As Double, idxC As Long, dAtpWin As Object, prAtp As Long, dProyTipo As Object
    Dim manRows() As Variant, nManAll As Long, manRow As Variant
    Dim descRows() As Variant, nDescAll As Long, descRow As Variant
    Dim texto As String, copiado As Boolean, slaLim As Long, diasHabPer As Long
    Dim iniAnio As Date, fIniMesTTM As Date, promPer As Double, dIniF As Variant
    Dim abFuTtm15 As Long, ttm15En As Long, ttm15Fu As Long, dIniT15 As Variant, dNetT15 As Long
    Dim e2eSumCp As Long, e2eCntCp As Long, avgE2eCp As Double, avgProvCp As Double
    Dim fasesCp As Variant, dPlanHoyCp As Object, planItCp As Variant, pPlanKeyCp As Variant, motCp As String, hoyPlanCnt As Long, hoyAprovPlanCnt As Long

    IniciarEventos
    mTargetSlaLoaded = False
    Set mFeriados = Nothing
    Set mRecMapa = Nothing
    datos = LeerBD(n)
    hoy = Date
    iniMes = DateSerial(Year(hoy), Month(hoy), 1)
    diasHab = DiasHabilesMes(iniMes, hoy)
    If diasHab < 1 Then diasHab = 1
    modo = ModoPeriodoDashboard()

    Set dRec = NuevoDic()
    Set dIniProv = NuevoDic()
    Set dMotEsp = NuevoDic()
    Set dAtpWin = NuevoDic()
    Set dProyTipo = ConstruirMapaTipoProyecto(datos, n)
    fasesCp = LeerFases()

    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
        If Len(pKey) > 0 And EsFaseBandejaProvision(Txt(datos(i, C_TAREA))) Then
            dIniFaseProv = datos(i, C_INICIO)
            If VarType(dIniFaseProv) = vbDate Then
                If Not dIniProv.Exists(pKey) Then
                    dIniProv(pKey) = Int(dIniFaseProv)
                ElseIf Int(dIniFaseProv) < CDate(dIniProv(pKey)) Then
                    dIniProv(pKey) = Int(dIniFaseProv)
                End If
            End If
        End If
        idxC = IndiceCoreConciliacionProy(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)), dProyTipo, pKey)
        If EsCerradaConciliable(datos, i, dProyTipo, fasesCp) Then
            If FilaTieneATPEfectivo(datos, i) Then
                If Len(pKey) = 0 Then pKey = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                prAtp = PrioridadFilaATP(idxC, Len(Trim$(Txt(datos(i, C_ENCARGADO)))) > 0)
                If Not dAtpWin.Exists(pKey) Then
                    dAtpWin(pKey) = Array(i, prAtp)
                ElseIf prAtp > CLng(dAtpWin(pKey)(1)) Then
                    dAtpWin(pKey) = Array(i, prAtp)
                End If
            End If
        End If
    Next
    wAtp = ValorATPConciliacion()

    Set dPlanHoyCp = RecolectarAsignadasDelDia(datos, n, hoy, dProyTipo, fasesCp)
    For Each pPlanKeyCp In dPlanHoyCp.Keys
        planItCp = dPlanHoyCp(pPlanKeyCp)
        hoyPlanCnt = hoyPlanCnt + 1
        If CBool(planItCp(2)) Then hoyAprovPlanCnt = hoyAprovPlanCnt + 1
    Next

    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        enc = Trim$(Txt(datos(i, C_ENCARGADO)))
        pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))

      If EsRecursoProvisionOBlanco(enc) Then
        If EsCerradaDash(datos, i, dProyTipo, fasesCp) Then
            totProvHist = totProvHist + 1
            v = FechaCierreUnificada(datos, i)
            esSeg = EsSegCPE(datos, i)
            If EsHoy(v) Then
                aprovHoy = aprovHoy + 1
                If esSeg Then segHoy = segHoy + 1
            End If
            If CumplePeriodoDash(v, modo, hoy) Then
                mesTot = mesTot + 1
                If esSeg Then segMes = segMes + 1
                If Len(enc) > 0 Then
                    If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&)
                    Sumar dRec, enc, 0
                    If esSeg Then Sumar dRec, enc, 1
                End If
                dIniP = FechaInicioFaseTarget(datos, i)
                slaLim = TargetDiasFase(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)))
                If slaLim > 0 And VarType(dIniP) = vbDate And VarType(v) = vbDate And b <> B_AVANZAR Then
                    pausaP = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
                    dNetP = DiasHabilesEntre(Int(dIniP), Int(v)) - pausaP: If dNetP < 0 Then dNetP = 0
                    If dNetP < slaLim Then cerrEnTgt = cerrEnTgt + 1 Else cerrFuTgt = cerrFuTgt + 1
                End If
                dIniT15 = datos(i, C_INI_PROY)
                If VarType(dIniT15) = vbDate And VarType(v) = vbDate And b <> B_AVANZAR Then
                    pausaP = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
                    dNetT15 = DiasHabilesEntre(Int(dIniT15), Int(v)) - pausaP: If dNetT15 < 0 Then dNetT15 = 0
                    e2eSumCp = e2eSumCp + dNetT15
                    e2eCntCp = e2eCntCp + 1
                    If dNetT15 < TTM_DIAS_HABILES Then ttm15En = ttm15En + 1 Else ttm15Fu = ttm15Fu + 1
                End If
                dIniFaseProv = Empty
                If Len(pKey) > 0 And dIniProv.Exists(pKey) Then
                    dIniFaseProv = dIniProv(pKey)
                Else
                    dIniFaseProv = dIniP
                End If
                If VarType(dIniFaseProv) = vbDate And VarType(v) = vbDate Then
                    pausaP = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
                    dAt = DiasHabilesEntre(Int(dIniFaseProv), Int(v)) - pausaP: If dAt < 0 Then dAt = 0
                    provTot = provTot + 1
                    provSuma = provSuma + dAt
                End If
            End If
        ElseIf EsPendiente(b) Then
            Select Case b
                Case B_POR_ASIGNAR, B_EN_PROCESO
                    kEnProc = kEnProc + 1
                    If Len(enc) > 0 Then
                        If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&)
                        Sumar dRec, enc, 2
                    End If
                Case B_ESPERA
                    kEspCli = kEspCli + 1
                    motCp = NormalizarMotivoEspera(datos(i, C_MOTIVO_ESPERA))
                    If Len(motCp) = 0 Then motCp = "Cliente"
                    dMotEsp(motCp) = CLng(dMotEsp(motCp)) + 1
                Case B_ESPERA_CPE
                    kEspCpe = kEspCpe + 1
            End Select
            dIniF = FechaInicioFaseTarget(datos, i)
            slaLim = TargetDiasFase(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)))
            If b <> B_ESPERA And slaLim > 0 And VarType(dIniF) = vbDate Then
                pausaP = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
                dNetP = DiasHabilesEntre(Int(dIniF), hoy) - pausaP: If dNetP < 0 Then dNetP = 0
                If dNetP < slaLim Then abEnTgt = abEnTgt + 1 Else abFuTgt = abFuTgt + 1
            End If
            dIniT15 = datos(i, C_INI_PROY)
            If b <> B_ESPERA And VarType(dIniT15) = vbDate Then
                pausaP = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
                dNetT15 = DiasHabilesEntre(Int(dIniT15), hoy) - pausaP: If dNetT15 < 0 Then dNetT15 = 0
                If dNetT15 >= TTM_DIAS_HABILES Then abFuTtm15 = abFuTtm15 + 1
            End If
        End If

        idxC = IndiceCoreConciliacionProy(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)), dProyTipo, pKey)
        If EsCerradaConciliable(datos, i, dProyTipo, fasesCp) Then
            If CumplePeriodoDash(FechaCierreConciliacion(datos, i), modo, hoy) Then
                concPts = concPts + ValorActividadConciliacion(IIf(idxC = 4, TAREA_DESINC_OFICIAL, Txt(datos(i, C_TAREA))))
                If Len(pKey) = 0 Then pKey = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                If dAtpWin.Exists(pKey) Then
                    If CLng(dAtpWin(pKey)(0)) = i Then concPts = concPts + wAtp
                End If
            End If
        End If
      End If
    Next
    LeerManualesCobrables manRows, nManAll
    For i = 1 To nManAll
        manRow = manRows(i)
        If CumplePeriodoDash(manRow(3), modo, hoy) Then concPts = concPts + CDbl(manRow(8))
    Next
    EvaluarManualesDescuento datos, n, dProyTipo, fasesCp, descRows, nDescAll
    For i = 1 To nDescAll
        descRow = descRows(i)
        If CBool(descRow(10)) And CumplePeriodoDash(descRow(3), modo, hoy) Then
            concPts = concPts - CDbl(descRow(8))
        End If
    Next

    Select Case modo
        Case "DIA": diasHabPer = 1
        Case "ANIO"
            iniAnio = DateSerial(Year(hoy), 1, 1)
            fIniMesTTM = DateSerial(CLng(Left$(MES_INICIO_TTM, 4)), CLng(Right$(MES_INICIO_TTM, 2)), 1)
            If fIniMesTTM > iniAnio And fIniMesTTM <= hoy Then iniAnio = fIniMesTTM
            diasHabPer = DiasHabilesMes(iniAnio, hoy): If diasHabPer < 1 Then diasHabPer = 1
        Case "TODO"
            diasHabPer = diasHab
            If ExisteHoja(HOJA_HIST_MES) Then
                Dim wsHmC As Worksheet, rHmC As Long, sumDH As Long
                Set wsHmC = Hoja(HOJA_HIST_MES)
                For rHmC = 2 To UltimaFila(wsHmC, 1)
                    sumDH = sumDH + CLng(Val(Txt(wsHmC.Cells(rHmC, 5).Value)))
                Next
                If sumDH > 0 Then diasHabPer = sumDH
            End If
        Case Else: diasHabPer = diasHab
    End Select
    promPer = IIf(diasHabPer > 0, mesTot / diasHabPer, 0)

    nRec = dRec.Count
    If nRec > 0 Then
        ReDim recs(0 To nRec - 1)
        i = 0
        For Each k In dRec.Keys
            a = dRec(k)
            recs(i) = Array(CStr(k), CLng(a(0)), CLng(a(1)), CLng(a(2)))
            i = i + 1
        Next
        For p = 0 To nRec - 2
            For q = p + 1 To nRec - 1
                If recs(q)(1) > recs(p)(1) Then tmp = recs(p): recs(p) = recs(q): recs(q) = tmp
            Next
        Next
        For p = 0 To nRec - 1
            If CLng(recs(p)(1)) > 0 Or CLng(recs(p)(3)) > 0 Then
                If Len(txtEsp) > 0 Then txtEsp = txtEsp & " | "
                txtEsp = txtEsp & recs(p)(0) & ": " & recs(p)(1) & " cerr. (" & Format$(CLng(recs(p)(1)) / diasHabPer, "0.0") & "/d)"
            End If
        Next
    End If

    kPend = kEnProc + kEspCli + kEspCpe
    If modo = "DIA" Then
        cumNum = hoyAprovPlanCnt: cumDen = hoyPlanCnt
    Else
        cumNum = mesTot: cumDen = mesTot + kEnProc
    End If
    For Each k In dMotEsp.Keys
        If Len(txtMot) > 0 Then txtMot = txtMot & ", "
        txtMot = txtMot & CStr(k) & ": " & CLng(dMotEsp(k))
    Next

    texto = "Resumen Ejecutivo · Provisión (Corte " & Format$(Now, "dd/mm/yyyy hh:mm") & " · " & EtiquetaPeriodoDash(modo, hoy) & ")" & vbCrLf & vbCrLf & _
            "• Producción hoy: " & aprovHoy & " proyectos cerrados (" & (aprovHoy - segHoy) & " Aprov. · " & segHoy & " Seg. CPE)" & vbCrLf & _
            "• Proyectos Cerrados (" & EtiquetaPeriodoDash(modo, hoy) & "): " & mesTot & _
            " | Actividades: " & Format$(concPts, "0.##") & " | Prom. diario hábil: " & Format$(promPer, "0.0") & "/d. háb."

    If cumDen > 0 Then
        texto = texto & vbCrLf & "• " & IIf(modo = "DIA", "Cumplimiento Hoy", "Avance Cerrados vs Proceso") & ": " & Format$(Proporcion(cumNum, cumDen), "0.0%") & _
                " (" & cumNum & "/" & cumDen & ")"
    End If
    If (cerrEnTgt + cerrFuTgt) > 0 Then
        texto = texto & vbCrLf & "• Efectividad Target Cerrados (solo fases ejecución): " & Format$(Proporcion(cerrEnTgt, cerrEnTgt + cerrFuTgt), "0.0%") & _
                " (" & cerrEnTgt & " En Target | " & cerrFuTgt & " Fuera de Target)"
    End If
    If provTot > 0 Then
        avgProvCp = provSuma / provTot
        texto = texto & vbCrLf & "• Promedio días en Provisión (desde 1ra fase/pregunta -> cierre): " & Format$(avgProvCp, "0.0") & _
                " días hábiles (" & provTot & " proyectos)"
    End If
    If Len(txtEsp) > 0 Then texto = texto & vbCrLf & "• Especialistas: " & txtEsp
    texto = texto & vbCrLf & "• Proyectos Abiertos (" & kPend & "): En proceso: " & kEnProc & _
            " | Req. seg. CPE?: " & kEspCpe & " | En Target (ejec.): " & abEnTgt & " | Fuera Target (ejec.): " & abFuTgt & _
            vbCrLf & "• Proyectos en Espera (" & kEspCli & "): " & IIf(Len(txtMot) > 0, txtMot, "0")

    copiado = CopiarAlPortapapeles(texto)
    If copiado Then
        MsgBox "Resumen ejecutivo copiado al portapapeles (listo para pegar con Ctrl+V):" & vbCrLf & vbCrLf & texto, _
               vbInformation, "Copiar resumen del día"
    Else
        MsgBox "Resumen ejecutivo:" & vbCrLf & vbCrLf & texto, vbInformation, "Resumen ejecutivo"
    End If
End Sub

Private Function CopiarAlPortapapeles(ByVal texto As String) As Boolean
    ' Usa la API nativa de Windows (CF_UNICODETEXT) para evitar el bug de caracteres basura de MSForms.DataObject en Windows 10/11
    Const GHND As Long = &H42
    Const CF_UNICODETEXT As Long = 13
    #If VBA7 Then
        Dim hGlobal As LongPtr, lpGlobal As LongPtr
    #Else
        Dim hGlobal As Long, lpGlobal As Long
    #End If
    On Error GoTo Fallo
    hGlobal = GlobalAlloc(GHND, (Len(texto) + 1) * 2)
    If hGlobal = 0 Then GoTo Fallo
    lpGlobal = GlobalLock(hGlobal)
    If lpGlobal = 0 Then GoTo Fallo
    lstrcpyW lpGlobal, StrPtr(texto)
    GlobalUnlock hGlobal
    If OpenClipboard(0) <> 0 Then
        EmptyClipboard
        If SetClipboardData(CF_UNICODETEXT, hGlobal) <> 0 Then
            CopiarAlPortapapeles = True
        End If
        CloseClipboard
        If CopiarAlPortapapeles Then Exit Function
    End If
Fallo:
    On Error Resume Next
    CreateObject("htmlfile").ParentWindow.ClipboardData.SetData "text", texto
    CopiarAlPortapapeles = (Err.Number = 0)
End Function

' ---- Buscador global en TODAS las hojas (vinculado a Ctrl+B) ----
Public Sub BotonBuscarProyecto()
    BuscarEnLibro
End Sub

Public Sub BuscarEnLibro()
    Dim q As String, ordenHojas As Variant, hNombre As Variant, ws As Worksheet
    Dim rngBusq As Range, cel As Range, primeraDir As String, filaMin As Long, ultFila As Long, ultCol As Long
    Dim dClavesVistas As Object, dFilasHoja As Object, claveFila As String, ctx As String, valTxt As String
    Dim resHoja() As String, resFila() As Long, resCol() As Long, resDesc() As String, saltar As Boolean
    Dim m As Long, maxMostrar As Long, i As Long, lista As String, resp As String, sel As Long

    ' Si el usuario está en otro libro de Excel, restaurar Ctrl+B nativo y abrir Buscar estándar
    If Not ActiveWorkbook Is ThisWorkbook Then
        DesactivarAtajos
        On Error Resume Next
        Application.Dialogs(xlDialogFormulaFind).Show
        On Error GoTo 0
        Exit Sub
    End If

    IniciarEventos
    q = Trim$(InputBox("Buscar en TODAS las hojas del libro (código, número, cliente, servicio, encargado o comentario):", _
                       "Buscar en todo el libro (Ctrl+B)", mUltimaBusqueda))
    If Len(q) = 0 Then Exit Sub
    mUltimaBusqueda = q

    ordenHojas = Array(HOJA_ABIERTOS, HOJA_APROV, HOJA_AVANZAR, HOJA_CONCILIACION, HOJA_ACT_MAN, _
                       HOJA_CONFIG, HOJA_BD)
    Set dClavesVistas = NuevoDic()
    ReDim resHoja(1 To 200)
    ReDim resFila(1 To 200)
    ReDim resCol(1 To 200)
    ReDim resDesc(1 To 200)

    For Each hNombre In ordenHojas
        If ExisteHoja(CStr(hNombre)) Then
            Set ws = Hoja(CStr(hNombre))
            Dim colMin As Long
            If ws.Name = HOJA_BD Then
                filaMin = 2: colMin = 2: ultCol = N_COLS_BD
                ultFila = UltimaFila(ws, C_CLAVE)
            ElseIf ws.Name = HOJA_ACT_MAN Then
                filaMin = FILA_ACT_MAN: colMin = 1: ultCol = CM_COMENT
                ultFila = UltimaFilaActManual(ws)
            ElseIf ws.Name = HOJA_CONFIG Then
                filaMin = 2: colMin = 1: ultCol = 22
                ultFila = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
            Else
                filaMin = FILA_DATOS_VISTA: colMin = 2: ultCol = 20
                ultFila = UltimaFila(ws, 1)
            End If

            If ultFila >= filaMin Then
                Set dFilasHoja = NuevoDic()
                Set rngBusq = ws.Range(ws.Cells(filaMin, colMin), ws.Cells(ultFila, ultCol))
                Set cel = rngBusq.Find(What:=q, LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, _
                                       SearchDirection:=xlNext, MatchCase:=False)
                If Not cel Is Nothing Then
                    primeraDir = cel.Address
                    Do
                        If Not ws.Columns(cel.Column).Hidden Then
                            claveFila = ""
                            If ws.Name = HOJA_BD Or IndiceVista(ws.Name) >= 0 Then
                                claveFila = Txt(ws.Cells(cel.Row, 1).Value)
                            End If

                            ' Evitar duplicar el mismo registro dentro de la hoja o repetir en BD lo ya visible en su hoja
                            saltar = dFilasHoja.Exists(CStr(cel.Row))
                            If Not saltar And ws.Name = HOJA_BD And Len(claveFila) > 0 Then
                                If dClavesVistas.Exists(claveFila) Then saltar = True
                            End If

                            If Not saltar Then
                                dFilasHoja(CStr(cel.Row)) = True
                                If Len(claveFila) > 0 And ws.Name <> HOJA_BD Then dClavesVistas(claveFila) = True
                                m = m + 1
                                If m > UBound(resHoja) Then
                                    ReDim Preserve resHoja(1 To m + 100)
                                    ReDim Preserve resFila(1 To m + 100)
                                    ReDim Preserve resCol(1 To m + 100)
                                    ReDim Preserve resDesc(1 To m + 100)
                                End If
                                resHoja(m) = ws.Name
                                resFila(m) = cel.Row
                                resCol(m) = cel.Column

                                valTxt = Left$(Trim$(Txt(cel.Value)), 42)
                                If ws.Name = HOJA_BD Then
                                    ctx = EtiquetaProyecto(ws.Cells(cel.Row, C_ID_SIP).Value, ws.Cells(cel.Row, C_PROYECTO).Value) & _
                                          " | " & Txt(ws.Cells(cel.Row, C_TAREA).Value) & _
                                          " [" & Txt(ws.Cells(cel.Row, C_BANDEJA).Value) & "]"
                                ElseIf IndiceVista(ws.Name) >= 0 Then
                                    ctx = EtiquetaProyecto(ws.Cells(cel.Row, 2).Value, ws.Cells(cel.Row, 3).Value) & " | " & Txt(ws.Cells(cel.Row, 4).Value)
                                ElseIf ws.Name = HOJA_ACT_MAN Then
                                    ctx = Txt(ws.Cells(cel.Row, CM_PROY).Value) & " | " & Txt(ws.Cells(cel.Row, CM_CLIENTE).Value) & _
                                          " [" & Txt(ws.Cells(cel.Row, CM_COBRO).Value) & "]"
                                Else
                                    ctx = valTxt
                                End If
                                If InStr(1, ctx, valTxt, vbTextCompare) = 0 And Len(valTxt) > 0 Then
                                    ctx = ctx & " -> """ & valTxt & """"
                                End If
                                resDesc(m) = "[" & ws.Name & " · F" & cel.Row & "]  " & ctx
                            End If
                        End If
                        Set cel = rngBusq.FindNext(cel)
                        If cel Is Nothing Then Exit Do
                    Loop While cel.Address <> primeraDir
                End If
            End If
        End If
    Next

    If m = 0 Then
        MsgBox "No se encontraron coincidencias para """ & q & """ en ninguna hoja del libro.", _
               vbInformation, "Buscar en todo el libro"
        Exit Sub
    End If

    ' Si hay una sola coincidencia, salta directo sin pedir confirmación
    If m = 1 Then
        IrAResultadoBusqueda resHoja(1), resFila(1), resCol(1)
        Exit Sub
    End If

    maxMostrar = Application.Min(m, 18)
    For i = 1 To maxMostrar
        lista = lista & i & ") " & resDesc(i) & vbCrLf
    Next
    If m > maxMostrar Then lista = lista & vbCrLf & "… y " & (m - maxMostrar) & " coincidencia(s) más (refine la búsqueda)." & vbCrLf

    resp = InputBox(m & " coincidencias encontradas en el libro para """ & q & """:" & vbCrLf & vbCrLf & _
                    lista & vbCrLf & "Escriba el número (1 a " & maxMostrar & ") para ir directamente a esa celda:", _
                    "Buscar en todo el libro (Ctrl+B)", "1")
    If Len(Trim$(resp)) = 0 Or Not IsNumeric(resp) Then Exit Sub
    sel = CLng(resp)
    If sel < 1 Or sel > maxMostrar Then Exit Sub
    IrAResultadoBusqueda resHoja(sel), resFila(sel), resCol(sel)
End Sub

Private Sub IrAResultadoBusqueda(ByVal nombreHoja As String, ByVal fila As Long, ByVal col As Long)
    Dim ws As Worksheet
    If Not ExisteHoja(nombreHoja) Then Exit Sub
    Set ws = Hoja(nombreHoja)
    ws.Activate
    On Error Resume Next
    If ws.Rows(fila).Hidden And ws.FilterMode Then ws.ShowAllData
    ws.Cells(fila, col).Select
    On Error GoTo 0
End Sub

Public Sub BotonSeguimiento()
    Dim claves As Collection, c As Variant, cOk As Long
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation
        Exit Sub
    End If
    ' Seguimiento en lote con 1 clic (sin pedir nota obligatoria por cada fila)
    For Each c In claves
        If SeguimientoClave(CStr(c), "", False) Then cOk = cOk + 1
    Next
    RefrescarTodo
    If cOk > 0 Then
        MsgBox "Seguimiento registrado en " & cOk & " caso(s)." & vbCrLf & _
               "Próximo seguimiento: " & Format$(ProximoSeguimiento(Date), "dd/mm/yyyy"), _
               vbInformation, "Seguimiento realizado"
    Else
        MsgBox "Los casos seleccionados no están en 'En espera'.", vbExclamation, "Seguimiento"
    End If
End Sub


'==============================================================================
'  CARGA DE PROYECTOS
'==============================================================================

' Procesa el texto copiado de la página. Devuelve el resumen de la carga.
Public Function ProcesarTexto(ByVal texto As String) As String
    Dim registros() As String, nReg As Long, cIgnDepto As Long
    nReg = ArmarRegistros(texto, registros, cIgnDepto)
    If nReg = 0 Then
        If cIgnDepto > 0 Then
            ProcesarTexto = "Se ignoraron " & cIgnDepto & " fila(s) porque pertenecen a un departamento distinto a Provisión (DEPARTAMENTO_ID <> 1140)."
            Exit Function
        End If
        ProcesarTexto = "No se encontró ningún proyecto en la información pegada." & vbCrLf & _
            "Formatos aceptados:" & vbCrLf & _
            "1) Copia de la tabla web SIP+ (ej. PEPSI_CCS_792768 ...)" & vbCrLf & _
            "2) Tabla BANDEJA / PROVISION (27-28 cols · DEPARTAMENTO_ID = 1140)" & vbCrLf & _
            "3) Tabla BDD SIP+ fases_sip (id | PROYECTO_ID | TAREA_ID | DEPARTAMENTO_ID = 1140 | ...)" & vbCrLf & _
            "4) Lista rápida de ID SIP+ y Tarea (ej. 781625 [Tab] Analisis Provision Acceso)"
        Exit Function
    End If
    ProcesarTexto = ProcesarRegistros(registros, nReg, cIgnDepto)
End Function

' Carga una lista de registros (campos separados por tabulación, en el orden E_...).
' La usan la ventana de carga y la tabla de carga manual. Devuelve el resumen.
Private Function ProcesarRegistros(ByRef registros() As String, ByVal nReg As Long, _
                                   Optional ByVal cIgnDepto As Long = 0) As String
    Dim fases As Variant
    Dim ws As Worksheet, wsH As Worksheet, dClaves As Object, dProyectos As Object, dIniProy As Object
    Dim datos As Variant, ultima As Long, i As Long, r As Long, k As Long, fila As Long, fh As Long
    Dim campos() As String, proyecto As String, tareaRaw As String, tarea As String, clave As String
    Dim idx As Long, codigo As String, categoria As String, bandeja As String
    Dim encargado As String
    Dim nuevos() As Variant, hist() As Variant
    Dim cRep As Long, cNRP As Long, cRev As Long, cNuevaFase As Long, cEsperaCli As Long
    Dim cIgnEst As Long, cDelEst As Long, cIgnFecha As Long, cCerrC As Long, cNuevosC As Long
    Dim cAct As Long, cSinCambios As Long, cReabiertos As Long, cRepBatch As Long
    Dim ev As Boolean, su As Boolean, tipo As String, idxTipo As Long, obsTxt As String, motivoObs As String, dDesc As Object
    Dim tareaNorm As String, claveU As String, repLista As String, cRepLista As Long, bandRep As String
    Dim idSip As String, claveIdU As String, pKeyU As String, iniProyRaw As String, vIniProy As Variant
    Dim srvIn As String, cliIn As String, regIn As String, tipoIn As String, encIn As String, actualizoAlgo As Boolean
    Dim estTarea As String, dBatchA As Object, dBatchC As Object, dBatchInact As Object
    Dim dBatchBestRow As Object, dBatchBestDate As Object, dBatchBestEst As Object, dCoreExist As Object
    Dim aDelRows() As Long, nDelRows As Long
    Dim clvExistU As String, bExist As String
    Dim vIniFaseIn As Variant, vFinFaseIn As Variant, vFinProyIn As Variant, fueraCorte As Boolean, fCierreC As Date
    Dim origenModo As String, esModo2 As Boolean, esBandeja As Boolean, esManual As Boolean, esRowManual As Boolean, dRecNorm As Object, curTxtTmp As String
    Dim vDiasEsp As Variant, tieneDiasEsp As Boolean, valDiasEsp As Long
    Dim vIniCorte As Variant, vFinCorte As Variant, vCurDt As Variant, cambiarDt As Boolean
    Dim dProyMeta As Object, dOpenPreg As Object, dOpenCore As Object
    Dim bRow As String, tRowNorm As String, tPair As String, encTmp As String
    Dim kPair As String, fPair As Long, tOldPair As String, prefPair As String, oldClvPair As String, newClvPair As String
    Dim esPreguntaSobreCore As Boolean, esPregConCore As Boolean, iMeta As Long, iMetaPrev As Long, scoreCur As Long, scorePrev As Long
    Dim estEffPre As String, dtRefPre As Double, esMejorBatch As Boolean, curDtPre As Double, curEstPre As String, curRowPre As Long
    Dim estNuevo As String, estActual As String, tExist As String, pExist As String, bOpenDest As String, kQCore As String, skipDupBatch As Boolean
    Dim nEnrRc As Long
    Dim stProyIn As String, vFciIn As Variant, mciIn As String, esEsperaSipE As Boolean, esCierreComCPE As Boolean
    Dim stProyExist As String, vFciExist As Variant, mciExist As String, dEspInit As Long

    If Not ExisteHoja(HOJA_BD) Then
        ProcesarRegistros = "Falta la hoja " & HOJA_BD & ". Ejecute primero la macro InstalarLibro."
        Exit Function
    End If
    If nReg <= 0 Then Exit Function
    VerificarEstructuraBD

    Dim calcPrev As XlCalculation
    ev = EventosOff()
    su = Application.ScreenUpdating
    calcPrev = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Fallo

    Set mRecMapa = Nothing
    fases = LeerFases()
    Set ws = HojaBD
    Set dClaves = NuevoDic()
    Set dProyectos = NuevoDic()
    Set dIniProy = NuevoDic()
    Set dDesc = NuevoDic()
    Set dBatchA = NuevoDic()
    Set dBatchC = NuevoDic()
    Set dBatchInact = NuevoDic()
    Set dBatchBestRow = NuevoDic()
    Set dBatchBestDate = NuevoDic()
    Set dBatchBestEst = NuevoDic()
    Set dCoreExist = NuevoDic()
    Set dProyMeta = NuevoDic()
    Set dOpenPreg = NuevoDic()
    Set dOpenCore = NuevoDic()
    Set dRecNorm = ConstruirMapaRecursos()

    AsegurarDicEliminadosBD

    ' 1) Pre-escaneo del lote entrante (V53):
    '    - Acepta estatus A (abiertas) y C (cerradas) dentro de la fecha de corte (>= FechaCorteFases).
    '    - Si en el mismo pegado viene duplicada una fase, selecciona la fila más reciente (mayor fecha o último estatus C/fila inferior).
    '    - Modo 2 (fases_sip): FECHA_INICIO -> Inicio proyecto (A y C); FECHA_FIN -> Fin proyecto (solo C); DIAS_EN_ESPERA -> En espera Cliente.
    '    - Descarta/borra únicamente X, N, otros estatus o fases fuera de corte (< FechaCorteFases).
    For r = 0 To nReg - 1
        campos = Split(registros(r), vbTab)
        AlinearCampos campos
        proyecto = Limpiar(Campo(campos, E_PROYECTO))
        tareaRaw = Limpiar(Campo(campos, E_TAREA))
        idSip = ExtraerIdSip(Limpiar(Campo(campos, E_ID_SIP)))
        If Len(idSip) = 0 And EsSoloDigitos(proyecto) Then
            idSip = proyecto
            proyecto = ""
        ElseIf Len(idSip) = 0 And Len(proyecto) > 0 Then
            idSip = ExtraerIdSip(proyecto)
        End If
        estTarea = UCase$(Trim$(Limpiar(Campo(campos, E_ESTATUS_TAREA))))
        stProyIn = UCase$(Trim$(Limpiar(Campo(campos, E_STATUS_PROY))))
        vFciIn = ConvertirFecha(Limpiar(Campo(campos, E_FECHA_CIERRE_ING)))
        If VarType(vFciIn) = vbDate Then vFciIn = Int(vFciIn) Else vFciIn = Empty
        mciIn = Trim$(Limpiar(Campo(campos, E_MES_CIERRE_ING)))
        esEsperaSipE = EsEstatusEsperaSIP(estTarea, stProyIn)
        origenModo = UCase$(Trim$(Limpiar(Campo(campos, E_ORIGEN_MODO))))
        esBandeja = (origenModo = "BANDEJA")
        esManual = (origenModo = "MANUAL")
        esModo2 = (origenModo = "BDD" Or esBandeja)
        iniProyRaw = Limpiar(Campo(campos, E_INI_PROY))
        vIniProy = Empty
        If Len(iniProyRaw) > 0 Then
            vIniProy = ConvertirFecha(iniProyRaw)
            If VarType(vIniProy) = vbDate Then vIniProy = Int(vIniProy) Else vIniProy = Empty
        End If
        vFinProyIn = ConvertirFecha(Limpiar(Campo(campos, E_FIN_PROY)))
        If VarType(vFinProyIn) = vbDate Then vFinProyIn = Int(vFinProyIn) Else vFinProyIn = Empty
        vIniFaseIn = ConvertirFecha(Limpiar(Campo(campos, E_INICIO)))
        If VarType(vIniFaseIn) = vbDate Then vIniFaseIn = Int(vIniFaseIn) Else vIniFaseIn = Empty
        vFinFaseIn = ConvertirFecha(Limpiar(Campo(campos, E_FIN_FASE)))
        If VarType(vFinFaseIn) = vbDate Then vFinFaseIn = Int(vFinFaseIn) Else vFinFaseIn = Empty

        If esModo2 Then
            vIniCorte = IIf(VarType(vIniFaseIn) = vbDate, vIniFaseIn, vIniProy)
            vFinCorte = vFinProyIn
        Else
            vIniCorte = vIniFaseIn
            vFinCorte = vFinFaseIn
        End If
        fueraCorte = Not CumpleCorteNoviembre(vIniCorte, vFinCorte, esModo2)
        pKeyU = ClaveProyecto(idSip, proyecto)
        If VarType(vIniProy) = vbDate And Len(pKeyU) > 0 Then
            If Not dIniProy.Exists(pKeyU) Then
                dIniProy(pKeyU) = Int(vIniProy)
            ElseIf Int(vIniProy) < CDate(dIniProy(pKeyU)) Then
                dIniProy(pKeyU) = Int(vIniProy)
            End If
        End If

        If (Len(proyecto) > 0 Or Len(idSip) > 0) And Len(tareaRaw) > 0 Then
            tareaNorm = NormalizarTareaOficial(tareaRaw)
            claveIdU = IIf(Len(idSip) > 0, UCase$(idSip & "|" & Esqueleto(tareaNorm)), UCase$(pKeyU & "|" & Esqueleto(tareaNorm)))
            If esEsperaSipE Then
                If VarType(vIniCorte) <> vbDate Or Int(vIniCorte) < FechaCorteEsperaE() Or Not EsFaseProvisionEspera(tareaNorm) Then
                    fueraCorte = True
                End If
            End If
            If fueraCorte Then
                dBatchInact(claveIdU) = "PRE_CORTE"
            ElseIf Len(estTarea) = 0 Or estTarea = "A" Or estTarea = "C" Or esEsperaSipE Then
                If esEsperaSipE Then
                    estEffPre = IIf(Len(estTarea) > 0, estTarea, "D")
                ElseIf Len(estTarea) > 0 Then
                    estEffPre = estTarea
                ElseIf VarType(vFinFaseIn) = vbDate Then
                    estEffPre = "C"
                Else
                    estEffPre = "A"
                End If
                dtRefPre = 0#
                If VarType(vFinProyIn) = vbDate Then If CDbl(Int(vFinProyIn)) > dtRefPre Then dtRefPre = CDbl(Int(vFinProyIn))
                If VarType(vFinFaseIn) = vbDate Then If CDbl(Int(vFinFaseIn)) > dtRefPre Then dtRefPre = CDbl(Int(vFinFaseIn))
                If VarType(vIniProy) = vbDate Then If CDbl(Int(vIniProy)) > dtRefPre Then dtRefPre = CDbl(Int(vIniProy))
                If VarType(vIniFaseIn) = vbDate Then If CDbl(Int(vIniFaseIn)) > dtRefPre Then dtRefPre = CDbl(Int(vIniFaseIn))

                If Not dBatchBestRow.Exists(claveIdU) Then
                    dBatchBestRow(claveIdU) = r
                    dBatchBestDate(claveIdU) = dtRefPre
                    dBatchBestEst(claveIdU) = estEffPre
                    esMejorBatch = True
                Else
                    curDtPre = CDbl(dBatchBestDate(claveIdU))
                    curEstPre = CStr(dBatchBestEst(claveIdU))
                    curRowPre = CLng(dBatchBestRow(claveIdU))
                    esMejorBatch = False
                    If dtRefPre > curDtPre Then
                        esMejorBatch = True
                    ElseIf dtRefPre = curDtPre Then
                        If estEffPre = "C" And curEstPre <> "C" Then
                            esMejorBatch = True
                        ElseIf estEffPre = curEstPre And r > curRowPre Then
                            esMejorBatch = True
                        End If
                    End If
                    If esMejorBatch Then
                        dBatchBestRow(claveIdU) = r
                        dBatchBestDate(claveIdU) = dtRefPre
                        dBatchBestEst(claveIdU) = estEffPre
                    End If
                End If

                If CStr(dBatchBestEst(claveIdU)) = "C" Then
                    If dBatchA.Exists(claveIdU) Then dBatchA.Remove claveIdU
                    If VarType(vFinProyIn) = vbDate Then
                        If Not dBatchC.Exists(claveIdU) Then
                            dBatchC(claveIdU) = Int(vFinProyIn)
                        Else
                            vCurDt = dBatchC(claveIdU)
                            If VarType(vCurDt) <> vbDate Then
                                dBatchC(claveIdU) = Int(vFinProyIn)
                            ElseIf Int(vFinProyIn) > Int(vCurDt) Then
                                dBatchC(claveIdU) = Int(vFinProyIn)
                            End If
                        End If
                    ElseIf VarType(vFinFaseIn) = vbDate Then
                        If Not dBatchC.Exists(claveIdU) Then
                            dBatchC(claveIdU) = Int(vFinFaseIn)
                        Else
                            vCurDt = dBatchC(claveIdU)
                            If VarType(vCurDt) <> vbDate Then dBatchC(claveIdU) = Int(vFinFaseIn)
                        End If
                    ElseIf Not dBatchC.Exists(claveIdU) Then
                        dBatchC(claveIdU) = Empty
                    End If
                Else
                    If dBatchC.Exists(claveIdU) Then dBatchC.Remove claveIdU
                    dBatchA(claveIdU) = True
                End If
            Else
                dBatchInact(claveIdU) = estTarea
            End If
        End If
    Next

    ' 2) Borrar automáticamente de BD_Proyectos SOLO actividades YA cargadas que vienen con estatus X/N (o fuera de corte)
    '    cuando NO tienen una fila hermana válida (A o C) en el mismo lote. Las actividades con estatus C NUNCA se borran.
    ultima = UltimaFila(ws, C_CLAVE)
    If ultima >= 2 And dBatchInact.Count > 0 Then
        datos = ws.Range(ws.Cells(2, 1), ws.Cells(ultima, N_COLS_BD)).Value
        ReDim aDelRows(1 To UBound(datos, 1))
        For i = 1 To UBound(datos, 1)
            If Len(Trim$(Txt(datos(i, C_CLAVE)))) > 0 Then
                bExist = Txt(datos(i, C_BANDEJA))
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                pKeyU = ClaveProyecto(idSip, datos(i, C_PROYECTO))
                ' Ya no propagamos Inicio proyecto entre fases distintas del mismo proyecto (cada fase tiene su propio Target).
                claveIdU = IIf(Len(idSip) > 0, UCase$(idSip & "|" & Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA))))), _
                               UCase$(pKeyU & "|" & Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA))))))
                If dBatchInact.Exists(claveIdU) And Not dBatchA.Exists(claveIdU) And Not dBatchC.Exists(claveIdU) Then
                    If Not EsCargaManual(Txt(datos(i, C_TIPO_CIERRE))) Then
                        clvExistU = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                        mDeletedRecordKeys(clvExistU) = True
                        mDeletedRecordKeys(claveIdU) = True
                        nDelRows = nDelRows + 1
                        aDelRows(nDelRows) = i + 1
                    End If
                End If
            End If
        Next
        If nDelRows > 0 Then
            EliminarFilasEnLote ws, aDelRows, nDelRows
            cDelEst = nDelRows
            mCambiosNube = True
        End If
    End If

    ' 3) Indexar proyectos existentes en BD_Proyectos tras la depuración por estatus
    ultima = UltimaFila(ws, C_CLAVE)
    If ultima >= 2 Then
        datos = ws.Range(ws.Cells(2, 1), ws.Cells(ultima, N_COLS_BD)).Value
        For i = 1 To UBound(datos, 1)
            If Len(Trim$(Txt(datos(i, C_CLAVE)))) > 0 Then
                claveU = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                dClaves(claveU) = i + 1
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                pKeyU = ClaveProyecto(idSip, datos(i, C_PROYECTO))
                If Len(idSip) > 0 Then
                    dClaves(UCase$(idSip & "|" & Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA)))))) = i + 1
                End If
                If Len(Trim$(Txt(datos(i, C_PROYECTO)))) > 0 Then
                    dClaves(UCase$(Trim$(Txt(datos(i, C_PROYECTO)))) & "|" & UCase$(Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA)))))) = i + 1
                End If
                If Len(pKeyU) > 0 Then
                    dProyectos(pKeyU) = True
                    If VarType(datos(i, C_INI_PROY)) = vbDate Then dIniProy(pKeyU) = Int(datos(i, C_INI_PROY))
                    scoreCur = ContarColumnasLlenasBD(datos, i)
                    If Len(Trim$(Txt(datos(i, C_PROYECTO)))) > 0 Then scoreCur = scoreCur + 100
                    If Not dProyMeta.Exists(pKeyU) Then
                        dProyMeta(pKeyU) = i
                    Else
                        iMetaPrev = CLng(dProyMeta(pKeyU))
                        scorePrev = ContarColumnasLlenasBD(datos, iMetaPrev)
                        If Len(Trim$(Txt(datos(iMetaPrev, C_PROYECTO)))) > 0 Then scorePrev = scorePrev + 100
                        If scoreCur > scorePrev Then dProyMeta(pKeyU) = i
                    End If
                    bRow = Txt(datos(i, C_BANDEJA))
                    tRowNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
                    If EsFaseCoreProvision(tRowNorm) Then
                        tPair = FasePreguntaDeCore(tRowNorm)
                        If Len(tPair) > 0 Then
                            dCoreExist(UCase$(pKeyU & "|" & Esqueleto(tPair))) = True
                        End If
                    End If
                    If EsBandejaAbierta(bRow) Then
                        If EsFasePreguntaCore(tRowNorm) Then
                            tPair = FaseCoreDePregunta(tRowNorm)
                            If Len(tPair) > 0 Then
                                kPair = UCase$(pKeyU & "|" & Esqueleto(tPair))
                                If Not dOpenPreg.Exists(kPair) Then dOpenPreg(kPair) = i + 1
                            End If
                        ElseIf EsFaseCoreProvision(tRowNorm) Then
                            tPair = FasePreguntaDeCore(tRowNorm)
                            If Len(tPair) > 0 Then
                                kPair = UCase$(pKeyU & "|" & Esqueleto(tPair))
                                If Not dOpenCore.Exists(kPair) Then dOpenCore(kPair) = i + 1
                            End If
                        End If
                    End If
                End If
            End If
        Next
    Else
        ultima = 1
    End If

    ReDim nuevos(1 To nReg, 1 To N_COLS_BD)
    ReDim hist(1 To nReg, 1 To 8)

    For r = 0 To nReg - 1
        campos = Split(registros(r), vbTab)
        AlinearCampos campos
        proyecto = Limpiar(Campo(campos, E_PROYECTO))
        tareaRaw = Limpiar(Campo(campos, E_TAREA))
        estTarea = UCase$(Trim$(Limpiar(Campo(campos, E_ESTATUS_TAREA))))
        stProyIn = UCase$(Trim$(Limpiar(Campo(campos, E_STATUS_PROY))))
        vFciIn = ConvertirFecha(Limpiar(Campo(campos, E_FECHA_CIERRE_ING)))
        If VarType(vFciIn) = vbDate Then vFciIn = Int(vFciIn) Else vFciIn = Empty
        mciIn = Trim$(Limpiar(Campo(campos, E_MES_CIERRE_ING)))
        esEsperaSipE = EsEstatusEsperaSIP(estTarea, stProyIn)
        origenModo = UCase$(Trim$(Limpiar(Campo(campos, E_ORIGEN_MODO))))
        esBandeja = (origenModo = "BANDEJA")
        esManual = (origenModo = "MANUAL")
        esModo2 = (origenModo = "BDD" Or esBandeja)
        idSip = ExtraerIdSip(Limpiar(Campo(campos, E_ID_SIP)))
        If Len(idSip) = 0 And EsSoloDigitos(proyecto) Then
            idSip = proyecto
            proyecto = ""
        ElseIf Len(idSip) = 0 And Len(proyecto) > 0 Then
            idSip = ExtraerIdSip(proyecto)
        End If
        iniProyRaw = Limpiar(Campo(campos, E_INI_PROY))
        vIniProy = Empty
        If Len(iniProyRaw) > 0 Then
            vIniProy = ConvertirFecha(iniProyRaw)
            If VarType(vIniProy) = vbDate Then vIniProy = Int(vIniProy) Else vIniProy = Empty
        End If
        vFinProyIn = ConvertirFecha(Limpiar(Campo(campos, E_FIN_PROY)))
        If VarType(vFinProyIn) = vbDate Then vFinProyIn = Int(vFinProyIn) Else vFinProyIn = Empty
        vIniFaseIn = ConvertirFecha(Limpiar(Campo(campos, E_INICIO)))
        If VarType(vIniFaseIn) = vbDate Then vIniFaseIn = Int(vIniFaseIn) Else vIniFaseIn = Empty
        vFinFaseIn = ConvertirFecha(Limpiar(Campo(campos, E_FIN_FASE)))
        If VarType(vFinFaseIn) = vbDate Then vFinFaseIn = Int(vFinFaseIn) Else vFinFaseIn = Empty
        vDiasEsp = ParseDiasEspera(Campo(campos, E_DIAS_ESPERA))
        tieneDiasEsp = Not IsEmpty(vDiasEsp)
        If tieneDiasEsp Then valDiasEsp = CLng(vDiasEsp) Else valDiasEsp = 0

        If esModo2 Then
            vIniCorte = IIf(VarType(vIniFaseIn) = vbDate, vIniFaseIn, vIniProy)
            vFinCorte = vFinProyIn
        Else
            vIniCorte = vIniFaseIn
            vFinCorte = vFinFaseIn
        End If
        fueraCorte = Not CumpleCorteNoviembre(vIniCorte, vFinCorte, esModo2)
        If esEsperaSipE Then
            If VarType(vIniCorte) <> vbDate Or Int(vIniCorte) < FechaCorteEsperaE() Or Not EsFaseProvisionEspera(NormalizarTareaOficial(tareaRaw)) Then
                fueraCorte = True
            End If
        End If

        ' Ignorar fases anteriores a la fecha de corte e ignorar filas BDD con estatus distinto de A, C o E|D válida
        If fueraCorte Then
            cIgnFecha = cIgnFecha + 1
        ElseIf Len(estTarea) > 0 And estTarea <> "A" And estTarea <> "C" And Not esEsperaSipE Then
            cIgnEst = cIgnEst + 1
        ElseIf (Len(proyecto) > 0 Or Len(idSip) > 0) And Len(tareaRaw) > 0 Then
            tareaNorm = NormalizarTareaOficial(tareaRaw)
            pKeyU = ClaveProyecto(idSip, proyecto)
            claveIdU = IIf(Len(idSip) > 0, UCase$(idSip & "|" & Esqueleto(tareaNorm)), UCase$(pKeyU & "|" & Esqueleto(tareaNorm)))
            skipDupBatch = False
            If dBatchBestRow.Exists(claveIdU) Then
                If CLng(dBatchBestRow(claveIdU)) <> r Then skipDupBatch = True
            End If
            If skipDupBatch Then
                cRepBatch = cRepBatch + 1
            Else
            If Len(proyecto) > 0 Then
                clave = UCase$(proyecto) & "|" & Esqueleto(tareaNorm)
            Else
                clave = idSip & "|" & Esqueleto(tareaNorm)
            End If
            claveU = UCase$(clave)
            claveIdU = IIf(Len(idSip) > 0, UCase$(idSip & "|" & Esqueleto(tareaNorm)), "")

            fila = -1
            If dClaves.Exists(claveU) Then
                fila = dClaves(claveU)
            ElseIf Len(claveIdU) > 0 And dClaves.Exists(claveIdU) Then
                fila = dClaves(claveIdU)
            End If

            esPreguntaSobreCore = False
            esPregConCore = False
            If Len(pKeyU) > 0 Then
                If EsFaseCoreProvision(tareaNorm) Then
                    kPair = UCase$(pKeyU & "|" & Esqueleto(tareaNorm))
                    If dOpenPreg.Exists(kPair) Then
                        fPair = CLng(dOpenPreg(kPair))
                        tOldPair = Txt(ws.Cells(fPair, C_TAREA).Value)
                        If Txt(ws.Cells(fPair, C_BANDEJA).Value) <> B_AVANZAR Then
                            MoverProyecto fPair, B_AVANZAR, "Pregunta avanzada automáticamente -> " & tareaNorm
                        End If
                        ws.Cells(fPair, C_ESTATUS_TAREA).Value = "C"
                        If VarType(ws.Cells(fPair, C_FIN_PROY).Value) <> vbDate Then
                            If VarType(vIniFaseIn) = vbDate Then
                                ws.Cells(fPair, C_FIN_PROY).Value = Int(vIniFaseIn)
                            ElseIf VarType(vIniProy) = vbDate Then
                                ws.Cells(fPair, C_FIN_PROY).Value = Int(vIniProy)
                            Else
                                ws.Cells(fPair, C_FIN_PROY).Value = Date
                            End If
                            ws.Cells(fPair, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                        End If
                        dOpenPreg.Remove kPair
                        RegistrarHistorial EtiquetaProyecto(idSip, Txt(ws.Cells(fPair, C_PROYECTO).Value)), tareaNorm, _
                                           "Avance automático en carga", tOldPair, tareaNorm, ws.Cells(fPair, C_ENCARGADO).Value, _
                                           "Conserva " & tOldPair & " en Avanzar fase (C) y abre " & tareaNorm
                    End If
                    tPair = FasePreguntaDeCore(tareaNorm)
                    If Len(tPair) > 0 Then dCoreExist(UCase$(pKeyU & "|" & Esqueleto(tPair))) = True
                ElseIf EsFasePreguntaCore(tareaNorm) Then
                    kPair = UCase$(pKeyU & "|" & Esqueleto(tareaNorm))
                    kQCore = UCase$(pKeyU & "|" & Esqueleto(tareaNorm))
                    If dOpenCore.Exists(kPair) Or dCoreExist.Exists(kQCore) Then
                        esPregConCore = True
                    End If
                End If
            End If

            If fila >= 0 And esPregConCore Then
                ' Ya existe la fase Core del mismo proyecto: no duplicar ni arrastrar la Pregunta a Avanzar fase.
                cRepBatch = cRepBatch + 1
            ElseIf fila >= 0 Then
                bandRep = "Misma carga"
                If fila > 0 Then
                    actualizoAlgo = False
                    bandeja = Txt(ws.Cells(fila, C_BANDEJA).Value)
                    bandRep = bandeja
                    tExist = NormalizarTareaOficial(Txt(ws.Cells(fila, C_TAREA).Value))
                    estActual = UCase$(Trim$(Txt(ws.Cells(fila, C_ESTATUS_TAREA).Value)))

                    If Len(idSip) > 0 And Len(Trim$(Txt(ws.Cells(fila, C_ID_SIP).Value))) = 0 Then
                        ws.Cells(fila, C_ID_SIP).Value = idSip: actualizoAlgo = True
                    End If
                    If Len(proyecto) > 0 Then
                        pExist = Trim$(Txt(ws.Cells(fila, C_PROYECTO).Value))
                        If Len(pExist) = 0 Then
                            ws.Cells(fila, C_PROYECTO).Value = proyecto: actualizoAlgo = True
                        ElseIf Len(proyecto) > Len(pExist) And StrComp(Right$(proyecto, Len(pExist)), pExist, vbTextCompare) = 0 Then
                            ws.Cells(fila, C_PROYECTO).Value = proyecto: actualizoAlgo = True
                        End If
                    End If

                    srvIn = Limpiar(Campo(campos, E_SERVICIO))
                    If Len(srvIn) > 0 Then
                        curTxtTmp = Trim$(Txt(ws.Cells(fila, C_SERVICIO).Value))
                        If StrComp(curTxtTmp, srvIn, vbBinaryCompare) <> 0 Then
                            If Len(curTxtTmp) = 0 Or Not esModo2 Or _
                               InStr(curTxtTmp, ChrW(65533)) > 0 Or InStr(curTxtTmp, "?") > 0 Then
                                ws.Cells(fila, C_SERVICIO).Value = srvIn: actualizoAlgo = True
                            End If
                        End If
                    End If
                    cliIn = Limpiar(Campo(campos, E_CLIENTE))
                    If Len(cliIn) > 0 Then
                        curTxtTmp = Trim$(Txt(ws.Cells(fila, C_CLIENTE).Value))
                        If StrComp(curTxtTmp, cliIn, vbBinaryCompare) <> 0 Then
                            If Len(curTxtTmp) = 0 Or Not esModo2 Or _
                               InStr(curTxtTmp, ChrW(65533)) > 0 Or InStr(curTxtTmp, "?") > 0 Then
                                ws.Cells(fila, C_CLIENTE).Value = cliIn: actualizoAlgo = True
                            End If
                        End If
                    End If
                    tipoIn = Limpiar(Campo(campos, E_TIPO))
                    If Len(tipoIn) > 0 Then
                        curTxtTmp = Trim$(Txt(ws.Cells(fila, C_TIPO).Value))
                        If StrComp(curTxtTmp, tipoIn, vbBinaryCompare) <> 0 Then
                            If Len(curTxtTmp) = 0 Or Not esModo2 Or _
                               InStr(curTxtTmp, ChrW(65533)) > 0 Or InStr(curTxtTmp, "?") > 0 Then
                                ws.Cells(fila, C_TIPO).Value = tipoIn: actualizoAlgo = True
                            End If
                        End If
                    End If
                    regIn = NormalizarRegion(Limpiar(Campo(campos, E_REGION)))
                    If Len(regIn) = 0 And Len(proyecto) > 0 Then regIn = RegionDesdeCodigoSip(proyecto)
                    If Len(regIn) > 0 Then
                        curTxtTmp = Trim$(Txt(ws.Cells(fila, C_REGION).Value))
                        If StrComp(curTxtTmp, regIn, vbBinaryCompare) <> 0 Then
                            If Len(curTxtTmp) = 0 Or Not esModo2 Then
                                ws.Cells(fila, C_REGION).Value = regIn: actualizoAlgo = True
                            End If
                        End If
                    End If
                    encIn = NormalizarEncargado(Limpiar(Campo(campos, E_ENCARGADO)), dRecNorm)
                    If Len(encIn) > 0 Then
                        If Len(Trim$(Txt(ws.Cells(fila, C_ENCARGADO).Value))) = 0 Or _
                           (EsBandejaAbierta(bandeja) And Not esModo2 And StrComp(Trim$(Txt(ws.Cells(fila, C_ENCARGADO).Value)), encIn, vbTextCompare) <> 0) Then
                            ws.Cells(fila, C_ENCARGADO).Value = encIn: actualizoAlgo = True
                        End If
                    End If

                    If VarType(vIniProy) = vbDate Then
                        vCurDt = ws.Cells(fila, C_INI_PROY).Value
                        If VarType(vCurDt) <> vbDate Then
                            cambiarDt = True
                        ElseIf Not esBandeja Then
                            cambiarDt = (Int(vCurDt) <> Int(vIniProy))
                        Else
                            cambiarDt = False
                        End If
                        If cambiarDt Then
                            ws.Cells(fila, C_INI_PROY).Value = Int(vIniProy)
                            If Len(pKeyU) > 0 Then dIniProy(pKeyU) = Int(vIniProy)
                            actualizoAlgo = True
                        End If
                    End If
                    If VarType(vIniFaseIn) = vbDate Then
                        vCurDt = ws.Cells(fila, C_INICIO).Value
                        If VarType(vCurDt) <> vbDate Then
                            cambiarDt = True
                        ElseIf Not esModo2 Then
                            cambiarDt = (Int(vCurDt) <> Int(vIniFaseIn))
                        Else
                            cambiarDt = False
                        End If
                        If cambiarDt Then
                            ws.Cells(fila, C_INICIO).Value = Int(vIniFaseIn): actualizoAlgo = True
                        End If
                    End If
                    If VarType(vFinFaseIn) = vbDate Then
                        vCurDt = ws.Cells(fila, C_RESOLUCION).Value
                        If VarType(vCurDt) <> vbDate Then
                            cambiarDt = True
                        ElseIf Not esModo2 Then
                            cambiarDt = (Int(vCurDt) <> Int(vFinFaseIn))
                        Else
                            cambiarDt = False
                        End If
                        If cambiarDt Then
                            ws.Cells(fila, C_RESOLUCION).Value = Int(vFinFaseIn): actualizoAlgo = True
                        End If
                    End If

                    ' V61: Actualizar STATUS comercial, FECHA_CIERRE_ING y MES_CIERRE_ING
                    If Len(stProyIn) > 0 Then
                        stProyExist = UCase$(Trim$(Txt(ws.Cells(fila, C_STATUS_PROY).Value)))
                        If stProyExist <> stProyIn Then
                            ws.Cells(fila, C_STATUS_PROY).Value = stProyIn: actualizoAlgo = True
                        End If
                    Else
                        stProyExist = UCase$(Trim$(Txt(ws.Cells(fila, C_STATUS_PROY).Value)))
                    End If
                    If VarType(vFciIn) = vbDate Then
                        vFciExist = ws.Cells(fila, C_FECHA_CIERRE_ING).Value
                        If VarType(vFciExist) <> vbDate Then
                            ws.Cells(fila, C_FECHA_CIERRE_ING).Value = Int(vFciIn): actualizoAlgo = True
                        ElseIf Int(vFciExist) <> Int(vFciIn) Then
                            ws.Cells(fila, C_FECHA_CIERRE_ING).Value = Int(vFciIn): actualizoAlgo = True
                        End If
                    End If
                    If Len(mciIn) > 0 Then
                        mciExist = Trim$(Txt(ws.Cells(fila, C_MES_CIERRE_ING).Value))
                        If mciExist <> mciIn Then
                            ws.Cells(fila, C_MES_CIERRE_ING).Value = mciIn: actualizoAlgo = True
                        End If
                    End If
                    esCierreComCPE = EsFasePreguntaCPE(tExist) And _
                        Not EsCpeCotizadoSi(ws.Cells(fila, C_CPE).Value) And _
                        EsProyectoCerradoComercial(IIf(Len(stProyIn) > 0, stProyIn, stProyExist), _
                                                   IIf(VarType(vFciIn) = vbDate, vFciIn, ws.Cells(fila, C_FECHA_CIERRE_ING).Value), _
                                                   IIf(Len(mciIn) > 0, mciIn, Txt(ws.Cells(fila, C_MES_CIERRE_ING).Value)))

                    ' Determinar estatus nuevo comparando con el recién cargado (los proyectos de Carga manual conservan A si están abiertos y C si ya están cerrados)
                    kQCore = UCase$(pKeyU & "|" & Esqueleto(tExist))
                    esRowManual = EsCargaManual(Txt(ws.Cells(fila, C_TIPO_CIERRE).Value)) Or esManual
                    If esRowManual Then
                        If bandeja = B_RESUELTOS Or bandeja = B_REVISADOS Or bandeja = B_CERRADO_SIP Then
                            estNuevo = "C"
                        Else
                            estNuevo = "A"
                        End If
                        If Not EsCargaManual(Txt(ws.Cells(fila, C_TIPO_CIERRE).Value)) Then
                            ws.Cells(fila, C_TIPO_CIERRE).Value = "Carga manual"
                            actualizoAlgo = True
                        End If
                    ElseIf esEsperaSipE Then
                        estNuevo = IIf(Len(estTarea) > 0, estTarea, "D")
                    ElseIf esCierreComCPE Then
                        estNuevo = "C"
                    ElseIf estTarea = "A" Or estTarea = "C" Then
                        estNuevo = estTarea
                    ElseIf VarType(vFinFaseIn) = vbDate Then
                        estNuevo = "C"
                    ElseIf bandeja = B_RESUELTOS Or bandeja = B_REVISADOS Then
                        estNuevo = IIf(estActual = "C", "C", "A")
                    ElseIf bandeja = B_AVANZAR And Txt(ws.Cells(fila, C_TIPO_CIERRE).Value) = "Avanzada manualmente" Then
                        estNuevo = IIf(estActual = "A", "A", "C")
                    ElseIf EsFasePreguntaCore(tExist) And (dCoreExist.Exists(kQCore) Or (EsFasePreguntaCPE(tExist) And NoRequiereSegCPE(fila))) Then
                        estNuevo = "C"
                    Else
                        estNuevo = "A"
                    End If
                    If Not esRowManual And Not esEsperaSipE And bandeja = B_AVANZAR And EsFasePreguntaCore(tExist) And (dCoreExist.Exists(kQCore) Or (EsFasePreguntaCPE(tExist) And NoRequiereSegCPE(fila))) Then
                        estNuevo = "C"
                    End If

                    If Len(estNuevo) > 0 And estActual <> estNuevo Then
                        ws.Cells(fila, C_ESTATUS_TAREA).Value = estNuevo
                        actualizoAlgo = True
                    End If

                    If esEsperaSipE Then
                        If Not tieneDiasEsp And VarType(vIniFaseIn) = vbDate Then
                            dEspInit = CLng(Date - Int(vIniFaseIn))
                            If dEspInit < 0 Then dEspInit = 0
                            If Len(Trim$(Txt(ws.Cells(fila, C_DIAS_ESPERA).Value))) = 0 Then
                                ws.Cells(fila, C_DIAS_ESPERA).Value = dEspInit
                                ws.Cells(fila, C_FECHA_ESPERA_ACT).Value = Date
                                actualizoAlgo = True
                            End If
                            If DiasHabilesEntre(Int(vIniFaseIn), Date) > CLng(Val(Txt(ws.Cells(fila, C_DIAS_PAUSA).Value))) Then
                                ws.Cells(fila, C_DIAS_PAUSA).Value = DiasHabilesEntre(Int(vIniFaseIn), Date)
                                actualizoAlgo = True
                            End If
                        End If
                        If Len(Trim$(Txt(ws.Cells(fila, C_MOTIVO_ESPERA).Value))) = 0 Then
                            ws.Cells(fila, C_MOTIVO_ESPERA).Value = "Cliente"
                            actualizoAlgo = True
                        End If
                        If bandeja <> B_ESPERA And bandeja <> B_RESUELTOS And bandeja <> B_REVISADOS And bandeja <> B_CERRADO_SIP Then
                            MoverProyecto fila, B_ESPERA, "En espera SIP+ (STATUS=E)"
                            bandeja = B_ESPERA: bandRep = B_ESPERA: cEsperaCli = cEsperaCli + 1
                            actualizoAlgo = True
                        End If
                    ElseIf tieneDiasEsp Then
                        If Trim$(Txt(ws.Cells(fila, C_DIAS_ESPERA).Value)) <> CStr(valDiasEsp) Then
                            ws.Cells(fila, C_DIAS_ESPERA).Value = valDiasEsp
                            actualizoAlgo = True
                        End If
                        ws.Cells(fila, C_FECHA_ESPERA_ACT).Value = Date
                        If DiasHabilesEnEsperaCal(valDiasEsp) > CLng(Val(Txt(ws.Cells(fila, C_DIAS_PAUSA).Value))) Then
                            ws.Cells(fila, C_DIAS_PAUSA).Value = DiasHabilesEnEsperaCal(valDiasEsp)
                            actualizoAlgo = True
                        End If
                    ElseIf esModo2 And Not esBandeja And estNuevo = "A" And bandeja = B_ESPERA Then
                        ws.Cells(fila, C_DIAS_ESPERA).ClearContents
                        If EsFasePreguntaCPE(tExist) And Not NoRequiereSegCPE(fila) Then
                            bOpenDest = B_ESPERA_CPE
                        Else
                            bOpenDest = B_EN_PROCESO
                        End If
                        MoverProyecto fila, bOpenDest, "Fin espera Cliente desde BDD SIP+ (DIAS_EN_ESPERA vacío)"
                        bandeja = bOpenDest: bandRep = bOpenDest
                        actualizoAlgo = True
                    ElseIf esBandeja And stProyIn = "A" And estNuevo = "A" And bandeja = B_ESPERA And stProyExist = "E" Then
                        ws.Cells(fila, C_DIAS_ESPERA).ClearContents
                        If EsFasePreguntaCPE(tExist) And Not NoRequiereSegCPE(fila) Then
                            bOpenDest = B_ESPERA_CPE
                        Else
                            bOpenDest = B_EN_PROCESO
                        End If
                        MoverProyecto fila, bOpenDest, "Reactivado desde SIP+ (STATUS E -> A)"
                        bandeja = bOpenDest: bandRep = bOpenDest
                        actualizoAlgo = True
                    End If

                    If estNuevo = "C" Then
                        If VarType(vFinProyIn) = vbDate Then
                            fCierreC = Int(vFinProyIn) + TimeSerial(12, 0, 0)
                        ElseIf VarType(vFinFaseIn) = vbDate Then
                            fCierreC = Int(vFinFaseIn) + TimeSerial(12, 0, 0)
                        Else
                            fCierreC = Now
                            If dBatchC.Exists(claveIdU) Then
                                vCurDt = dBatchC(claveIdU)
                                If VarType(vCurDt) = vbDate Then fCierreC = Int(vCurDt) + TimeSerial(12, 0, 0)
                            End If
                        End If
                        If VarType(vFinProyIn) = vbDate Then
                            vCurDt = ws.Cells(fila, C_FIN_PROY).Value
                            If VarType(vCurDt) <> vbDate Then
                                ws.Cells(fila, C_FIN_PROY).Value = Int(vFinProyIn): actualizoAlgo = True
                            ElseIf Int(vCurDt) <> Int(vFinProyIn) Then
                                ws.Cells(fila, C_FIN_PROY).Value = Int(vFinProyIn): actualizoAlgo = True
                            End If
                        ElseIf VarType(ws.Cells(fila, C_FIN_PROY).Value) <> vbDate Then
                            ws.Cells(fila, C_FIN_PROY).Value = Int(fCierreC): actualizoAlgo = True
                        End If

                        If EsBandejaAbierta(bandeja) Or (esRowManual And bandeja = B_AVANZAR) Or (bandeja = B_AVANZAR And EsFaseActualizarBDD(tExist)) Then
                            If esCierreComCPE Then
                                MoverProyecto fila, B_AVANZAR, "Cierre comercial (Activación) -> Avanzar fase"
                                ws.Cells(fila, C_TIPO_CIERRE).Value = "Cierre comercial (Activación)"
                                If VarType(vFciIn) = vbDate Then
                                    ws.Cells(fila, C_FIN_PROY).Value = Int(vFciIn)
                                ElseIf VarType(ws.Cells(fila, C_FECHA_CIERRE_ING).Value) = vbDate Then
                                    ws.Cells(fila, C_FIN_PROY).Value = Int(ws.Cells(fila, C_FECHA_CIERRE_ING).Value)
                                End If
                                ws.Cells(fila, C_ULT_SEG).ClearContents
                                ws.Cells(fila, C_PROX_SEG).ClearContents
                                bandeja = B_AVANZAR: bandRep = B_AVANZAR
                                actualizoAlgo = True
                            ElseIf NoRequiereSegCPE(fila) Or _
                               EsSoloRevisarYAvanzar(tExist, Txt(ws.Cells(fila, C_OBS).Value), Txt(ws.Cells(fila, C_TIPO).Value), Txt(ws.Cells(fila, C_SERVICIO).Value), fases) Or _
                               Not (EsFaseCoreProvision(tExist) Or (EsFaseDesincRedReing(tExist) And EsTipoReingenieria(Txt(ws.Cells(fila, C_TIPO).Value)))) Then
                                If Not esRowManual Then
                                    MoverProyecto fila, B_AVANZAR, "Actualizado a Cerrado (C) en carga -> Avanzar fase"
                                    bandeja = B_AVANZAR: bandRep = B_AVANZAR
                                    actualizoAlgo = True
                                End If
                            Else
                                MoverProyecto fila, B_CERRADO_SIP, IIf(esRowManual, "Carga manual (Estatus C)", "Actualizado a Cerrado (C) en carga"), fCierreC, True
                                If esRowManual Then ws.Cells(fila, C_TIPO_CIERRE).Value = "Carga manual"
                                bandeja = B_CERRADO_SIP: bandRep = B_CERRADO_SIP
                                cCerrC = cCerrC + 1
                                actualizoAlgo = True
                            End If
                        End If
                    ElseIf estNuevo = "A" Then
                        If Len(Trim$(Txt(ws.Cells(fila, C_FIN_PROY).Value))) > 0 Then
                            ws.Cells(fila, C_FIN_PROY).ClearContents: actualizoAlgo = True
                        End If
                        If tieneDiasEsp Then
                            bOpenDest = B_ESPERA
                        ElseIf EsFasePreguntaCPE(tExist) And Not NoRequiereSegCPE(fila) Then
                            bOpenDest = B_ESPERA_CPE
                        Else
                            bOpenDest = B_EN_PROCESO
                        End If
                        If bandeja = B_CERRADO_SIP Then
                            MoverProyecto fila, bOpenDest, "Reabierto (Estatus A) en carga"
                            bandeja = bOpenDest: bandRep = bOpenDest
                            If bOpenDest = B_ESPERA Then cEsperaCli = cEsperaCli + 1
                            cReabiertos = cReabiertos + 1
                            actualizoAlgo = True
                        ElseIf bandeja = B_AVANZAR Then
                            If (EsFaseCoreProvision(tExist) Or EsFaseChecklist(tExist) Or _
                               (EsFaseMonitoreo(tExist) And Txt(ws.Cells(fila, C_TIPO_CIERRE).Value) <> "Avanzada manualmente") Or _
                               (EsFasePreguntaProvision(tExist) And Not dCoreExist.Exists(kQCore)) Or _
                               (EsFasePreguntaCPE(tExist) And Not NoRequiereSegCPE(fila) And Not dCoreExist.Exists(kQCore))) Then
                                MoverProyecto fila, bOpenDest, "Reabierto (Estatus A) en carga"
                                bandeja = bOpenDest: bandRep = bOpenDest
                                If bOpenDest = B_ESPERA Then cEsperaCli = cEsperaCli + 1
                                cReabiertos = cReabiertos + 1
                                actualizoAlgo = True
                            End If
                        ElseIf EsBandejaAbierta(bandeja) Then
                            If tieneDiasEsp And bandeja <> B_ESPERA Then
                                MoverProyecto fila, B_ESPERA, "En espera Cliente (DIAS_EN_ESPERA=" & valDiasEsp & ")"
                                bandeja = B_ESPERA: bandRep = B_ESPERA: cEsperaCli = cEsperaCli + 1
                                actualizoAlgo = True
                            End If
                        End If
                    End If

                    If actualizoAlgo Then
                        ws.Cells(fila, C_ACTUALIZ).Value = Now
                        cAct = cAct + 1
                    Else
                        cSinCambios = cSinCambios + 1
                    End If
                Else
                    cRepBatch = cRepBatch + 1
                End If
                cRep = cRep + 1
                If (actualizoAlgo Or fila = 0) And cRepLista < 8 Then
                    cRepLista = cRepLista + 1
                    repLista = repLista & "    · " & EtiquetaProyecto(idSip, proyecto) & " (" & tareaNorm & ") -> " & IIf(actualizoAlgo, "actualizado: " & bandRep & " (" & estNuevo & ")", bandRep) & vbCrLf
                End If
            Else
                ' Extraer y sanear Observaciones y Encargado primero (por si texto de Obs cayó en Encargado)
                encTmp = Limpiar(Campo(campos, E_ENCARGADO))
                obsTxt = Limpiar(Campo(campos, E_OBS))
                encargado = NormalizarEncargado(encTmp, dRecNorm)
                If Len(encTmp) > 0 And Len(encargado) = 0 And Not esModo2 And _
                   InStr(1, encTmp, "asignar", vbTextCompare) = 0 And InStr(1, encTmp, "manejar", vbTextCompare) = 0 Then
                    obsTxt = Trim$(obsTxt & " " & encTmp)
                End If

                ' Clasificación por fase, Tipo y reglas de Observaciones (LDI / Migración tarjeta o SAR)
                idx = BuscarFase(fases, tareaNorm)
                tarea = tareaNorm
                If idx >= 0 Then
                    If InStr(tareaNorm, ChrW(65533)) > 0 Then tarea = fases(idx)(0)
                End If
                tipo = Limpiar(Campo(campos, E_TIPO))
                idxTipo = BuscarFaseDescarte(fases, tipo)
                motivoObs = MotivoDescarteObservaciones(obsTxt, tipo, Limpiar(Campo(campos, E_SERVICIO)))
                iMeta = 0
                If esModo2 And Len(pKeyU) > 0 And dProyMeta.Exists(pKeyU) Then
                    iMeta = CLng(dProyMeta(pKeyU))
                    If iMeta < 1 Or iMeta > UBound(datos, 1) Then iMeta = 0
                End If

                If Len(motivoObs) > 0 Then
                    If estTarea <> "C" And (EsFaseCoreProvision(tareaNorm) Or EsFasePreguntaProvision(tareaNorm) Or _
                       EsFasePreguntaCPE(tareaNorm) Or EsFaseMonitoreo(tareaNorm)) Then
                        codigo = "REV_AVZ"
                        categoria = "Revisar y avanzar"
                    Else
                        codigo = "AVZ"
                        categoria = "Avanzar fase"
                    End If
                ElseIf idxTipo >= 0 Then
                    If estTarea <> "C" And (EsFaseCoreProvision(tareaNorm) Or EsFasePreguntaProvision(tareaNorm) Or _
                       EsFasePreguntaCPE(tareaNorm) Or EsFaseMonitoreo(tareaNorm)) Then
                        codigo = "REV_AVZ"
                        categoria = "Revisar y avanzar"
                    Else
                        codigo = "AVZ"
                        categoria = fases(idxTipo)(2)
                    End If
                ElseIf idx >= 0 Then
                    codigo = fases(idx)(4)
                    categoria = fases(idx)(2)
                    If EsFaseActualizarBDD(CStr(fases(idx)(0))) And Not EsFaseActualizarBDD(tareaNorm) Then
                        codigo = "AVZ"
                        categoria = "Avanzar fase"
                    End If
                    If EsFaseDesincRecursos(tareaNorm) And Len(tipo) > 0 And Not EsTipoReingenieria(tipo) Then
                        codigo = "AVZ"
                        categoria = "Avanzar fase"
                    ElseIf EsFaseDesincRedReing(tareaNorm) And estTarea = "C" Then
                        If EsTipoReingenieria(tipo) Or (iMeta >= 1 And EsTipoReingenieria(Txt(datos(iMeta, C_TIPO)))) Then
                            codigo = "PROV"
                            categoria = "Provisión"
                        End If
                    End If
                    If EsFaseMonitoreo(tareaNorm) Then
                        If estTarea = "C" Then
                            codigo = "AVZ"
                            categoria = "Avanzar fase"
                        Else
                            codigo = "MON"
                            categoria = "Monitoreo (SLA)"
                        End If
                    End If
                ElseIf EsFaseMonitoreo(tareaNorm) Then
                    If estTarea = "C" Then
                        codigo = "AVZ"
                        categoria = "Avanzar fase"
                    Else
                        codigo = "MON"
                        categoria = "Monitoreo (SLA)"
                    End If
                ElseIf EsFaseChecklist(tareaNorm) Then
                    codigo = "AVZ"
                    categoria = "Avanzar fase"
                Else
                    codigo = "REV"
                End If

                If codigo = "REV" Then
                    dDesc(tarea) = dDesc(tarea) + 1
                    cRev = cRev + 1
                ElseIf codigo = "PREG" And esPregConCore Then
                    cRepBatch = cRepBatch + 1
                Else

                esCierreComCPE = EsFasePreguntaCPE(tareaNorm) And _
                    EsProyectoCerradoComercial(stProyIn, vFciIn, mciIn)
                Select Case codigo
                    Case "PROV"
                        If estTarea = "C" Then
                            bandeja = B_CERRADO_SIP     ' Core cerrada en SIP+ -> Cerrado en SIP+ (Conciliación, sin ensuciar Aprovisionamientos realizados)
                        ElseIf esEsperaSipE Or tieneDiasEsp Then
                            bandeja = B_ESPERA          ' STATUS=E / DIAS_EN_ESPERA -> En espera (TTM pausado)
                            cEsperaCli = cEsperaCli + 1
                        Else
                            bandeja = B_EN_PROCESO      ' Core abierta -> Casos Abiertos (En proceso)
                        End If
                    Case "MON"
                        If estTarea = "C" Then
                            bandeja = B_AVANZAR
                            cNRP = cNRP + 1
                        ElseIf esEsperaSipE Or tieneDiasEsp Then
                            bandeja = B_ESPERA
                            cEsperaCli = cEsperaCli + 1
                        Else
                            bandeja = B_EN_PROCESO      ' Monitoreo abierto (A) -> Casos Abiertos / Monitoreo Revisar
                        End If
                    Case "REV_AVZ"
                        If estTarea = "C" Then
                            bandeja = B_AVANZAR
                            cNRP = cNRP + 1
                        ElseIf esEsperaSipE Or tieneDiasEsp Then
                            bandeja = B_ESPERA
                            cEsperaCli = cEsperaCli + 1
                        Else
                            bandeja = B_EN_PROCESO      ' Solo revisar y avanzar (abierto A) -> Casos Abiertos (cian)
                        End If
                    Case "PREG"
                        If estTarea = "C" Or esPregConCore Or esCierreComCPE Then
                            bandeja = B_AVANZAR         ' Pregunta cerrada en SIP+, Core existente o cierre comercial CPE? -> Avanzar fase
                            cNRP = cNRP + 1
                        ElseIf EsFasePreguntaCPE(tareaNorm) Then
                            If esEsperaSipE Or tieneDiasEsp Then
                                bandeja = B_ESPERA
                                cEsperaCli = cEsperaCli + 1
                            Else
                                bandeja = B_ESPERA_CPE  ' Monitoreo para validar: Requiere configurar CPE? -> Requiere seg. CPE?
                            End If
                        ElseIf EsFasePreguntaProvision(tareaNorm) Then
                            If esEsperaSipE Or tieneDiasEsp Then
                                bandeja = B_ESPERA
                                cEsperaCli = cEsperaCli + 1
                            Else
                                bandeja = B_EN_PROCESO  ' V54: Requiere Provision? abierta cae primero en Casos Abiertos
                            End If
                        Else
                            bandeja = B_AVANZAR         ' Otras preguntas (Router CP?) -> Avanzar fase
                            cNRP = cNRP + 1
                        End If
                    Case Else
                        If EsFaseChecklist(tareaNorm) And estTarea <> "C" Then
                            If esEsperaSipE Or tieneDiasEsp Then
                                bandeja = B_ESPERA
                                cEsperaCli = cEsperaCli + 1
                            Else
                                bandeja = B_EN_PROCESO  ' V61: Levantamiento check list abierto -> Casos Abiertos / Cartera Abierta
                            End If
                        Else
                            bandeja = B_AVANZAR
                            cNRP = cNRP + 1
                        End If
                End Select

                iMeta = 0
                If esModo2 And Len(pKeyU) > 0 And dProyMeta.Exists(pKeyU) Then
                    iMeta = CLng(dProyMeta(pKeyU))
                    If iMeta >= 1 And iMeta <= UBound(datos, 1) Then
                        If Len(proyecto) = 0 And Len(Trim$(Txt(datos(iMeta, C_PROYECTO)))) > 0 Then
                            proyecto = Trim$(Txt(datos(iMeta, C_PROYECTO)))
                            clave = UCase$(proyecto) & "|" & Esqueleto(tareaNorm)
                            claveU = UCase$(clave)
                        End If
                    Else
                        iMeta = 0
                    End If
                End If

                k = k + 1
                nuevos(k, C_CLAVE) = clave
                nuevos(k, C_ID_SIP) = idSip
                nuevos(k, C_PROYECTO) = proyecto
                nuevos(k, C_TAREA) = tarea
                If esManual Then
                    If bandeja = B_RESUELTOS Or bandeja = B_REVISADOS Or bandeja = B_CERRADO_SIP Then
                        nuevos(k, C_ESTATUS_TAREA) = "C"
                    Else
                        nuevos(k, C_ESTATUS_TAREA) = "A"
                    End If
                ElseIf esEsperaSipE Then
                    nuevos(k, C_ESTATUS_TAREA) = IIf(Len(estTarea) > 0, estTarea, "D")
                ElseIf esCierreComCPE Then
                    nuevos(k, C_ESTATUS_TAREA) = "C"
                ElseIf Len(estTarea) = 0 Then
                    If bandeja = B_RESUELTOS Or bandeja = B_REVISADOS Or bandeja = B_CERRADO_SIP Or esPregConCore Then
                        nuevos(k, C_ESTATUS_TAREA) = "C"
                    Else
                        nuevos(k, C_ESTATUS_TAREA) = "A"
                    End If
                ElseIf esPregConCore And bandeja = B_AVANZAR Then
                    nuevos(k, C_ESTATUS_TAREA) = "C"
                Else
                    nuevos(k, C_ESTATUS_TAREA) = estTarea
                End If
                If Len(stProyIn) > 0 Then nuevos(k, C_STATUS_PROY) = stProyIn
                If VarType(vFciIn) = vbDate Then nuevos(k, C_FECHA_CIERRE_ING) = Int(vFciIn)
                If Len(mciIn) > 0 Then nuevos(k, C_MES_CIERRE_ING) = mciIn
                nuevos(k, C_SERVICIO) = Limpiar(Campo(campos, E_SERVICIO))
                nuevos(k, C_CLIENTE) = Limpiar(Campo(campos, E_CLIENTE))
                nuevos(k, C_TIPO) = tipo
                regIn = NormalizarRegion(Limpiar(Campo(campos, E_REGION)))
                If Len(regIn) = 0 And Len(proyecto) > 0 Then regIn = RegionDesdeCodigoSip(proyecto)
                nuevos(k, C_REGION) = regIn
                If esModo2 And iMeta >= 1 Then
                    If Len(Trim$(Txt(nuevos(k, C_SERVICIO)))) = 0 Then nuevos(k, C_SERVICIO) = Txt(datos(iMeta, C_SERVICIO))
                    If Len(Trim$(Txt(nuevos(k, C_CLIENTE)))) = 0 Then nuevos(k, C_CLIENTE) = Txt(datos(iMeta, C_CLIENTE))
                    If Len(Trim$(Txt(nuevos(k, C_TIPO)))) = 0 Then nuevos(k, C_TIPO) = Txt(datos(iMeta, C_TIPO))
                    If Len(Trim$(Txt(nuevos(k, C_REGION)))) = 0 Then nuevos(k, C_REGION) = Txt(datos(iMeta, C_REGION))
                End If
                nuevos(k, C_ENCARGADO) = encargado
                If (Not esModo2 Or esBandeja) And VarType(vIniFaseIn) = vbDate Then
                    nuevos(k, C_INICIO) = Int(vIniFaseIn)
                End If
                If Not esModo2 And VarType(vFinFaseIn) = vbDate Then
                    nuevos(k, C_RESOLUCION) = Int(vFinFaseIn)
                End If
                If VarType(vIniProy) = vbDate Then
                    If esBandeja And Len(pKeyU) > 0 And dIniProy.Exists(pKeyU) Then
                        If CDate(dIniProy(pKeyU)) < Int(vIniProy) Then
                            nuevos(k, C_INI_PROY) = Int(CDate(dIniProy(pKeyU)))
                        Else
                            nuevos(k, C_INI_PROY) = Int(vIniProy)
                        End If
                    Else
                        nuevos(k, C_INI_PROY) = Int(vIniProy)
                    End If
                    If Len(pKeyU) > 0 Then
                        If Not dIniProy.Exists(pKeyU) Then
                            dIniProy(pKeyU) = Int(vIniProy)
                        ElseIf Int(vIniProy) < CDate(dIniProy(pKeyU)) Then
                            dIniProy(pKeyU) = Int(vIniProy)
                        End If
                    End If
                ElseIf Len(pKeyU) > 0 And dIniProy.Exists(pKeyU) Then
                    nuevos(k, C_INI_PROY) = Int(dIniProy(pKeyU))
                End If
                If (estTarea = "C" Or (esPregConCore And bandeja = B_AVANZAR) Or esCierreComCPE) Then
                    If VarType(vFinProyIn) = vbDate Then
                        nuevos(k, C_FIN_PROY) = Int(vFinProyIn)
                    ElseIf esCierreComCPE And VarType(vFciIn) = vbDate Then
                        nuevos(k, C_FIN_PROY) = Int(vFciIn)
                    ElseIf VarType(vFinFaseIn) = vbDate Then
                        nuevos(k, C_FIN_PROY) = Int(vFinFaseIn)
                    ElseIf esPregConCore Or esCierreComCPE Then
                        nuevos(k, C_FIN_PROY) = IIf(VarType(vIniProy) = vbDate, Int(vIniProy), Date)
                    End If
                End If
                If tieneDiasEsp Then
                    nuevos(k, C_DIAS_ESPERA) = valDiasEsp
                    nuevos(k, C_FECHA_ESPERA_ACT) = Date
                    nuevos(k, C_DIAS_PAUSA) = DiasHabilesEnEsperaCal(valDiasEsp)
                ElseIf esEsperaSipE And VarType(vIniFaseIn) = vbDate Then
                    dEspInit = CLng(Date - Int(vIniFaseIn))
                    If dEspInit < 0 Then dEspInit = 0
                    nuevos(k, C_DIAS_ESPERA) = dEspInit
                    nuevos(k, C_FECHA_ESPERA_ACT) = Date
                    nuevos(k, C_DIAS_PAUSA) = DiasHabilesEntre(Int(vIniFaseIn), Date)
                End If
                If esEsperaSipE Then nuevos(k, C_MOTIVO_ESPERA) = "Cliente"
                nuevos(k, C_OBS) = obsTxt
                nuevos(k, C_BANDEJA) = bandeja
                nuevos(k, C_BANDEJA_PREV) = bandeja
                nuevos(k, C_INGRESO) = Date
                If bandeja = B_ESPERA_CPE Or bandeja = B_ESPERA Then
                    nuevos(k, C_ULT_SEG) = Date
                    nuevos(k, C_PROX_SEG) = ProximoSeguimiento(Date)
                End If
                nuevos(k, C_CARGA) = Now
                nuevos(k, C_ACTUALIZ) = Now
                nuevos(k, C_REVISADO_SN) = "No"
                nuevos(k, C_ATP) = "No"
                If bandeja = B_RESUELTOS Or bandeja = B_CERRADO_SIP Then
                    If VarType(vFinProyIn) = vbDate Then
                        fCierreC = Int(vFinProyIn) + TimeSerial(12, 0, 0)
                    Else
                        fCierreC = Now
                        If dBatchC.Exists(claveIdU) Then
                            vCurDt = dBatchC(claveIdU)
                            If VarType(vCurDt) = vbDate Then fCierreC = Int(vCurDt) + TimeSerial(12, 0, 0)
                        End If
                    End If
                    If VarType(nuevos(k, C_FIN_PROY)) <> vbDate Then nuevos(k, C_FIN_PROY) = Int(fCierreC)
                    If esManual Then
                        nuevos(k, C_TIPO_CIERRE) = "Carga manual"
                    ElseIf bandeja = B_RESUELTOS Then
                        If Not esModo2 And VarType(nuevos(k, C_RESOLUCION)) <> vbDate Then nuevos(k, C_RESOLUCION) = fCierreC
                        If EsFaseCPE(tareaNorm) Then
                            nuevos(k, C_SEGCPE) = fCierreC
                            nuevos(k, C_TIPO_CIERRE) = "Seguridad CPE"
                        Else
                            nuevos(k, C_TIPO_CIERRE) = "Aprovisionamiento"
                        End If
                    Else
                        nuevos(k, C_TIPO_CIERRE) = "Cerrado en SIP+"
                    End If
                    cNuevosC = cNuevosC + 1
                Else
                    nuevos(k, C_TIPO_CIERRE) = IIf(esManual, "Carga manual", IIf(esCierreComCPE, "Cierre comercial (Activación)", IIf(bandeja = B_AVANZAR, "Avanzar fase", "Abierta")))
                End If
                hist(k, 8) = ""
                If Len(pKeyU) > 0 And dProyectos.Exists(pKeyU) Then
                    hist(k, 8) = "Nueva fase"
                    cNuevaFase = cNuevaFase + 1
                End If
                If mDeletedRecordKeys.Exists(claveU) Then mDeletedRecordKeys.Remove claveU
                If Len(claveIdU) > 0 And mDeletedRecordKeys.Exists(claveIdU) Then mDeletedRecordKeys.Remove claveIdU
                If Len(pKeyU) > 0 Then dProyectos(pKeyU) = True
                dClaves(claveU) = 0     ' Evita duplicados dentro de la misma carga
                If Len(claveIdU) > 0 Then dClaves(claveIdU) = 0

                hist(k, 1) = Now
                hist(k, 2) = EtiquetaProyecto(idSip, proyecto)
                hist(k, 3) = tarea
                hist(k, 4) = "Carga"
                hist(k, 5) = ""
                hist(k, 6) = bandeja
                hist(k, 7) = encargado
                End If          ' fin de "fase reconocida"
            End If
            End If
        End If
    Next

    If k > 0 Then
        ws.Cells(ultima + 1, 1).Resize(k, N_COLS_BD).Value = nuevos
        AjustarFormatosBD ws
        If ExisteHoja(HOJA_HIST) Then
            Set wsH = Hoja(HOJA_HIST)
            fh = UltimaFila(wsH, 1) + 1
            wsH.Cells(fh, 1).Resize(k, 8).Value = hist
        End If
    End If

    DepurarDuplicadosBD
    SincronizarParesAnalisisEjecucion
    SincronizarFasesPreguntaAvanzar
    ReclasificarMonitoreo
    PurgarAvanzarEstatusInvalido
    nEnrRc = PropagarMetadatosPorIdBD()
    nEnrRc = nEnrRc + EnriquecerDesdeReporteConsolidado()

    ImportarCambiosWebSilencioso
    mCambiosNube = True
    RefrescarTodo True

    ProcesarRegistros = "Carga terminada:" & vbCrLf & vbCrLf & _
        "• Actividades nuevas cargadas (estatus A y C): " & k & vbCrLf & _
        "    – de ellas, nuevas fases de proyectos ya cargados: " & cNuevaFase & vbCrLf & _
        IIf(nEnrRc > 0, "• Filas completadas automáticamente (mismo ID / reporte_consolidado.csv): " & nEnrRc & vbCrLf, "") & _
        IIf(cEsperaCli > 0, "    – enrutadas / actualizadas en En espera por DIAS_EN_ESPERA: " & cEsperaCli & vbCrLf, "") & _
        IIf(cNuevosC > 0, "    – fases Core nuevas cerradas en SIP+ (C) hacia " & B_CERRADO_SIP & " / Conciliación: " & cNuevosC & vbCrLf, "") & _
        "• Registros existentes ACTUALIZADOS (estatus / fechas / bandeja / datos): " & cAct & vbCrLf & _
        IIf(cCerrC > 0, "    – casos abiertos cerrados en carga (C) hacia " & B_CERRADO_SIP & ": " & cCerrC & vbCrLf, "") & _
        IIf(cReabiertos > 0, "    – casos reabiertos en carga (A) hacia Casos Abiertos: " & cReabiertos & vbCrLf, "") & _
        "• Registros existentes sin cambios (ya al día en BD): " & cSinCambios & vbCrLf & _
        IIf(cRepBatch > 0, "• Duplicados consolidados dentro del mismo pegado: " & cRepBatch & vbCrLf, "") & _
        IIf(Len(repLista) > 0, repLista & IIf(cRep > cRepLista, "    · ... y " & (cRep - cRepLista) & " más" & vbCrLf, ""), "") & _
        IIf(cIgnFecha > 0, "• Ignorados por fecha Inicio/Fin anterior al corte (" & Format$(FechaCorteFases(), "dd/mm/yyyy") & "): " & cIgnFecha & vbCrLf, "") & _
        IIf(cIgnDepto > 0, "• Ignorados por departamento distinto a Provisión (1140): " & cIgnDepto & vbCrLf, "") & _
        IIf(cIgnEst > 0, "• Ignorados por estatus descartado (X / N): " & cIgnEst & vbCrLf, "") & _
        IIf(cDelEst > 0, "• Borrados de BD_Proyectos por estatus X / N o fecha < corte: " & cDelEst & vbCrLf, "") & _
        "• Enviados / restablecidos en " & B_AVANZAR & ": " & cNRP & vbCrLf & _
        "• No cargados por fase no reconocida: " & cRev
    If dDesc.Count > 0 Then
        Application.ScreenUpdating = True
        OfrecerAgregarFases dDesc
    End If

Salir:
    On Error Resume Next
    If Not mInstalando Then
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    Else
        Application.Calculation = calcPrev
        Application.ScreenUpdating = su
        Application.EnableEvents = ev
    End If
    On Error GoTo 0
    Exit Function
Fallo:
    ProcesarRegistros = "Ocurrió un error durante la carga: " & Err.Description
    Resume Salir
End Function

' Procesa las filas armadas en el tablero "Carga manual" (frmCargaManual).
' Cada línea separada por vbLf trae columnas separadas por vbTab:
' 0:Proyecto, 1:Tarea, 2:Servicio, 3:Cliente, 4:Tipo, 5:Región, 6:Inicio, 7:Progreso, 8:Obs, 9:Encargado, 10:IdSip, 11:IniProy
Public Function ProcesarCargaManualTexto(ByVal textoTab As String) As String
    Dim lineas As Variant, i As Long, c As Long, n As Long, incompletas As Long
    Dim partes As Variant, campos(0 To E_MAX_CAMPO) As String, registros() As String
    Dim lin As String, resumen As String
    IniciarEventos
    textoTab = Replace(Replace(textoTab, vbCrLf, vbLf), vbCr, vbLf)
    lineas = Split(textoTab, vbLf)
    If UBound(lineas) < 0 Then
        ProcesarCargaManualTexto = "No hay filas para procesar."
        Exit Function
    End If
    ReDim registros(0 To UBound(lineas))
    For i = 0 To UBound(lineas)
        lin = lineas(i)
        If Len(Trim$(Replace(lin, vbTab, ""))) > 0 Then
            partes = Split(lin, vbTab)
            For c = 0 To E_MAX_CAMPO
                campos(c) = ""
            Next
            For c = 0 To E_INI_PROY
                If c <= UBound(partes) Then campos(c) = Limpiar(partes(c))
            Next
            campos(E_ESTATUS_TAREA) = "A"
            campos(E_ORIGEN_MODO) = "MANUAL"
            If (Len(campos(E_PROYECTO)) = 0 And Len(campos(E_ID_SIP)) = 0) Or Len(campos(E_TAREA)) = 0 Then
                incompletas = incompletas + 1
            Else
                registros(n) = Join(campos, vbTab)
                n = n + 1
            End If
        End If
    Next
    If n = 0 Then
        ProcesarCargaManualTexto = "No hay filas completas para cargar. Proyecto/ID y Tarea son obligatorios." & _
            IIf(incompletas > 0, vbCrLf & incompletas & " fila(s) incompleta(s) omitida(s).", "")
        Exit Function
    End If
    resumen = ProcesarRegistros(registros, n)
    If incompletas > 0 Then
        resumen = resumen & vbCrLf & vbCrLf & incompletas & " fila(s) sin Proyecto/ID o Tarea se omitieron."
    End If
    ProcesarCargaManualTexto = resumen
End Function

' Devuelve la lista de fases configuradas en Config (Provisión primero, luego Solo avanzar, luego NRP)
' para el desplegable de Tarea en el tablero frmCargaManual.
Public Function ListaFasesConfig() As Variant
    Dim fases As Variant, i As Long, paso As Long, cod As String, nom As String
    Dim col As New Collection, dVisto As Object, res() As String
    fases = LeerFases()
    If Not IsArray(fases) Then Exit Function
    Set dVisto = NuevoDic()
    For paso = 1 To 3
        For i = 0 To UBound(fases)
            nom = Trim$(CStr(fases(i)(0)))
            cod = CStr(fases(i)(4))
            If Len(nom) > 0 And Not dVisto.Exists(UCase$(nom)) Then
                If (paso = 1 And cod = "PROV") Or (paso = 2 And cod = "AVZ") Or (paso = 3 And cod <> "PROV" And cod <> "AVZ") Then
                    dVisto.Add UCase$(nom), True
                    col.Add nom
                End If
            End If
        Next
    Next
    If col.Count = 0 Then Exit Function
    ReDim res(0 To col.Count - 1)
    For i = 1 To col.Count
        res(i - 1) = CStr(col(i))
    Next
    ListaFasesConfig = res
End Function

Public Sub ProcesarTablaManual()
    AbrirCargaManual
End Sub

Public Sub LimpiarTablaManual()
    AbrirCargaManual
End Sub

Private Function TextoCelda(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If VarType(v) = vbDate Then
        TextoCelda = Format$(v, "dd/mm/yyyy")
    Else
        TextoCelda = Replace(Replace(Replace(CStr(v), vbTab, " "), vbCr, " "), vbLf, " ")
    End If
End Function

' Avisa qué fases no se reconocieron y ofrece agregarlas a Config para elegir su categoría.
Private Sub OfrecerAgregarFases(ByVal dDesc As Object)
    Dim k As Variant, lista As String, ws As Worksheet, r As Long, primera As Long, existentes As Object
    For Each k In dDesc.Keys
        lista = lista & "• " & k & "   (" & dDesc(k) & " proyecto(s))" & vbCrLf
    Next
    If MsgBox("Estas fases no se reconocen y sus proyectos NO se cargaron:" & vbCrLf & vbCrLf & lista & vbCrLf & _
              "¿Agregarlas a la hoja Config para que les asigne una categoría?" & vbCrLf & _
              "Después vuelva a cargar los proyectos.", vbExclamation + vbYesNo, "Fase no reconocida") = vbNo Then Exit Sub
    Set ws = Hoja(HOJA_CONFIG)
    Set existentes = NuevoDic()
    r = 2
    Do While Len(Trim$(Txt(ws.Cells(r, 4).Value))) > 0
        existentes(Esqueleto(Txt(ws.Cells(r, 4).Value))) = True
        r = r + 1
    Loop
    For Each k In dDesc.Keys
        If Not existentes.Exists(Esqueleto(CStr(k))) Then
            ws.Cells(r, 3).Value = "+"
            ws.Cells(r, 4).Value = k
            ws.Cells(r, 5).Value = k
            ws.Cells(r, 6).ClearContents
            ws.Cells(r, 7).Value = "(escriba la acción)"
            ws.Range(ws.Cells(r, 3), ws.Cells(r, 7)).Interior.Color = RGB(255, 242, 204)
            If primera = 0 Then primera = r
            existentes(Esqueleto(CStr(k))) = True
            r = r + 1
        End If
    Next
    ActualizarConfig
    ws.Activate
    If primera > 0 Then ws.Cells(primera, 6).Select
    MsgBox "Las fases quedaron en Config (filas en amarillo)." & vbCrLf & vbCrLf & _
           "En la columna 'Categoría' elija: Provisión, Avanzar fase o No requiere provisión." & vbCrLf & _
           "Luego cierre la ventana de carga (si está abierta) y vuelva a cargar los proyectos.", vbInformation, "Config"
End Sub

' Une las líneas partidas y devuelve un registro por proyecto.
Private Function QuitarComillas(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) >= 2 And Left$(s, 1) = """" And Right$(s, 1) = """" Then
        s = Mid$(s, 2, Len(s) - 2)
    End If
    QuitarComillas = Trim$(Replace(s, """""", """"))
End Function

' Detecta el encabezado tabular oficial de la BDD SIP+ (V45, sustituye por completo el antiguo formato "#"):
' id [Tab] PROYECTO_ID [Tab] TAREA_ID [Tab] DEPARTAMENTO_ID [Tab] NOMBRE_FASE [Tab] NOMBRE_TAREA [Tab] ESTATUS_TAREA ...
Private Function EsEncabezadoBdd(ByVal l As String) As Boolean
    Dim u As String
    u = UCase$(Trim$(l))
    EsEncabezadoBdd = ((InStr(u, "PROYECTO_ID") > 0 Or InStr(u, "CODIGO_SIP") > 0) And _
                       InStr(u, "NOMBRE_TAREA") > 0 And _
                       (InStr(u, vbTab) > 0 Or InStr(u, ";") > 0))
End Function

Private Function ParsearLineaSipDirecta(ByVal linea As String, ByRef colsBdd() As Long, _
                                        ByVal tieneHdrBdd As Boolean, ByVal esHdrBandeja As Boolean) As String
    Dim p() As String, outC(0 To E_MAX_CAMPO) As String
    Dim idSip As String, codSip As String, cliTxt As String, tipoTxt As String, srvTxt As String
    Dim regTxt As String, encTxt As String, obsTxt As String, tarea As String
    Dim fIni As String, fFin As String, fReg As String, estT As String, dEsp As String
    Dim stProy As String, fciTxt As String, mciTxt As String
    Dim sep As String, esBandejaRow As Boolean, esBdd14 As Boolean
    Dim idxP As Long, idxCod As Long, idxCli As Long, idxTipo As Long, idxSrv As Long, idxReg As Long
    Dim idxF As Long, idxT As Long, idxEnc As Long, idxE As Long, idxIni As Long, idxFin As Long, idxFecReg As Long
    Dim idxDEsp As Long, idxObs As Long, idxDep As Long, depTxt As String
    Dim idxSt As Long, idxFci As Long, idxMci As Long

    linea = Trim$(linea)
    If Len(linea) = 0 Then Exit Function
    If InStr(linea, vbTab) > 0 Then
        sep = vbTab
    ElseIf InStr(linea, ";") > 0 Then
        sep = ";"
    Else
        Exit Function
    End If

    p = Split(linea, sep)
    idxP = -1: idxCod = -1: idxCli = -1: idxTipo = -1: idxSrv = -1: idxReg = -1
    idxF = -1: idxT = -1: idxEnc = -1: idxE = -1: idxIni = -1: idxFin = -1: idxFecReg = -1
    idxDEsp = -1: idxObs = -1: idxDep = -1: idxSt = -1: idxFci = -1: idxMci = -1

    ' 1) Formato tabla BANDEJA / PROVISION de SIP+ (27-28 cols: PROYECTO_ID | CODIGO_SIP | CLIENTE | TIPO | LOB | STATUS | NOMBRE_TAREA | ... | MES_CIERRE_ING=11 | ... | DEPARTAMENTO_ID=24 | fecha_inicio | fecha_fin | FECHA_CIERRE_ING=27)
    If tieneHdrBdd Then
        If esHdrBandeja And (colsBdd(0) >= 0 Or colsBdd(1) >= 0) And colsBdd(7) >= 0 Then esBandejaRow = True
    ElseIf UBound(p) >= 16 Then
        If EsSoloDigitos(QuitarComillas(p(0))) And EmpiezaConCodigo(QuitarComillas(p(1))) And _
           Len(QuitarComillas(p(6))) > 0 And Not EsSoloDigitos(QuitarComillas(p(6))) Then
            esBandejaRow = True
        End If
    End If

    If esBandejaRow Then
        If tieneHdrBdd Then
            idxP = colsBdd(0): idxCod = colsBdd(1): idxCli = colsBdd(2): idxTipo = colsBdd(3)
            idxSrv = colsBdd(4): idxReg = colsBdd(5): idxF = colsBdd(6): idxT = colsBdd(7)
            idxEnc = colsBdd(8): idxE = colsBdd(9): idxIni = colsBdd(10): idxFin = colsBdd(11)
            idxDEsp = colsBdd(13): idxObs = colsBdd(14): idxDep = colsBdd(15)
            idxSt = colsBdd(16): idxFci = colsBdd(17): idxMci = colsBdd(18)
        Else
            idxP = 0: idxCod = 1: idxCli = 2: idxTipo = 3: idxSrv = 4: idxSt = 5
            idxT = 6: idxMci = 11: idxEnc = 14: idxE = 16
            If UBound(p) >= 24 Then idxDep = 24
            If UBound(p) >= 25 Then idxIni = 25
            If UBound(p) >= 26 Then idxFin = 26
            If UBound(p) >= 27 Then idxFci = 27
        End If

        If idxDep >= 0 Then
            If idxDep <= UBound(p) Then depTxt = Trim$(QuitarComillas(p(idxDep))) Else depTxt = ""
            If depTxt <> "1140" Then
                ParsearLineaSipDirecta = "__SKIP_DEP__"
                Exit Function
            End If
        End If

        If idxP >= 0 And idxP <= UBound(p) Then idSip = ExtraerIdSip(QuitarComillas(p(idxP)))
        If idxCod >= 0 And idxCod <= UBound(p) Then codSip = Limpiar(QuitarComillas(p(idxCod)))
        If Len(idSip) = 0 And Len(codSip) > 0 Then idSip = ExtraerIdSip(codSip)
        If idxCli >= 0 And idxCli <= UBound(p) Then cliTxt = Limpiar(QuitarComillas(p(idxCli)))
        If idxTipo >= 0 And idxTipo <= UBound(p) Then tipoTxt = Limpiar(QuitarComillas(p(idxTipo)))
        If idxSrv >= 0 And idxSrv <= UBound(p) Then srvTxt = Limpiar(QuitarComillas(p(idxSrv)))
        If idxReg >= 0 And idxReg <= UBound(p) Then regTxt = NormalizarRegion(QuitarComillas(p(idxReg)))
        If Len(regTxt) = 0 And Len(codSip) > 0 Then regTxt = RegionDesdeCodigoSip(codSip)
        If idxT >= 0 And idxT <= UBound(p) Then tarea = Limpiar(QuitarComillas(p(idxT)))
        If Len(tarea) = 0 And idxF >= 0 And idxF <= UBound(p) Then tarea = Limpiar(QuitarComillas(p(idxF)))
        If idxEnc >= 0 And idxEnc <= UBound(p) Then encTxt = Limpiar(QuitarComillas(p(idxEnc)))
        If idxE >= 0 And idxE <= UBound(p) Then estT = UCase$(QuitarComillas(p(idxE)))
        If idxIni >= 0 And idxIni <= UBound(p) Then fIni = QuitarComillas(p(idxIni))
        If idxFin >= 0 And idxFin <= UBound(p) Then fFin = QuitarComillas(p(idxFin))
        If idxDEsp >= 0 And idxDEsp <= UBound(p) Then dEsp = QuitarComillas(p(idxDEsp))
        If idxObs >= 0 And idxObs <= UBound(p) Then obsTxt = Limpiar(QuitarComillas(p(idxObs)))
        If idxSt >= 0 And idxSt <= UBound(p) Then stProy = UCase$(Trim$(QuitarComillas(p(idxSt))))
        If idxFci >= 0 And idxFci <= UBound(p) Then fciTxt = Trim$(QuitarComillas(p(idxFci)))
        If idxMci >= 0 And idxMci <= UBound(p) Then mciTxt = Trim$(QuitarComillas(p(idxMci)))

        If (Len(idSip) > 0 Or Len(codSip) > 0) And Len(tarea) > 0 Then
            outC(E_PROYECTO) = codSip
            outC(E_TAREA) = tarea
            outC(E_SERVICIO) = srvTxt
            outC(E_CLIENTE) = cliTxt
            outC(E_TIPO) = tipoTxt
            outC(E_REGION) = regTxt
            outC(E_INICIO) = fIni                           ' fecha_inicio de BANDEJA = Inicio fase
            outC(E_OBS) = obsTxt
            outC(E_ENCARGADO) = encTxt
            outC(E_ID_SIP) = idSip
            outC(E_INI_PROY) = fIni                         ' Respaldo si Inicio proyecto está vacío
            outC(E_ESTATUS_TAREA) = estT                    ' Estrictamente ESTATUS_TAREA (nunca STATUS)
            outC(E_FIN_PROY) = IIf(estT = "C", fFin, "")
            outC(E_DIAS_ESPERA) = dEsp
            outC(E_FIN_FASE) = ""                           ' No pisar Fin fase de aprovisionamientos manuales
            outC(E_ORIGEN_MODO) = "BANDEJA"
            outC(E_STATUS_PROY) = stProy
            outC(E_FECHA_CIERRE_ING) = fciTxt
            outC(E_MES_CIERRE_ING) = mciTxt
            ParsearLineaSipDirecta = Join(outC, vbTab)
        End If
        Exit Function
    End If

    ' 2) Formato tabla BDD SIP+ fases_sip (14 cols):
    '    0:id | 1:PROYECTO_ID | 2:TAREA_ID | 3:DEPARTAMENTO_ID | 4:NOMBRE_FASE | 5:NOMBRE_TAREA |
    '    6:ESTATUS_TAREA | 7:FECHA_INICIO | 8:FECHA_FIN | 9:FECHA_REGISTRO | 10:DIAS_EN_ESPERA | ...
    esBdd14 = (tieneHdrBdd And Not esHdrBandeja And colsBdd(0) >= 0 And colsBdd(7) >= 0)
    If Not tieneHdrBdd And UBound(p) >= 9 Then
        If EsSoloDigitos(QuitarComillas(p(0))) And EsSoloDigitos(QuitarComillas(p(1))) And EsSoloDigitos(QuitarComillas(p(2))) Then
            esBdd14 = True
        End If
    End If

    If esBdd14 Then
        If tieneHdrBdd Then
            idxP = colsBdd(0): idxF = colsBdd(6): idxT = colsBdd(7): idxE = colsBdd(9)
            idxIni = colsBdd(10): idxFin = colsBdd(11): idxFecReg = colsBdd(12): idxDEsp = colsBdd(13): idxDep = colsBdd(15)
            idxSt = colsBdd(16): idxFci = colsBdd(17): idxMci = colsBdd(18)
        Else
            idxP = 1: idxDep = 3: idxF = 4: idxT = 5: idxE = 6: idxIni = 7: idxFin = 8: idxFecReg = 9: idxDEsp = 10
            If UBound(p) >= 12 Then idxSt = 12
        End If

        If idxDep >= 0 Then
            If idxDep <= UBound(p) Then depTxt = Trim$(QuitarComillas(p(idxDep))) Else depTxt = ""
            If depTxt <> "1140" Then
                ParsearLineaSipDirecta = "__SKIP_DEP__"
                Exit Function
            End If
        End If

        If idxP >= 0 And idxP <= UBound(p) Then idSip = ExtraerIdSip(QuitarComillas(p(idxP)))
        If idxT >= 0 And idxT <= UBound(p) Then tarea = QuitarComillas(p(idxT))
        If Len(tarea) = 0 And idxF >= 0 And idxF <= UBound(p) Then tarea = QuitarComillas(p(idxF))
        If idxE >= 0 And idxE <= UBound(p) Then estT = UCase$(QuitarComillas(p(idxE)))
        If idxIni >= 0 And idxIni <= UBound(p) Then fIni = QuitarComillas(p(idxIni))
        If idxFin >= 0 And idxFin <= UBound(p) Then fFin = QuitarComillas(p(idxFin))
        If idxFecReg >= 0 And idxFecReg <= UBound(p) Then fReg = QuitarComillas(p(idxFecReg))
        If idxDEsp >= 0 And idxDEsp <= UBound(p) Then dEsp = QuitarComillas(p(idxDEsp))
        If idxSt >= 0 And idxSt <= UBound(p) Then stProy = UCase$(Trim$(QuitarComillas(p(idxSt))))
        If idxFci >= 0 And idxFci <= UBound(p) Then fciTxt = Trim$(QuitarComillas(p(idxFci)))
        If idxMci >= 0 And idxMci <= UBound(p) Then mciTxt = Trim$(QuitarComillas(p(idxMci)))

        If Len(idSip) > 0 And Len(tarea) > 0 Then
            outC(E_PROYECTO) = ""
            outC(E_TAREA) = tarea
            outC(E_INICIO) = fIni                           ' FECHA_INICIO (tarea) -> Inicio fase (si estaba vacío)
            outC(E_ID_SIP) = idSip
            outC(E_INI_PROY) = IIf(Len(fReg) > 0, fReg, fIni) ' FECHA_REGISTRO -> Inicio proyecto global
            outC(E_ESTATUS_TAREA) = estT
            outC(E_FIN_PROY) = IIf(estT = "C", fFin, "")    ' FECHA_FIN -> Fin proyecto solo si C
            outC(E_DIAS_ESPERA) = dEsp                      ' DIAS_EN_ESPERA (índice 10)
            outC(E_FIN_FASE) = ""                           ' Modo 2 nunca llena Fin fase
            outC(E_ORIGEN_MODO) = "BDD"
            outC(E_STATUS_PROY) = stProy
            outC(E_FECHA_CIERRE_ING) = fciTxt
            outC(E_MES_CIERRE_ING) = mciTxt
            ParsearLineaSipDirecta = Join(outC, vbTab)
        End If
        Exit Function
    End If

    ' 3) Lista rápida 2-6 columnas: ID SIP+ [Tab/;] Tarea [Tab/; Inicio fase opcional] [Tab/; Fin fase opcional]
    If UBound(p) >= 1 And UBound(p) <= 5 Then
        If EsSoloDigitos(QuitarComillas(p(0))) And Not EsSoloDigitos(QuitarComillas(p(1))) Then
            idSip = QuitarComillas(p(0))
            tarea = QuitarComillas(p(1))
            If Len(tarea) > 0 Then
                outC(E_PROYECTO) = ""
                outC(E_TAREA) = tarea
                outC(E_ID_SIP) = idSip
                If UBound(p) >= 2 Then
                    If VarType(ConvertirFecha(QuitarComillas(p(2)))) = vbDate Then
                        outC(E_INICIO) = QuitarComillas(p(2))
                    End If
                End If
                If UBound(p) >= 3 Then
                    If VarType(ConvertirFecha(QuitarComillas(p(3)))) = vbDate Then
                        outC(E_FIN_FASE) = QuitarComillas(p(3))
                    End If
                End If
                outC(E_ORIGEN_MODO) = "RAP"
                ParsearLineaSipDirecta = Join(outC, vbTab)
            End If
        End If
    End If
End Function

Private Function ArmarRegistros(ByVal texto As String, ByRef registros() As String, _
                                Optional ByRef cIgnDepto As Long = 0) As Long
    Dim lineas() As String, i As Long, n As Long, l As String, lt As String
    Dim hParts() As String, j As Long, hKey As String, regDirecto As String, sepH As String
    Dim colsBdd(0 To 18) As Long, tieneHdrBdd As Boolean, esHdrBandeja As Boolean, modoDirecto As Boolean
    If Len(texto) = 0 Then Exit Function
    texto = Replace(texto, vbCrLf, vbLf)
    texto = Replace(texto, vbCr, vbLf)
    lineas = Split(texto, vbLf)
    ReDim registros(0 To UBound(lineas))
    For j = 0 To 18: colsBdd(j) = -1: Next

    For i = 0 To UBound(lineas)
        l = Replace(lineas(i), ChrW(160), " ")
        If Len(Trim$(Replace(l, vbTab, ""))) > 0 Then
            lt = QuitarTabsIniciales(l)
            If EsEncabezadoBdd(lt) Then
                sepH = IIf(InStr(lt, vbTab) > 0, vbTab, ";")
                hParts = Split(lt, sepH)
                For j = 0 To 18: colsBdd(j) = -1: Next
                For j = 0 To UBound(hParts)
                    hKey = UCase$(SinAcentos(QuitarComillas(hParts(j))))
                    Select Case hKey
                        Case "PROYECTO_ID": colsBdd(0) = j
                        Case "CODIGO_SIP": colsBdd(1) = j
                        Case "CLIENTE": colsBdd(2) = j
                        Case "TIPO": colsBdd(3) = j
                        Case "LOB", "SERVICIO": colsBdd(4) = j
                        Case "REGION": colsBdd(5) = j
                        Case "NOMBRE_FASE": colsBdd(6) = j
                        Case "NOMBRE_TAREA": colsBdd(7) = j
                        Case "ENCARGADO_PROVISION", "ENCARGADO": colsBdd(8) = j
                        Case "ESTATUS_TAREA": colsBdd(9) = j
                        Case "FECHA_INICIO": colsBdd(10) = j
                        Case "FECHA_FIN": colsBdd(11) = j
                        Case "FECHA_REGISTRO": colsBdd(12) = j
                        Case "DIAS_EN_ESPERA": colsBdd(13) = j
                        Case "OBSERVACIONES": colsBdd(14) = j
                        Case "DEPARTAMENTO_ID": colsBdd(15) = j
                        Case "STATUS": colsBdd(16) = j
                        Case "FECHA_CIERRE_ING": colsBdd(17) = j
                        Case "MES_CIERRE_ING": colsBdd(18) = j
                    End Select
                Next
                tieneHdrBdd = True
                esHdrBandeja = (colsBdd(1) >= 0 Or colsBdd(2) >= 0 Or colsBdd(3) >= 0 Or colsBdd(4) >= 0 Or colsBdd(8) >= 0)
                modoDirecto = True
            ElseIf Not tieneHdrBdd And EmpiezaConCodigo(lt) Then
                registros(n) = lt
                n = n + 1
                modoDirecto = False
            Else
                regDirecto = ParsearLineaSipDirecta(lt, colsBdd, tieneHdrBdd, esHdrBandeja)
                If regDirecto = "__SKIP_DEP__" Then
                    cIgnDepto = cIgnDepto + 1
                    modoDirecto = True
                ElseIf Len(regDirecto) > 0 Then
                    registros(n) = regDirecto
                    n = n + 1
                    modoDirecto = True
                ElseIf n > 0 And Not modoDirecto Then
                    If Not EsEncabezado(lt) Then registros(n - 1) = registros(n - 1) & " " & lt
                End If
            End If
        End If
    Next
    ArmarRegistros = n
End Function

' Si las Observaciones traían tabulaciones o saltos de línea, los campos se corren hacia la
' derecha. El texto de los botones de la página ("ManejarAsignar Encargado Tarea") marca el
' final real de la fila: lo que está justo antes es el Encargado y todo lo que sobra entre
' Progreso y Encargado se une a las Observaciones.
Private Sub AlinearCampos(ByRef campos() As String)
    Dim u As Long, i As Long, ancla As Long, obs As String, nuevo() As String, origModo As String
    If UBound(campos) >= E_ORIGEN_MODO Then
        origModo = UCase$(Trim$(campos(E_ORIGEN_MODO)))
        If origModo = "BDD" Or origModo = "BANDEJA" Or origModo = "RAP" Or origModo = "MANUAL" Then Exit Sub
    End If
    If E_ENCARGADO <> E_OBS + 1 Then Exit Sub
    u = UBound(campos)
    ancla = -1
    For i = u To E_ENCARGADO + 1 Step -1
        If InStr(1, campos(i), "asignar", vbTextCompare) > 0 Then
            ancla = i
            Exit For
        End If
    Next
    If ancla <= E_ENCARGADO + 1 Then Exit Sub        ' Sin ancla o la fila ya está bien alineada
    obs = campos(E_OBS)
    For i = E_OBS + 1 To ancla - 2
        obs = obs & " " & campos(i)
    Next
    ReDim nuevo(0 To E_ENCARGADO)
    For i = 0 To E_OBS - 1
        nuevo(i) = campos(i)
    Next
    nuevo(E_OBS) = obs
    nuevo(E_ENCARGADO) = campos(ancla - 1)
    campos = nuevo
End Sub

' Un encargado válido es un nombre de persona: sin números y de largo razonable.
Private Function EncargadoValido(ByVal s As String) As Boolean
    Dim u As String
    s = Trim$(s)
    u = UCase$(SinAcentos(s))
    If Len(s) = 0 Then
        EncargadoValido = True
    ElseIf u = "NULL" Or u = "N/A" Or u = "NA" Or u = "NONE" Or u = "NINGUNO" Or _
           u = "TRUE" Or u = "FALSE" Or u = "-" Or u = "--" Or _
           InStr(1, u, "SIN ASIGNAR", vbBinaryCompare) > 0 Or _
           InStr(1, u, "POR ASIGNAR", vbBinaryCompare) > 0 Then
        EncargadoValido = False
    ElseIf Len(s) > 40 Or s Like "*[0-9]*" Or UBound(Split(s, " ")) > 5 Then
        EncargadoValido = False
    Else
        EncargadoValido = True
    End If
End Function

Private Function ConstruirMapaRecursos() As Object
    Dim d As Object, recs As Variant, idx As Long, kNorm As String
    Set d = NuevoDic()
    recs = LeerRecursos()
    If IsArray(recs) Then
        For idx = LBound(recs) To UBound(recs)
            kNorm = SinAcentos(LCase$(Trim$(CStr(recs(idx)))))
            If Len(kNorm) > 0 And Not d.Exists(kNorm) Then d(kNorm) = CStr(recs(idx))
        Next
    End If
    Set ConstruirMapaRecursos = d
End Function

Private Function MapaRecursosProvision() As Object
    If mRecMapa Is Nothing Then Set mRecMapa = ConstruirMapaRecursos()
    Set MapaRecursosProvision = mRecMapa
End Function

Private Function EsRecursoProvisionOBlanco(ByVal encargado As String) As Boolean
    Dim e As String, d As Object
    e = SinAcentos(LCase$(Trim$(Replace(encargado, ChrW(160), " "))))
    Do While InStr(1, e, "  ", vbBinaryCompare) > 0
        e = Replace(e, "  ", " ")
    Loop
    If Len(e) = 0 Or e = "(en blanco)" Or e = "(sin especialista / sip+)" Then
        EsRecursoProvisionOBlanco = True
        Exit Function
    End If
    Select Case e
        Case "antony fernandez", "anthony fernandez", "aury galan", "tulio valdez", "tulio valdes", "jose camacaro"
            EsRecursoProvisionOBlanco = True
            Exit Function
    End Select
    Set d = MapaRecursosProvision()
    EsRecursoProvisionOBlanco = d.Exists(e)
End Function

Private Function NormalizarEncargado(ByVal s As String, Optional ByVal dRec As Object = Nothing) As String
    Dim kNorm As String
    s = Limpiar(s)
    If Len(s) = 0 Then Exit Function
    If InStr(1, s, "asignar", vbTextCompare) > 0 Or InStr(1, s, "manejar", vbTextCompare) > 0 Then Exit Function
    If Not EncargadoValido(s) Then Exit Function
    If dRec Is Nothing Then Set dRec = ConstruirMapaRecursos()
    kNorm = SinAcentos(LCase$(s))
    If dRec.Exists(kNorm) Then
        NormalizarEncargado = CStr(dRec(kNorm))
    ElseIf StrComp(s, UCase$(s), vbBinaryCompare) = 0 Or StrComp(s, LCase$(s), vbBinaryCompare) = 0 Then
        NormalizarEncargado = StrConv(s, vbProperCase)
    Else
        NormalizarEncargado = s
    End If
End Function

' Corrige casos ya cargados cuyo Encargado es en realidad texto de Observaciones:
' lo devuelve a Observaciones, deja el Encargado vacío y, si estaba "En proceso" por
' ese motivo, lo regresa a "Por asignar". Devuelve cuántos corrigió.
Private Function SanearEncargados() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long, enc As String, ev As Boolean
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    ev = EventosOff()
    For i = 1 To n
        enc = Trim$(Txt(datos(i, C_ENCARGADO)))
        If Not EncargadoValido(enc) Then
            f = i + 1
            ws.Cells(f, C_OBS).Value = Trim$(Txt(datos(i, C_OBS)) & " " & enc)
            ws.Cells(f, C_ENCARGADO).Value = ""
            RegistrarHistorial ws.Cells(f, C_PROYECTO).Value, ws.Cells(f, C_TAREA).Value, "Corrección", _
                               datos(i, C_BANDEJA), datos(i, C_BANDEJA), "", "Texto movido de Encargado a Observaciones"
            ' Se mantiene en En proceso (resaltado como sin asignar)
            SanearEncargados = SanearEncargados + 1
        End If
    Next
    Application.EnableEvents = ev
End Function

Private Function QuitarTabsIniciales(ByVal l As String) As String
    Do While Left$(l, 1) = vbTab Or Left$(l, 1) = " "
        l = Mid$(l, 2)
    Loop
    QuitarTabsIniciales = l
End Function

' Código de proyecto: sin espacios, al menos dos "_" y termina en números (ej. PEPSI_CCS_792768).
Private Function EmpiezaConCodigo(ByVal l As String) As Boolean
    Dim primero As String, partes() As String, ult As String
    If Len(l) = 0 Then Exit Function
    primero = Trim$(Split(l, vbTab)(0))
    If Len(primero) = 0 Or InStr(primero, " ") > 0 Then Exit Function
    partes = Split(primero, "_")
    If UBound(partes) < 2 Then Exit Function
    ult = partes(UBound(partes))
    If Len(ult) = 0 Then Exit Function
    EmpiezaConCodigo = Not (ult Like "*[!0-9]*")
End Function

Private Function EsEncabezado(ByVal l As String) As Boolean
    EsEncabezado = (LCase$(Trim$(Split(l & vbTab, vbTab)(0))) = "proyecto")
End Function

Private Function Campo(ByRef campos() As String, ByVal i As Long) As String
    If i <= UBound(campos) Then Campo = campos(i)
End Function

' Quita espacios sobrantes y no separables, y corrige caracteres dañados.
Private Function Limpiar(ByVal s As String) As String
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Limpiar = CorregirTexto(s)
End Function

' Corrige las palabras más comunes que llegan con carácter dañado (U+FFFD o "?" intra-palabra).
Private Function CorregirTexto(ByVal s As String) As String
    Dim d As String
    d = ChrW(65533)
    If InStr(s, d) > 0 Then
        s = Replace(s, "Reingenier" & d & "a", "Reingeniería")
        s = Replace(s, "reingenier" & d & "a", "reingeniería")
        s = Replace(s, "REINGENIER" & d & "A", "REINGENIERÍA")
        s = Replace(s, "Dise" & d & "o", "Diseño")
        s = Replace(s, "dise" & d & "o", "diseño")
        s = Replace(s, "DISE" & d & "O", "DISEÑO")
        s = Replace(s, "Compa" & d & "ia", "Compañía")
        s = Replace(s, "Compa" & d & "ía", "Compañía")
        s = Replace(s, "COMPA" & d & "IA", "COMPAÑÍA")
        s = Replace(s, "Se" & d & "ora", "Señora")
        s = Replace(s, "SE" & d & "ORA", "SEÑORA")
        s = Replace(s, "Espa" & d & "a", "España")
        s = Replace(s, "ESPA" & d & "A", "ESPAÑA")
        s = Replace(s, "Kari" & d & "a", "Kariña")
        s = Replace(s, "KARI" & d & "A", "KARIÑA")
        s = Replace(s, "Electr" & d & "nico", "Electrónico")
        s = Replace(s, "ELECTR" & d & "NICO", "ELECTRÓNICO")
        s = Replace(s, "Corporaci" & d & "n", "Corporación")
        s = Replace(s, "CORPORACI" & d & "N", "CORPORACIÓN")
        s = Replace(s, "Migraci" & d & "n", "Migración")
        s = Replace(s, "migraci" & d & "n", "migración")
        s = Replace(s, "Instalaci" & d & "n", "Instalación")
        s = Replace(s, "Modificaci" & d & "n", "Modificación")
        s = Replace(s, "Desinstalaci" & d & "n", "Desinstalación")
        s = Replace(s, "Desincorporaci" & d & "n", "Desincorporación")
        s = Replace(s, "Configuraci" & d & "n", "Configuración")
        s = Replace(s, "Ampliaci" & d & "n", "Ampliación")
        s = Replace(s, "Sustituci" & d & "n", "Sustitución")
        s = Replace(s, "Optimizaci" & d & "n", "Optimización")
        s = Replace(s, "Comunicaci" & d & "n", "Comunicación")
        s = Replace(s, "Tecnolog" & d & "a", "Tecnología")
        s = Replace(s, "L" & d & "nea", "Línea")
        s = Replace(s, "ci" & d & "n", "ción")
        s = Replace(s, "si" & d & "n", "sión")
        s = Replace(s, "gi" & d & "n", "gión")
        s = Replace(s, "CI" & d & "N", "CIÓN")
        s = Replace(s, "SI" & d & "N", "SIÓN")
        s = Replace(s, "GI" & d & "N", "GIÓN")
        s = Replace(s, "l" & d & "gica", "lógica")
        s = Replace(s, "f" & d & "nica", "fónica")
        s = Replace(s, "d" & d & "a", "día")
    End If
    If InStr(s, "?") > 0 Then
        s = Replace(s, "Reingenieria de Dise?o", "Reingeniería de Diseño")
        s = Replace(s, "Reingenier?a de Dise?o", "Reingeniería de Diseño")
        s = Replace(s, "Reingenier?a", "Reingeniería")
        s = Replace(s, "reingenier?a", "reingeniería")
        s = Replace(s, "Dise?o", "Diseño")
        s = Replace(s, "DISE?O", "DISEÑO")
        s = Replace(s, "dise?o", "diseño")
        s = Replace(s, "COMPA??A", "COMPAÑÍA")
        s = Replace(s, "COMPA?IA", "COMPAÑÍA")
        s = Replace(s, "COMPA?ÍA", "COMPAÑÍA")
        s = Replace(s, "Compa?ia", "Compañía")
        s = Replace(s, "Compa?ía", "Compañía")
        s = Replace(s, "ELECTR??NICO", "ELECTRÓNICO")
        s = Replace(s, "ELECTR?NICO", "ELECTRÓNICO")
        s = Replace(s, "Electr??nico", "Electrónico")
        s = Replace(s, "Electr?nico", "Electrónico")
        s = Replace(s, "CORPORACI??N", "CORPORACIÓN")
        s = Replace(s, "CORPORACI?N", "CORPORACIÓN")
        s = Replace(s, "Corporaci??n", "Corporación")
        s = Replace(s, "Corporaci?n", "Corporación")
        s = Replace(s, "ESPA??A", "ESPAÑA")
        s = Replace(s, "ESPA?A", "ESPAÑA")
        s = Replace(s, "Espa??a", "España")
        s = Replace(s, "Espa?a", "España")
        s = Replace(s, "SE??ORA", "SEÑORA")
        s = Replace(s, "SE?ORA", "SEÑORA")
        s = Replace(s, "Se?ora", "Señora")
        s = Replace(s, "KARI?A", "KARIÑA")
        s = Replace(s, "Kari?a", "Kariña")
        s = Replace(s, "migraci??n", "migración")
        s = Replace(s, "migraci?n", "migración")
        s = Replace(s, "Migraci??n", "Migración")
        s = Replace(s, "Migraci?n", "Migración")
    End If
    CorregirTexto = s
End Function

' Quita acentos (el texto debe venir en minúsculas).
Private Function SinAcentos(ByVal s As String) As String
    s = Replace(s, "á", "a"): s = Replace(s, "à", "a"): s = Replace(s, "ä", "a"): s = Replace(s, "â", "a")
    s = Replace(s, "é", "e"): s = Replace(s, "è", "e"): s = Replace(s, "ë", "e"): s = Replace(s, "ê", "e")
    s = Replace(s, "í", "i"): s = Replace(s, "ì", "i"): s = Replace(s, "ï", "i"): s = Replace(s, "î", "i")
    s = Replace(s, "ó", "o"): s = Replace(s, "ò", "o"): s = Replace(s, "ö", "o"): s = Replace(s, "ô", "o")
    s = Replace(s, "ú", "u"): s = Replace(s, "ù", "u"): s = Replace(s, "ü", "u"): s = Replace(s, "û", "u")
    s = Replace(s, "ñ", "n")
    SinAcentos = s
End Function

' "Esqueleto" del texto: solo consonantes y números, sin acentos ni signos.
' Así "Migración", "Migracion" y "Migraci?n" (carácter dañado) se reconocen igual.
Private Function Esqueleto(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    s = SinAcentos(LCase$(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[b-df-hj-np-tv-z0-9]" Then r = r & ch
    Next
    Esqueleto = r
End Function

' Convierte dd/mm/aaaa en fecha sin confundir día y mes.
Private Function ConvertirFecha(ByVal s As String) As Variant
    Dim p() As String, y As Long
    s = Trim$(Replace(Replace(s, "-", "/"), "T", " "))
    If Len(s) = 0 Then
        ConvertirFecha = Empty
        Exit Function
    End If
    ConvertirFecha = s
    p = Split(Split(s, " ")(0), "/")
    If UBound(p) = 2 Then
        If IsNumeric(p(0)) And IsNumeric(p(1)) And IsNumeric(p(2)) Then
            On Error Resume Next
            If Len(p(0)) = 4 Then
                ConvertirFecha = DateSerial(CLng(p(0)), CLng(p(1)), CLng(p(2)))
            Else
                y = CLng(p(2))
                If y < 100 Then y = y + 2000
                ConvertirFecha = DateSerial(y, CLng(p(1)), CLng(p(0)))
            End If
            On Error GoTo 0
        End If
    End If
End Function

'==============================================================================
'  CONFIGURACIÓN (hoja Config)
'==============================================================================

' Devuelve las fases: (0) nombre, (1) esqueleto del texto para reconocer,
' (2) categoría, (3) acción, (4) código de categoría, (5) esqueleto del nombre exacto.
Private Function LeerFases() As Variant
    Dim ws As Worksheet, r As Long, ultF As Long, n As Long, idx As Long, res() As Variant, txtClave As String
    Set ws = Hoja(HOJA_CONFIG)
    ultF = UltimaFila(ws, 4)
    If ultF < 2 Then Exit Function
    For r = 2 To ultF
        If Len(Trim$(Txt(ws.Cells(r, 4).Value))) > 0 Then n = n + 1
    Next
    If n = 0 Then Exit Function
    ReDim res(0 To n - 1)
    idx = 0
    For r = 2 To ultF
        If Len(Trim$(Txt(ws.Cells(r, 4).Value))) > 0 Then
            txtClave = Trim$(Txt(ws.Cells(r, 5).Value))
            If Len(txtClave) = 0 Then txtClave = Txt(ws.Cells(r, 4).Value)
            res(idx) = Array(Txt(ws.Cells(r, 4).Value), Esqueleto(txtClave), Txt(ws.Cells(r, 6).Value), _
                             Txt(ws.Cells(r, 7).Value), CodigoCategoria(Txt(ws.Cells(r, 6).Value)), _
                             Esqueleto(Txt(ws.Cells(r, 4).Value)))
            idx = idx + 1
        End If
    Next
    LeerFases = res
End Function

Private Function CodigoCategoria(ByVal cat As String) As String
    Dim s As String
    s = SinAcentos(LCase$(cat))
    If InStr(s, "pregunta") > 0 Then
        CodigoCategoria = "PREG"
    ElseIf InStr(s, "avanzar") > 0 Or InStr(s, "no requiere") > 0 Then
        CodigoCategoria = "AVZ"
    ElseIf InStr(s, "provision") > 0 Then
        CodigoCategoria = "PROV"
    Else
        CodigoCategoria = "REV"
    End If
End Function

' Busca primero coincidencia exacta (nombre oficial o texto clave) y luego parcial por palabra clave.
' Evita colisiones entre "Requiere Provision?" vs "Ejecucion Provision" o "Requiere Desincorporacion..." vs "Desinscorporacion...".
Private Function BuscarFase(ByVal fases As Variant, ByVal tarea As String) As Long
    Dim i As Long, esq As String
    BuscarFase = -1
    If Not IsArray(fases) Then Exit Function
    esq = Esqueleto(tarea)
    If Len(esq) = 0 Then Exit Function
    For i = 0 To UBound(fases)
        If UBound(fases(i)) >= 5 Then
            If fases(i)(5) = esq Then
                BuscarFase = i
                Exit Function
            End If
        End If
        If Len(fases(i)(1)) > 0 Then
            If fases(i)(1) = esq Then
                BuscarFase = i
                Exit Function
            End If
        End If
    Next
    For i = 0 To UBound(fases)
        If Len(fases(i)(1)) > 0 Then
            If InStr(esq, fases(i)(1)) > 0 Then
                BuscarFase = i
                Exit Function
            End If
        End If
    Next
End Function

' V47: busca si el campo Tipo menciona alguna fase de "Avanzar fase" (antes "No requiere provisión").
Private Function BuscarFaseDescarte(ByVal fases As Variant, ByVal texto As String) As Long
    Dim i As Long, esq As String
    BuscarFaseDescarte = -1
    If Not IsArray(fases) Then Exit Function
    esq = Esqueleto(texto)
    If Len(esq) = 0 Then Exit Function
    For i = 0 To UBound(fases)
        If (fases(i)(4) = "AVZ" Or fases(i)(4) = "NRP") And Len(fases(i)(1)) > 0 Then
            If InStr(esq, fases(i)(1)) > 0 Then
                BuscarFaseDescarte = i
                Exit Function
            End If
        End If
    Next
End Function

' V54: La regla de Tipo no Core envía a Avanzar fase SOLO casos cerrados (C).
' Los casos abiertos (A) con esa condición se rescatan a Casos Abiertos para revisarlos y avanzarlos en color cian.
Private Function ReclasificarPorTipo() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, idx As Long, f As Long
    Dim fases As Variant, b As String, tipo As String
    Dim dHasEjec As Object, pKeyRt As String, estRt As String, destRt As String, tRt As String
    fases = LeerFases()
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    Set dHasEjec = NuevoDic()
    For i = 1 To n
        pKeyRt = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
        If Len(pKeyRt) > 0 And EsFaseEjecucionProvision(Txt(datos(i, C_TAREA))) Then dHasEjec(pKeyRt) = True
    Next
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        estRt = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
        tipo = Txt(datos(i, C_TIPO))
        tRt = Txt(datos(i, C_TAREA))
        idx = BuscarFaseDescarte(fases, tipo)
        If idx >= 0 Then
            f = i + 1
            If estRt = "C" And (b = B_POR_ASIGNAR Or b = B_EN_PROCESO) Then
                MoverProyecto f, B_AVANZAR, "Reclasificado por el campo Tipo (Cerrado C)"
                ReclasificarPorTipo = ReclasificarPorTipo + 1
            ElseIf estRt = "A" And b = B_AVANZAR And Txt(datos(i, C_TIPO_CIERRE)) <> "Avanzada manualmente" Then
                pKeyRt = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
                If EsFaseCoreProvision(tRt) Or EsFaseMonitoreo(tRt) Or _
                   (EsFasePreguntaProvision(tRt) And (Len(pKeyRt) = 0 Or Not dHasEjec.Exists(pKeyRt))) Then
                    destRt = IIf(Len(Trim$(Txt(datos(i, C_DIAS_ESPERA)))) > 0, B_ESPERA, B_EN_PROCESO)
                    MoverProyecto f, destRt, "Rescatado a Casos Abiertos (revisar y avanzar en cian)"
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                    ws.Cells(f, C_FIN_PROY).ClearContents
                    ReclasificarPorTipo = ReclasificarPorTipo + 1
                End If
            End If
        End If
    Next
End Function


' Normaliza texto a minúsculas sin acentos dejando solo letras y números separados por un espacio,
' rodeado de espacios al inicio y final para coincidencias exactas de palabra (evita "alcaldia" -> "ldi").
Private Function NormalizarTokens(ByVal texto As String) As String
    Dim s As String, i As Long, ch As String, res As String, prevSp As Boolean
    s = SinAcentos(LCase$(texto))
    prevSp = True
    res = " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            res = res & ch
            prevSp = False
        ElseIf Not prevSp Then
            res = res & " "
            prevSp = True
        End If
    Next
    If Right$(res, 1) <> " " Then res = res & " "
    NormalizarTokens = res
End Function

' Detecta en Observaciones (y Tipo) proyectos que NO pasan por Provisión aunque tengan fase de Provisión:
'   1) LDI / Troncal internacional / Larga distancia internacional.
'   2) Migración de servicios de red / Migración de tarjeta / Migración de servicios entre SAR M y SAR 8
'      o entre puertos de tarjetas en equipos SAR.
' Devuelve el motivo de descarte o "" si sí corresponde a Provisión.
Private Function MotivoDescarteObservaciones(ByVal obsTxt As String, Optional ByVal tipoTxt As String = "", _
                                             Optional ByVal srvTxt As String = "") As String
    Dim s As String, tTipo As String, tSrv As String, esMigr As Boolean, esTipoMigr As Boolean
    Dim tieneSarM As Boolean, tieneSar8 As Boolean, tienePuerto As Boolean
    Dim tieneLdi As Boolean, esNegLdi As Boolean, esProvReal As Boolean

    s = NormalizarTokens(obsTxt)
    If s = " " Then Exit Function
    tTipo = NormalizarTokens(tipoTxt)
    tSrv = NormalizarTokens(srvTxt)

    ' 1) LDI / Troncal internacional:
    '    - "troncal(es) internacional(es)" siempre se descarta.
    '    - "ldi" / "larga distancia internacional" SOLO se descarta si es un requerimiento exclusivamente LDI;
    '      NO se descarta cuando es una instalación/migración real (ej. MIG-CPA a Troncal SIP con sesiones/extensiones/cabecera
    '      que adicionalmente indica "Requiere LDI" o "con Servicio LDI", ni cuando dice "sin LDI" / "no requiere LDI").
    If InStr(1, s, " troncal internacional ", vbBinaryCompare) > 0 Or _
       InStr(1, s, " troncales internacionales ", vbBinaryCompare) > 0 Then
        MotivoDescarteObservaciones = "Observaciones (LDI / Troncal internacional): Esta fase no pasa por Provisión."
        Exit Function
    End If

    tieneLdi = (InStr(1, s, " ldi ", vbBinaryCompare) > 0) Or _
               (InStr(1, s, " larga distancia internacional ", vbBinaryCompare) > 0)
    If tieneLdi Then
        esNegLdi = (InStr(1, s, " sin ldi ", vbBinaryCompare) > 0) Or _
                   (InStr(1, s, " no ldi ", vbBinaryCompare) > 0) Or _
                   (InStr(1, s, " no requiere ldi ", vbBinaryCompare) > 0) Or _
                   (InStr(1, s, " ldi no ", vbBinaryCompare) > 0) Or _
                   (InStr(1, s, " sin servicio ldi ", vbBinaryCompare) > 0)
        esProvReal = (InStr(1, tTipo, " instalacion ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " mig cpa ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " migracion cpa ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " migracion de cpa ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " troncal sip ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " trocal sip ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " sesiones ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " extensiones ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " cabecera ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " cabeceras ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " ancho de banda ", vbBinaryCompare) > 0) Or _
                     (InStr(1, tTipo, " ancho de banda ", vbBinaryCompare) > 0) Or _
                     (InStr(1, s, " ampliacion ", vbBinaryCompare) > 0) Or _
                     (InStr(1, tSrv, " internet dedicado ", vbBinaryCompare) > 0) Or _
                     (InStr(1, tSrv, " mpls ", vbBinaryCompare) > 0)
        If Not esNegLdi And Not esProvReal Then
            MotivoDescarteObservaciones = "Observaciones (LDI / Troncal internacional): Esta fase no pasa por Provisión."
            Exit Function
        End If
    End If

    ' 2) Migración de servicios de red / tarjeta / equipos SAR (no afecta "MIG_CPA a Troncal SIP" ni ampliaciones)
    esMigr = (InStr(1, s, " migr", vbBinaryCompare) > 0) Or _
             (InStr(1, s, " mudar ", vbBinaryCompare) > 0) Or _
             (InStr(1, s, " mudanza ", vbBinaryCompare) > 0) Or _
             (InStr(1, s, " cambio de tarjeta ", vbBinaryCompare) > 0) Or _
             (InStr(1, s, " reubicacion de tarjeta ", vbBinaryCompare) > 0)
    esTipoMigr = (InStr(1, tTipo, " migr", vbBinaryCompare) > 0)

    If esMigr Or esTipoMigr Then
        ' 2a) Frase explícita de migración de servicios de red
        If InStr(1, s, " servicios de red ", vbBinaryCompare) > 0 Or _
           InStr(1, s, " servicio de red ", vbBinaryCompare) > 0 Then
            MotivoDescarteObservaciones = "Observaciones (Migración de servicios de red): Esta fase no pasa por Provisión."
            Exit Function
        End If

        ' 2b) Migración o cambio de tarjeta (ej. tarjeta 1/3 -> tarjeta 1/1)
        If InStr(1, s, " tarjeta ", vbBinaryCompare) > 0 Or _
           InStr(1, s, " tarjetas ", vbBinaryCompare) > 0 Then
            MotivoDescarteObservaciones = "Observaciones (Migración de tarjeta): Esta fase no pasa por Provisión."
            Exit Function
        End If

        ' 2c) Migración entre SAR M y SAR 8 (ej. "del SAR M al SAR 8", "SARM01 ... SAR801")
        tieneSarM = (InStr(1, s, " sar m ", vbBinaryCompare) > 0) Or (InStr(1, s, " sarm", vbBinaryCompare) > 0)
        tieneSar8 = (InStr(1, s, " sar 8 ", vbBinaryCompare) > 0) Or (InStr(1, s, " sar8", vbBinaryCompare) > 0)
        If tieneSarM And tieneSar8 Then
            MotivoDescarteObservaciones = "Observaciones (Migración SAR M a SAR 8): Esta fase no pasa por Provisión."
            Exit Function
        End If

        ' 2d) Migración de puertos en equipos SAR
        tienePuerto = (InStr(1, s, " puerto ", vbBinaryCompare) > 0) Or (InStr(1, s, " puertos ", vbBinaryCompare) > 0)
        If tienePuerto And (tieneSar8 Or tieneSarM) Then
            MotivoDescarteObservaciones = "Observaciones (Migración de puertos/equipo SAR): Esta fase no pasa por Provisión."
            Exit Function
        End If
    End If
End Function

' V54: Las condicionales de Observaciones (LDI o Migración tarjeta/SAR) envían a Avanzar fase SOLO casos cerrados (C).
' Los casos abiertos (A) permanecen / regresan a Casos Abiertos resaltados en cian para revisión y avance manual.
Private Function ReclasificarPorObservaciones() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long
    Dim b As String, motivo As String, obsTok As String, fases As Variant, idxF As Long, dest As String
    Dim dHasEjec As Object, pKeyRo As String, estRo As String, tRo As String
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set mRecMapa = Nothing
    fases = LeerFases()
    Set ws = HojaBD
    Set dHasEjec = NuevoDic()
    For i = 1 To n
        pKeyRo = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
        If Len(pKeyRo) > 0 And EsFaseEjecucionProvision(Txt(datos(i, C_TAREA))) Then dHasEjec(pKeyRo) = True
    Next
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        estRo = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
        tRo = Txt(datos(i, C_TAREA))
        motivo = MotivoDescarteObservaciones(Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)))
        If b = B_POR_ASIGNAR Or b = B_EN_PROCESO Or b = B_ESPERA_CPE Or b = B_ESPERA Then
            If Len(motivo) > 0 And estRo = "C" Then
                f = i + 1
                MoverProyecto f, B_AVANZAR, motivo & " (Cerrado C)"
                ReclasificarPorObservaciones = ReclasificarPorObservaciones + 1
            End If
        ElseIf b = B_AVANZAR And estRo = "A" And Txt(datos(i, C_TIPO_CIERRE)) <> "Avanzada manualmente" Then
            pKeyRo = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
            If Len(motivo) > 0 Then
                If EsFaseCoreProvision(tRo) Or EsFaseMonitoreo(tRo) Or _
                   (EsFasePreguntaProvision(tRo) And (Len(pKeyRo) = 0 Or Not dHasEjec.Exists(pKeyRo))) Then
                    f = i + 1
                    dest = IIf(Len(Trim$(Txt(datos(i, C_DIAS_ESPERA)))) > 0, B_ESPERA, B_EN_PROCESO)
                    MoverProyecto f, dest, "Rescatado a Casos Abiertos (revisar y avanzar en cian)"
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                    ws.Cells(f, C_FIN_PROY).ClearContents
                    ReclasificarPorObservaciones = ReclasificarPorObservaciones + 1
                End If
            Else
                obsTok = NormalizarTokens(Txt(datos(i, C_OBS)))
                If InStr(1, obsTok, " ldi ", vbBinaryCompare) > 0 And BuscarFaseDescarte(fases, Txt(datos(i, C_TIPO))) < 0 Then
                    f = i + 1
                    If Not NoRequiereSegCPE(f) Then
                        idxF = BuscarFase(fases, tRo)
                        If idxF >= 0 Then
                            If CStr(fases(idxF)(4)) = "PROV" Or CStr(fases(idxF)(4)) = "PREG" Then
                                If EsFasePreguntaCPE(tRo) Or EsFasePreguntaRouterCP(tRo) Then
                                    dest = B_ESPERA_CPE
                                Else
                                    dest = B_EN_PROCESO
                                End If
                                MoverProyecto f, dest, "Rescatado de Avanzar fase (falso positivo LDI en instalación/Troncal SIP)"
                                ReclasificarPorObservaciones = ReclasificarPorObservaciones + 1
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next
End Function

' Fecha oficial de corte para fases (editable en Config!L14; por defecto 01/11/2026):
' toda fase abierta o cerrada antes de esta fecha no se toma en cuenta.
' FECHA_REGISTRO (Inicio proyecto) puede ser de cualquier fecha.
Private Function FechaCorteFases() As Date
    Dim v As Variant
    If ExisteHoja(HOJA_CONFIG) Then
        v = Hoja(HOJA_CONFIG).Range("L14").Value
        If VarType(v) = vbDate Then
            FechaCorteFases = Int(v)
            Exit Function
        ElseIf Len(Trim$(Txt(v))) > 0 Then
            v = ConvertirFecha(Txt(v))
            If VarType(v) = vbDate Then
                FechaCorteFases = Int(v)
                Exit Function
            End If
        End If
    End If
    FechaCorteFases = DateSerial(2026, 11, 1)
End Function

' Evalúa si una fase cumple el corte >= 01/11/2026 usando FECHA_INICIO y FECHA_FIN:
'   - Si está cerrada (tiene FECHA_FIN): requiere FECHA_FIN >= 01/11/2026.
'   - Si está abierta (sin FECHA_FIN): requiere FECHA_INICIO >= 01/11/2026.
'   - Si viene de la BDD tabular (esDesdeBdd=True) y no tiene ninguna de las dos fechas, se descarta.
'   - FECHA_REGISTRO nunca restringe el ingreso.
Private Function CumpleCorteNoviembre(ByVal vIniFase As Variant, ByVal vFinFase As Variant, _
                                      Optional ByVal esDesdeBdd As Boolean = False) As Boolean
    Dim corte As Date
    corte = FechaCorteFases()
    If VarType(vFinFase) = vbDate Then
        CumpleCorteNoviembre = (Int(vFinFase) >= corte)
    ElseIf VarType(vIniFase) = vbDate Then
        CumpleCorteNoviembre = (Int(vIniFase) >= corte)
    Else
        CumpleCorteNoviembre = Not esDesdeBdd
    End If
End Function

' Elimina de BD_Proyectos toda fase abierta cuya Fecha inicio sea < 01/11/2026
' y toda fase cerrada cuya Fecha cierre sea < 01/11/2026 (nunca filtra por Inicio proyecto / FECHA_REGISTRO).
Private Function DepurarAnterioresANoviembre() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, ev As Boolean, filtros As Variant
    Dim corte As Date, b As String, vIni As Variant, vFin As Variant, eliminar As Boolean
    Dim aDel() As Long, nDel As Long, clvU As String, idSip As String, clvIdU As String
    Set ws = HojaBD
    ev = EventosOff()
    filtros = GuardarYQuitarFiltros(ws)
    datos = LeerBD(n)
    If n = 0 Then
        RestaurarFiltros ws, ws.Range("A1").Resize(1, N_COLS_BD), filtros
        Application.EnableEvents = ev
        Exit Function
    End If

    AsegurarDicEliminadosBD
    corte = FechaCorteFases()
    ReDim aDel(1 To n)

    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        vIni = datos(i, C_INICIO)
        vFin = FechaCierreEfectiva(datos, i)
        eliminar = False
        If b = B_RESUELTOS Or b = B_REVISADOS Or b = B_CERRADO_SIP Then
            If VarType(vFin) = vbDate Then
                If Int(vFin) < corte Then eliminar = True
            ElseIf VarType(vIni) = vbDate Then
                If Int(vIni) < corte Then eliminar = True
            End If
        ElseIf b = B_AVANZAR And VarType(vFin) = vbDate Then
            If Int(vFin) < corte Then eliminar = True
        Else
            If VarType(vIni) = vbDate Then
                If Int(vIni) < corte Then eliminar = True
            ElseIf VarType(datos(i, C_FIN_PROY)) = vbDate Then
                If Int(datos(i, C_FIN_PROY)) < corte Then eliminar = True
            ElseIf Len(Trim$(Txt(datos(i, C_ESTATUS_TAREA)))) > 0 And VarType(datos(i, C_INI_PROY)) = vbDate Then
                If Int(datos(i, C_INI_PROY)) < corte Then eliminar = True
            End If
        End If
        If eliminar Then
            clvU = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
            If Len(clvU) > 0 Then mDeletedRecordKeys(clvU) = True
            idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            If Len(idSip) > 0 Then
                clvIdU = UCase$(idSip & "|" & Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA)))))
                mDeletedRecordKeys(clvIdU) = True
            End If
            nDel = nDel + 1
            aDel(nDel) = i + 1
        End If
    Next

    If nDel > 0 Then
        EliminarFilasEnLote ws, aDel, nDel
        mCambiosNube = True
    End If

    RestaurarFiltros ws, ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFila(ws, C_CLAVE), N_COLS_BD)), filtros
    Application.EnableEvents = ev
    DepurarAnterioresANoviembre = nDel
End Function

' Purga automáticamente de BD_Proyectos cualquier registro en "Avanzar fase" cuyo Estatus_Tarea no sea "A" ni "C".
Private Function PurgarAvanzarEstatusInvalido() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, ev As Boolean, filtros As Variant
    Dim aDel() As Long, nDel As Long, estU As String, clvU As String, idSip As String, clvIdU As String
    Set ws = HojaBD
    ev = EventosOff()
    filtros = GuardarYQuitarFiltros(ws)
    datos = LeerBD(n)
    If n = 0 Then
        RestaurarFiltros ws, ws.Range("A1").Resize(1, N_COLS_BD), filtros
        Application.EnableEvents = ev
        Exit Function
    End If
    AsegurarDicEliminadosBD
    ReDim aDel(1 To n)
    For i = 1 To n
        If Txt(datos(i, C_BANDEJA)) = B_AVANZAR Then
            estU = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
            If estU <> "A" And estU <> "C" Then
                clvU = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                If Len(clvU) > 0 Then mDeletedRecordKeys(clvU) = True
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                If Len(idSip) > 0 Then
                    clvIdU = UCase$(idSip & "|" & Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA)))))
                    mDeletedRecordKeys(clvIdU) = True
                End If
                nDel = nDel + 1
                aDel(nDel) = i + 1
            End If
        End If
    Next
    If nDel > 0 Then
        EliminarFilasEnLote ws, aDel, nDel
        mCambiosNube = True
    End If
    RestaurarFiltros ws, ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFila(ws, C_CLAVE), N_COLS_BD)), filtros
    Application.EnableEvents = ev
    PurgarAvanzarEstatusInvalido = nDel
End Function

' Macro pública (Alt+F8 -> DepurarFasesAntesNoviembre): elimina de BD_Proyectos las fases abiertas o cerradas
' antes del 01/11/2026 (respetando cualquier FECHA_REGISTRO / Inicio proyecto).
Public Sub DepurarFasesAntesNoviembre()
    Dim nDel As Long
    IniciarEventos
    nDel = DepurarAnterioresANoviembre()
    If nDel > 0 Then RefrescarTodo True
    MsgBox "Depuración por corte >= " & Format$(FechaCorteFases(), "dd/mm/yyyy") & " terminada:" & vbCrLf & vbCrLf & _
           "• Fases anteriores al corte eliminadas: " & nDel & vbCrLf & _
           "(La columna Inicio proyecto / FECHA_REGISTRO se respeta sin restricción de fecha.)", _
           vbInformation, "Corte de Fases"
End Sub

' En V53: las fases de Monitoreo con Estatus A van a Casos Abiertos/Dashboard (SLA);
' las cerradas (C) van a "Avanzar fase" (sin tocar casos ya Aprovisionados, Revisados o Cerrado en SIP+).
Private Function ReclasificarMonitoreo() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long, b As String
    Dim estM As String, destM As String
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        If EsFaseMonitoreo(Txt(datos(i, C_TAREA))) Then
            estM = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
            f = i + 1
            If estM = "C" Then
                If EsBandejaAbierta(b) Or b = B_CERRADO_SIP Then
                    MoverProyecto f, B_AVANZAR, "Fase de Monitoreo cerrada (C) -> Avanzar fase"
                    ReclasificarMonitoreo = ReclasificarMonitoreo + 1
                End If
            ElseIf estM = "A" And b = B_AVANZAR And Txt(datos(i, C_TIPO_CIERRE)) <> "Avanzada manualmente" Then
                If Len(Trim$(Txt(datos(i, C_DIAS_ESPERA)))) > 0 Then destM = B_ESPERA Else destM = B_EN_PROCESO
                MoverProyecto f, destM, "Fase de Monitoreo abierta (A) -> Casos Abiertos (SLA)"
                ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                ws.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                ws.Cells(f, C_FIN_PROY).ClearContents
                ReclasificarMonitoreo = ReclasificarMonitoreo + 1
            ElseIf b = B_POR_ASIGNAR Then
                MoverProyecto f, B_EN_PROCESO, "Fase de Monitoreo abierta -> En proceso (SLA)"
                ReclasificarMonitoreo = ReclasificarMonitoreo + 1
            End If
        End If
    Next
End Function

' ---- Preguntas de Provisión (pueden quedar abiertas en Casos Abiertos, pero NO cuentan como actividad) ----
Private Function EsFasePreguntaProvision(ByVal tarea As String) As Boolean
    EsFasePreguntaProvision = (Esqueleto(tarea) = Esqueleto("Requiere Provision?"))
End Function

Private Function EsFasePreguntaCPE(ByVal tarea As String) As Boolean
    Dim esq As String
    esq = Esqueleto(tarea)
    EsFasePreguntaCPE = (InStr(esq, Esqueleto("Requiere configurar CPE")) > 0) Or _
                        (InStr(esq, Esqueleto("Requiere configura CPE")) > 0) Or _
                        (InStr(esq, Esqueleto("Requiere seguridad CPE")) > 0)
End Function

Private Function EsFasePreguntaRouterCP(ByVal tarea As String) As Boolean
    Dim esq As String
    esq = Esqueleto(tarea)
    EsFasePreguntaRouterCP = (InStr(esq, Esqueleto("Requiere configurar router CP")) > 0) Or _
                             (InStr(esq, Esqueleto("Requiere configura router CP")) > 0)
End Function

Private Function EsTipoReingenieria(ByVal tipo As String) As Boolean
    EsTipoReingenieria = (InStr(1, SinAcentos(LCase$(Trim$(Replace(tipo, ChrW(160), " ")))), "reingenier", vbBinaryCompare) > 0)
End Function

Private Function EsFasePreguntaDesinc(ByVal tarea As String) As Boolean
    Dim s As String, esq As String
    s = SinAcentos(LCase$(Trim$(Replace(tarea, ChrW(160), " "))))
    If InStr(1, s, "tx", vbBinaryCompare) > 0 Then Exit Function
    esq = Esqueleto(tarea)
    EsFasePreguntaDesinc = (esq = Esqueleto("Requiere Desincorporacion de los Recursos Anteriores?")) Or _
                           (esq = Esqueleto("Requiere Desinscorporacion de los Recursos Anteriores?")) Or _
                           (esq = Esqueleto("Requiere Desincorporacion de Recursos Anteriores?")) Or _
                           (esq = Esqueleto("Requiere Desinscorporacion de Recursos Anteriores?"))
End Function

Private Function EsFasePreguntaCore(ByVal tarea As String) As Boolean
    EsFasePreguntaCore = EsFasePreguntaProvision(tarea) Or _
                         EsFasePreguntaCPE(tarea) Or _
                         EsFasePreguntaRouterCP(tarea) Or _
                         EsFasePreguntaDesinc(tarea)
End Function

' ---- 5 Fases Core de Provisión (las únicas que cuentan en TTM 15d, Dashboard y Conciliación) ----
Private Function EsFaseAnalisisAcceso(ByVal tarea As String) As Boolean
    EsFaseAnalisisAcceso = (Esqueleto(tarea) = Esqueleto("Analisis Provision Acceso"))
End Function

Private Function EsFaseEjecucionProvision(ByVal tarea As String) As Boolean
    Dim esq As String
    esq = Esqueleto(tarea)
    EsFaseEjecucionProvision = (esq = Esqueleto("Ejecucion Provision")) Or _
                               (esq = Esqueleto("AEjecucion Provision"))
End Function

Private Function EsFaseConfiguraCPE(ByVal tarea As String) As Boolean
    Dim esq As String
    esq = Esqueleto(tarea)
    EsFaseConfiguraCPE = (esq = Esqueleto("Configura CPE")) Or _
                         (esq = Esqueleto("Configurar CPE")) Or _
                         (esq = Esqueleto("Instalacion o configuracion remota de CPE"))
End Function

Private Function EsFaseConfigurarRouterCP(ByVal tarea As String) As Boolean
    Dim esq As String
    esq = Esqueleto(tarea)
    EsFaseConfigurarRouterCP = (esq = Esqueleto("Configurar Router CP")) Or _
                               (esq = Esqueleto("Configura Router CP"))
End Function

Private Function EsFaseDesincRecursos(ByVal tarea As String) As Boolean
    Dim s As String, esq As String
    s = SinAcentos(LCase$(Trim$(Replace(tarea, ChrW(160), " "))))
    If InStr(1, s, "tx", vbBinaryCompare) > 0 Then Exit Function
    esq = Esqueleto(tarea)
    EsFaseDesincRecursos = (esq = Esqueleto("Desinscorporacion de los Recursos Anteriores")) Or _
                           (esq = Esqueleto("Desincorporacion de los Recursos Anteriores")) Or _
                           (esq = Esqueleto("Desinscorporacion de Recursos Anteriores")) Or _
                           (esq = Esqueleto("Desincorporacion de Recursos Anteriores"))
End Function

Private Function EsFaseDesincRedReing(ByVal tarea As String) As Boolean
    Dim s As String, esq As String
    s = SinAcentos(LCase$(Trim$(Replace(tarea, ChrW(160), " "))))
    If InStr(1, s, "tx", vbBinaryCompare) > 0 Or _
       InStr(1, s, "bdu", vbBinaryCompare) > 0 Or _
       InStr(1, s, "monitoreo", vbBinaryCompare) > 0 Then Exit Function
    esq = Esqueleto(tarea)
    EsFaseDesincRedReing = (esq = Esqueleto("Desincorporacion de Recursos de Red")) Or _
                           (esq = Esqueleto("Desinscorporacion de Recursos de Red"))
End Function

Private Function EsFaseActualizarBDD(ByVal tarea As String) As Boolean
    Dim esq As String
    esq = Esqueleto(tarea)
    EsFaseActualizarBDD = (esq = Esqueleto("Actualizar BDD, Plantilla Flotante y Diagrama del Servicio")) Or _
                          (esq = Esqueleto("Actualizar BDD, Plantilla Flotante y Diagrama"))
End Function

' V61: Fases de checklist de provisión (si están abiertas van a Casos Abiertos / Cartera Abierta).
Private Function EsFaseChecklist(ByVal tarea As String) As Boolean
    Dim s As String
    s = SinAcentos(LCase$(Trim$(tarea)))
    EsFaseChecklist = (InStr(1, s, "levantamiento check list", vbBinaryCompare) > 0) Or _
                      (InStr(1, s, "levantamiento checklist", vbBinaryCompare) > 0)
End Function

' V61: Cierre comercial del proyecto en SIP+ (STATUS=C, FECHA_CIERRE_ING válida o MES_CIERRE_ING lleno).
Private Function EsProyectoCerradoComercial(ByVal statusProy As String, ByVal vFci As Variant, ByVal mesCierreIng As String) As Boolean
    Dim st As String
    st = UCase$(Trim$(statusProy))
    If st = "C" Then
        EsProyectoCerradoComercial = True
    ElseIf VarType(vFci) = vbDate Then
        EsProyectoCerradoComercial = True
    ElseIf Len(Trim$(mesCierreIng)) > 0 Then
        EsProyectoCerradoComercial = True
    End If
End Function

' V61: Detecta tareas detenidas/en espera en SIP+ (BANDEJA usa STATUS=E + ESTATUS_TAREA=D).
Private Function EsEstatusEsperaSIP(ByVal estTarea As String, ByVal statusProy As String) As Boolean
    Dim estU As String, stU As String
    estU = UCase$(Trim$(estTarea))
    stU = UCase$(Trim$(statusProy))
    If stU = "E" And (estU = "D" Or estU = "A") Then EsEstatusEsperaSIP = True
End Function

Private Function FechaCorteEsperaE() As Date
    FechaCorteEsperaE = DateSerial(2026, 11, 2)
End Function

' V61: Fases de provisión elegibles para entrar a En espera cuando STATUS=E (excluye descartes no-provisión).
Private Function EsFaseProvisionEspera(ByVal tarea As String) As Boolean
    EsFaseProvisionEspera = EsFaseCoreProvision(tarea) Or _
                            EsFasePreguntaCore(tarea) Or _
                            EsFaseMonitoreo(tarea) Or _
                            EsFaseChecklist(tarea) Or _
                            EsFaseDesincRedReing(tarea)
End Function

Private Function EsFaseCoreProvision(ByVal tarea As String) As Boolean
    EsFaseCoreProvision = EsFaseAnalisisAcceso(tarea) Or _
                          EsFaseEjecucionProvision(tarea) Or _
                          EsFaseConfiguraCPE(tarea) Or _
                          EsFaseConfigurarRouterCP(tarea) Or _
                          EsFaseDesincRecursos(tarea) Or _
                          EsFaseActualizarBDD(tarea)
End Function

Private Function FaseCoreDePregunta(ByVal tarea As String) As String
    If EsFasePreguntaProvision(tarea) Then
        FaseCoreDePregunta = TAREA_EJECUCION_OFICIAL
    ElseIf EsFasePreguntaCPE(tarea) Then
        FaseCoreDePregunta = TAREA_CONFIG_CPE_OFICIAL
    ElseIf EsFasePreguntaRouterCP(tarea) Then
        FaseCoreDePregunta = TAREA_CONFIG_ROUTER_OFICIAL
    ElseIf EsFasePreguntaDesinc(tarea) Then
        FaseCoreDePregunta = TAREA_DESINC_OFICIAL
    End If
End Function

Private Function FasePreguntaDeCore(ByVal tarea As String) As String
    Dim esq As String
    esq = Esqueleto(NormalizarTareaOficial(tarea))
    If esq = Esqueleto(TAREA_EJECUCION_OFICIAL) Then
        FasePreguntaDeCore = TAREA_PROV_OFICIAL
    ElseIf esq = Esqueleto(TAREA_CONFIG_CPE_OFICIAL) Then
        FasePreguntaDeCore = TAREA_CPE_OFICIAL
    ElseIf esq = Esqueleto(TAREA_CONFIG_ROUTER_OFICIAL) Then
        FasePreguntaDeCore = TAREA_ROUTER_CP_OFICIAL
    ElseIf esq = Esqueleto(TAREA_DESINC_OFICIAL) Then
        FasePreguntaDeCore = TAREA_PREG_DESINC_OFICIAL
    End If
End Function

Private Function EsBandejaAbierta(ByVal b As String) As Boolean
    EsBandejaAbierta = (b = B_EN_PROCESO Or b = B_POR_ASIGNAR Or b = B_ESPERA Or b = B_ESPERA_CPE)
End Function

Private Function EsCargaManual(ByVal tipoCierre As String) As Boolean
    EsCargaManual = (InStr(1, SinAcentos(LCase$(Trim$(tipoCierre))), "carga manual", vbBinaryCompare) > 0)
End Function

Private Function EsServicioTroncalSIP(ByVal servicio As String) As Boolean
    Dim s As String
    s = SinAcentos(LCase$(Trim$(Replace(servicio, ChrW(160), " "))))
    EsServicioTroncalSIP = (InStr(1, s, "troncal", vbBinaryCompare) > 0)
End Function

Private Function EsFaseSegCpeCore(ByVal tarea As String) As Boolean
    EsFaseSegCpeCore = EsFaseConfiguraCPE(tarea) Or EsFaseConfigurarRouterCP(tarea)
End Function

Private Function EsFaseSoloCPE(ByVal tarea As String) As Boolean
    EsFaseSoloCPE = EsFasePreguntaCPE(tarea) Or EsFaseConfiguraCPE(tarea)
End Function

Private Function EsFaseRouterCP(ByVal tarea As String) As Boolean
    EsFaseRouterCP = EsFasePreguntaRouterCP(tarea) Or EsFaseConfigurarRouterCP(tarea)
End Function

Private Function EsFaseCPE(ByVal tarea As String) As Boolean
    EsFaseCPE = EsFaseSoloCPE(tarea) Or EsFaseRouterCP(tarea)
End Function

Private Function EsFaseProvision(ByVal tarea As String) As Boolean
    EsFaseProvision = EsFaseEjecucionProvision(tarea)
End Function

Private Function EsCpeCotizadoSi(ByVal vCpe As Variant) As Boolean
    EsCpeCotizadoSi = (SinAcentos(LCase$(Trim$(Txt(vCpe)))) = "si")
End Function

' Detecta cualquier fase de Monitoreo (Requiere Monitoreo?, Provision Monitoreo, Servicio Monitoreado por Telefonica?,
' Desincorporacion en herramientas de Monitoreo, etc.) -> todas van a "Avanzar fase".
Private Function EsFaseMonitoreo(ByVal tarea As String) As Boolean
    Dim s As String
    s = SinAcentos(LCase$(Trim$(tarea)))
    EsFaseMonitoreo = (InStr(1, s, "monitoreo", vbBinaryCompare) > 0) Or _
                      (InStr(1, s, "monitoreado", vbBinaryCompare) > 0)
End Function

' V54: Indica si una fase abierta se resalta en cian/turquesa en Casos Abiertos ("Solo revisar y avanzar fase"):
' Monitoreo abierto + condicionales de Observaciones (LDI/Migración tarjeta-SAR) + Tipo operativo no Core.
Private Function EsSoloRevisarYAvanzar(ByVal tarea As String, ByVal obsTxt As String, _
                                       ByVal tipoTxt As String, ByVal srvTxt As String, _
                                       Optional ByVal fases As Variant) As Boolean
    Dim fArr As Variant
    If EsFaseMonitoreo(tarea) Then
        EsSoloRevisarYAvanzar = True
        Exit Function
    End If
    If Len(MotivoDescarteObservaciones(obsTxt, tipoTxt, srvTxt)) > 0 Then
        EsSoloRevisarYAvanzar = True
        Exit Function
    End If
    If IsMissing(fases) Or Not IsArray(fases) Then fArr = LeerFases() Else fArr = fases
    If BuscarFaseDescarte(fArr, tipoTxt) >= 0 Then
        EsSoloRevisarYAvanzar = True
    End If
End Function

' V47: NO unifica fases distintas. Solo corrige mayúsculas, signos sobrantes (ej. "?Requiere...")
' o errores tipográficos menores manteniendo el nombre oficial exacto de SIP+.
Private Function NormalizarTareaOficial(ByVal tarea As String) As String
    If EsFaseAnalisisAcceso(tarea) Then
        NormalizarTareaOficial = TAREA_ANALISIS_OFICIAL
    ElseIf EsFaseEjecucionProvision(tarea) Then
        NormalizarTareaOficial = TAREA_EJECUCION_OFICIAL
    ElseIf EsFaseConfiguraCPE(tarea) Then
        NormalizarTareaOficial = TAREA_CONFIG_CPE_OFICIAL
    ElseIf EsFaseConfigurarRouterCP(tarea) Then
        NormalizarTareaOficial = TAREA_CONFIG_ROUTER_OFICIAL
    ElseIf EsFaseDesincRecursos(tarea) Then
        NormalizarTareaOficial = TAREA_DESINC_OFICIAL
    ElseIf EsFaseActualizarBDD(tarea) Then
        NormalizarTareaOficial = TAREA_ACT_BDD_OFICIAL
    ElseIf EsFasePreguntaProvision(tarea) Then
        NormalizarTareaOficial = TAREA_PROV_OFICIAL
    ElseIf EsFasePreguntaRouterCP(tarea) Then
        NormalizarTareaOficial = TAREA_ROUTER_CP_OFICIAL
    ElseIf EsFasePreguntaCPE(tarea) Then
        NormalizarTareaOficial = TAREA_CPE_OFICIAL
    ElseIf EsFasePreguntaDesinc(tarea) Then
        NormalizarTareaOficial = TAREA_PREG_DESINC_OFICIAL
    Else
        NormalizarTareaOficial = Trim$(tarea)
    End If
End Function

Private Function LeerRecursos() As Variant
    Dim ws As Worksheet, r As Long, n As Long, res() As String
    If Not ExisteHoja(HOJA_CONFIG) Then Exit Function
    Set ws = Hoja(HOJA_CONFIG)
    r = 2
    Do While Len(Trim$(Txt(ws.Cells(r, 1).Value))) > 0
        ReDim Preserve res(0 To n)
        res(n) = Trim$(Txt(ws.Cells(r, 1).Value))
        n = n + 1
        r = r + 1
    Loop
    If n > 0 Then LeerRecursos = res
End Function

Private Function LeerFeriados() As Object
    Dim ws As Worksheet, r As Long, v As Variant, fConv As Variant, dSer As Long, p As Long, q As Long, tmp As Long
    If Not mFeriados Is Nothing Then
        Set LeerFeriados = mFeriados
        Exit Function
    End If
    Set mFeriados = NuevoDic()
    mFerCount = 0
    Erase mFerArr
    If ExisteHoja(HOJA_CONFIG) Then
        Set ws = Hoja(HOJA_CONFIG)
        For r = 7 To 100
            v = ws.Cells(r, 9).Value
            dSer = 0
            If VarType(v) = vbDate Then
                dSer = CLng(Int(v))
            ElseIf Len(Trim$(Txt(v))) > 0 Then
                fConv = ConvertirFecha(Trim$(Txt(v)))
                If VarType(fConv) = vbDate Then dSer = CLng(Int(fConv))
            End If
            If dSer > 0 Then
                If Not mFeriados.Exists(CStr(dSer)) Then
                    mFeriados(CStr(dSer)) = True
                    If Weekday(CDate(dSer), vbMonday) <= 5 Then
                        mFerCount = mFerCount + 1
                        ReDim Preserve mFerArr(1 To mFerCount)
                        mFerArr(mFerCount) = dSer
                    End If
                End If
            End If
        Next
        ' Ordenar mFerArr ascendente para búsqueda rápida en memoria
        For p = 1 To mFerCount - 1
            For q = p + 1 To mFerCount
                If mFerArr(q) < mFerArr(p) Then
                    tmp = mFerArr(p): mFerArr(p) = mFerArr(q): mFerArr(q) = tmp
                End If
            Next
        Next
    End If
    Set LeerFeriados = mFeriados
End Function

' Día hábil = lunes a viernes que no figure en la tabla de Feriados de la hoja Config.
Private Function EsDiaHabil(ByVal d As Date) As Boolean
    Dim fer As Object
    d = Int(d)
    If Weekday(d, vbMonday) > 5 Then Exit Function
    Set fer = LeerFeriados()
    EsDiaHabil = Not fer.Exists(CStr(CLng(d)))
End Function

Private Function ProximoSeguimiento(ByVal desde As Date) As Date
    Dim dias As Long, ws As Worksheet, d As Date, n As Long
    Set ws = Hoja(HOJA_CONFIG)
    dias = Val(Txt(ws.Range("J2").Value))
    If dias <= 0 Then dias = 2
    ' Sábados, domingos y feriados de Config nunca cuentan como días hábiles
    d = Int(desde)
    Do While n < dias
        d = d + 1
        If EsDiaHabil(d) Then n = n + 1
    Loop
    ProximoSeguimiento = d
End Function

' Motor O(1) en memoria (mFerArr): cuenta días hábiles (lunes a viernes sin feriados VE)
' estrictamente después de "desde" hasta "hasta" inclusive.
Private Function DiasHabilesEntre(ByVal desde As Date, ByVal hasta As Date) As Long
    Dim d1 As Long, d2 As Long, tot As Long, sem As Long, remD As Long, k As Long, n As Long, i As Long
    d1 = CLng(Int(desde))
    d2 = CLng(Int(hasta))
    If d2 <= d1 Then Exit Function
    If mFeriados Is Nothing Then LeerFeriados
    tot = d2 - d1
    sem = tot \ 7
    remD = tot Mod 7
    n = sem * 5
    For k = 1 To remD
        If Weekday(CDate(d1 + k), vbMonday) <= 5 Then n = n + 1
    Next
    For i = 1 To mFerCount
        If mFerArr(i) > d2 Then Exit For
        If mFerArr(i) > d1 Then n = n - 1
    Next
    If n < 0 Then n = 0
    DiasHabilesEntre = n
End Function

' Convierte días calendario en espera (SIP+) a días hábiles usando el calendario VE de Config.
Private Function DiasHabilesEnEsperaCal(ByVal valCal As Long) As Long
    If valCal <= 0 Then Exit Function
    DiasHabilesEnEsperaCal = DiasHabilesEntre(Date - valCal, Date)
End Function

' Cuenta los días hábiles inclusivos entre "desde" y "hasta" (excluyendo fines de semana y feriados).
Private Function DiasHabilesMes(ByVal desde As Date, ByVal hasta As Date) As Long
    If Int(hasta) < Int(desde) Then Exit Function
    DiasHabilesMes = DiasHabilesEntre(Int(desde) - 1, Int(hasta))
End Function

' Suma n días hábiles (lunes a viernes, excluyendo feriados nacionales VE de Config) a "desde".
Private Function SumarDiasHabiles(ByVal desde As Date, ByVal nHabiles As Long) As Date
    Dim d As Date, n As Long
    d = Int(desde)
    If nHabiles <= 0 Then
        SumarDiasHabiles = d
        Exit Function
    End If
    Do While n < nHabiles
        d = d + 1
        If EsDiaHabil(d) Then n = n + 1
    Loop
    SumarDiasHabiles = d
End Function

' Fecha calendario exacta en que una fase cruza su límite hábil (TTM 15d si tarea="", o Target si fase ejecución).
Private Function FechaQuemaTTM(ByVal dIniRef As Date, ByVal diasPausa As Long, Optional ByVal tarea As String = "", Optional ByVal tipo As String = "") As Date
    Dim totDias As Long
    If Len(Trim$(tarea)) > 0 Then
        totDias = TargetDiasFase(tarea, tipo)
    Else
        totDias = TTM_DIAS_HABILES
    End If
    If totDias <= 0 Then totDias = TTM_DIAS_HABILES
    If diasPausa > 0 Then totDias = totDias + diasPausa
    FechaQuemaTTM = SumarDiasHabiles(Int(dIniRef), totDias)
End Function

' Lee los días hábiles de Target configurados en Config!Z2:Z7 (0:Analisis=2, 1:Ejecucion=3, 2:ConfigCPE=3, 3:RouterCP=2, 4:Desinc=2, 5:ActBDD=1).
Private Sub AsegurarCacheTargetSla()
    Dim wsCfg As Worksheet, defs As Variant, r As Long, vNum As Long
    If mTargetSlaLoaded Then Exit Sub
    defs = Array(2&, 3&, 3&, 2&, 2&, 1&)
    For r = 0 To 5
        mTargetSla(r) = CLng(defs(r))
    Next
    If ExisteHoja(HOJA_CONFIG) Then
        Set wsCfg = Hoja(HOJA_CONFIG)
        For r = 0 To 5
            If r < 5 Or EsFaseActualizarBDD(Txt(wsCfg.Cells(r + 2, 24).Value)) Then
                If IsNumeric(wsCfg.Cells(r + 2, 26).Value) And Len(Trim$(Txt(wsCfg.Cells(r + 2, 26).Value))) > 0 Then
                    vNum = CLng(Val(Replace(Trim$(Txt(wsCfg.Cells(r + 2, 26).Value)), ",", ".")))
                    If vNum > 0 Then mTargetSla(r) = vNum
                End If
            End If
        Next
    End If
    mTargetSlaLoaded = True
End Sub

' Target por fase: aplica SOLO a las 6 fases de ejecución Core (NO aplica a preguntas ni fases no Core).
' Retorna 0 cuando la tarea no es una fase de ejecución sujeta a Target.
Private Function TargetDiasFase(ByVal tarea As String, Optional ByVal tipo As String = "") As Long
    AsegurarCacheTargetSla
    If EsFaseAnalisisAcceso(tarea) Then
        TargetDiasFase = mTargetSla(0)
    ElseIf EsFaseEjecucionProvision(tarea) Then
        TargetDiasFase = mTargetSla(1)
    ElseIf EsFaseConfiguraCPE(tarea) Then
        TargetDiasFase = mTargetSla(2)
    ElseIf EsFaseConfigurarRouterCP(tarea) Then
        TargetDiasFase = mTargetSla(3)
    ElseIf EsFaseDesincRecursos(tarea) Or EsFaseDesincRedReing(tarea) Then
        If Len(Trim$(tipo)) = 0 Or EsTipoReingenieria(tipo) Then
            TargetDiasFase = mTargetSla(4)
        Else
            TargetDiasFase = 0
        End If
    ElseIf EsFaseActualizarBDD(tarea) Then
        TargetDiasFase = mTargetSla(5)
    Else
        TargetDiasFase = 0
    End If
End Function

' Fecha de inicio efectiva para Target por fase:
'   Prioridad 1: Inicio fase (caída en bandeja SIP+)
'   Prioridad 2: Inicio proyecto (FECHA_INICIO propia de la fila cuando llegó solo por Modo 2)
Private Function FechaInicioFaseTarget(ByRef datos As Variant, ByVal i As Long) As Variant
    If VarType(datos(i, C_INICIO)) = vbDate Then
        FechaInicioFaseTarget = Int(datos(i, C_INICIO))
    ElseIf VarType(datos(i, C_INI_PROY)) = vbDate Then
        FechaInicioFaseTarget = Int(datos(i, C_INI_PROY))
    End If
End Function

' Fecha de cierre unificada entre Dashboard, Historial_Mensual y Conciliación.
Private Function FechaCierreUnificada(ByRef datos As Variant, ByVal i As Long) As Variant
    Dim b As String, estU As String, vF As Variant
    b = Txt(datos(i, C_BANDEJA))
    estU = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
    If (estU = "C" Or b = B_CERRADO_SIP) And VarType(datos(i, C_FIN_PROY)) = vbDate Then
        FechaCierreUnificada = Int(datos(i, C_FIN_PROY))
    Else
        vF = FechaCierreEfectiva(datos, i)
        If VarType(vF) = vbDate Then FechaCierreUnificada = vF
    End If
End Function

' Criterio único de actividad cerrada conciliable (Core + Estatus_Tarea = C + recurso Provisión o en blanco + no cian + fecha cierre).
Private Function EsCerradaConciliable(ByRef datos As Variant, ByVal i As Long, _
                                      Optional ByVal dProyTipo As Object = Nothing, _
                                      Optional ByVal fases As Variant) As Boolean
    Dim b As String, estU As String, tNom As String, pKey As String, idxC As Long
    b = Txt(datos(i, C_BANDEJA))
    If b = B_AVANZAR Or EsBandejaAbierta(b) Then Exit Function
    estU = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
    If Len(estU) = 0 Then
        If b = B_CERRADO_SIP Then estU = "C" Else estU = "A"
    End If
    If estU <> "C" Then Exit Function
    If Not EsRecursoProvisionOBlanco(Txt(datos(i, C_ENCARGADO))) Then Exit Function
    tNom = Txt(datos(i, C_TAREA))
    If EsSoloRevisarYAvanzar(tNom, Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fases) Then Exit Function
    pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
    idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(i, C_TIPO)), dProyTipo, pKey)
    If idxC < 0 Then Exit Function
    EsCerradaConciliable = (VarType(FechaCierreUnificada(datos, i)) = vbDate)
End Function

' En V56, Dashboard Ejecutivo comparte exactamente el criterio unificado de cerradas conciliables (C).
Private Function EsCerradaDash(ByRef datos As Variant, ByVal i As Long, _
                               Optional ByVal dProyTipo As Object = Nothing, _
                               Optional ByVal fases As Variant) As Boolean
    EsCerradaDash = EsCerradaConciliable(datos, i, dProyTipo, fases)
End Function

' Mapa de eventos de Asignación en Bitacora_Eventos ocurridos exactamente en dRef.
Private Function ConstruirMapaEventosAsignacion(ByVal dRef As Date) As Object
    Dim d As Object, wsH As Worksheet, ultH As Long, evVals As Variant, r As Long
    Dim dtEv As Variant, acc As String, evProy As String, evTar As String, evEnc As String
    Dim idEv As String, tEsq As String, k1 As String, k2 As String
    Set d = NuevoDic()
    If ExisteHoja(HOJA_HIST) Then
        Set wsH = Hoja(HOJA_HIST)
        ultH = UltimaFila(wsH, 1)
        If ultH >= 2 Then
            evVals = wsH.Range(wsH.Cells(2, 1), wsH.Cells(ultH, 8)).Value
            For r = 1 To UBound(evVals, 1)
                dtEv = LeerFechaHoraCelda(evVals(r, 1))
                If VarType(dtEv) = vbDate Then
                    If Int(dtEv) = Int(dRef) Then
                        acc = SinAcentos(LCase$(Trim$(Txt(evVals(r, 4)))))
                        evEnc = Trim$(Txt(evVals(r, 7)))
                        If acc = "asignacion" And Len(evEnc) > 0 Then
                            evProy = Trim$(Txt(evVals(r, 2)))
                            evTar = Esqueleto(NormalizarTareaOficial(Txt(evVals(r, 3))))
                            idEv = ExtraerIdSip(evProy)
                            If Len(idEv) > 0 Then
                                k1 = UCase$(idEv & "|" & evTar)
                                d(k1) = True
                            End If
                            If Len(evProy) > 0 Then
                                k2 = UCase$(evProy & "|" & evTar)
                                d(k2) = True
                            End If
                        End If
                    End If
                End If
            Next
        End If
    End If
    Set ConstruirMapaEventosAsignacion = d
End Function

' Elegibilidad + prioridad de Asignadas del Día (V56):
'   0 = no elegible; 1 = pregunta elegible (Req. Prov? o Req. Desinc? Reingeniería); 2 = fase Core.
Private Function TipoElegibleAsignadasDelDia(ByRef datos As Variant, ByVal i As Long, _
                                             ByVal dProyTipo As Object, ByVal fases As Variant) As Long
    Dim enc As String, b As String, tNom As String, pKey As String, tipoEff As String, idxC As Long
    enc = Trim$(Txt(datos(i, C_ENCARGADO)))
    If Len(enc) = 0 Then Exit Function
    If Not EsRecursoProvisionOBlanco(enc) Then Exit Function
    b = Txt(datos(i, C_BANDEJA))
    If b = B_AVANZAR Or b = B_ESPERA Or b = B_ESPERA_CPE Or b = B_CERRADO_SIP Then Exit Function
    tNom = Txt(datos(i, C_TAREA))
    If EsFasePreguntaCPE(tNom) Or EsFasePreguntaRouterCP(tNom) Or EsFaseMonitoreo(tNom) Then Exit Function
    If EsSoloRevisarYAvanzar(tNom, Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fases) Then Exit Function
    pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
    idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(i, C_TIPO)), dProyTipo, pKey)
    If idxC >= 0 Then
        TipoElegibleAsignadasDelDia = 2
    ElseIf EsFasePreguntaProvision(tNom) Then
        TipoElegibleAsignadasDelDia = 1
    ElseIf EsFasePreguntaDesinc(tNom) Then
        tipoEff = Trim$(Txt(datos(i, C_TIPO)))
        If Len(tipoEff) = 0 And Len(pKey) > 0 And Not dProyTipo Is Nothing Then
            If dProyTipo.Exists(pKey) Then tipoEff = CStr(dProyTipo(pKey))
        End If
        If Len(tipoEff) = 0 Or EsTipoReingenieria(tipoEff) Then TipoElegibleAsignadasDelDia = 1
    End If
End Function

' Recolecta filas asignadas/atendidas en dRef deduplicando por proyecto (Core > Pregunta, Cerrada > Abierta).
' Retorna Diccionario pKey -> Array(0:idxBD, 1:prioTipo, 2:esDone, 3:encargado)
Private Function RecolectarAsignadasDelDia(ByRef datos As Variant, ByVal n As Long, ByVal dRef As Date, _
                                           ByVal dProyTipo As Object, ByVal fases As Variant) As Object
    Dim dRes As Object, dAsigEv As Object, i As Long, prioT As Long, b As String, tNom As String, enc As String
    Dim pKey As String, idSip As String, tEsq As String, kEv1 As String, kEv2 As String
    Dim esDone As Boolean, esMatch As Boolean, fRef As Variant, cur As Variant, tomar As Boolean
    Dim tsNew As Variant, tsCur As Variant, idxCur As Long
    Set dRes = NuevoDic()
    Set dAsigEv = ConstruirMapaEventosAsignacion(dRef)
    For i = 1 To n
        prioT = TipoElegibleAsignadasDelDia(datos, i, dProyTipo, fases)
        If prioT > 0 Then
            b = Txt(datos(i, C_BANDEJA))
            tNom = Txt(datos(i, C_TAREA))
            enc = Trim$(Txt(datos(i, C_ENCARGADO)))
            esDone = EsProvisionada(datos, i) Or EsCerradaConciliable(datos, i, dProyTipo, fases)
            esMatch = False
            If esDone Then
                fRef = FechaCierreEfectiva(datos, i)
                If VarType(fRef) <> vbDate Then fRef = FechaCierreUnificada(datos, i)
                If VarType(fRef) = vbDate Then
                    If Int(fRef) = Int(dRef) Then esMatch = True
                End If
            ElseIf b = B_EN_PROCESO Or b = B_POR_ASIGNAR Then
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                tEsq = Esqueleto(NormalizarTareaOficial(tNom))
                kEv1 = IIf(Len(idSip) > 0, UCase$(idSip & "|" & tEsq), "")
                kEv2 = UCase$(Trim$(Txt(datos(i, C_PROYECTO))) & "|" & tEsq)
                If (Len(kEv1) > 0 And dAsigEv.Exists(kEv1)) Or dAsigEv.Exists(kEv2) Then
                    esMatch = True
                Else
                    fRef = datos(i, C_INGRESO)
                    If VarType(fRef) <> vbDate Then fRef = datos(i, C_CARGA)
                    If VarType(fRef) = vbDate Then
                        If Int(fRef) = Int(dRef) Then esMatch = True
                    End If
                End If
            End If
            If esMatch Then
                pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
                If Len(pKey) = 0 Then pKey = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                If Not dRes.Exists(pKey) Then
                    dRes(pKey) = Array(i, prioT, esDone, enc)
                Else
                    cur = dRes(pKey)
                    tomar = False
                    If prioT > CLng(cur(1)) Then
                        tomar = True
                    ElseIf prioT = CLng(cur(1)) Then
                        If esDone And Not CBool(cur(2)) Then
                            tomar = True
                        ElseIf esDone = CBool(cur(2)) Then
                            idxCur = CLng(cur(0))
                            tsNew = LeerFechaHoraCelda(datos(i, C_ACTUALIZ))
                            tsCur = LeerFechaHoraCelda(datos(idxCur, C_ACTUALIZ))
                            If VarType(tsNew) = vbDate And VarType(tsCur) = vbDate Then
                                If CDbl(tsNew) > CDbl(tsCur) Then tomar = True
                            ElseIf VarType(tsNew) = vbDate And VarType(tsCur) <> vbDate Then
                                tomar = True
                            End If
                        End If
                    End If
                    If tomar Then dRes(pKey) = Array(i, prioT, esDone, enc)
                End If
            End If
        End If
    Next
    Set RecolectarAsignadasDelDia = dRes
End Function

' Fases abiertas cuyo TTM corre todos los días hábiles:
' cualquier caso en Casos Abiertos que no esté en Avanzar fase, cerrado ni pausado en En espera Cliente.
Private Function EsFaseAbiertaTTM(ByVal b As String) As Boolean
    Select Case b
        Case B_POR_ASIGNAR, B_EN_PROCESO, B_ESPERA_CPE
            EsFaseAbiertaTTM = True
    End Select
End Function

' Actualiza diariamente la columna dias_en_espera (+1 día por jornada transcurrida desde el último corte)
' para todos los casos que permanecen en "En espera Cliente" (B_ESPERA).
Private Sub ActualizarDiasEnEspera()
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, ev As Boolean
    Dim b As String, fRef As Date, delta As Long, curVal As Long, huboCambio As Boolean
    Dim colEsp() As Variant, colFAct() As Variant
    datos = LeerBD(n)
    If n = 0 Then Exit Sub
    Set ws = HojaBD
    ReDim colEsp(1 To n, 1 To 1)
    ReDim colFAct(1 To n, 1 To 1)
    For i = 1 To n
        colEsp(i, 1) = datos(i, C_DIAS_ESPERA)
        colFAct(i, 1) = datos(i, C_FECHA_ESPERA_ACT)
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            b = Txt(datos(i, C_BANDEJA))
            If b = B_ESPERA Then
                If VarType(datos(i, C_FECHA_ESPERA_ACT)) = vbDate Then
                    fRef = Int(datos(i, C_FECHA_ESPERA_ACT))
                ElseIf VarType(datos(i, C_INGRESO)) = vbDate Then
                    fRef = Int(datos(i, C_INGRESO))
                Else
                    fRef = Date
                End If
                delta = CLng(Date - fRef)
                If delta < 0 Then delta = 0
                If Len(Trim$(Txt(datos(i, C_DIAS_ESPERA)))) = 0 Then
                    colEsp(i, 1) = delta
                    colFAct(i, 1) = Date
                    huboCambio = True
                ElseIf delta > 0 Then
                    curVal = CLng(Val(Txt(datos(i, C_DIAS_ESPERA))))
                    colEsp(i, 1) = curVal + delta
                    colFAct(i, 1) = Date
                    huboCambio = True
                ElseIf VarType(datos(i, C_FECHA_ESPERA_ACT)) <> vbDate Then
                    colFAct(i, 1) = Date
                    huboCambio = True
                End If
            End If
        End If
    Next
    If huboCambio Then
        ev = EventosOff()
        ws.Cells(2, C_DIAS_ESPERA).Resize(n, 1).Value = colEsp
        ws.Cells(2, C_FECHA_ESPERA_ACT).Resize(n, 1).Value = colFAct
        Application.EnableEvents = ev
    End If
End Sub

' Recalcula Próximo seguimiento en días hábiles para casos actualmente en espera.
Private Sub RecalcularSeguimientosHabiles()
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, b As String, vUlt As Variant, ev As Boolean
    datos = LeerBD(n)
    If n = 0 Then Exit Sub
    Set ws = HojaBD
    ev = EventosOff()
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        If b = B_ESPERA Or b = B_ESPERA_CPE Then
            vUlt = datos(i, C_ULT_SEG)
            If VarType(vUlt) <> vbDate Then vUlt = datos(i, C_INGRESO)
            If VarType(vUlt) = vbDate Then
                ws.Cells(i + 1, C_PROX_SEG).Value = ProximoSeguimiento(Int(vUlt))
            End If
        End If
    Next
    Application.EnableEvents = ev
End Sub

' Calcula el texto de "Target" SOLO para fases de ejecución Core (desde Inicio fase o FECHA_INICIO propia).
' Las preguntas y fases no ejecutables devuelven "" (no afectan el Target).
Private Function CalcularTextoTargetFase(ByVal bandeja As String, ByVal vIniFase As Variant, _
                                           Optional ByVal vDiasPausa As Variant = 0, _
                                           Optional ByRef diasNetos As Long = -1, _
                                           Optional ByVal vFechaCierre As Variant = Empty, _
                                           Optional ByVal vMotivoEspera As Variant = "", _
                                           Optional ByVal tarea As String = "", _
                                           Optional ByVal tipo As String = "") As String
    Dim diasTot As Long, pausa As Long, fFin As Date, mot As String, sufD As String
    Dim slaLim As Long, quedan As Long, retraso As Long, dCons As Long
    diasNetos = -1
    If bandeja = B_AVANZAR Then Exit Function
    slaLim = TargetDiasFase(tarea, tipo)
    If slaLim <= 0 Then Exit Function
    If bandeja = B_ESPERA Then
        mot = NormalizarMotivoEspera(vMotivoEspera)
        If Len(mot) = 0 Then mot = "Cliente"
        CalcularTextoTargetFase = "En espera (" & mot & ")"
        Exit Function
    End If
    If VarType(vIniFase) <> vbDate Then Exit Function
    pausa = CLng(Val(Txt(vDiasPausa)))
    If pausa < 0 Then pausa = 0

    If bandeja = B_RESUELTOS Or bandeja = B_REVISADOS Or bandeja = B_CERRADO_SIP Then
        If VarType(vFechaCierre) = vbDate Then fFin = Int(vFechaCierre) Else fFin = Date
        diasTot = DiasHabilesEntre(Int(vIniFase), fFin)
        diasNetos = diasTot - pausa
        If diasNetos < 0 Then diasNetos = 0
        dCons = diasNetos + 1
        sufD = IIf(dCons = 1, " día)", " días)")
        If diasNetos >= slaLim Then
            CalcularTextoTargetFase = "Fuera de tiempo (" & dCons & sufD
        Else
            CalcularTextoTargetFase = "En tiempo (" & dCons & sufD
        End If
    ElseIf EsFaseAbiertaTTM(bandeja) Then
        fFin = Date
        diasTot = DiasHabilesEntre(Int(vIniFase), fFin)
        diasNetos = diasTot - pausa
        If diasNetos < 0 Then diasNetos = 0
        quedan = (slaLim - 1) - diasNetos
        If quedan >= 0 Then
            sufD = IIf(quedan = 1, " día)", " días)")
            CalcularTextoTargetFase = "En tiempo (Quedan " & quedan & sufD
        Else
            retraso = -quedan
            sufD = IIf(retraso = 1, " día retraso)", " días retraso)")
            CalcularTextoTargetFase = "Fuera de tiempo (" & retraso & sufD
        End If
    End If
End Function

' Calcula el texto de "TTM 15d" global del proyecto (desde Inicio proyecto FECHA_INICIO -> cierre/hoy, límite 15 d. háb.).
Private Function CalcularTextoTTM15(ByVal bandeja As String, ByVal vIniProy As Variant, _
                                    Optional ByVal vDiasPausa As Variant = 0, _
                                    Optional ByRef diasNetos As Long = -1, _
                                    Optional ByVal vFechaCierre As Variant = Empty, _
                                    Optional ByVal vMotivoEspera As Variant = "") As String
    Dim diasTot As Long, pausa As Long, fFin As Date, mot As String, sufD As String, sufS As String, quedan As Long
    diasNetos = -1
    If bandeja = B_AVANZAR Then Exit Function
    If bandeja = B_ESPERA Then
        mot = NormalizarMotivoEspera(vMotivoEspera)
        If Len(mot) = 0 Then mot = "Cliente"
        CalcularTextoTTM15 = "En espera (" & mot & ")"
        Exit Function
    End If
    If VarType(vIniProy) <> vbDate Then Exit Function
    pausa = CLng(Val(Txt(vDiasPausa)))
    If pausa < 0 Then pausa = 0

    If bandeja = B_RESUELTOS Or bandeja = B_REVISADOS Or bandeja = B_CERRADO_SIP Then
        If VarType(vFechaCierre) = vbDate Then fFin = Int(vFechaCierre) Else fFin = Date
        diasTot = DiasHabilesEntre(Int(vIniProy), fFin)
        diasNetos = diasTot - pausa
        If diasNetos < 0 Then diasNetos = 0
        sufD = IIf(diasNetos = 1, " día)", " días)")
        If diasNetos >= TTM_DIAS_HABILES Then
            CalcularTextoTTM15 = "Fuera de tiempo (" & diasNetos & sufD
        Else
            CalcularTextoTTM15 = "En tiempo (" & diasNetos & sufD
        End If
    ElseIf EsFaseAbiertaTTM(bandeja) Then
        fFin = Date
        diasTot = DiasHabilesEntre(Int(vIniProy), fFin)
        diasNetos = diasTot - pausa
        If diasNetos < 0 Then diasNetos = 0
        sufD = IIf(diasNetos = 1, " día)", " días)")
        sufS = IIf(diasNetos = 1, " día", " días")
        If diasNetos >= TTM_DIAS_HABILES Then
            CalcularTextoTTM15 = "Fuera de tiempo (" & diasNetos & sufD
        ElseIf diasNetos >= TTM_DIAS_HABILES - 3 Then
            quedan = TTM_DIAS_HABILES - diasNetos
            CalcularTextoTTM15 = "En tiempo (" & diasNetos & sufS & " · Quedan " & quedan & "d)"
        Else
            CalcularTextoTTM15 = "En tiempo (" & diasNetos & sufD
        End If
    End If
End Function

' Recalcula C_TTM15 (TTM 15d global proyecto) y C_TARGET (Target por fase ejecución) en BD_Proyectos.
Private Sub ActualizarTTM15()
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, txtTtm As String, txtTgt As String, ev As Boolean
    Dim colTtm() As Variant, colTgt() As Variant, chgTtm As Boolean, chgTgt As Boolean, vFinEff As Variant, vIniEff As Variant
    datos = LeerBD(n)
    If n = 0 Then Exit Sub
    Set ws = HojaBD
    mTargetSlaLoaded = False
    ReDim colTtm(1 To n, 1 To 1)
    ReDim colTgt(1 To n, 1 To 1)
    For i = 1 To n
        colTtm(i, 1) = datos(i, C_TTM15)
        colTgt(i, 1) = datos(i, C_TARGET)
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            vFinEff = FechaCierreUnificada(datos, i)
            txtTtm = CalcularTextoTTM15(Txt(datos(i, C_BANDEJA)), datos(i, C_INI_PROY), datos(i, C_DIAS_PAUSA), , vFinEff, datos(i, C_MOTIVO_ESPERA))
            If Txt(datos(i, C_TTM15)) <> txtTtm Then
                colTtm(i, 1) = txtTtm
                chgTtm = True
            End If
            vIniEff = FechaInicioFaseTarget(datos, i)
            txtTgt = CalcularTextoTargetFase(Txt(datos(i, C_BANDEJA)), vIniEff, datos(i, C_DIAS_PAUSA), , vFinEff, datos(i, C_MOTIVO_ESPERA), Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)))
            If Txt(datos(i, C_TARGET)) <> txtTgt Then
                colTgt(i, 1) = txtTgt
                chgTgt = True
            End If
        End If
    Next
    If chgTtm Or chgTgt Then
        ev = EventosOff()
        If chgTtm Then ws.Cells(2, C_TTM15).Resize(n, 1).Value = colTtm
        If chgTgt Then ws.Cells(2, C_TARGET).Resize(n, 1).Value = colTgt
        Application.EnableEvents = ev
    End If
End Sub

' Guarda la fecha Inicio proyecto (SIP+) en la fila editada y la propaga automáticamente
' a todas las demás fases que compartan el mismo código de proyecto.
Private Sub ActualizarInicioProyecto(ByVal fila As Long, ByVal valorRaw As Variant)
    Dim ws As Worksheet, proyKey As String, fechaConv As Variant, datos As Variant, n As Long, i As Long, ev As Boolean
    Set ws = HojaBD
    proyKey = ClaveProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value)
    If Len(proyKey) = 0 Then Exit Sub

    If IsEmpty(valorRaw) Or Len(Trim$(Txt(valorRaw))) = 0 Then
        fechaConv = Empty
    ElseIf VarType(valorRaw) = vbDate Then
        fechaConv = Int(valorRaw)
    Else
        fechaConv = ConvertirFecha(Trim$(Txt(valorRaw)))
        If VarType(fechaConv) <> vbDate Then
            MsgBox "Formato de fecha no válido en 'Inicio proyecto'. Use dd/mm/aaaa (por ejemplo 05/11/2026).", _
                   vbExclamation, "Inicio proyecto"
            Exit Sub
        End If
    End If

    ev = EventosOff()
    datos = LeerBD(n)
    For i = 1 To n
        If ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO)) = proyKey Then
            If IsEmpty(fechaConv) Then
                ws.Cells(i + 1, C_INI_PROY).ClearContents
            Else
                ws.Cells(i + 1, C_INI_PROY).Value = fechaConv
            End If
            ws.Cells(i + 1, C_ACTUALIZ).Value = Now
        End If
    Next
    Application.EnableEvents = ev
End Sub

Private Function SplitHashCsv(ByVal lin As String) As Variant
    Dim res() As String, nRes As Long, cap As Long, i As Long, nLen As Long
    Dim ch As String, enCom As Boolean, cur As String
    nLen = Len(lin)
    cap = 32
    ReDim res(0 To cap)
    For i = 1 To nLen
        ch = Mid$(lin, i, 1)
        If ch = """" Then
            If enCom And i < nLen Then
                If Mid$(lin, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    enCom = False
                End If
            Else
                enCom = Not enCom
            End If
        ElseIf ch = "#" And Not enCom Then
            If nRes > cap Then
                cap = cap + 32
                ReDim Preserve res(0 To cap)
            End If
            res(nRes) = cur
            nRes = nRes + 1
            cur = ""
        Else
            cur = cur & ch
        End If
    Next
    If nRes > cap Then
        cap = nRes
        ReDim Preserve res(0 To cap)
    End If
    res(nRes) = cur
    nRes = nRes + 1
    ReDim Preserve res(0 To nRes - 1)
    SplitHashCsv = res
End Function

Private Function RutaArchivoReporteConsolidado() As String
    Dim cands As Variant, c As Variant, r As String
    Dim carpLoc As String, carpCod As String
    carpLoc = Trim$(RutaCarpetaLocal())
    carpCod = Trim$(BuscarCarpetaCodigoVBA())
    cands = Array(carpLoc, IIf(Len(carpLoc) > 0, carpLoc & "\excel", ""), _
                  carpCod, IIf(Len(carpCod) > 0, carpCod & "\excel", ""))
    For Each c In cands
        r = Trim$(CStr(c))
        If Len(r) > 0 Then
            Do While Len(r) > 3 And Right$(r, 1) = "\"
                r = Left$(r, Len(r) - 1)
            Loop
            If ArchivoExiste(r & "\reporte_consolidado.csv") Then
                RutaArchivoReporteConsolidado = r & "\reporte_consolidado.csv"
                Exit Function
            End If
        End If
    Next
End Function

Private Function RutaArchivoFasesSip() As String
    Dim cands As Variant, c As Variant, r As String
    Dim carpLoc As String, carpCod As String
    carpLoc = Trim$(RutaCarpetaLocal())
    carpCod = Trim$(BuscarCarpetaCodigoVBA())
    cands = Array(carpLoc, IIf(Len(carpLoc) > 0, carpLoc & "\excel", ""), _
                  carpCod, IIf(Len(carpCod) > 0, carpCod & "\excel", ""))
    For Each c In cands
        r = Trim$(CStr(c))
        If Len(r) > 0 Then
            Do While Len(r) > 3 And Right$(r, 1) = "\"
                r = Left$(r, Len(r) - 1)
            Loop
            If ArchivoExiste(r & "\fases_sip.csv") Then
                RutaArchivoFasesSip = r & "\fases_sip.csv"
                Exit Function
            End If
        End If
    Next
End Function

' Audita BD_Proyectos contra fases_sip.csv local:
'   - Conserva cargas manuales ("Carga manual") y Configura CPE abierta (A) cuya pregunta "Requiere configurar CPE?" esta abierta (A).
'   - Elimina filas cuya tarea no existe en A ni C en fases_sip.csv (por ejemplo X o N como 793644 Analisis X / Ejecucion N).
'   - Corrige estatus A -> C si la fase en fases_sip.csv solo existe cerrada (C).
Private Function DepurarFasesInvalidasVsCSV() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long
    Dim dIds As Object, dFsIds As Object, dFsAC As Object
    Dim rutaFs As String, stm As Object, esStream As Boolean, fn As Integer
    Dim hdrLine As String, lin As String, hdr As Variant, cols As Variant, j As Long, hKey As String
    Dim iPid As Long, iTar As Long, iEst As Long, iSt As Long, pid As String, tRaw As String, estFs As String, stFs As String
    Dim kFs As String, curEstS As String, p1 As Long, p2 As Long
    Dim idS As String, tBD As String, estBD As String, bBD As String, kCpeQ As String
    Dim esValida As Boolean, clvDel As String, ev As Boolean, nCamb As Long

    If Not ExisteHoja(HOJA_BD) Then Exit Function
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    rutaFs = RutaArchivoFasesSip()
    If Len(rutaFs) = 0 Then Exit Function

    Set dIds = NuevoDic()
    For i = 1 To n
        idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
        If Len(idS) > 0 Then dIds(idS) = True
    Next
    If dIds.Count = 0 Then Exit Function

    Set dFsIds = NuevoDic()
    Set dFsAC = NuevoDic()
    iPid = -1: iTar = -1: iEst = -1: iSt = -1

    On Error GoTo ErrFs
    On Error Resume Next
    Set stm = CreateObject("ADODB.Stream")
    If Not stm Is Nothing Then
        stm.Type = 2
        stm.Charset = "utf-8"
        stm.LineSeparator = 10
        stm.Open
        stm.LoadFromFile rutaFs
        If Err.Number = 0 Then esStream = True Else Err.Clear
    End If
    On Error GoTo ErrFs

    If esStream Then
        If stm.EOS Then GoTo CerrarFs
        hdrLine = Replace(stm.ReadText(-2), vbCr, "")
    Else
        fn = FreeFile
        Open rutaFs For Input As #fn
        If EOF(fn) Then GoTo CerrarFs
        Line Input #fn, hdrLine
    End If

    hdr = SplitHashCsv(hdrLine)
    For j = 0 To UBound(hdr)
        hKey = UCase$(Trim$(Txt(hdr(j))))
        Select Case hKey
            Case "PROYECTO_ID": iPid = j
            Case "NOMBRE_TAREA": iTar = j
            Case "ESTATUS_TAREA": iEst = j
            Case "STATUS": iSt = j
        End Select
    Next
    If iPid < 0 Or iTar < 0 Or iEst < 0 Then GoTo CerrarFs

    Do While True
        If esStream Then
            If stm.EOS Then Exit Do
            lin = Replace(stm.ReadText(-2), vbCr, "")
        Else
            If EOF(fn) Then Exit Do
            Line Input #fn, lin
        End If
        If Len(Trim$(lin)) > 0 Then
            pid = ""
            If iPid = 1 Then
                p1 = InStr(1, lin, "#", vbBinaryCompare)
                If p1 > 0 Then
                    p2 = InStr(p1 + 1, lin, "#", vbBinaryCompare)
                    If p2 > p1 Then pid = ExtraerIdSip(QuitarComillas(Mid$(lin, p1 + 1, p2 - p1 - 1)))
                End If
                If Len(pid) > 0 Then
                    If Not dIds.Exists(pid) Then pid = ""
                End If
            Else
                pid = "PARSE_ALL"
            End If

            If Len(pid) > 0 Then
                cols = SplitHashCsv(lin)
                If iPid <= UBound(cols) And iTar <= UBound(cols) And iEst <= UBound(cols) Then
                    pid = ExtraerIdSip(Trim$(Txt(cols(iPid))))
                    If Len(pid) > 0 And dIds.Exists(pid) Then
                        dFsIds(pid) = True
                        estFs = UCase$(Trim$(Txt(cols(iEst))))
                        stFs = ""
                        If iSt >= 0 And iSt <= UBound(cols) Then stFs = UCase$(Trim$(Txt(cols(iSt))))
                        If estFs = "A" Or estFs = "C" Or (estFs = "D" And stFs = "E") Then
                            tRaw = CorregirTexto(Trim$(Txt(cols(iTar))))
                            If Len(tRaw) > 0 Then
                                kFs = UCase$(pid & "|" & Esqueleto(NormalizarTareaOficial(tRaw)))
                                curEstS = IIf(dFsAC.Exists(kFs), CStr(dFsAC(kFs)), "")
                                If InStr(1, curEstS, estFs, vbBinaryCompare) = 0 Then
                                    dFsAC(kFs) = curEstS & estFs
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Loop

CerrarFs:
    On Error Resume Next
    If esStream And Not stm Is Nothing Then stm.Close
    If fn > 0 Then Close #fn
    On Error GoTo 0
    GoTo AplicarFs

ErrFs:
    On Error Resume Next
    If esStream And Not stm Is Nothing Then stm.Close
    If fn > 0 Then Close #fn
    On Error GoTo 0
    Exit Function

AplicarFs:
    If dFsIds.Count = 0 Then Exit Function
    Set ws = HojaBD
    AsegurarDicEliminadosBD
    ev = EventosOff()
    For i = n To 1 Step -1
        f = i + 1
        If Not EsCargaManual(Txt(datos(i, C_TIPO_CIERRE))) Then
            idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            If Len(idS) > 0 And dFsIds.Exists(idS) Then
                tBD = Txt(datos(i, C_TAREA))
                estBD = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
                bBD = Txt(datos(i, C_BANDEJA))
                kFs = UCase$(idS & "|" & Esqueleto(NormalizarTareaOficial(tBD)))
                esValida = dFsAC.Exists(kFs)
                If Not esValida And (estBD = "A" Or estBD = "D") And EsFaseCPE(tBD) Then
                    kCpeQ = UCase$(idS & "|" & Esqueleto(TAREA_CPE_OFICIAL))
                    If dFsAC.Exists(kCpeQ) Then
                        If InStr(1, CStr(dFsAC(kCpeQ)), "A", vbBinaryCompare) > 0 Or _
                           InStr(1, CStr(dFsAC(kCpeQ)), "D", vbBinaryCompare) > 0 Then esValida = True
                    End If
                End If
                If Not esValida Then
                    clvDel = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                    If Len(clvDel) > 0 Then mDeletedRecordKeys(clvDel) = True
                    ws.Rows(f).Delete
                    nCamb = nCamb + 1
                ElseIf dFsAC.Exists(kFs) Then
                    If CStr(dFsAC(kFs)) = "C" And (estBD = "A" Or estBD = "D") And bBD <> B_RESUELTOS And bBD <> B_REVISADOS Then
                        ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                        nCamb = nCamb + 1
                    End If
                End If
            End If
        End If
    Next
    Application.EnableEvents = ev
    If nCamb > 0 Then mCambiosNube = True
    DepurarFasesInvalidasVsCSV = nCamb
End Function

' Propaga Proyecto, Cliente, Tipo, Servicio y Región entre filas del mismo ID_SIP dentro de BD_Proyectos (sin pisar datos limpios).
Private Function PropagarMetadatosPorIdBD() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long
    Dim dMeta As Object, idS As String, arr As Variant
    Dim pVal As String, cVal As String, tVal As String, sVal As String, rVal As String
    Dim stVal As String, fciVal As Variant, mciVal As String
    Dim curP As String, curC As String, curT As String, curS As String, curR As String
    Dim curSt As String, curMci As String
    Dim nMod As Long, modFila As Boolean, ev As Boolean

    If Not ExisteHoja(HOJA_BD) Then Exit Function
    datos = LeerBD(n)
    If n = 0 Then Exit Function

    Set dMeta = NuevoDic()
    For i = 1 To n
        idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
        If Len(idS) > 0 Then
            pVal = Limpiar(Txt(datos(i, C_PROYECTO)))
            cVal = Trim$(Txt(datos(i, C_CLIENTE)))
            tVal = Trim$(Txt(datos(i, C_TIPO)))
            sVal = Trim$(Txt(datos(i, C_SERVICIO)))
            rVal = NormalizarRegion(Txt(datos(i, C_REGION)))
            If Len(rVal) = 0 And Len(pVal) > 0 Then rVal = RegionDesdeCodigoSip(pVal)
            stVal = UCase$(Trim$(Txt(datos(i, C_STATUS_PROY))))
            fciVal = datos(i, C_FECHA_CIERRE_ING)
            If VarType(fciVal) <> vbDate Then fciVal = Empty
            mciVal = Trim$(Txt(datos(i, C_MES_CIERRE_ING)))

            If Not dMeta.Exists(idS) Then
                dMeta(idS) = Array( _
                    pVal, _
                    IIf(InStr(cVal, ChrW(65533)) = 0 And InStr(cVal, "?") = 0, Limpiar(cVal), ""), _
                    IIf(InStr(tVal, ChrW(65533)) = 0 And InStr(tVal, "?") = 0, Limpiar(tVal), ""), _
                    IIf(InStr(sVal, ChrW(65533)) = 0 And InStr(sVal, "?") = 0, Limpiar(sVal), ""), _
                    rVal, stVal, fciVal, mciVal)
            Else
                arr = dMeta(idS)
                If Len(CStr(arr(0))) = 0 And Len(pVal) > 0 Then arr(0) = pVal
                If Len(CStr(arr(1))) = 0 And Len(cVal) > 0 And InStr(cVal, ChrW(65533)) = 0 And InStr(cVal, "?") = 0 Then arr(1) = Limpiar(cVal)
                If Len(CStr(arr(2))) = 0 And Len(tVal) > 0 And InStr(tVal, ChrW(65533)) = 0 And InStr(tVal, "?") = 0 Then arr(2) = Limpiar(tVal)
                If Len(CStr(arr(3))) = 0 And Len(sVal) > 0 And InStr(sVal, ChrW(65533)) = 0 And InStr(sVal, "?") = 0 Then arr(3) = Limpiar(sVal)
                If Len(CStr(arr(4))) = 0 And Len(rVal) > 0 Then arr(4) = rVal
                If Len(CStr(arr(5))) = 0 And Len(stVal) > 0 Then
                    arr(5) = stVal
                ElseIf stVal = "C" Then
                    arr(5) = "C"
                End If
                If VarType(arr(6)) <> vbDate And VarType(fciVal) = vbDate Then arr(6) = fciVal
                If Len(CStr(arr(7))) = 0 And Len(mciVal) > 0 Then arr(7) = mciVal
                dMeta(idS) = arr
            End If
        End If
    Next
    If dMeta.Count = 0 Then Exit Function

    Set ws = HojaBD
    ev = EventosOff()
    For i = 1 To n
        idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
        If Len(idS) > 0 Then
            If dMeta.Exists(idS) Then
                arr = dMeta(idS)
                f = i + 1
                modFila = False
                curP = Trim$(Txt(datos(i, C_PROYECTO)))
                If Len(curP) = 0 And Len(CStr(arr(0))) > 0 Then
                    ws.Cells(f, C_PROYECTO).Value = CStr(arr(0)): modFila = True
                End If
                curC = Trim$(Txt(datos(i, C_CLIENTE)))
                If (Len(curC) = 0 Or InStr(curC, ChrW(65533)) > 0 Or InStr(curC, "?") > 0) And Len(CStr(arr(1))) > 0 Then
                    If StrComp(curC, CStr(arr(1)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_CLIENTE).Value = CStr(arr(1)): modFila = True
                    End If
                End If
                curT = Trim$(Txt(datos(i, C_TIPO)))
                If (Len(curT) = 0 Or InStr(curT, ChrW(65533)) > 0 Or InStr(curT, "?") > 0) And Len(CStr(arr(2))) > 0 Then
                    If StrComp(curT, CStr(arr(2)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_TIPO).Value = CStr(arr(2)): modFila = True
                    End If
                End If
                curS = Trim$(Txt(datos(i, C_SERVICIO)))
                If (Len(curS) = 0 Or InStr(curS, ChrW(65533)) > 0 Or InStr(curS, "?") > 0) And Len(CStr(arr(3))) > 0 Then
                    If StrComp(curS, CStr(arr(3)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_SERVICIO).Value = CStr(arr(3)): modFila = True
                    End If
                End If
                curR = Trim$(Txt(datos(i, C_REGION)))
                If Len(curR) = 0 And Len(CStr(arr(4))) > 0 Then
                    ws.Cells(f, C_REGION).Value = CStr(arr(4)): modFila = True
                End If
                curSt = UCase$(Trim$(Txt(datos(i, C_STATUS_PROY))))
                If Len(curSt) = 0 And Len(CStr(arr(5))) > 0 Then
                    ws.Cells(f, C_STATUS_PROY).Value = CStr(arr(5)): modFila = True
                End If
                If VarType(datos(i, C_FECHA_CIERRE_ING)) <> vbDate And VarType(arr(6)) = vbDate Then
                    ws.Cells(f, C_FECHA_CIERRE_ING).Value = Int(arr(6))
                    ws.Cells(f, C_FECHA_CIERRE_ING).NumberFormat = "dd/mm/yyyy"
                    modFila = True
                End If
                curMci = Trim$(Txt(datos(i, C_MES_CIERRE_ING)))
                If Len(curMci) = 0 And Len(CStr(arr(7))) > 0 Then
                    ws.Cells(f, C_MES_CIERRE_ING).Value = CStr(arr(7)): modFila = True
                End If
                If modFila Then
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    nMod = nMod + 1
                End If
            End If
        End If
    Next
    Application.EnableEvents = ev
    If nMod > 0 Then mCambiosNube = True
    PropagarMetadatosPorIdBD = nMod
End Function

' Completa metadatos vacíos (Proyecto, Cliente, Tipo, Servicio, Región, Obs, Encargado nombre)
' en BD_Proyectos cruzando por ID_SIP contra reporte_consolidado.csv local (sin pisar datos ya llenos).
Private Function EnriquecerDesdeReporteConsolidado() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long
    Dim dNeed As Object, dRc As Object, dRecNorm As Object
    Dim idS As String, proy As String, cli As String, tp As String, srv As String, reg As String, obs As String, enc As String
    Dim rutaRc As String, stm As Object, esStream As Boolean, fn As Integer
    Dim hdrLine As String, lin As String, hdr As Variant, cols As Variant, j As Long, hKey As String
    Dim iPid As Long, iCod As Long, iCli As Long, iTp As Long, iLob As Long, iRegI As Long, iRegA As Long, iObs As Long, iEnc As Long, iFecReg As Long
    Dim iStProy As Long, iFci As Long, iMci As Long, iEspPor As Long
    Dim stProyR As String, fciStrR As String, mciR As String, espPorR As String, dtFciR As Variant, motEspR As String
    Dim pid As String, rcArr As Variant, regVal As String, encVal As String, modFila As Boolean, nMod As Long, ev As Boolean
    Dim p1 As Long, p2 As Long, curVal As String, fRegStr As String, dtReg As Variant, oldIniP As Variant

    If Not ExisteHoja(HOJA_BD) Then Exit Function
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    Set dNeed = NuevoDic()

    For i = 1 To n
        idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
        If Len(idS) > 0 Then dNeed(idS) = True
    Next
    If dNeed.Count = 0 Then Exit Function

    rutaRc = RutaArchivoReporteConsolidado()
    If Len(rutaRc) = 0 Then Exit Function

    iPid = -1: iCod = -1: iCli = -1: iTp = -1: iLob = -1: iRegI = -1: iRegA = -1: iObs = -1: iEnc = -1: iFecReg = -1
    iStProy = -1: iFci = -1: iMci = -1: iEspPor = -1
    Set dRc = NuevoDic()

    On Error GoTo ErrRc
    On Error Resume Next
    Set stm = CreateObject("ADODB.Stream")
    If Not stm Is Nothing Then
        stm.Type = 2
        stm.Charset = "utf-8"
        stm.LineSeparator = 10
        stm.Open
        stm.LoadFromFile rutaRc
        If Err.Number = 0 Then esStream = True Else Err.Clear
    End If
    On Error GoTo ErrRc

    If esStream Then
        If stm.EOS Then GoTo CerrarRc
        hdrLine = Replace(stm.ReadText(-2), vbCr, "")
    Else
        fn = FreeFile
        Open rutaRc For Input As #fn
        If EOF(fn) Then GoTo CerrarRc
        Line Input #fn, hdrLine
    End If

    hdr = SplitHashCsv(hdrLine)
    For j = 0 To UBound(hdr)
        hKey = UCase$(Trim$(Txt(hdr(j))))
        Select Case hKey
            Case "PROYECTO_ID": iPid = j
            Case "CODIGO_SIP": iCod = j
            Case "CLIENTE": iCli = j
            Case "TIPO": iTp = j
            Case "LOB": iLob = j
            Case "REGION_INSTALACION": iRegI = j
            Case "REGION_ADM": iRegA = j
            Case "OBSERVACIONES": iObs = j
            Case "ENCARGADO_PROVISION": iEnc = j
            Case "FECHA_REGISTRO": iFecReg = j
            Case "STATUS": iStProy = j
            Case "FECHA_CIERRE_ING": iFci = j
            Case "MES_CIERRE_ING": iMci = j
            Case "EN_ESPERA_POR": iEspPor = j
        End Select
    Next
    If iPid < 0 Then GoTo CerrarRc

    Do While True
        If esStream Then
            If stm.EOS Then Exit Do
            lin = Replace(stm.ReadText(-2), vbCr, "")
        Else
            If EOF(fn) Then Exit Do
            Line Input #fn, lin
        End If
        If Len(Trim$(lin)) > 0 Then
            pid = ""
            If iPid = 1 Then
                p1 = InStr(1, lin, "#", vbBinaryCompare)
                If p1 > 0 Then
                    p2 = InStr(p1 + 1, lin, "#", vbBinaryCompare)
                    If p2 > p1 Then pid = ExtraerIdSip(QuitarComillas(Mid$(lin, p1 + 1, p2 - p1 - 1)))
                End If
                If Len(pid) > 0 Then
                    If Not dNeed.Exists(pid) Then pid = ""
                End If
            ElseIf iPid = 0 Then
                p1 = InStr(1, lin, "#", vbBinaryCompare)
                If p1 > 0 Then pid = ExtraerIdSip(QuitarComillas(Left$(lin, p1 - 1))) Else pid = ExtraerIdSip(QuitarComillas(lin))
                If Len(pid) > 0 Then
                    If Not dNeed.Exists(pid) Then pid = ""
                End If
            Else
                pid = "PARSE_ALL"
            End If

            If Len(pid) > 0 Then
                cols = SplitHashCsv(lin)
                If iPid <= UBound(cols) Then
                    pid = ExtraerIdSip(Trim$(Txt(cols(iPid))))
                    If Len(pid) > 0 Then
                        If dNeed.Exists(pid) Then
                            proy = IIf(iCod >= 0 And iCod <= UBound(cols), Limpiar(Txt(cols(iCod))), "")
                            cli = IIf(iCli >= 0 And iCli <= UBound(cols), CorregirTexto(Trim$(Txt(cols(iCli)))), "")
                            tp = IIf(iTp >= 0 And iTp <= UBound(cols), CorregirTexto(Trim$(Txt(cols(iTp)))), "")
                            srv = IIf(iLob >= 0 And iLob <= UBound(cols), CorregirTexto(Trim$(Txt(cols(iLob)))), "")
                            reg = ""
                            If iRegI >= 0 And iRegI <= UBound(cols) Then reg = Trim$(Txt(cols(iRegI)))
                            If Len(reg) = 0 And iRegA >= 0 And iRegA <= UBound(cols) Then reg = Trim$(Txt(cols(iRegA)))
                            reg = NormalizarRegion(reg)
                            If Len(reg) = 0 And Len(proy) > 0 Then reg = RegionDesdeCodigoSip(proy)
                            obs = IIf(iObs >= 0 And iObs <= UBound(cols), CorregirTexto(Trim$(Txt(cols(iObs)))), "")
                            enc = IIf(iEnc >= 0 And iEnc <= UBound(cols), Trim$(Txt(cols(iEnc))), "")
                            If EsSoloDigitos(enc) Then enc = ""
                            fRegStr = IIf(iFecReg >= 0 And iFecReg <= UBound(cols), Trim$(QuitarComillas(Txt(cols(iFecReg)))), "")
                            stProyR = IIf(iStProy >= 0 And iStProy <= UBound(cols), UCase$(Trim$(QuitarComillas(Txt(cols(iStProy))))), "")
                            fciStrR = IIf(iFci >= 0 And iFci <= UBound(cols), Trim$(QuitarComillas(Txt(cols(iFci)))), "")
                            mciR = IIf(iMci >= 0 And iMci <= UBound(cols), Trim$(QuitarComillas(Txt(cols(iMci)))), "")
                            espPorR = IIf(iEspPor >= 0 And iEspPor <= UBound(cols), CorregirTexto(Trim$(QuitarComillas(Txt(cols(iEspPor))))), "")
                            dRc(pid) = Array(proy, cli, tp, srv, reg, obs, enc, fRegStr, stProyR, fciStrR, mciR, espPorR)
                        End If
                    End If
                End If
            End If
        End If
    Loop

CerrarRc:
    On Error Resume Next
    If esStream And Not stm Is Nothing Then stm.Close
    If fn > 0 Then Close #fn
    On Error GoTo 0
    GoTo AplicarRc

ErrRc:
    On Error Resume Next
    If esStream And Not stm Is Nothing Then stm.Close
    If fn > 0 Then Close #fn
    On Error GoTo 0
    Exit Function

AplicarRc:
    If dRc.Count = 0 Then Exit Function
    Set dRecNorm = ConstruirMapaRecursos()
    ev = EventosOff()
    For i = 1 To n
        idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
        If Len(idS) > 0 Then
            If dRc.Exists(idS) Then
                rcArr = dRc(idS)
                f = i + 1
                modFila = False
                If Len(Trim$(Txt(ws.Cells(f, C_PROYECTO).Value))) = 0 And Len(CStr(rcArr(0))) > 0 Then
                    ws.Cells(f, C_PROYECTO).Value = Limpiar(CStr(rcArr(0))): modFila = True
                End If
                curVal = Trim$(Txt(ws.Cells(f, C_CLIENTE).Value))
                If (Len(curVal) = 0 Or InStr(curVal, ChrW(65533)) > 0 Or InStr(curVal, "?") > 0) And Len(CStr(rcArr(1))) > 0 Then
                    If StrComp(curVal, CStr(rcArr(1)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_CLIENTE).Value = CStr(rcArr(1)): modFila = True
                    End If
                End If
                curVal = Trim$(Txt(ws.Cells(f, C_TIPO).Value))
                If (Len(curVal) = 0 Or InStr(curVal, ChrW(65533)) > 0 Or InStr(curVal, "?") > 0) And Len(CStr(rcArr(2))) > 0 Then
                    If StrComp(curVal, CStr(rcArr(2)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_TIPO).Value = CStr(rcArr(2)): modFila = True
                    End If
                End If
                curVal = Trim$(Txt(ws.Cells(f, C_SERVICIO).Value))
                If (Len(curVal) = 0 Or InStr(curVal, ChrW(65533)) > 0 Or InStr(curVal, "?") > 0) And Len(CStr(rcArr(3))) > 0 Then
                    If StrComp(curVal, CStr(rcArr(3)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_SERVICIO).Value = CStr(rcArr(3)): modFila = True
                    End If
                End If
                regVal = Trim$(Txt(ws.Cells(f, C_REGION).Value))
                If Len(regVal) = 0 Then
                    regVal = CStr(rcArr(4))
                    If Len(regVal) = 0 And Len(Trim$(Txt(ws.Cells(f, C_PROYECTO).Value))) > 0 Then
                        regVal = RegionDesdeCodigoSip(Txt(ws.Cells(f, C_PROYECTO).Value))
                    End If
                    If Len(regVal) > 0 Then ws.Cells(f, C_REGION).Value = regVal: modFila = True
                End If
                If Len(Trim$(Txt(ws.Cells(f, C_OBS).Value))) = 0 And Len(CStr(rcArr(5))) > 0 Then
                    ws.Cells(f, C_OBS).Value = CStr(rcArr(5)): modFila = True
                End If
                If Len(Trim$(Txt(ws.Cells(f, C_ENCARGADO).Value))) = 0 And Len(CStr(rcArr(6))) > 0 Then
                    encVal = NormalizarEncargado(CStr(rcArr(6)), dRecNorm)
                    If Len(encVal) > 0 And Not EsSoloDigitos(encVal) Then
                        ws.Cells(f, C_ENCARGADO).Value = encVal: modFila = True
                    End If
                End If
                If Len(CStr(rcArr(7))) > 0 Then
                    dtReg = ConvertirFecha(CStr(rcArr(7)))
                    If VarType(dtReg) = vbDate Then
                        oldIniP = ws.Cells(f, C_INI_PROY).Value
                        If VarType(ws.Cells(f, C_INICIO).Value) <> vbDate And VarType(oldIniP) = vbDate Then
                            ws.Cells(f, C_INICIO).Value = Int(oldIniP)
                            ws.Cells(f, C_INICIO).NumberFormat = "dd/mm/yyyy"
                        End If
                        If VarType(oldIniP) <> vbDate Then
                            ws.Cells(f, C_INI_PROY).Value = Int(dtReg)
                            ws.Cells(f, C_INI_PROY).NumberFormat = "dd/mm/yyyy"
                            modFila = True
                        ElseIf Int(oldIniP) <> Int(dtReg) Then
                            ws.Cells(f, C_INI_PROY).Value = Int(dtReg)
                            ws.Cells(f, C_INI_PROY).NumberFormat = "dd/mm/yyyy"
                            modFila = True
                        End If
                    End If
                End If
                If Len(CStr(rcArr(8))) > 0 Then
                    If StrComp(UCase$(Trim$(Txt(ws.Cells(f, C_STATUS_PROY).Value))), CStr(rcArr(8)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_STATUS_PROY).Value = CStr(rcArr(8))
                        modFila = True
                    End If
                End If
                If Len(CStr(rcArr(9))) > 0 Then
                    dtFciR = ConvertirFecha(CStr(rcArr(9)))
                    If VarType(dtFciR) = vbDate Then
                        If VarType(ws.Cells(f, C_FECHA_CIERRE_ING).Value) <> vbDate Or Int(ws.Cells(f, C_FECHA_CIERRE_ING).Value) <> Int(dtFciR) Then
                            ws.Cells(f, C_FECHA_CIERRE_ING).Value = Int(dtFciR)
                            ws.Cells(f, C_FECHA_CIERRE_ING).NumberFormat = "dd/mm/yyyy"
                            modFila = True
                        End If
                    End If
                End If
                If Len(CStr(rcArr(10))) > 0 Then
                    If StrComp(Trim$(Txt(ws.Cells(f, C_MES_CIERRE_ING).Value)), CStr(rcArr(10)), vbBinaryCompare) <> 0 Then
                        ws.Cells(f, C_MES_CIERRE_ING).Value = CStr(rcArr(10))
                        modFila = True
                    End If
                End If
                If Len(CStr(rcArr(11))) > 0 And Txt(ws.Cells(f, C_BANDEJA).Value) = B_ESPERA And _
                   Len(Trim$(Txt(ws.Cells(f, C_MOTIVO_ESPERA).Value))) = 0 Then
                    motEspR = NormalizarMotivoEspera(CStr(rcArr(11)))
                    If Len(motEspR) > 0 Then
                        ws.Cells(f, C_MOTIVO_ESPERA).Value = motEspR
                        modFila = True
                    End If
                End If
                If modFila Then
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    nMod = nMod + 1
                End If
            End If
        End If
    Next
    Application.EnableEvents = ev
    If nMod > 0 Then mCambiosNube = True
    EnriquecerDesdeReporteConsolidado = nMod
End Function

' Depuración V57 (idempotente):
'   1) Marca IANCA_COC_792532 (Ejecucion Provision) como "Carga manual" con Estatus_Tarea = C.
'   2) Elimina de BD_Proyectos los 3 registros de error confirmados (792898 Ejecucion, 792964 Configura CPE, 792829 Analisis) si no son Carga manual.
'   3) Enriquece metadatos vacíos desde reporte_consolidado.csv.
Public Sub DepurarConciliacionV57(Optional ByVal silencioso As Boolean = False)
    Static enDep As Boolean
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long
    Dim idS As String, tNom As String, tcTxt As String, clvU As String, clvId As String
    Dim delRows() As Long, nDel As Long, nMan As Long, nEnr As Long, ev As Boolean
    If enDep Or Not ExisteHoja(HOJA_BD) Then Exit Sub
    enDep = True
    On Error GoTo SalirDep

    datos = LeerBD(n)
    If n > 0 Then
        Set ws = HojaBD
        AsegurarDicEliminadosBD
        ReDim delRows(1 To n)
        ev = EventosOff()
        For i = 1 To n
            f = i + 1
            idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            tNom = Txt(datos(i, C_TAREA))
            tcTxt = Txt(datos(i, C_TIPO_CIERRE))

            If idS = "792532" And EsFaseEjecucionProvision(tNom) Then
                If Not EsCargaManual(tcTxt) Or UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA)))) <> "C" Then
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Carga manual"
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                    If VarType(ws.Cells(f, C_FIN_PROY).Value) <> vbDate And VarType(ws.Cells(f, C_RESOLUCION).Value) = vbDate Then
                        ws.Cells(f, C_FIN_PROY).Value = Int(ws.Cells(f, C_RESOLUCION).Value)
                    End If
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    RegistrarHistorial EtiquetaProyecto(idS, datos(i, C_PROYECTO)), tNom, "Carga manual (V57)", _
                                       Txt(datos(i, C_BANDEJA)), Txt(datos(i, C_BANDEJA)), Txt(datos(i, C_ENCARGADO)), _
                                       "Marcado como Carga manual protegida (Estatus_Tarea = C)"
                    nMan = nMan + 1
                End If
            ElseIf (idS = "792898" And EsFaseEjecucionProvision(tNom)) Or _
                   (idS = "792964" And EsFaseConfiguraCPE(tNom)) Or _
                   (idS = "792829" And EsFaseAnalisisAcceso(tNom)) Then
                If Not EsCargaManual(tcTxt) Then
                    clvU = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                    clvId = UCase$(idS & "|" & Esqueleto(NormalizarTareaOficial(tNom)))
                    If Len(clvU) > 0 Then mDeletedRecordKeys(clvU) = True
                    mDeletedRecordKeys(clvId) = True
                    nDel = nDel + 1
                    delRows(nDel) = f
                    RegistrarHistorial EtiquetaProyecto(idS, datos(i, C_PROYECTO)), tNom, "Depuración V57", _
                                       Txt(datos(i, C_BANDEJA)), "(Eliminado)", Txt(datos(i, C_ENCARGADO)), _
                                       "Registro de error depurado en V57"
                End If
            End If
        Next
        If nDel > 0 Then EliminarFilasEnLote ws, delRows, nDel
        Application.EnableEvents = ev
    End If

    nEnr = EnriquecerDesdeReporteConsolidado()
    If nMan + nDel + nEnr > 0 Then mCambiosNube = True
    If Not silencioso Then
        RefrescarTodo
        MsgBox "Depuración y enriquecimiento V57 completados:" & vbCrLf & vbCrLf & _
               "• Marcados como Carga manual (Estatus C): " & nMan & vbCrLf & _
               "• Registros de error eliminados (792898/792964/792829): " & nDel & vbCrLf & _
               "• Filas enriquecidas desde reporte_consolidado.csv: " & nEnr, _
               vbInformation, "Depuración V57"
    End If

SalirDep:
    enDep = False
End Sub

' Repara inconsistencias puntuales detectadas en BD_Proyectos (columnas corridas,
' tarea mal escrita, región en minúscula, fecha de revisión faltante y estado Revisado).
Private Function RepararBD() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long, ev As Boolean
    Dim regTxt As String, esRowManRep As Boolean, aplicaAtpRep As Boolean
    Dim dSeen As Object, clvOld As String, clvNew As String
    Dim dProyTipo As Object, pKeyRep As String, tipoEffRep As String
    Dim fasesRep As Variant, dHasEjec As Object, pKeyH As String
    Dim dRecRep As Object, tmpCorr As String, proyRep As String, encRepNorm As String
    DepurarConciliacionV57 True
    DepurarDuplicadosActManual
    PropagarMetadatosPorIdBD
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    Set dSeen = NuevoDic()
    Set dHasEjec = NuevoDic()
    Set dRecRep = ConstruirMapaRecursos()
    fasesRep = LeerFases()
    Set dProyTipo = ConstruirMapaTipoProyecto(datos, n)
    AsegurarDicEliminadosBD
    For i = 1 To n
        clvOld = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
        If Len(clvOld) > 0 Then dSeen(clvOld) = i + 1
        pKeyH = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
        If Len(pKeyH) > 0 And EsFaseEjecucionProvision(Txt(datos(i, C_TAREA))) Then dHasEjec(pKeyH) = True
    Next
    ev = EventosOff()
    For i = 1 To n
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            f = i + 1
            If Len(Trim$(Txt(ws.Cells(f, C_ID_SIP).Value))) = 0 Then
                Dim idAuto As String
                idAuto = ExtraerIdSip(Txt(ws.Cells(f, C_PROYECTO).Value))
                If Len(idAuto) = 0 Then idAuto = ExtraerIdSip(Split(Txt(ws.Cells(f, C_CLAVE).Value) & "|", "|")(0))
                If Len(idAuto) > 0 Then
                    ws.Cells(f, C_ID_SIP).Value = idAuto
                    RepararBD = RepararBD + 1
                End If
            End If

            ' 1) Normalización no unificadora de fases Core y Pregunta (mantiene nombres oficiales exactos de SIP+)
            Dim tCur As String, tOfic As String, prefClv As String
            tCur = Txt(ws.Cells(f, C_TAREA).Value)
            If EsFaseCoreProvision(tCur) Or EsFasePreguntaCore(tCur) Then
                tOfic = NormalizarTareaOficial(tCur)
                If StrComp(Trim$(tCur), tOfic, vbBinaryCompare) <> 0 Then
                    ws.Cells(f, C_TAREA).Value = tOfic
                    RepararBD = RepararBD + 1
                End If
                clvOld = UCase$(Trim$(Txt(ws.Cells(f, C_CLAVE).Value)))
                prefClv = UCase$(Trim$(Txt(ws.Cells(f, C_PROYECTO).Value)))
                If Len(prefClv) = 0 Then prefClv = ExtraerIdSip(Txt(ws.Cells(f, C_ID_SIP).Value))
                clvNew = prefClv & "|" & Esqueleto(tOfic)
                If Len(prefClv) > 0 And clvOld <> UCase$(clvNew) Then
                    If Not dSeen.Exists(UCase$(clvNew)) Then
                        ws.Cells(f, C_CLAVE).Value = clvNew
                        dSeen(UCase$(clvNew)) = f
                        RepararBD = RepararBD + 1
                    End If
                End If
            End If

            ' 2) Validación estricta: ejecución Core vs Preguntas (solo Requiere configurar CPE? permanece abierta en monitoreo)
            Dim bCur As String, tBD As String, estMig As String, tExecRep As String, encRep As String
            bCur = Txt(ws.Cells(f, C_BANDEJA).Value)
            tBD = Txt(ws.Cells(f, C_TAREA).Value)
            estMig = UCase$(Trim$(Txt(ws.Cells(f, C_ESTATUS_TAREA).Value)))
            encRep = Trim$(Txt(ws.Cells(f, C_ENCARGADO).Value))
            esRowManRep = EsCargaManual(Txt(ws.Cells(f, C_TIPO_CIERRE).Value))
            If esRowManRep Then
                If Txt(ws.Cells(f, C_TIPO_CIERRE).Value) <> "Carga manual" Then
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Carga manual"
                    RepararBD = RepararBD + 1
                End If
                If bCur = B_AVANZAR And _
                   VarType(ws.Cells(f, C_FIN_PROY).Value) <> vbDate And _
                   VarType(ws.Cells(f, C_RESOLUCION).Value) <> vbDate Then
                    bCur = B_EN_PROCESO
                    ws.Cells(f, C_BANDEJA).Value = B_EN_PROCESO
                    ws.Cells(f, C_BANDEJA_PREV).Value = B_EN_PROCESO
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                    estMig = "A"
                    If VarType(ws.Cells(f, C_INGRESO).Value) <> vbDate Then
                        ws.Cells(f, C_INGRESO).Value = Date
                        ws.Cells(f, C_INGRESO).NumberFormat = "dd/mm/yyyy"
                    End If
                    RepararBD = RepararBD + 1
                ElseIf bCur = B_RESUELTOS Or bCur = B_REVISADOS Or bCur = B_CERRADO_SIP Then
                    If estMig <> "C" Then
                        ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                        estMig = "C"
                        RepararBD = RepararBD + 1
                    End If
                ElseIf EsBandejaAbierta(bCur) Then
                    If estMig <> "A" Then
                        ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                        estMig = "A"
                        RepararBD = RepararBD + 1
                    End If
                End If
            End If
            If bCur = "NO REQUIERE PROVISIÓN" Or bCur = "Solo avanzar fase" Then
                bCur = B_AVANZAR
                ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                RepararBD = RepararBD + 1
            End If

            ' 2a) Normalizar tipo efectivo del proyecto para evaluar Reingeniería
            pKeyRep = ClaveProyecto(Txt(ws.Cells(f, C_ID_SIP).Value), Txt(ws.Cells(f, C_PROYECTO).Value))
            tipoEffRep = Trim$(Txt(ws.Cells(f, C_TIPO).Value))
            If Not EsTipoReingenieria(tipoEffRep) And Len(pKeyRep) > 0 Then
                If dProyTipo.Exists(pKeyRep) Then tipoEffRep = CStr(dProyTipo(pKeyRep))
            End If

            ' Migración V50: rescatar filas de Desinscorporacion de los Recursos Anteriores (o Desinc. Recursos de Red en Reingeniería)
            ' que quedaron en Avanzar fase en versiones anteriores.
            If bCur = B_AVANZAR And (EsFaseDesincRecursos(tBD) Or (EsFaseDesincRedReing(tBD) And EsTipoReingenieria(tipoEffRep))) Then
                If Len(Trim$(tipoEffRep)) = 0 Or EsTipoReingenieria(tipoEffRep) Then
                    If estMig = "C" Then
                        bCur = B_CERRADO_SIP
                        ws.Cells(f, C_BANDEJA).Value = B_CERRADO_SIP
                        ws.Cells(f, C_BANDEJA_PREV).Value = B_CERRADO_SIP
                        ws.Cells(f, C_TIPO_CIERRE).Value = "Cerrado en SIP+"
                        ws.Cells(f, C_ACTUALIZ).Value = Now
                        RepararBD = RepararBD + 1
                    ElseIf estMig = "A" And EsFaseDesincRecursos(tBD) And _
                           (Len(Trim$(Txt(ws.Cells(f, C_TIPO_CIERRE).Value))) = 0 Or _
                            Txt(ws.Cells(f, C_TIPO_CIERRE).Value) = "No aplica") Then
                        bCur = B_EN_PROCESO
                        ws.Cells(f, C_BANDEJA).Value = B_EN_PROCESO
                        ws.Cells(f, C_BANDEJA_PREV).Value = B_EN_PROCESO
                        ws.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                        ws.Cells(f, C_ACTUALIZ).Value = Now
                        RepararBD = RepararBD + 1
                    End If
                End If
            End If

            ' Migración V60: rescatar filas de Actualizar BDD, Plantilla Flotante y Diagrama (del Servicio)
            ' que quedaron en Avanzar fase en versiones anteriores.
            If bCur = B_AVANZAR And EsFaseActualizarBDD(tBD) Then
                If estMig = "C" Then
                    bCur = B_CERRADO_SIP
                    ws.Cells(f, C_BANDEJA).Value = B_CERRADO_SIP
                    ws.Cells(f, C_BANDEJA_PREV).Value = B_CERRADO_SIP
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Cerrado en SIP+"
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    RepararBD = RepararBD + 1
                ElseIf estMig = "A" And Txt(ws.Cells(f, C_TIPO_CIERRE).Value) <> "Avanzada manualmente" Then
                    bCur = IIf(Len(Trim$(Txt(ws.Cells(f, C_DIAS_ESPERA).Value))) > 0, B_ESPERA, B_EN_PROCESO)
                    ws.Cells(f, C_BANDEJA).Value = bCur
                    ws.Cells(f, C_BANDEJA_PREV).Value = bCur
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                    ws.Cells(f, C_FIN_PROY).ClearContents
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    RepararBD = RepararBD + 1
                End If
            End If

            ' Rescate V53/V54/V61: Monitoreo A (salvo Avanzada manualmente), Checklist A y Requiere Provision? A (sin Ejecucion Provision existente) regresan a Casos Abiertos;
            ' Requiere configurar CPE? con cierre comercial (STATUS=C / FECHA_CIERRE_ING / MES_CIERRE_ING) o CPE=No se cierra a Avanzar fase.
            If bCur = B_AVANZAR And (estMig = "A" Or estMig = "D") And Txt(ws.Cells(f, C_TIPO_CIERRE).Value) <> "Avanzada manualmente" And _
               (EsFaseMonitoreo(tBD) Or EsFaseChecklist(tBD) Or (EsFasePreguntaProvision(tBD) And (Len(pKeyRep) = 0 Or Not dHasEjec.Exists(pKeyRep)))) Then
                If EsEstatusEsperaSIP(estMig, Txt(ws.Cells(f, C_STATUS_PROY).Value)) Then
                    bCur = B_ESPERA
                Else
                    bCur = IIf(Len(Trim$(Txt(ws.Cells(f, C_DIAS_ESPERA).Value))) > 0, B_ESPERA, B_EN_PROCESO)
                End If
                ws.Cells(f, C_BANDEJA).Value = bCur
                ws.Cells(f, C_BANDEJA_PREV).Value = bCur
                ws.Cells(f, C_TIPO_CIERRE).Value = "Abierta"
                ws.Cells(f, C_FIN_PROY).ClearContents
                ws.Cells(f, C_ACTUALIZ).Value = Now
                RepararBD = RepararBD + 1
            ElseIf EsFasePreguntaCPE(tBD) And estMig <> "C" And _
                   EsProyectoCerradoComercial(Txt(ws.Cells(f, C_STATUS_PROY).Value), ws.Cells(f, C_FECHA_CIERRE_ING).Value, Txt(ws.Cells(f, C_MES_CIERRE_ING).Value)) And _
                   (bCur = B_AVANZAR Or (EsBandejaAbierta(bCur) And Not EsCpeCotizadoSi(ws.Cells(f, C_CPE).Value))) Then
                bCur = B_AVANZAR
                ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                ws.Cells(f, C_TIPO_CIERRE).Value = "Cierre comercial (Activación)"
                ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                estMig = "C"
                If VarType(ws.Cells(f, C_FECHA_CIERRE_ING).Value) = vbDate Then
                    ws.Cells(f, C_FIN_PROY).Value = Int(ws.Cells(f, C_FECHA_CIERRE_ING).Value)
                    ws.Cells(f, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                ElseIf VarType(ws.Cells(f, C_FIN_PROY).Value) <> vbDate Then
                    ws.Cells(f, C_FIN_PROY).Value = Date
                    ws.Cells(f, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                End If
                ws.Cells(f, C_ULT_SEG).ClearContents
                ws.Cells(f, C_PROX_SEG).ClearContents
                ws.Cells(f, C_ACTUALIZ).Value = Now
                RepararBD = RepararBD + 1
            ElseIf bCur = B_AVANZAR And EsFasePreguntaCPE(tBD) And NoRequiereSegCPE(f) And estMig <> "C" Then
                ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                estMig = "C"
                If VarType(ws.Cells(f, C_FIN_PROY).Value) <> vbDate Then
                    ws.Cells(f, C_FIN_PROY).Value = Date
                    ws.Cells(f, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                End If
                ws.Cells(f, C_ACTUALIZ).Value = Now
                RepararBD = RepararBD + 1
            End If

            ' 2b) Migración y limpieza V47.1:
            '     - Caso A: Filas auto-cerradas en V46 desde fases_sip (SIN Encargado, Estatus C, Revisado <> Sí)
            '       que quedaron en Aprovisionamientos realizados -> Core pasa a Cerrado en SIP+, preguntas a Avanzar fase.
            '     - Caso B: Filas genuinamente aprovisionadas (CON Encargado) en B_RESUELTOS/B_REVISADOS ->
            '       preguntas Core convierten a su fase de ejecución; otras preguntas -> Avanzar fase.
            '     - En casos abiertos solo permanecen las 4 fases de ejecución Core + "Requiere configurar CPE?" (monitoreo).
            If Not esRowManRep And (bCur = B_RESUELTOS Or bCur = B_REVISADOS) And Len(encRep) = 0 And estMig = "C" And _
               SinAcentos(LCase$(Trim$(Txt(ws.Cells(f, C_REVISADO_SN).Value)))) <> "si" Then
                ws.Cells(f, C_RESOLUCION).ClearContents
                ws.Cells(f, C_SEGCPE).ClearContents
                If EsFaseCoreProvision(tBD) Then
                    bCur = B_CERRADO_SIP
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Cerrado en SIP+"
                Else
                    bCur = B_AVANZAR
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Avanzar fase"
                End If
                ws.Cells(f, C_BANDEJA).Value = bCur
                ws.Cells(f, C_BANDEJA_PREV).Value = bCur
                ws.Cells(f, C_REVISADO_SN).Value = "No"
                ws.Cells(f, C_ACTUALIZ).Value = Now
                RepararBD = RepararBD + 1
            ElseIf Not esRowManRep And bCur = B_RESUELTOS And Len(encRep) = 0 And VarType(ws.Cells(f, C_RESOLUCION).Value) <> vbDate And _
               VarType(ws.Cells(f, C_FIN_PROY).Value) = vbDate And _
               SinAcentos(LCase$(Trim$(Txt(ws.Cells(f, C_REVISADO_SN).Value)))) <> "si" Then
                If EsFaseCoreProvision(tBD) Then bCur = B_CERRADO_SIP Else bCur = B_AVANZAR
                ws.Cells(f, C_BANDEJA).Value = bCur
                ws.Cells(f, C_BANDEJA_PREV).Value = bCur
                ws.Cells(f, C_TIPO_CIERRE).Value = IIf(bCur = B_CERRADO_SIP, "Cerrado en SIP+", "Avanzar fase")
                ws.Cells(f, C_SEGCPE).ClearContents
                ws.Cells(f, C_ACTUALIZ).Value = Now
                RepararBD = RepararBD + 1
            End If

            If (bCur = B_RESUELTOS Or bCur = B_REVISADOS) And Not EsFaseCoreProvision(tBD) Then
                tExecRep = FaseCoreDePregunta(tBD)
                If Len(tExecRep) > 0 And Not NoRequiereSegCPE(f) Then
                    clvOld = UCase$(Trim$(Txt(ws.Cells(f, C_CLAVE).Value)))
                    ws.Cells(f, C_TAREA).Value = tExecRep
                    If (EsFasePreguntaCPE(tBD) Or EsFasePreguntaRouterCP(tBD)) And Len(Trim$(Txt(ws.Cells(f, C_CPE).Value))) = 0 Then
                        ws.Cells(f, C_CPE).Value = "Sí"
                    End If
                    tBD = tExecRep
                    prefClv = UCase$(Trim$(Txt(ws.Cells(f, C_PROYECTO).Value)))
                    If Len(prefClv) = 0 Then prefClv = ExtraerIdSip(Txt(ws.Cells(f, C_ID_SIP).Value))
                    If Len(prefClv) > 0 Then
                        clvNew = prefClv & "|" & Esqueleto(tBD)
                        If Not dSeen.Exists(UCase$(clvNew)) Then
                            ws.Cells(f, C_CLAVE).Value = clvNew
                            dSeen(UCase$(clvNew)) = f
                        End If
                    End If
                    If EsFaseSegCpeCore(tBD) And VarType(ws.Cells(f, C_SEGCPE).Value) <> vbDate Then MarcarSegCPE f
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    RepararBD = RepararBD + 1
                Else
                    bCur = B_AVANZAR
                    ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                    ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Avanzar fase"
                    ws.Cells(f, C_RESOLUCION).ClearContents
                    ws.Cells(f, C_REVISION).ClearContents
                    ws.Cells(f, C_SEGCPE).ClearContents
                    ws.Cells(f, C_REVISADO_SN).Value = "No"
                    ws.Cells(f, C_ATP).Value = "No"
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    RepararBD = RepararBD + 1
                End If
            ElseIf Not esRowManRep And bCur = B_CERRADO_SIP And (Not (EsFaseCoreProvision(tBD) Or (EsFaseDesincRedReing(tBD) And EsTipoReingenieria(tipoEffRep))) Or _
                   EsSoloRevisarYAvanzar(tBD, Txt(ws.Cells(f, C_OBS).Value), tipoEffRep, Txt(ws.Cells(f, C_SERVICIO).Value), fasesRep)) Then
                bCur = B_AVANZAR
                ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                ws.Cells(f, C_TIPO_CIERRE).Value = "Avanzar fase"
                ws.Cells(f, C_ACTUALIZ).Value = Now
                RepararBD = RepararBD + 1
            ElseIf EsBandejaAbierta(bCur) Then
                If EsFasePreguntaCPE(tBD) And estMig <> "C" Then
                    If EsCpeCotizadoSi(ws.Cells(f, C_CPE).Value) Or SinAcentos(LCase$(Trim$(Txt(ws.Cells(f, C_CERT_OK).Value)))) = "si" Then
                        If Len(Trim$(Txt(ws.Cells(f, C_CPE).Value))) = 0 Then ws.Cells(f, C_CPE).Value = "Sí"
                        AvanzarTareaFila f, TAREA_CONFIG_CPE_OFICIAL, "CPE cotizado: Sí -> Configura CPE", B_EN_PROCESO
                        bCur = Txt(ws.Cells(f, C_BANDEJA).Value)
                        RepararBD = RepararBD + 1
                    ElseIf NoRequiereSegCPE(f) Then
                        bCur = B_AVANZAR
                        ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                        ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                        ws.Cells(f, C_TIPO_CIERRE).Value = "Avanzar fase"
                        ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                        estMig = "C"
                        If VarType(ws.Cells(f, C_FIN_PROY).Value) <> vbDate Then
                            ws.Cells(f, C_FIN_PROY).Value = Date
                            ws.Cells(f, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                        End If
                        ws.Cells(f, C_ULT_SEG).ClearContents
                        ws.Cells(f, C_PROX_SEG).ClearContents
                        ws.Cells(f, C_ACTUALIZ).Value = Now
                        RepararBD = RepararBD + 1
                    ElseIf bCur = B_EN_PROCESO Or bCur = B_POR_ASIGNAR Then
                        bCur = B_ESPERA_CPE
                        ws.Cells(f, C_BANDEJA).Value = B_ESPERA_CPE
                        ws.Cells(f, C_BANDEJA_PREV).Value = B_ESPERA_CPE
                        If VarType(ws.Cells(f, C_ULT_SEG).Value) <> vbDate Then ws.Cells(f, C_ULT_SEG).Value = Date
                        If VarType(ws.Cells(f, C_PROX_SEG).Value) <> vbDate Then ws.Cells(f, C_PROX_SEG).Value = ProximoSeguimiento(Date)
                        ws.Cells(f, C_ACTUALIZ).Value = Now
                        RepararBD = RepararBD + 1
                    End If
                ElseIf (EsFaseMonitoreo(tBD) Or EsFaseChecklist(tBD) Or (EsFasePreguntaProvision(tBD) And (Len(pKeyRep) = 0 Or Not dHasEjec.Exists(pKeyRep)))) And estMig <> "C" Then
                    If bCur = B_POR_ASIGNAR Then
                        bCur = B_EN_PROCESO
                        ws.Cells(f, C_BANDEJA).Value = B_EN_PROCESO
                        ws.Cells(f, C_BANDEJA_PREV).Value = B_EN_PROCESO
                        ws.Cells(f, C_ACTUALIZ).Value = Now
                        RepararBD = RepararBD + 1
                    End If
                ElseIf EsEstatusEsperaSIP(estMig, Txt(ws.Cells(f, C_STATUS_PROY).Value)) And EsFaseProvisionEspera(tBD) Then
                    If bCur <> B_ESPERA Then
                        bCur = B_ESPERA
                        ws.Cells(f, C_BANDEJA).Value = B_ESPERA
                        ws.Cells(f, C_BANDEJA_PREV).Value = B_ESPERA
                        If Len(Trim$(Txt(ws.Cells(f, C_MOTIVO_ESPERA).Value))) = 0 Then ws.Cells(f, C_MOTIVO_ESPERA).Value = "Cliente"
                        ws.Cells(f, C_ACTUALIZ).Value = Now
                        RepararBD = RepararBD + 1
                    End If
                ElseIf Not EsFaseCoreProvision(tBD) Then
                    bCur = B_AVANZAR
                    ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                    ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                    ws.Cells(f, C_TIPO_CIERRE).Value = "Avanzar fase"
                    ws.Cells(f, C_ULT_SEG).ClearContents
                    ws.Cells(f, C_PROX_SEG).ClearContents
                    ws.Cells(f, C_ACTUALIZ).Value = Now
                    RepararBD = RepararBD + 1
                End If
            End If

            ' 3) Completar Estatus_Tarea SOLO si está vacío (nunca sobrescribir A/C/D existente de fases_sip)
            Dim estRep As String, bandRepCur As String
            estRep = UCase$(Trim$(Txt(ws.Cells(f, C_ESTATUS_TAREA).Value)))
            bandRepCur = Txt(ws.Cells(f, C_BANDEJA).Value)
            If estRep <> "A" And estRep <> "C" And Not (estRep = "D" And (bandRepCur = B_ESPERA Or UCase$(Trim$(Txt(ws.Cells(f, C_STATUS_PROY).Value))) = "E")) Then
                If bandRepCur = B_CERRADO_SIP Then
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                    estRep = "C"
                    RepararBD = RepararBD + 1
                ElseIf bandRepCur <> B_AVANZAR Then
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                    estRep = "A"
                    RepararBD = RepararBD + 1
                End If
            End If
            If estRep = "A" Or estRep = "D" Then
                If Len(Trim$(Txt(ws.Cells(f, C_FIN_PROY).Value))) > 0 Then
                    ws.Cells(f, C_FIN_PROY).ClearContents
                    RepararBD = RepararBD + 1
                End If
            End If

            If InStr(Txt(ws.Cells(f, C_PROYECTO).Value), ChrW(160)) > 0 Or _
               StrComp(Txt(ws.Cells(f, C_PROYECTO).Value), Limpiar(Txt(ws.Cells(f, C_PROYECTO).Value)), vbBinaryCompare) <> 0 Then
                ws.Cells(f, C_PROYECTO).Value = Limpiar(Txt(ws.Cells(f, C_PROYECTO).Value))
                RepararBD = RepararBD + 1
            End If
            proyRep = Trim$(Txt(ws.Cells(f, C_PROYECTO).Value))
            regTxt = NormalizarRegion(Txt(ws.Cells(f, C_REGION).Value))
            If Len(regTxt) = 0 And Len(proyRep) > 0 Then regTxt = RegionDesdeCodigoSip(proyRep)
            If Len(regTxt) > 0 And StrComp(Txt(ws.Cells(f, C_REGION).Value), regTxt, vbBinaryCompare) <> 0 Then
                ws.Cells(f, C_REGION).Value = regTxt
                RepararBD = RepararBD + 1
            End If
            tmpCorr = Txt(ws.Cells(f, C_TIPO).Value)
            If InStr(tmpCorr, ChrW(65533)) > 0 Or InStr(tmpCorr, "?") > 0 Then
                If StrComp(tmpCorr, CorregirTexto(tmpCorr), vbBinaryCompare) <> 0 Then
                    ws.Cells(f, C_TIPO).Value = CorregirTexto(tmpCorr)
                    RepararBD = RepararBD + 1
                End If
            End If
            tmpCorr = Txt(ws.Cells(f, C_CLIENTE).Value)
            If InStr(tmpCorr, ChrW(65533)) > 0 Or InStr(tmpCorr, "?") > 0 Then
                If StrComp(tmpCorr, CorregirTexto(tmpCorr), vbBinaryCompare) <> 0 Then
                    ws.Cells(f, C_CLIENTE).Value = CorregirTexto(tmpCorr)
                    RepararBD = RepararBD + 1
                End If
            End If
            tmpCorr = Txt(ws.Cells(f, C_SERVICIO).Value)
            If InStr(tmpCorr, ChrW(65533)) > 0 Or InStr(tmpCorr, "?") > 0 Then
                If StrComp(tmpCorr, CorregirTexto(tmpCorr), vbBinaryCompare) <> 0 Then
                    ws.Cells(f, C_SERVICIO).Value = CorregirTexto(tmpCorr)
                    RepararBD = RepararBD + 1
                End If
            End If
            If Len(encRep) > 0 Then
                encRepNorm = NormalizarEncargado(encRep, dRecRep)
                If Len(encRepNorm) > 0 And StrComp(encRep, encRepNorm, vbBinaryCompare) <> 0 Then
                    ws.Cells(f, C_ENCARGADO).Value = encRepNorm
                    RepararBD = RepararBD + 1
                End If
            End If
            ' Limpieza de espacios no separables en Observaciones y Comentarios
            If InStr(Txt(ws.Cells(f, C_OBS).Value), ChrW(160)) > 0 Then
                ws.Cells(f, C_OBS).Value = Limpiar(Txt(ws.Cells(f, C_OBS).Value))
            End If
            If InStr(Txt(ws.Cells(f, C_COMENT).Value), ChrW(160)) > 0 Then
                ws.Cells(f, C_COMENT).Value = Limpiar(Txt(ws.Cells(f, C_COMENT).Value))
            End If

            ' 4) Revisados sin Fecha revisión (toma Fin fase / Fin proyecto) y ATP obligatorio en Revisados (>= 01/12/2026)
            aplicaAtpRep = FilaAplicaATPBD(ws, f)
            If Txt(ws.Cells(f, C_BANDEJA).Value) = B_REVISADOS Then
                If VarType(ws.Cells(f, C_REVISION).Value) <> vbDate Then
                    If VarType(ws.Cells(f, C_RESOLUCION).Value) = vbDate Then
                        ws.Cells(f, C_REVISION).Value = ws.Cells(f, C_RESOLUCION).Value
                        RepararBD = RepararBD + 1
                    ElseIf VarType(ws.Cells(f, C_FIN_PROY).Value) = vbDate Then
                        ws.Cells(f, C_REVISION).Value = ws.Cells(f, C_FIN_PROY).Value
                        RepararBD = RepararBD + 1
                    End If
                End If
                If Txt(ws.Cells(f, C_REVISADO_SN).Value) <> "Sí" Then ws.Cells(f, C_REVISADO_SN).Value = "Sí"
                If aplicaAtpRep Then
                    If Txt(ws.Cells(f, C_ATP).Value) <> "Sí" Then
                        ws.Cells(f, C_ATP).Value = "Sí"
                        RepararBD = RepararBD + 1
                    End If
                ElseIf Txt(ws.Cells(f, C_ATP).Value) <> "No" Then
                    ws.Cells(f, C_ATP).Value = "No"
                    RepararBD = RepararBD + 1
                End If
            Else
                If Txt(ws.Cells(f, C_REVISADO_SN).Value) <> "No" Then ws.Cells(f, C_REVISADO_SN).Value = "No"
                If Not aplicaAtpRep Then
                    If Txt(ws.Cells(f, C_ATP).Value) <> "No" Then
                        ws.Cells(f, C_ATP).Value = "No"
                        RepararBD = RepararBD + 1
                    End If
                ElseIf EsATPSi(ws.Cells(f, C_ATP).Value) Then
                    If Txt(ws.Cells(f, C_ATP).Value) <> "Sí" Then ws.Cells(f, C_ATP).Value = "Sí"
                ElseIf Txt(ws.Cells(f, C_ATP).Value) <> "No" Then
                    ws.Cells(f, C_ATP).Value = "No"
                End If
            End If
        End If
    Next
    Application.EnableEvents = ev
    Dim nDupElim As Long, nDupNorm As Long, nDupResc As Long, nParEj As Long, nPregAvz As Long, nPurgeNrp As Long, nCsvPurge As Long
    nDupElim = DepurarDuplicadosBD(nDupNorm, nDupResc)
    nParEj = SincronizarParesAnalisisEjecucion()
    nPregAvz = SincronizarFasesPreguntaAvanzar()
    nPurgeNrp = PurgarAvanzarEstatusInvalido()
    nCsvPurge = DepurarFasesInvalidasVsCSV()
    RepararBD = RepararBD + nDupElim + nDupNorm + nParEj + nPregAvz + nPurgeNrp + nCsvPurge
End Function

' Macro pública (Alt+F8 -> DepurarDuplicadosProvision): consolida pares abiertos Pregunta/Core del mismo proyecto,
' depura duplicados conservando el registro con más columnas llenas y mayor antigüedad, y rescata campos vacíos.
Public Sub DepurarDuplicadosProvision()
    Dim nElim As Long, nNorm As Long, nResc As Long, nRep As Long
    IniciarEventos
    nRep = RepararBD()
    nElim = DepurarDuplicadosBD(nNorm, nResc)
    mCambiosNube = True
    RefrescarTodo True
    MsgBox "Validación y depuración V47 completada:" & vbCrLf & vbCrLf & _
           "• Ajustes y consolidaciones aplicadas en BD_Proyectos: " & (nRep + nNorm) & vbCrLf & _
           "• Duplicados adicionales eliminados en esta pasada: " & nElim & vbCrLf & _
           "• Campos vacíos rescatados: " & nResc & vbCrLf & vbCrLf & _
           "Los proyectos abiertos quedaron consolidados sin duplicar preguntas con fases Core.", _
           vbInformation, "Depurar Duplicados V47"
End Sub

Private Function ContarColumnasLlenasBD(ByRef datos As Variant, ByVal i As Long) As Long
    Dim cols As Variant, k As Long
    cols = Array(C_ID_SIP, C_PROYECTO, C_ESTATUS_TAREA, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, C_ENCARGADO, _
                 C_CPE, C_CERT_OK, C_INICIO, C_INI_PROY, C_FIN_PROY, C_RESOLUCION, C_DIAS_ESPERA, C_PROX_SEG, _
                 C_COMENT, C_OBS, C_ULT_SEG, C_CERT, C_SEGCPE, C_REVISION)
    For k = LBound(cols) To UBound(cols)
        If Len(Trim$(Txt(datos(i, CLng(cols(k)))))) > 0 Then ContarColumnasLlenasBD = ContarColumnasLlenasBD + 1
    Next
End Function

' Prioridad de bandeja para conservar el registro de mayor jerarquía al deduplicar.
Private Function PrioridadBandejaDedup(ByVal b As String) As Long
    Select Case b
        Case B_REVISADOS: PrioridadBandejaDedup = 5
        Case B_RESUELTOS: PrioridadBandejaDedup = 4
        Case B_CERRADO_SIP: PrioridadBandejaDedup = 3
        Case B_POR_ASIGNAR, B_EN_PROCESO, B_ESPERA, B_ESPERA_CPE: PrioridadBandejaDedup = 2
        Case B_AVANZAR: PrioridadBandejaDedup = 1
        Case Else: PrioridadBandejaDedup = 0
    End Select
End Function

' Devuelve True si iCand es mejor ganador que iBest:
' 1) Jerarquía de bandeja; 2) Más columnas con información; 3) Fecha de carga más antigua; 4) Inicio fase más antiguo; 5) Fila anterior.
Private Function EsMejorRegistroBD(ByRef datos As Variant, ByVal iCand As Long, ByVal iBest As Long) As Boolean
    Dim rCand As Long, rBest As Long, fCand As Long, fBest As Long
    Dim cCand As Double, cBest As Double, iniCand As Double, iniBest As Double
    rCand = PrioridadBandejaDedup(Txt(datos(iCand, C_BANDEJA)))
    rBest = PrioridadBandejaDedup(Txt(datos(iBest, C_BANDEJA)))
    If rCand <> rBest Then
        EsMejorRegistroBD = (rCand > rBest)
        Exit Function
    End If
    fCand = ContarColumnasLlenasBD(datos, iCand)
    fBest = ContarColumnasLlenasBD(datos, iBest)
    If fCand <> fBest Then
        EsMejorRegistroBD = (fCand > fBest)
        Exit Function
    End If
    If VarType(datos(iCand, C_CARGA)) = vbDate Then cCand = CDbl(datos(iCand, C_CARGA)) Else cCand = 999999#
    If VarType(datos(iBest, C_CARGA)) = vbDate Then cBest = CDbl(datos(iBest, C_CARGA)) Else cBest = 999999#
    If cCand <> cBest Then
        EsMejorRegistroBD = (cCand < cBest)
        Exit Function
    End If
    If VarType(datos(iCand, C_INICIO)) = vbDate Then iniCand = CDbl(datos(iCand, C_INICIO)) Else iniCand = 999999#
    If VarType(datos(iBest, C_INICIO)) = vbDate Then iniBest = CDbl(datos(iBest, C_INICIO)) Else iniBest = 999999#
    If iniCand <> iniBest Then
        EsMejorRegistroBD = (iniCand < iniBest)
        Exit Function
    End If
    EsMejorRegistroBD = (iCand < iBest)
End Function

' Unifica nombres de fase oficiales y elimina duplicados por (ID/Proyecto | Tarea normalizada),
' conservando el registro con mayor cantidad de columnas llenas y mayor antigüedad, y rescatando campos vacíos.
Private Function DepurarDuplicadosBD(Optional ByRef nNormalizadas As Long = 0, _
                                     Optional ByRef nRescatados As Long = 0) As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, k As Long, ev As Boolean, filtros As Variant
    Dim dGrupo As Object, idSip As String, pKey As String, tNorm As String, clvCan As String
    Dim idxBest As Long, idxLoser As Long, colResc As Variant, colRescPreg As Variant, cCol As Long
    Dim aEliminar() As Long, nElim As Long, fWin As Long, fDup As Long
    Dim pWin As String, pDup As String, prefClv As String, clvFinal As String
    Dim vKey As Variant, p1 As Long, p2 As Long, tmp As Long
    Dim elim() As Boolean, dOpenCoreIdx As Object, kCorePair As String, tCorePair As String
    Dim bWin As String, bLos As String
    Dim dIniProyPair As Object, dMetaProy As Object, dEncApa As Object, dClvUsed As Object
    Dim metaArr As Variant, mFields As Variant, mColIdx As Long, kMeta As Long
    Dim encCurRow As String, oldClvK As String, pMetaNew As String, tmpS As String, vIniTmp As Variant

    Set ws = HojaBD
    ev = EventosOff()
    filtros = GuardarYQuitarFiltros(ws)
    datos = LeerBD(n)
    If n = 0 Then
        RestaurarFiltros ws, ws.Range("A1").Resize(1, N_COLS_BD), filtros
        Application.EnableEvents = ev
        Exit Function
    End If

    AsegurarDicEliminadosBD
    Set dGrupo = NuevoDic()
    ReDim aEliminar(1 To n)
    ReDim elim(1 To n)
    colResc = Array(C_ID_SIP, C_PROYECTO, C_ESTATUS_TAREA, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, C_ENCARGADO, _
                    C_CPE, C_CERT_OK, C_INICIO, C_INI_PROY, C_FIN_PROY, C_RESOLUCION, C_DIAS_ESPERA, C_PROX_SEG, _
                    C_MOTIVO_ESPERA, _
                    C_COMENT, C_OBS, C_ULT_SEG, C_CERT, C_SEGCPE, C_REVISION)
    colRescPreg = Array(C_ID_SIP, C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, C_ENCARGADO, _
                        C_CPE, C_CERT_OK, C_INI_PROY, C_COMENT, C_OBS, C_CERT)

    For i = 1 To n
        tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
        If StrComp(Trim$(Txt(datos(i, C_TAREA))), tNorm, vbBinaryCompare) <> 0 Then
            ws.Cells(i + 1, C_TAREA).Value = tNorm
            datos(i, C_TAREA) = tNorm
            nNormalizadas = nNormalizadas + 1
        End If
        idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
        pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
        If Len(pKey) > 0 And Len(tNorm) > 0 Then
            clvCan = UCase$(pKey & "|" & Esqueleto(tNorm))
            If Not dGrupo.Exists(clvCan) Then
                dGrupo(clvCan) = i
            Else
                idxBest = CLng(dGrupo(clvCan))
                If EsMejorRegistroBD(datos, i, idxBest) Then
                    idxLoser = idxBest
                    idxBest = i
                    dGrupo(clvCan) = idxBest
                Else
                    idxLoser = i
                End If
                fWin = idxBest + 1
                fDup = idxLoser + 1
                ' Rescatar campos vacíos del duplicado sin sobrescribir datos del ganador
                For k = LBound(colResc) To UBound(colResc)
                    cCol = CLng(colResc(k))
                    If Len(Trim$(Txt(datos(idxBest, cCol)))) = 0 And Len(Trim$(Txt(datos(idxLoser, cCol)))) > 0 Then
                        ws.Cells(fWin, cCol).Value = datos(idxLoser, cCol)
                        datos(idxBest, cCol) = datos(idxLoser, cCol)
                        nRescatados = nRescatados + 1
                    End If
                Next
                ' Restaurar código de proyecto si el ganador tenía un prefijo truncado (ej. EGPR_CCS_793199 vs SEGPR_CCS_793199)
                pWin = Trim$(Txt(datos(idxBest, C_PROYECTO)))
                pDup = Trim$(Txt(datos(idxLoser, C_PROYECTO)))
                If Len(pWin) > 0 And Len(pDup) > Len(pWin) Then
                    If StrComp(Right$(pDup, Len(pWin)), pWin, vbTextCompare) = 0 Then
                        ws.Cells(fWin, C_PROYECTO).Value = pDup
                        datos(idxBest, C_PROYECTO) = pDup
                        nRescatados = nRescatados + 1
                    End If
                End If
                ' Si un caso en Aprovisionamientos realizados se fusiona con su par Cerrado en SIP+, hereda Estatus_Tarea = C y Fin proyecto
                bWin = Txt(datos(idxBest, C_BANDEJA))
                bLos = Txt(datos(idxLoser, C_BANDEJA))
                If bWin = B_CERRADO_SIP And (bLos = B_RESUELTOS Or bLos = B_REVISADOS) Then
                    ws.Cells(fWin, C_BANDEJA).Value = bLos
                    ws.Cells(fWin, C_BANDEJA_PREV).Value = bLos
                    datos(idxBest, C_BANDEJA) = bLos
                    If bLos = B_REVISADOS Then
                        ws.Cells(fWin, C_REVISADO_SN).Value = "Sí"
                        datos(idxBest, C_REVISADO_SN) = "Sí"
                        If FilaAplicaATPBD(ws, fWin) Then
                            ws.Cells(fWin, C_ATP).Value = "Sí"
                            datos(idxBest, C_ATP) = "Sí"
                        Else
                            ws.Cells(fWin, C_ATP).Value = "No"
                            datos(idxBest, C_ATP) = "No"
                        End If
                    End If
                    bWin = bLos
                End If
                If FilaAplicaATPBD(ws, fWin) Then
                    If Not EsATPSi(datos(idxBest, C_ATP)) And EsATPSi(datos(idxLoser, C_ATP)) Then
                        ws.Cells(fWin, C_ATP).Value = "Sí"
                        datos(idxBest, C_ATP) = "Sí"
                        nRescatados = nRescatados + 1
                    End If
                ElseIf Txt(datos(idxBest, C_ATP)) <> "No" Then
                    ws.Cells(fWin, C_ATP).Value = "No"
                    datos(idxBest, C_ATP) = "No"
                End If
                If (bWin = B_RESUELTOS Or bWin = B_REVISADOS) And _
                   (bLos = B_CERRADO_SIP Or UCase$(Trim$(Txt(datos(idxLoser, C_ESTATUS_TAREA)))) = "C") Then
                    If UCase$(Trim$(Txt(datos(idxBest, C_ESTATUS_TAREA)))) <> "C" Then
                        ws.Cells(fWin, C_ESTATUS_TAREA).Value = "C"
                        datos(idxBest, C_ESTATUS_TAREA) = "C"
                        nRescatados = nRescatados + 1
                    End If
                    If VarType(datos(idxBest, C_FIN_PROY)) <> vbDate And VarType(datos(idxLoser, C_FIN_PROY)) = vbDate Then
                        ws.Cells(fWin, C_FIN_PROY).Value = Int(datos(idxLoser, C_FIN_PROY))
                        datos(idxBest, C_FIN_PROY) = Int(datos(idxLoser, C_FIN_PROY))
                        nRescatados = nRescatados + 1
                    End If
                ElseIf bWin = B_AVANZAR And UCase$(Trim$(Txt(datos(idxLoser, C_ESTATUS_TAREA)))) = "C" Then
                    If UCase$(Trim$(Txt(datos(idxBest, C_ESTATUS_TAREA)))) <> "C" Then
                        ws.Cells(fWin, C_ESTATUS_TAREA).Value = "C"
                        datos(idxBest, C_ESTATUS_TAREA) = "C"
                        nRescatados = nRescatados + 1
                    End If
                    If VarType(datos(idxBest, C_FIN_PROY)) <> vbDate And VarType(datos(idxLoser, C_FIN_PROY)) = vbDate Then
                        ws.Cells(fWin, C_FIN_PROY).Value = Int(datos(idxLoser, C_FIN_PROY))
                        datos(idxBest, C_FIN_PROY) = Int(datos(idxLoser, C_FIN_PROY))
                        nRescatados = nRescatados + 1
                    End If
                End If
                If Len(Trim$(Txt(datos(idxLoser, C_CLAVE)))) > 0 Then
                    mDeletedRecordKeys(UCase$(Trim$(Txt(datos(idxLoser, C_CLAVE))))) = True
                End If
                elim(idxLoser) = True
                nElim = nElim + 1
                aEliminar(nElim) = fDup
            End If
        End If
    Next

    ' Paso 2: Si ya existe la fase Core del mismo proyecto (abierta, aprovisionada o cerrada), conservar la Pregunta en "Avanzar fase"
    ' (rescatando primero cualquier metadato vacío hacia la fase Core, sin eliminar la fila de Pregunta).
    Set dOpenCoreIdx = NuevoDic()
    For i = 1 To n
        If Not elim(i) Then
            tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
            If Txt(datos(i, C_BANDEJA)) <> B_AVANZAR And EsFaseCoreProvision(tNorm) Then
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
                If Len(pKey) > 0 Then
                    kCorePair = UCase$(pKey & "|" & Esqueleto(tNorm))
                    If Not dOpenCoreIdx.Exists(kCorePair) Then dOpenCoreIdx(kCorePair) = i
                End If
            End If
        End If
    Next
    For i = 1 To n
        If Not elim(i) Then
            tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
            If Txt(datos(i, C_BANDEJA)) <> B_AVANZAR And EsFasePreguntaCore(tNorm) Then
                tCorePair = FaseCoreDePregunta(tNorm)
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
                If Len(pKey) > 0 And Len(tCorePair) > 0 Then
                    kCorePair = UCase$(pKey & "|" & Esqueleto(tCorePair))
                    If dOpenCoreIdx.Exists(kCorePair) Then
                        idxBest = CLng(dOpenCoreIdx(kCorePair))
                        idxLoser = i
                        fWin = idxBest + 1
                        fDup = idxLoser + 1
                        For k = LBound(colRescPreg) To UBound(colRescPreg)
                            cCol = CLng(colRescPreg(k))
                            If Len(Trim$(Txt(datos(idxBest, cCol)))) = 0 And Len(Trim$(Txt(datos(idxLoser, cCol)))) > 0 Then
                                ws.Cells(fWin, cCol).Value = datos(idxLoser, cCol)
                                datos(idxBest, cCol) = datos(idxLoser, cCol)
                                nRescatados = nRescatados + 1
                            End If
                        Next
                        pWin = Trim$(Txt(datos(idxBest, C_PROYECTO)))
                        pDup = Trim$(Txt(datos(idxLoser, C_PROYECTO)))
                        If Len(pWin) > 0 And Len(pDup) > Len(pWin) Then
                            If StrComp(Right$(pDup, Len(pWin)), pWin, vbTextCompare) = 0 Then
                                ws.Cells(fWin, C_PROYECTO).Value = pDup
                                datos(idxBest, C_PROYECTO) = pDup
                                nRescatados = nRescatados + 1
                            End If
                        End If
                        If Txt(datos(idxBest, C_BANDEJA)) = B_POR_ASIGNAR And Len(Trim$(Txt(datos(idxBest, C_ENCARGADO)))) > 0 Then
                            ws.Cells(fWin, C_BANDEJA).Value = B_EN_PROCESO
                            ws.Cells(fWin, C_BANDEJA_PREV).Value = B_EN_PROCESO
                            datos(idxBest, C_BANDEJA) = B_EN_PROCESO
                        End If
                        ws.Cells(fDup, C_BANDEJA).Value = B_AVANZAR
                        ws.Cells(fDup, C_BANDEJA_PREV).Value = B_AVANZAR
                        ws.Cells(fDup, C_TIPO_CIERRE).Value = "Avanzar fase"
                        ws.Cells(fDup, C_ESTATUS_TAREA).Value = "C"
                        datos(idxLoser, C_ESTATUS_TAREA) = "C"
                        If VarType(datos(idxLoser, C_FIN_PROY)) <> vbDate Then
                            If VarType(datos(idxBest, C_INICIO)) = vbDate Then
                                ws.Cells(fDup, C_FIN_PROY).Value = Int(datos(idxBest, C_INICIO))
                            ElseIf VarType(datos(idxBest, C_INI_PROY)) = vbDate Then
                                ws.Cells(fDup, C_FIN_PROY).Value = Int(datos(idxBest, C_INI_PROY))
                            ElseIf VarType(datos(idxBest, C_FIN_PROY)) = vbDate Then
                                ws.Cells(fDup, C_FIN_PROY).Value = Int(datos(idxBest, C_FIN_PROY))
                            Else
                                ws.Cells(fDup, C_FIN_PROY).Value = Date
                            End If
                            ws.Cells(fDup, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
                        End If
                        ws.Cells(fDup, C_ULT_SEG).ClearContents
                        ws.Cells(fDup, C_PROX_SEG).ClearContents
                        ws.Cells(fDup, C_RESOLUCION).ClearContents
                        ws.Cells(fDup, C_REVISION).ClearContents
                        ws.Cells(fDup, C_SEGCPE).ClearContents
                        ws.Cells(fDup, C_REVISADO_SN).Value = "No"
                        ws.Cells(fDup, C_ATP).Value = "No"
                        ws.Cells(fDup, C_ACTUALIZ).Value = Now
                        datos(idxLoser, C_BANDEJA) = B_AVANZAR
                        mCambiosNube = True
                    End If
                End If
            End If
        End If
    Next

    ' Paso 3: Enriquecer filas Core sin metadatos/Encargado/Inicio proyecto desde filas hermanas del mismo proyecto
    ' (Analisis Provision Acceso y Ejecucion Provision SIEMPRE permanecen como 2 fases de ejecución independientes).
    Set dMetaProy = NuevoDic()
    Set dEncApa = NuevoDic()
    Set dIniProyPair = NuevoDic()
    Set dClvUsed = NuevoDic()
    mFields = Array(C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION)
    For i = 1 To n
        If Not elim(i) Then
            oldClvK = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
            If Len(oldClvK) > 0 Then dClvUsed(oldClvK) = i
            idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
            If Len(pKey) > 0 Then
                If Not dMetaProy.Exists(pKey) Then dMetaProy(pKey) = Array("", "", "", "", "")
                metaArr = dMetaProy(pKey)
                For kMeta = 0 To 4
                    mColIdx = CLng(mFields(kMeta))
                    tmpS = Trim$(Txt(datos(i, mColIdx)))
                    If Len(tmpS) > 0 Then
                        If Len(CStr(metaArr(kMeta))) = 0 Or _
                           (kMeta = 0 And Len(tmpS) > Len(CStr(metaArr(0))) And StrComp(Right$(tmpS, Len(CStr(metaArr(0)))), CStr(metaArr(0)), vbTextCompare) = 0) Then
                            metaArr(kMeta) = tmpS
                        End If
                    End If
                Next
                dMetaProy(pKey) = metaArr
                If VarType(datos(i, C_INI_PROY)) = vbDate Then
                    vIniTmp = Int(datos(i, C_INI_PROY))
                    If Not dIniProyPair.Exists(pKey) Then
                        dIniProyPair(pKey) = vIniTmp
                    ElseIf vIniTmp < dIniProyPair(pKey) Then
                        dIniProyPair(pKey) = vIniTmp
                    End If
                End If
                tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
                encCurRow = Trim$(Txt(datos(i, C_ENCARGADO)))
                If Len(encCurRow) > 0 And (EsFaseAnalisisAcceso(tNorm) Or EsFaseEjecucionProvision(tNorm)) And Not dEncApa.Exists(pKey) Then
                    dEncApa(pKey) = encCurRow
                End If
            End If
        End If
    Next

    For i = 1 To n
        If Not elim(i) Then
            tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
            idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
            If Len(pKey) > 0 And dMetaProy.Exists(pKey) Then
                metaArr = dMetaProy(pKey)
                For kMeta = 0 To 4
                    mColIdx = CLng(mFields(kMeta))
                    pMetaNew = CStr(metaArr(kMeta))
                    If Len(pMetaNew) > 0 Then
                        tmpS = Trim$(Txt(datos(i, mColIdx)))
                        If Len(tmpS) = 0 Or _
                           (kMeta = 0 And Len(pMetaNew) > Len(tmpS) And StrComp(Right$(pMetaNew, Len(tmpS)), tmpS, vbTextCompare) = 0) Then
                            ws.Cells(i + 1, mColIdx).Value = pMetaNew
                            datos(i, mColIdx) = pMetaNew
                            nRescatados = nRescatados + 1
                        End If
                    End If
                Next
            End If
            If Len(Trim$(Txt(datos(i, C_REGION)))) = 0 And Len(Trim$(Txt(datos(i, C_PROYECTO)))) > 0 Then
                pMetaNew = RegionDesdeCodigoSip(Txt(datos(i, C_PROYECTO)))
                If Len(pMetaNew) > 0 Then
                    ws.Cells(i + 1, C_REGION).Value = pMetaNew
                    datos(i, C_REGION) = pMetaNew
                    nRescatados = nRescatados + 1
                End If
            End If
            If EsFaseCoreProvision(tNorm) Or EsFasePreguntaCore(tNorm) Or EsFaseMonitoreo(tNorm) Then
                ' Completa Inicio proyecto en celdas vacías entre fases del mismo proyecto para TTM 15d global
                ' (sin sobrescribir una FECHA_INICIO existente ni tocar Inicio fase).
                If VarType(datos(i, C_INI_PROY)) <> vbDate And Len(pKey) > 0 Then
                    If dIniProyPair.Exists(pKey) Then
                        ws.Cells(i + 1, C_INI_PROY).Value = dIniProyPair(pKey)
                        datos(i, C_INI_PROY) = dIniProyPair(pKey)
                        nRescatados = nRescatados + 1
                    End If
                End If
                If (EsFaseEjecucionProvision(tNorm) Or EsFaseAnalisisAcceso(tNorm) Or EsFaseDesincRecursos(tNorm)) And Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0 And Len(pKey) > 0 Then
                    If dEncApa.Exists(pKey) Then
                        ws.Cells(i + 1, C_ENCARGADO).Value = CStr(dEncApa(pKey))
                        datos(i, C_ENCARGADO) = CStr(dEncApa(pKey))
                        nRescatados = nRescatados + 1
                    End If
                End If
                prefClv = UCase$(Trim$(Txt(datos(i, C_PROYECTO))))
                If Len(prefClv) = 0 Then prefClv = idSip
                If Len(prefClv) > 0 Then
                    clvFinal = prefClv & "|" & Esqueleto(tNorm)
                    oldClvK = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                    If oldClvK <> UCase$(clvFinal) And Not dClvUsed.Exists(UCase$(clvFinal)) Then
                        ws.Cells(i + 1, C_CLAVE).Value = clvFinal
                        If Len(oldClvK) > 0 Then
                            mDeletedRecordKeys(oldClvK) = True
                            If dClvUsed.Exists(oldClvK) Then dClvUsed.Remove oldClvK
                        End If
                        dClvUsed(UCase$(clvFinal)) = i
                    End If
                End If
            End If
        End If
    Next

    ' Normalizar la Clave en los ganadores para fases Core y Preguntas (sin fusionar fases distintas entre sí)
    For Each vKey In dGrupo.Keys
        idxBest = CLng(dGrupo(vKey))
        If Not elim(idxBest) Then
        tNorm = Txt(datos(idxBest, C_TAREA))
        If EsFaseCoreProvision(tNorm) Or EsFasePreguntaCore(tNorm) Then
            prefClv = UCase$(Trim$(Txt(datos(idxBest, C_PROYECTO))))
            If Len(prefClv) = 0 Then prefClv = ExtraerIdSip(Txt(datos(idxBest, C_ID_SIP)))
            If Len(prefClv) > 0 Then
                clvFinal = prefClv & "|" & Esqueleto(tNorm)
                If UCase$(Trim$(Txt(datos(idxBest, C_CLAVE)))) <> UCase$(clvFinal) Then
                    ws.Cells(idxBest + 1, C_CLAVE).Value = clvFinal
                End If
            End If
        End If
        End If
    Next

    ' Eliminar duplicados en lote (bloques de 50 filas con Union)
    If nElim > 0 Then
        EliminarFilasEnLote ws, aEliminar, nElim
        mCambiosNube = True
    End If

    RestaurarFiltros ws, ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFila(ws, C_CLAVE), N_COLS_BD)), filtros
    Application.EnableEvents = ev
    DepurarDuplicadosBD = nElim
End Function

' Garantiza que todo proyecto con "Analisis Provision Acceso" en Aprovisionamientos realizados (B_RESUELTOS/B_REVISADOS)
' tenga su segunda fase de ejecución "Ejecucion Provision" tratada de forma coherente:
' - Si "Ejecucion Provision" ya existe en Cerrado en SIP+ (est=C), la promueve a Aprovisionamientos realizados/Revisados
'   heredando metadatos y fechas (solo si faltaba Fin fase) para contar ambas fases en Conciliación y Producción.
' - Si aún no existe fila de "Ejecucion Provision" (p. ej. APA aprovisionado pero abierto en SIP+), la abre en En proceso.
' - Los casos de APA que siguen abiertos en En proceso o cerrados sin aprovisionar en Cerrado en SIP+ no se tocan.
Private Function SincronizarParesAnalisisEjecucion() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, ev As Boolean
    Dim dEjByProy As Object, dClvUsed As Object, idSip As String, pKey As String
    Dim tNom As String, clvU As String, bApa As String, bEj As String
    Dim iEj As Long, fEj As Long, fApa As Long, fNew As Long, nSync As Long
    Dim colResc As Variant, kCol As Long, cCol As Long
    Dim pApa As String, pEj As String, clvNew As String, oldClvK As String
    Dim vRes As Variant

    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    Set dEjByProy = NuevoDic()
    Set dClvUsed = NuevoDic()
    AsegurarDicEliminadosBD

    For i = 1 To n
        clvU = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
        If Len(clvU) > 0 Then dClvUsed(clvU) = i + 1
        tNom = Txt(datos(i, C_TAREA))
        If EsFaseEjecucionProvision(tNom) Then
            idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
            If Len(pKey) > 0 And Not dEjByProy.Exists(pKey) Then
                dEjByProy(pKey) = i
            End If
        End If
    Next

    colResc = Array(C_ID_SIP, C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, C_ENCARGADO, C_INI_PROY)
    ev = EventosOff()
    For i = 1 To n
        If EsFaseAnalisisAcceso(Txt(datos(i, C_TAREA))) Then
            bApa = Txt(datos(i, C_BANDEJA))
            If bApa = B_RESUELTOS Or bApa = B_REVISADOS Then
                idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
                If Len(pKey) > 0 Then
                    If dEjByProy.Exists(pKey) Then
                        iEj = CLng(dEjByProy(pKey))
                        fEj = iEj + 1
                        fApa = i + 1
                        bEj = Txt(ws.Cells(fEj, C_BANDEJA).Value)
                        If bEj = B_CERRADO_SIP Then
                            For kCol = LBound(colResc) To UBound(colResc)
                                cCol = CLng(colResc(kCol))
                                If Len(Trim$(Txt(ws.Cells(fEj, cCol).Value))) = 0 And Len(Trim$(Txt(ws.Cells(fApa, cCol).Value))) > 0 Then
                                    ws.Cells(fEj, cCol).Value = ws.Cells(fApa, cCol).Value
                                End If
                            Next
                            pApa = Trim$(Txt(ws.Cells(fApa, C_PROYECTO).Value))
                            pEj = Trim$(Txt(ws.Cells(fEj, C_PROYECTO).Value))
                            If Len(pApa) > 0 And (Len(pEj) = 0 Or (Len(pApa) > Len(pEj) And StrComp(Right$(pApa, Len(pEj)), pEj, vbTextCompare) = 0)) Then
                                ws.Cells(fEj, C_PROYECTO).Value = pApa
                                pEj = pApa
                            End If
                            If Len(pEj) > 0 Then
                                clvNew = UCase$(pEj) & "|" & Esqueleto(TAREA_EJECUCION_OFICIAL)
                                oldClvK = UCase$(Trim$(Txt(ws.Cells(fEj, C_CLAVE).Value)))
                                If oldClvK <> UCase$(clvNew) And Not dClvUsed.Exists(UCase$(clvNew)) Then
                                    ws.Cells(fEj, C_CLAVE).Value = clvNew
                                    If Len(oldClvK) > 0 Then mDeletedRecordKeys(oldClvK) = True
                                    dClvUsed(UCase$(clvNew)) = fEj
                                End If
                            End If
                            ws.Cells(fEj, C_BANDEJA).Value = bApa
                            ws.Cells(fEj, C_BANDEJA_PREV).Value = bApa
                            ws.Cells(fEj, C_TIPO_CIERRE).Value = "Aprovisionamiento"
                            If VarType(ws.Cells(fEj, C_RESOLUCION).Value) <> vbDate Then
                                If VarType(ws.Cells(fEj, C_FIN_PROY).Value) = vbDate Then
                                    vRes = Int(ws.Cells(fEj, C_FIN_PROY).Value) + TimeSerial(12, 0, 0)
                                Else
                                    vRes = Now
                                End If
                                ws.Cells(fEj, C_RESOLUCION).Value = vRes
                                ws.Cells(fEj, C_RESOLUCION).NumberFormat = "dd/mm/yyyy hh:mm"
                            End If
                            If bApa = B_REVISADOS Then
                                ws.Cells(fEj, C_REVISADO_SN).Value = "Sí"
                                ws.Cells(fEj, C_ATP).Value = IIf(FilaAplicaATPBD(ws, fEj), "Sí", "No")
                                If VarType(ws.Cells(fEj, C_REVISION).Value) <> vbDate Then
                                    If VarType(ws.Cells(fApa, C_REVISION).Value) = vbDate Then
                                        ws.Cells(fEj, C_REVISION).Value = ws.Cells(fApa, C_REVISION).Value
                                    Else
                                        ws.Cells(fEj, C_REVISION).Value = ws.Cells(fEj, C_RESOLUCION).Value
                                    End If
                                    ws.Cells(fEj, C_REVISION).NumberFormat = "dd/mm/yyyy hh:mm"
                                End If
                            Else
                                ws.Cells(fEj, C_REVISADO_SN).Value = "No"
                                ws.Cells(fEj, C_REVISION).ClearContents
                                If Not FilaAplicaATPBD(ws, fEj) Then
                                    ws.Cells(fEj, C_ATP).Value = "No"
                                ElseIf EsATPSi(ws.Cells(fApa, C_ATP).Value) Then
                                    ws.Cells(fEj, C_ATP).Value = "Sí"
                                ElseIf Len(Trim$(Txt(ws.Cells(fEj, C_ATP).Value))) = 0 Then
                                    ws.Cells(fEj, C_ATP).Value = "No"
                                End If
                            End If
                            ws.Cells(fEj, C_ACTUALIZ).Value = Now
                            nSync = nSync + 1
                        End If
                    Else
                        fNew = AsegurarParEjecucionProvision(i + 1, B_EN_PROCESO, Empty, "Fase par pendiente (Analisis Provision Acceso ya aprovisionado)")
                        If fNew > 0 Then
                            dEjByProy(pKey) = fNew - 1
                            nSync = nSync + 1
                        End If
                    End If
                End If
            End If
        End If
    Next
    If nSync > 0 Then
        AjustarFormatosBD ws
        mCambiosNube = True
    End If
    Application.EnableEvents = ev
    SincronizarParesAnalisisEjecucion = nSync
End Function

' Cuando existe una fase Core ejecutiva ("Ejecucion Provision", "Configura CPE", "Configurar Router CP", "Desinscorporacion..."),
' rescata sus metadatos desde la fase Pregunta previa ("Requiere ...?") y ELIMINA la Pregunta redundante de BD_Proyectos / Avanzar fase (V59).
Private Function SincronizarFasesPreguntaAvanzar() As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, ev As Boolean
    Dim dCoreByPregKey As Object, tNorm As String, idSip As String, proy As String, pKey As String
    Dim tPreg As String, kPreg As String, fQ As Long, fCore As Long, nSync As Long
    Dim colResc As Variant, kCol As Long, cCol As Long
    Dim pCore As String, pQ As String, clvQ As String, clvCore As String, idSipQ As String
    Dim encQ As String, cpeQ As String
    Dim delRows() As Long, nDel As Long

    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set ws = HojaBD
    Set dCoreByPregKey = NuevoDic()
    AsegurarDicEliminadosBD

    For i = 1 To n
        tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
        If EsFaseEjecucionProvision(tNorm) Or EsFaseConfiguraCPE(tNorm) Or EsFaseConfigurarRouterCP(tNorm) Or EsFaseDesincRecursos(tNorm) Then
            idSip = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idSip) = 0 Then idSip = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            pKey = ClaveProyecto(idSip, datos(i, C_PROYECTO))
            If Len(pKey) > 0 Then
                tPreg = FasePreguntaDeCore(tNorm)
                If Len(tPreg) > 0 Then
                    kPreg = UCase$(pKey & "|" & Esqueleto(tPreg))
                    If Not dCoreByPregKey.Exists(kPreg) Then dCoreByPregKey(kPreg) = i + 1
                End If
            End If
        End If
    Next
    If dCoreByPregKey.Count = 0 Then Exit Function

    colResc = Array(C_ID_SIP, C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, C_INI_PROY, C_OBS, C_COMENT)
    ReDim delRows(1 To n)
    ev = EventosOff()
    For i = 1 To n
        tNorm = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
        If EsFasePreguntaCore(tNorm) Then
            proy = Trim$(Txt(datos(i, C_PROYECTO)))
            idSipQ = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idSipQ) = 0 Then idSipQ = ExtraerIdSip(proy)
            pKey = ClaveProyecto(idSipQ, proy)
            If Len(pKey) > 0 Then
                kPreg = UCase$(pKey & "|" & Esqueleto(tNorm))
                If dCoreByPregKey.Exists(kPreg) Then
                    fQ = i + 1
                    fCore = CLng(dCoreByPregKey(kPreg))
                    If fCore <> fQ Then
                        For kCol = LBound(colResc) To UBound(colResc)
                            cCol = CLng(colResc(kCol))
                            If Len(Trim$(Txt(ws.Cells(fCore, cCol).Value))) = 0 And Len(Trim$(Txt(ws.Cells(fQ, cCol).Value))) > 0 Then
                                ws.Cells(fCore, cCol).Value = ws.Cells(fQ, cCol).Value
                            End If
                        Next
                        pCore = Trim$(Txt(ws.Cells(fCore, C_PROYECTO).Value))
                        pQ = Trim$(Txt(ws.Cells(fQ, C_PROYECTO).Value))
                        If Len(pQ) > 0 And (Len(pCore) = 0 Or (Len(pQ) > Len(pCore) And StrComp(Right$(pQ, Len(pCore)), pCore, vbTextCompare) = 0)) Then
                            ws.Cells(fCore, C_PROYECTO).Value = pQ
                        End If
                        encQ = Trim$(Txt(ws.Cells(fQ, C_ENCARGADO).Value))
                        If Len(Trim$(Txt(ws.Cells(fCore, C_ENCARGADO).Value))) = 0 And Len(encQ) > 0 Then
                            ws.Cells(fCore, C_ENCARGADO).Value = encQ
                        End If
                        cpeQ = Trim$(Txt(ws.Cells(fQ, C_CPE).Value))
                        If Len(Trim$(Txt(ws.Cells(fCore, C_CPE).Value))) = 0 And Len(cpeQ) > 0 Then
                            ws.Cells(fCore, C_CPE).Value = cpeQ
                        End If
                        If VarType(ws.Cells(fCore, C_INICIO).Value) <> vbDate And VarType(ws.Cells(fQ, C_INICIO).Value) = vbDate Then
                            ws.Cells(fCore, C_INICIO).Value = Int(ws.Cells(fQ, C_INICIO).Value)
                            ws.Cells(fCore, C_INICIO).NumberFormat = "dd/mm/yyyy"
                        End If
                        ws.Cells(fCore, C_ACTUALIZ).Value = Now

                        clvQ = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                        clvCore = UCase$(Trim$(Txt(ws.Cells(fCore, C_CLAVE).Value)))
                        If Len(clvQ) > 0 And clvQ <> clvCore Then mDeletedRecordKeys(clvQ) = True
                        If Len(idSipQ) > 0 Then mDeletedRecordKeys(UCase$(idSipQ & "|" & Esqueleto(tNorm))) = True

                        nDel = nDel + 1
                        delRows(nDel) = fQ
                        nSync = nSync + 1
                    End If
                End If
            End If
        End If
    Next
    If nDel > 0 Then
        EliminarFilasEnLote ws, delRows, nDel
        mCambiosNube = True
    End If
    Application.EnableEvents = ev
    SincronizarFasesPreguntaAvanzar = nSync
End Function

Private Function EsNombreRegion(ByVal s As String) As Boolean
    Select Case SinAcentos(LCase$(Trim$(Replace(s, ChrW(160), " "))))
        Case "gran caracas", "centro occidente", "centro llano", "centro llanos", "oriente", "los andes", "occidente", "centro", "guayana"
            EsNombreRegion = True
    End Select
End Function

Private Function RegionDesdeCodigoSip(ByVal codigo As String) As String
    Dim partes() As String, tok As String, i As Long, segNum As Boolean
    codigo = UCase$(Trim$(Replace(codigo, ChrW(160), " ")))
    If InStr(codigo, "_") = 0 Then Exit Function
    partes = Split(codigo, "_")
    If UBound(partes) >= 2 Then
        segNum = (Len(partes(UBound(partes))) > 0 And Not (partes(UBound(partes)) Like "*[!0-9]*"))
        If segNum Then
            tok = Trim$(partes(UBound(partes) - 1))
            Select Case tok
                Case "CCS": RegionDesdeCodigoSip = "Gran Caracas": Exit Function
                Case "CLL": RegionDesdeCodigoSip = "Centro Llano": Exit Function
                Case "CEN": RegionDesdeCodigoSip = "Centro": Exit Function
                Case "COC": RegionDesdeCodigoSip = "Centro Occidente": Exit Function
                Case "OCC": RegionDesdeCodigoSip = "Occidente": Exit Function
                Case "ORI": RegionDesdeCodigoSip = "Oriente": Exit Function
                Case "GUA": RegionDesdeCodigoSip = "Guayana": Exit Function
                Case "LAN": RegionDesdeCodigoSip = "Los Andes": Exit Function
                Case "INT": RegionDesdeCodigoSip = "Internacional": Exit Function
            End Select
        End If
    End If
    For i = LBound(partes) To UBound(partes)
        Select Case Trim$(partes(i))
            Case "CCS": RegionDesdeCodigoSip = "Gran Caracas": Exit Function
            Case "CLL": RegionDesdeCodigoSip = "Centro Llano": Exit Function
            Case "CEN": RegionDesdeCodigoSip = "Centro": Exit Function
            Case "COC": RegionDesdeCodigoSip = "Centro Occidente": Exit Function
            Case "OCC": RegionDesdeCodigoSip = "Occidente": Exit Function
            Case "ORI": RegionDesdeCodigoSip = "Oriente": Exit Function
            Case "GUA": RegionDesdeCodigoSip = "Guayana": Exit Function
            Case "LAN": RegionDesdeCodigoSip = "Los Andes": Exit Function
            Case "INT": RegionDesdeCodigoSip = "Internacional": Exit Function
        End Select
    Next
End Function

' Estandariza los nombres de Región para evitar duplicados por mayúsculas/minúsculas en el Dashboard Web.
Private Function NormalizarRegion(ByVal s As String) As String
    Dim limpio As String
    limpio = Limpiar(s)
    If Len(limpio) = 0 Then Exit Function
    Select Case SinAcentos(LCase$(limpio))
        Case "gran caracas": NormalizarRegion = "Gran Caracas"
        Case "centro occidente": NormalizarRegion = "Centro Occidente"
        Case "centro llano", "centro llanos": NormalizarRegion = "Centro Llano"
        Case "oriente": NormalizarRegion = "Oriente"
        Case "los andes": NormalizarRegion = "Los Andes"
        Case "occidente": NormalizarRegion = "Occidente"
        Case "centro": NormalizarRegion = "Centro"
        Case "guayana": NormalizarRegion = "Guayana"
        Case Else: NormalizarRegion = Application.WorksheetFunction.Proper(limpio)
    End Select
End Function


'==============================================================================
'  OPERACIONES SOBRE LOS PROYECTOS
'==============================================================================

Public Function FilaDeClave(ByVal clave As String) As Long
    Dim r As Variant
    If Len(clave) = 0 Then Exit Function
    r = Application.Match(clave, HojaBD.Columns(C_CLAVE), 0)
    If Not IsError(r) Then FilaDeClave = CLng(r)
End Function

Public Function BandejaDeClave(ByVal clave As String) As String
    Dim f As Long
    f = FilaDeClave(clave)
    If f > 0 Then BandejaDeClave = Txt(HojaBD.Cells(f, C_BANDEJA).Value)
End Function

' Cambia la bandeja de una fila, actualiza fechas y registra en el historial.
Private Sub MoverProyecto(ByVal fila As Long, ByVal nueva As String, Optional ByVal nota As String = "", _
                          Optional ByVal fechaCierre As Variant = Empty, Optional ByVal cierreDesdeBdd As Boolean = False)
    Dim ws As Worksheet, anterior As String, ev As Boolean, fResVal As Date
    Dim tMov As String, tExecMov As String, fDestMov As Long
    Set ws = HojaBD
    anterior = Txt(ws.Cells(fila, C_BANDEJA_PREV).Value)
    If anterior = nueva And Txt(ws.Cells(fila, C_BANDEJA).Value) = nueva Then Exit Sub
    If nueva = B_RESUELTOS Or nueva = B_REVISADOS Then
        tMov = Txt(ws.Cells(fila, C_TAREA).Value)
        If Not EsFaseCoreProvision(tMov) Then
            tExecMov = FaseCoreDePregunta(tMov)
            If Len(tExecMov) > 0 And Not NoRequiereSegCPE(fila) Then
                If (EsFasePreguntaCPE(tMov) Or EsFasePreguntaRouterCP(tMov)) And _
                   Len(Trim$(Txt(ws.Cells(fila, C_CPE).Value))) = 0 Then
                    ws.Cells(fila, C_CPE).Value = "Sí"
                End If
                fDestMov = AvanzarTareaFila(fila, tExecMov, "Avance automático al provisionar -> " & tExecMov, B_EN_PROCESO)
                If fDestMov > 0 And fDestMov <> fila Then
                    MoverProyecto fDestMov, nueva, nota, fechaCierre, cierreDesdeBdd
                End If
                Exit Sub
            Else
                nueva = B_AVANZAR
                nota = "Fase no ejecutable / pregunta -> Avanzar fase"
            End If
        End If
    End If
    ev = EventosOff()
    ' Al salir de "En espera por Cliente": congela y acumula permanentemente los días hábiles
    ' pausados para descontarlos del TTM de 15 días hábiles, y fija la fecha de corte de dias_en_espera.
    If anterior = B_ESPERA And nueva <> B_ESPERA Then
        Dim fDesdePausa As Date, dPausa As Long, fRefEsp As Date, deltaEsp As Long
        If VarType(ws.Cells(fila, C_INGRESO).Value) = vbDate Then
            fDesdePausa = Int(ws.Cells(fila, C_INGRESO).Value)
            If VarType(ws.Cells(fila, C_INI_PROY).Value) = vbDate Then
                If Int(ws.Cells(fila, C_INI_PROY).Value) > fDesdePausa Then
                    fDesdePausa = Int(ws.Cells(fila, C_INI_PROY).Value)
                End If
            End If
            dPausa = DiasHabilesEntre(fDesdePausa, Date)
            If dPausa > 0 Then
                ws.Cells(fila, C_DIAS_PAUSA).Value = CLng(Val(Txt(ws.Cells(fila, C_DIAS_PAUSA).Value))) + dPausa
            End If
        End If
        If VarType(ws.Cells(fila, C_FECHA_ESPERA_ACT).Value) = vbDate Then
            fRefEsp = Int(ws.Cells(fila, C_FECHA_ESPERA_ACT).Value)
            deltaEsp = CLng(Date - fRefEsp)
            If deltaEsp > 0 Then
                ws.Cells(fila, C_DIAS_ESPERA).Value = CLng(Val(Txt(ws.Cells(fila, C_DIAS_ESPERA).Value))) + deltaEsp
            End If
        End If
        ws.Cells(fila, C_FECHA_ESPERA_ACT).Value = Date
        If EsFaseAbiertaTTM(nueva) Then ws.Cells(fila, C_ACTUALIZ).Value = Now
    End If

    ws.Cells(fila, C_BANDEJA).Value = nueva
    ws.Cells(fila, C_BANDEJA_PREV).Value = nueva
    ws.Cells(fila, C_INGRESO).Value = Date

    If nueva = B_ESPERA Then
        If Len(Trim$(Txt(ws.Cells(fila, C_DIAS_ESPERA).Value))) = 0 Then ws.Cells(fila, C_DIAS_ESPERA).Value = 0
        If Len(Trim$(Txt(ws.Cells(fila, C_MOTIVO_ESPERA).Value))) = 0 Then ws.Cells(fila, C_MOTIVO_ESPERA).Value = "Cliente"
        ws.Cells(fila, C_FECHA_ESPERA_ACT).Value = Date
    End If

    If nueva = B_ESPERA Or nueva = B_ESPERA_CPE Then
        ws.Cells(fila, C_ULT_SEG).Value = Date
        ws.Cells(fila, C_PROX_SEG).Value = ProximoSeguimiento(Date)
    Else
        ws.Cells(fila, C_ULT_SEG).ClearContents
        ws.Cells(fila, C_PROX_SEG).ClearContents
    End If

    ' Fin fase (cierre manual en Provisión): se fija al cerrar manualmente en Provisión y se conserva al revisar.
    ' Si el cierre proviene de BDD SIP+ (cierreDesdeBdd=True), NO sobrescribe Fin fase (se conserva Fin proyecto).
    ' V47: Estatus_Tarea NO se sobrescribe automáticamente al aprovisionar ni al devolver; solo lo gobierna fases_sip (o edición directa).
    If nueva = B_RESUELTOS Or nueva = B_REVISADOS Then
        If EsCargaManual(Txt(ws.Cells(fila, C_TIPO_CIERRE).Value)) Then
            ws.Cells(fila, C_ESTATUS_TAREA).Value = "C"
        ElseIf Len(Trim$(Txt(ws.Cells(fila, C_ESTATUS_TAREA).Value))) = 0 Then
            ws.Cells(fila, C_ESTATUS_TAREA).Value = "A"
        End If
        If cierreDesdeBdd Then
            If anterior <> B_RESUELTOS And anterior <> B_REVISADOS Then
                MarcarSegCPE fila, anterior
            End If
        Else
            If VarType(fechaCierre) = vbDate Then fResVal = fechaCierre Else fResVal = Now
            If anterior <> B_RESUELTOS And anterior <> B_REVISADOS Then
                ws.Cells(fila, C_RESOLUCION).Value = fResVal
                MarcarSegCPE fila, anterior
            ElseIf VarType(ws.Cells(fila, C_RESOLUCION).Value) <> vbDate And VarType(ws.Cells(fila, C_FIN_PROY).Value) <> vbDate Then
                ws.Cells(fila, C_RESOLUCION).Value = fResVal
            End If
            If EsCargaManual(Txt(ws.Cells(fila, C_TIPO_CIERRE).Value)) And VarType(ws.Cells(fila, C_FIN_PROY).Value) <> vbDate Then
                ws.Cells(fila, C_FIN_PROY).Value = Int(fResVal)
                ws.Cells(fila, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
            End If
        End If
        If nueva = B_REVISADOS Then
            ws.Cells(fila, C_REVISION).Value = Now
            ws.Cells(fila, C_REVISADO_SN).Value = "Sí"
            ws.Cells(fila, C_ATP).Value = IIf(FilaAplicaATPBD(ws, fila), "Sí", "No")
        Else
            ws.Cells(fila, C_REVISION).ClearContents
            ws.Cells(fila, C_REVISADO_SN).Value = "No"
            If Len(Trim$(Txt(ws.Cells(fila, C_ATP).Value))) = 0 Then ws.Cells(fila, C_ATP).Value = "No"
        End If
    ElseIf nueva = B_CERRADO_SIP Then
        If Len(Trim$(Txt(ws.Cells(fila, C_ESTATUS_TAREA).Value))) = 0 Then ws.Cells(fila, C_ESTATUS_TAREA).Value = "C"
        ws.Cells(fila, C_REVISION).ClearContents
        ws.Cells(fila, C_REVISADO_SN).Value = "No"
        If Len(Trim$(Txt(ws.Cells(fila, C_ATP).Value))) = 0 Then ws.Cells(fila, C_ATP).Value = "No"
    Else
        If Len(Trim$(Txt(ws.Cells(fila, C_ESTATUS_TAREA).Value))) = 0 Then ws.Cells(fila, C_ESTATUS_TAREA).Value = "A"
        ws.Cells(fila, C_RESOLUCION).ClearContents
        ws.Cells(fila, C_REVISION).ClearContents
        ws.Cells(fila, C_SEGCPE).ClearContents
        ws.Cells(fila, C_REVISADO_SN).Value = "No"
        If Len(Trim$(Txt(ws.Cells(fila, C_ATP).Value))) = 0 Then ws.Cells(fila, C_ATP).Value = "No"
    End If

    ws.Cells(fila, C_ACTUALIZ).Value = Now
    RegistrarHistorial EtiquetaProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value), _
                       ws.Cells(fila, C_TAREA).Value, "Movimiento", _
                       anterior, nueva, ws.Cells(fila, C_ENCARGADO).Value, nota
    Application.EnableEvents = ev
End Sub

' Avanza de forma segura una fase Pregunta hacia su fase Core ejecutiva (sin duplicar C_CLAVE si el destino ya existe).
' Devuelve el número de fila destino resultante en BD_Proyectos.
Private Function AvanzarTareaFila(ByVal fila As Long, ByVal nuevaTarea As String, ByVal nota As String, _
                                  Optional ByVal destinoBandeja As String = "") As Long
    Dim ws As Worksheet, tOld As String, tDest As String, proy As String, idSip As String, pKey As String
    Dim prefClv As String, clvDest As String, fExist As Long, ultF As Long, r As Long
    Dim rPKey As String, rId As String, encSrc As String, cpeSrc As String, bExist As String
    Dim colResc As Variant, kCol As Long, cCol As Long, pSrc As String, pExist As String
    Dim clvExistNew As String, fCol As Long, bSrc As String, fNew As Long, destBand As String, colCopy As Variant
    Dim ev As Boolean

    Set ws = HojaBD
    bSrc = Txt(ws.Cells(fila, C_BANDEJA).Value)
    If Not EsBandejaAbierta(bSrc) Then
        AvanzarTareaFila = fila
        Exit Function
    End If
    tOld = Txt(ws.Cells(fila, C_TAREA).Value)
    tDest = NormalizarTareaOficial(nuevaTarea)
    If Esqueleto(tOld) = Esqueleto(tDest) Then
        If Len(destinoBandeja) > 0 Then
            If Txt(ws.Cells(fila, C_BANDEJA).Value) <> destinoBandeja Then
                MoverProyecto fila, destinoBandeja, nota
            End If
        End If
        AvanzarTareaFila = fila
        Exit Function
    End If

    proy = Trim$(Txt(ws.Cells(fila, C_PROYECTO).Value))
    idSip = ExtraerIdSip(Txt(ws.Cells(fila, C_ID_SIP).Value))
    If Len(idSip) = 0 Then idSip = ExtraerIdSip(proy)
    pKey = ClaveProyecto(idSip, proy)
    prefClv = IIf(Len(proy) > 0, UCase$(proy), idSip)
    clvDest = prefClv & "|" & Esqueleto(tDest)

    ' Verificar si ya existe otra fila para el mismo proyecto y la tarea destino
    ultF = UltimaFila(ws, C_CLAVE)
    For r = 2 To ultF
        If r <> fila And Len(Trim$(Txt(ws.Cells(r, C_CLAVE).Value))) > 0 Then
            If Esqueleto(Txt(ws.Cells(r, C_TAREA).Value)) = Esqueleto(tDest) Then
                rId = ExtraerIdSip(Txt(ws.Cells(r, C_ID_SIP).Value))
                If Len(rId) = 0 Then rId = ExtraerIdSip(Txt(ws.Cells(r, C_PROYECTO).Value))
                rPKey = ClaveProyecto(rId, Txt(ws.Cells(r, C_PROYECTO).Value))
                If (Len(pKey) > 0 And rPKey = pKey) Or UCase$(Trim$(Txt(ws.Cells(r, C_CLAVE).Value))) = UCase$(clvDest) Then
                    fExist = r
                    Exit For
                End If
            End If
        End If
    Next

    ev = EventosOff()
    If fExist > 0 Then
        ' Ya existe la fase destino: rescatar todos los metadatos vacíos hacia fExist y mover la pregunta origen a Avanzar fase
        colResc = Array(C_ID_SIP, C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, _
                        C_CPE, C_CERT_OK, C_INICIO, C_INI_PROY, C_RESOLUCION, C_COMENT, C_OBS, C_CERT)
        For kCol = LBound(colResc) To UBound(colResc)
            cCol = CLng(colResc(kCol))
            If Len(Trim$(Txt(ws.Cells(fExist, cCol).Value))) = 0 And Len(Trim$(Txt(ws.Cells(fila, cCol).Value))) > 0 Then
                ws.Cells(fExist, cCol).Value = ws.Cells(fila, cCol).Value
            End If
        Next
        pSrc = Trim$(Txt(ws.Cells(fila, C_PROYECTO).Value))
        pExist = Trim$(Txt(ws.Cells(fExist, C_PROYECTO).Value))
        If Len(pExist) > 0 And Len(pSrc) > Len(pExist) Then
            If StrComp(Right$(pSrc, Len(pExist)), pExist, vbTextCompare) = 0 Then
                ws.Cells(fExist, C_PROYECTO).Value = pSrc
                pExist = pSrc
            End If
        End If
        encSrc = Trim$(Txt(ws.Cells(fila, C_ENCARGADO).Value))
        cpeSrc = Trim$(Txt(ws.Cells(fila, C_CPE).Value))
        If Len(encSrc) > 0 Then ws.Cells(fExist, C_ENCARGADO).Value = encSrc
        If Len(cpeSrc) > 0 Then ws.Cells(fExist, C_CPE).Value = cpeSrc
        If Len(pExist) > 0 Then
            clvExistNew = UCase$(pExist) & "|" & Esqueleto(tDest)
            If UCase$(Trim$(Txt(ws.Cells(fExist, C_CLAVE).Value))) <> UCase$(clvExistNew) Then
                fCol = FilaDeClave(clvExistNew)
                If fCol = 0 Or fCol = fExist Then ws.Cells(fExist, C_CLAVE).Value = clvExistNew
            End If
        End If
        If Len(destinoBandeja) > 0 Then
            bExist = Txt(ws.Cells(fExist, C_BANDEJA).Value)
            If bExist <> B_RESUELTOS And bExist <> B_REVISADOS And bExist <> B_CERRADO_SIP Then
                If bExist <> destinoBandeja Then
                    MoverProyecto fExist, destinoBandeja, nota
                ElseIf destinoBandeja = B_EN_PROCESO Then
                    ws.Cells(fExist, C_INGRESO).Value = Date
                End If
            End If
        End If
        ws.Cells(fExist, C_ACTUALIZ).Value = Now
        MoverProyecto fila, B_AVANZAR, "Pregunta avanzada (fusionada con " & tDest & ")"
        ws.Cells(fila, C_ESTATUS_TAREA).Value = "C"
        If VarType(ws.Cells(fila, C_FIN_PROY).Value) <> vbDate Then
            ws.Cells(fila, C_FIN_PROY).Value = Date
            ws.Cells(fila, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
        End If
        AvanzarTareaFila = fExist
    ElseIf EsFasePreguntaCore(tOld) Then
        fNew = UltimaFila(ws, C_CLAVE) + 1
        If fNew < 2 Then fNew = 2
        destBand = IIf(Len(destinoBandeja) > 0, destinoBandeja, B_EN_PROCESO)
        colCopy = Array(C_ID_SIP, C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, _
                        C_ENCARGADO, C_CPE, C_CERT_OK, C_INI_PROY, C_COMENT, C_OBS, C_CERT)
        For kCol = LBound(colCopy) To UBound(colCopy)
            cCol = CLng(colCopy(kCol))
            If Len(Trim$(Txt(ws.Cells(fila, cCol).Value))) > 0 Then
                ws.Cells(fNew, cCol).Value = ws.Cells(fila, cCol).Value
            End If
        Next
        ws.Cells(fNew, C_CLAVE).Value = clvDest
        ws.Cells(fNew, C_TAREA).Value = tDest
        ws.Cells(fNew, C_ESTATUS_TAREA).Value = "A"
        ws.Cells(fNew, C_INICIO).Value = Date
        ws.Cells(fNew, C_INICIO).NumberFormat = "dd/mm/yyyy"
        If VarType(ws.Cells(fNew, C_INI_PROY).Value) = vbDate Then ws.Cells(fNew, C_INI_PROY).NumberFormat = "dd/mm/yyyy"
        ws.Cells(fNew, C_BANDEJA).Value = destBand
        ws.Cells(fNew, C_BANDEJA_PREV).Value = destBand
        If EsCargaManual(Txt(ws.Cells(fila, C_TIPO_CIERRE).Value)) Then
            ws.Cells(fNew, C_TIPO_CIERRE).Value = "Carga manual"
        Else
            ws.Cells(fNew, C_TIPO_CIERRE).Value = "Abierta"
        End If
        ws.Cells(fNew, C_REVISADO_SN).Value = "No"
        ws.Cells(fNew, C_ATP).Value = "No"
        ws.Cells(fNew, C_INGRESO).Value = Date
        ws.Cells(fNew, C_INGRESO).NumberFormat = "dd/mm/yyyy"
        ws.Cells(fNew, C_CARGA).Value = Now
        ws.Cells(fNew, C_CARGA).NumberFormat = "dd/mm/yyyy hh:mm"
        ws.Cells(fNew, C_ACTUALIZ).Value = Now
        ws.Cells(fNew, C_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
        ws.Cells(fNew, C_DIAS_PAUSA).Value = 0
        AsegurarDicEliminadosBD
        If mDeletedRecordKeys.Exists(UCase$(clvDest)) Then mDeletedRecordKeys.Remove UCase$(clvDest)
        If Len(idSip) > 0 Then
            If mDeletedRecordKeys.Exists(UCase$(idSip & "|" & Esqueleto(tDest))) Then
                mDeletedRecordKeys.Remove UCase$(idSip & "|" & Esqueleto(tDest))
            End If
        End If
        RegistrarHistorial EtiquetaProyecto(idSip, proy), tDest, "Avance de fase", _
                           tOld, tDest, ws.Cells(fNew, C_ENCARGADO).Value, nota
        MoverProyecto fila, B_AVANZAR, "Pregunta avanzada -> " & tDest
        ws.Cells(fila, C_ESTATUS_TAREA).Value = "C"
        If VarType(ws.Cells(fila, C_FIN_PROY).Value) <> vbDate Then
            ws.Cells(fila, C_FIN_PROY).Value = Date
            ws.Cells(fila, C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
        End If
        mCambiosNube = True
        AvanzarTareaFila = fNew
    Else
        ws.Cells(fila, C_TAREA).Value = tDest
        If Len(prefClv) > 0 Then ws.Cells(fila, C_CLAVE).Value = clvDest
        ws.Cells(fila, C_ACTUALIZ).Value = Now
        RegistrarHistorial EtiquetaProyecto(idSip, proy), tDest, "Avance de fase", _
                           tOld, tDest, ws.Cells(fila, C_ENCARGADO).Value, nota
        If Len(destinoBandeja) > 0 Then
            If Txt(ws.Cells(fila, C_BANDEJA).Value) <> destinoBandeja Then
                MoverProyecto fila, destinoBandeja, nota
            ElseIf destinoBandeja = B_EN_PROCESO Then
                ws.Cells(fila, C_INGRESO).Value = Date
            End If
        End If
        AvanzarTareaFila = fila
    End If
    Application.EnableEvents = ev
End Function

' Garantiza que un registro de "Analisis Provision Acceso" tenga su 2.ª fase de ejecución "Ejecucion Provision"
' sin sobrescribir ni eliminar la fila de "Analisis Provision Acceso". Devuelve el número de fila destino en BD_Proyectos.
Private Function AsegurarParEjecucionProvision(ByVal filaApa As Long, ByVal destinoBandeja As String, _
                                               Optional ByVal fechaCierre As Variant = Empty, _
                                               Optional ByVal nota As String = "") As Long
    Dim ws As Worksheet, idSip As String, proy As String, pKey As String, prefClv As String, clvDest As String
    Dim ultF As Long, r As Long, fExist As Long, fNew As Long, rId As String, rPKey As String
    Dim colResc As Variant, kCol As Long, cCol As Long, pExist As String, clvExistNew As String, fCol As Long
    Dim bExist As String, fCierreVal As Variant, ev As Boolean, estApa As String

    Set ws = HojaBD
    proy = Trim$(Txt(ws.Cells(filaApa, C_PROYECTO).Value))
    idSip = ExtraerIdSip(Txt(ws.Cells(filaApa, C_ID_SIP).Value))
    If Len(idSip) = 0 Then idSip = ExtraerIdSip(proy)
    pKey = ClaveProyecto(idSip, proy)
    If Len(pKey) = 0 Then Exit Function
    prefClv = IIf(Len(proy) > 0, UCase$(proy), idSip)
    clvDest = prefClv & "|" & Esqueleto(TAREA_EJECUCION_OFICIAL)

    ultF = UltimaFila(ws, C_CLAVE)
    For r = 2 To ultF
        If r <> filaApa And Len(Trim$(Txt(ws.Cells(r, C_CLAVE).Value))) > 0 Then
            If EsFaseEjecucionProvision(Txt(ws.Cells(r, C_TAREA).Value)) Then
                rId = ExtraerIdSip(Txt(ws.Cells(r, C_ID_SIP).Value))
                If Len(rId) = 0 Then rId = ExtraerIdSip(Txt(ws.Cells(r, C_PROYECTO).Value))
                rPKey = ClaveProyecto(rId, Txt(ws.Cells(r, C_PROYECTO).Value))
                If (Len(pKey) > 0 And rPKey = pKey) Or UCase$(Trim$(Txt(ws.Cells(r, C_CLAVE).Value))) = UCase$(clvDest) Then
                    fExist = r
                    Exit For
                End If
            End If
        End If
    Next

    If VarType(fechaCierre) = vbDate Then
        fCierreVal = fechaCierre
    ElseIf VarType(ws.Cells(filaApa, C_RESOLUCION).Value) = vbDate Then
        fCierreVal = ws.Cells(filaApa, C_RESOLUCION).Value
    Else
        fCierreVal = Now
    End If

    AsegurarDicEliminadosBD
    ev = EventosOff()
    If fExist > 0 Then
        colResc = Array(C_ID_SIP, C_PROYECTO, C_SERVICIO, C_CLIENTE, C_TIPO, C_REGION, C_ENCARGADO, C_INI_PROY)
        For kCol = LBound(colResc) To UBound(colResc)
            cCol = CLng(colResc(kCol))
            If Len(Trim$(Txt(ws.Cells(fExist, cCol).Value))) = 0 And Len(Trim$(Txt(ws.Cells(filaApa, cCol).Value))) > 0 Then
                ws.Cells(fExist, cCol).Value = ws.Cells(filaApa, cCol).Value
            End If
        Next
        pExist = Trim$(Txt(ws.Cells(fExist, C_PROYECTO).Value))
        If Len(proy) > 0 And (Len(pExist) = 0 Or (Len(proy) > Len(pExist) And StrComp(Right$(proy, Len(pExist)), pExist, vbTextCompare) = 0)) Then
            ws.Cells(fExist, C_PROYECTO).Value = proy
            pExist = proy
        End If
        If Len(pExist) > 0 Then
            clvExistNew = UCase$(pExist) & "|" & Esqueleto(TAREA_EJECUCION_OFICIAL)
            If UCase$(Trim$(Txt(ws.Cells(fExist, C_CLAVE).Value))) <> UCase$(clvExistNew) Then
                fCol = FilaDeClave(clvExistNew)
                If fCol = 0 Or fCol = fExist Then ws.Cells(fExist, C_CLAVE).Value = clvExistNew
            End If
        End If
        bExist = Txt(ws.Cells(fExist, C_BANDEJA).Value)
        If destinoBandeja = B_RESUELTOS Then
            If bExist <> B_RESUELTOS And bExist <> B_REVISADOS Then
                MoverProyecto fExist, B_RESUELTOS, IIf(Len(nota) > 0, nota, "Fase par automática al provisionar Analisis Provision Acceso"), fCierreVal, False
            ElseIf VarType(ws.Cells(fExist, C_RESOLUCION).Value) <> vbDate Then
                ws.Cells(fExist, C_RESOLUCION).Value = fCierreVal
                ws.Cells(fExist, C_RESOLUCION).NumberFormat = "dd/mm/yyyy hh:mm"
            End If
        ElseIf destinoBandeja = B_EN_PROCESO Then
            If bExist <> B_RESUELTOS And bExist <> B_REVISADOS And bExist <> B_CERRADO_SIP And Not EsBandejaAbierta(bExist) Then
                MoverProyecto fExist, B_EN_PROCESO, IIf(Len(nota) > 0, nota, "Fase par abierta tras Analisis Provision Acceso")
            End If
            If VarType(ws.Cells(fExist, C_INICIO).Value) <> vbDate Then
                ws.Cells(fExist, C_INICIO).Value = Date
                ws.Cells(fExist, C_INICIO).NumberFormat = "dd/mm/yyyy"
            End If
        End If
        If Len(Trim$(Txt(ws.Cells(fExist, C_ATP).Value))) = 0 Then ws.Cells(fExist, C_ATP).Value = "No"
        ws.Cells(fExist, C_ACTUALIZ).Value = Now
        mCambiosNube = True
        AsegurarParEjecucionProvision = fExist
    Else
        fNew = UltimaFila(ws, C_CLAVE) + 1
        If fNew < 2 Then fNew = 2
        ws.Cells(fNew, C_CLAVE).Value = clvDest
        ws.Cells(fNew, C_ID_SIP).Value = idSip
        ws.Cells(fNew, C_PROYECTO).Value = proy
        ws.Cells(fNew, C_TAREA).Value = TAREA_EJECUCION_OFICIAL
        estApa = UCase$(Trim$(Txt(ws.Cells(filaApa, C_ESTATUS_TAREA).Value)))
        ws.Cells(fNew, C_ESTATUS_TAREA).Value = IIf(estApa = "C" And destinoBandeja = B_RESUELTOS, "C", "A")
        ws.Cells(fNew, C_SERVICIO).Value = ws.Cells(filaApa, C_SERVICIO).Value
        ws.Cells(fNew, C_CLIENTE).Value = ws.Cells(filaApa, C_CLIENTE).Value
        ws.Cells(fNew, C_TIPO).Value = ws.Cells(filaApa, C_TIPO).Value
        ws.Cells(fNew, C_REGION).Value = ws.Cells(filaApa, C_REGION).Value
        ws.Cells(fNew, C_ENCARGADO).Value = ws.Cells(filaApa, C_ENCARGADO).Value
        If VarType(ws.Cells(filaApa, C_INI_PROY).Value) = vbDate Then
            ws.Cells(fNew, C_INI_PROY).Value = Int(ws.Cells(filaApa, C_INI_PROY).Value)
            ws.Cells(fNew, C_INI_PROY).NumberFormat = "dd/mm/yyyy"
        End If
        If destinoBandeja = B_RESUELTOS Then
            ws.Cells(fNew, C_INICIO).Value = Int(fCierreVal)
            ws.Cells(fNew, C_RESOLUCION).Value = fCierreVal
            ws.Cells(fNew, C_RESOLUCION).NumberFormat = "dd/mm/yyyy hh:mm"
            ws.Cells(fNew, C_TIPO_CIERRE).Value = "Aprovisionamiento"
        Else
            ws.Cells(fNew, C_INICIO).Value = Date
            ws.Cells(fNew, C_TIPO_CIERRE).Value = "Abierta"
        End If
        ws.Cells(fNew, C_INICIO).NumberFormat = "dd/mm/yyyy"
        ws.Cells(fNew, C_BANDEJA).Value = destinoBandeja
        ws.Cells(fNew, C_BANDEJA_PREV).Value = destinoBandeja
        ws.Cells(fNew, C_INGRESO).Value = Date
        ws.Cells(fNew, C_INGRESO).NumberFormat = "dd/mm/yyyy"
        ws.Cells(fNew, C_CARGA).Value = Now
        ws.Cells(fNew, C_CARGA).NumberFormat = "dd/mm/yyyy hh:mm"
        ws.Cells(fNew, C_ACTUALIZ).Value = Now
        ws.Cells(fNew, C_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
        ws.Cells(fNew, C_DIAS_PAUSA).Value = 0
        ws.Cells(fNew, C_REVISADO_SN).Value = "No"
        ws.Cells(fNew, C_ATP).Value = "No"
        If mDeletedRecordKeys.Exists(UCase$(clvDest)) Then mDeletedRecordKeys.Remove UCase$(clvDest)
        If Len(idSip) > 0 Then
            If mDeletedRecordKeys.Exists(UCase$(idSip & "|" & Esqueleto(TAREA_EJECUCION_OFICIAL))) Then
                mDeletedRecordKeys.Remove UCase$(idSip & "|" & Esqueleto(TAREA_EJECUCION_OFICIAL))
            End If
        End If
        RegistrarHistorial EtiquetaProyecto(idSip, proy), TAREA_EJECUCION_OFICIAL, "Fase par automática", _
                           "", destinoBandeja, ws.Cells(fNew, C_ENCARGADO).Value, nota
        mCambiosNube = True
        AsegurarParEjecucionProvision = fNew
    End If
    Application.EnableEvents = ev
End Function

' Al aprovisionar una fase CPE / Router CP ("Configura CPE" o "Configurar Router CP") se registra la configuración
' de seguridad CPE, salvo que "CPE cotizado" diga No.
Private Sub MarcarSegCPE(ByVal fila As Long, Optional ByVal bandejaAnt As String = "")
    Dim ws As Worksheet, esCPE As Boolean, vFechaSeg As Variant
    Set ws = HojaBD
    esCPE = EsFaseCPE(Txt(ws.Cells(fila, C_TAREA).Value)) Or (bandejaAnt = B_ESPERA_CPE)
    If esCPE And SinAcentos(LCase$(Trim$(Txt(ws.Cells(fila, C_CPE).Value)))) <> "no" Then
        vFechaSeg = ws.Cells(fila, C_RESOLUCION).Value
        If VarType(vFechaSeg) <> vbDate Then vFechaSeg = ws.Cells(fila, C_FIN_PROY).Value
        If VarType(vFechaSeg) <> vbDate Then vFechaSeg = Now
        ws.Cells(fila, C_SEGCPE).Value = vFechaSeg
        If EsFaseCPE(Txt(ws.Cells(fila, C_TAREA).Value)) Then
            ws.Cells(fila, C_TAREA).Value = NormalizarTareaOficial(Txt(ws.Cells(fila, C_TAREA).Value))
        End If
    Else
        ws.Cells(fila, C_SEGCPE).ClearContents
    End If
End Sub

' Casos aprovisionados con versiones anteriores: registra la Seg. CPE que corresponda.
Private Function CompletarSegCPE() As Long
    Dim datos As Variant, n As Long, i As Long, ev As Boolean
    datos = LeerBD(n)
    ev = EventosOff()
    For i = 1 To n
        If EsFaseCPE(Txt(datos(i, C_TAREA))) Then
            Dim tOfC As String
            tOfC = NormalizarTareaOficial(Txt(datos(i, C_TAREA)))
            If StrComp(Trim$(Txt(datos(i, C_TAREA))), tOfC, vbBinaryCompare) <> 0 Then
                HojaBD.Cells(i + 1, C_TAREA).Value = tOfC
            End If
            If EsProvisionada(datos, i) And Len(Txt(datos(i, C_SEGCPE))) = 0 Then
                MarcarSegCPE i + 1
                If Len(Txt(HojaBD.Cells(i + 1, C_SEGCPE).Value)) > 0 Then CompletarSegCPE = CompletarSegCPE + 1
            End If
        End If
    Next
    Application.EnableEvents = ev
End Function

Private Sub AsignarFila(ByVal fila As Long, ByVal recurso As String)
    Dim ws As Worksheet, anterior As String, bandeja As String, nota As String, ev As Boolean
    Set ws = HojaBD
    ev = EventosOff()
    anterior = Txt(ws.Cells(fila, C_ENCARGADO).Value)
    ws.Cells(fila, C_ENCARGADO).Value = recurso
    ws.Cells(fila, C_ACTUALIZ).Value = Now
    bandeja = Txt(ws.Cells(fila, C_BANDEJA).Value)
    If Len(anterior) > 0 And anterior <> recurso Then nota = "Antes: " & anterior
    RegistrarHistorial EtiquetaProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value), _
                       ws.Cells(fila, C_TAREA).Value, "Asignación", _
                       bandeja, bandeja, recurso, nota
    If bandeja = B_POR_ASIGNAR And Len(Trim$(recurso)) > 0 Then
        MoverProyecto fila, B_EN_PROCESO, "Asignado a " & recurso
    End If
    Application.EnableEvents = ev
End Sub

Private Sub ActualizarEstadoCPE(ByVal fila As Long)
    Dim ws As Worksheet, tCur As String, cpeVal As String, fDest As Long, bCurCpe As String
    Set ws = HojaBD
    ws.Cells(fila, C_ACTUALIZ).Value = Now
    cpeVal = Txt(ws.Cells(fila, C_CPE).Value)
    bCurCpe = Txt(ws.Cells(fila, C_BANDEJA).Value)
    RegistrarHistorial EtiquetaProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value), _
                       ws.Cells(fila, C_TAREA).Value, _
                       "CPE cotizado: " & cpeVal, bCurCpe, _
                       bCurCpe, ws.Cells(fila, C_ENCARGADO).Value, ""
    ' CPE cotizado = No: no requiere seguridad CPE -> Avanzar fase
    If NoRequiereSegCPE(fila) Then
        If Len(Trim$(Txt(ws.Cells(fila, C_ESTATUS_TAREA).Value))) = 0 Then ws.Cells(fila, C_ESTATUS_TAREA).Value = "A"
        MoverProyecto fila, B_AVANZAR, "CPE cotizado: No (no requiere seguridad CPE)"
    ElseIf EsCpeCotizadoSi(cpeVal) Then
        If EsBandejaAbierta(bCurCpe) Then
            tCur = Txt(ws.Cells(fila, C_TAREA).Value)
            If EsFasePreguntaCPE(tCur) Then
                fDest = AvanzarTareaFila(fila, TAREA_CONFIG_CPE_OFICIAL, "CPE cotizado: Sí -> Configura CPE", B_EN_PROCESO)
            ElseIf EsFasePreguntaRouterCP(tCur) Then
                fDest = AvanzarTareaFila(fila, TAREA_CONFIG_ROUTER_OFICIAL, "Router CP cotizado: Sí -> Configurar Router CP", B_EN_PROCESO)
            End If
        ElseIf bCurCpe = B_RESUELTOS Or bCurCpe = B_REVISADOS Then
            MarcarSegCPE fila
        End If
    End If
End Sub

' No requiere seguridad CPE: "CPE cotizado" = No en una fase CPE/Router CP o en "Requiere seg. CPE?".
Private Function NoRequiereSegCPE(ByVal fila As Long) As Boolean
    Dim ws As Worksheet
    Set ws = HojaBD
    If SinAcentos(LCase$(Trim$(Txt(ws.Cells(fila, C_CPE).Value)))) <> "no" Then Exit Function
    NoRequiereSegCPE = EsFaseCPE(Txt(ws.Cells(fila, C_TAREA).Value)) Or _
                       (Txt(ws.Cells(fila, C_BANDEJA).Value) = B_ESPERA_CPE)
End Function

' Botones "Config. Seg CPE" y "No requiere Seg CPE": marcan CPE cotizado = Sí / No en las filas seleccionadas.
Public Sub BotonConfigSegCPE()
    MarcarCpeCotizado "Sí"
End Sub

Public Sub BotonNoSegCPE()
    MarcarCpeCotizado "No"
End Sub

Private Sub MarcarCpeCotizado(ByVal valor As String)
    Dim claves As Collection, c As Variant, f As Long, n As Long, nNrp As Long, ev As Boolean, msg As String
    IniciarEventos
    Set claves = ClavesSeleccionadas()
    If claves.Count = 0 Then
        MsgBox "Seleccione una o más filas de proyectos en esta hoja.", vbExclamation
        Exit Sub
    End If
    If valor = "No" Then
        If MsgBox("¿Marcar " & claves.Count & " caso(s) como que NO requieren seguridad CPE?" & vbCrLf & _
                  "Pasarán a '" & B_AVANZAR & "' y no cuentan en Conciliación.", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "No requiere Seg CPE") = vbNo Then Exit Sub
    End If
    ev = EventosOff()
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 0 Then
            HojaBD.Cells(f, C_CPE).Value = valor
            ActualizarEstadoCPE f                    ' Con Sí avanza a Configura CPE / Router CP; con No pasa a Avanzar fase
            If valor = "Sí" Then
                If Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_RESUELTOS Or _
                   Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_REVISADOS Then MarcarSegCPE f
            ElseIf Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_AVANZAR Then
                nNrp = nNrp + 1
            End If
            n = n + 1
        End If
    Next
    Application.EnableEvents = ev
    RefrescarTodo
    If valor = "Sí" Then
        msg = n & " caso(s) con CPE cotizado = Sí (avanzados a Configura CPE / Configurar Router CP cuando aplica)."
    Else
        msg = nNrp & " caso(s) pasaron a '" & B_AVANZAR & "'."
    End If
    MsgBox msg, vbInformation
End Sub

Private Sub RegistrarHistorial(ByVal proyecto As Variant, ByVal tarea As Variant, ByVal accion As String, _
                               ByVal bAnt As Variant, ByVal bNueva As Variant, ByVal encargado As Variant, _
                               ByVal nota As String)
    Dim ws As Worksheet, f As Long
    If Not ExisteHoja(HOJA_HIST) Then Exit Sub
    Set ws = Hoja(HOJA_HIST)
    f = UltimaFila(ws, 1) + 1
    ws.Cells(f, 1).Resize(1, 8).Value = Array(Now, Txt(proyecto), Txt(tarea), accion, Txt(bAnt), _
                                              Txt(bNueva), Txt(encargado), nota)
    ws.Cells(f, 1).NumberFormat = "dd/mm/yyyy hh:mm"
End Sub

' Aplica los cambios hechos a mano en BD_Proyectos aunque no se hayan detectado
' al momento (por ejemplo, si las macros se reiniciaron).
Private Sub SincronizarCambios()
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, f As Long
    Dim b As String, p As String, enc As String
    Set ws = HojaBD
    datos = LeerBD(n)
    For i = 1 To n
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            f = i + 1
            b = Txt(datos(i, C_BANDEJA))
            p = Txt(datos(i, C_BANDEJA_PREV))
            If b = "NO REQUIERE PROVISIÓN" Or b = "Solo avanzar fase" Then
                b = B_AVANZAR
                ws.Cells(f, C_BANDEJA).Value = B_AVANZAR
                ws.Cells(f, C_BANDEJA_PREV).Value = B_AVANZAR
                p = B_AVANZAR
            End If
            If Len(b) = 0 And Len(p) > 0 Then
                ws.Cells(f, C_BANDEJA).Value = p          ' No se permite dejarla vacía
                b = p
            ElseIf Len(b) > 0 And b <> p Then
                MoverProyecto f, b, "Cambio manual en BD_Proyectos"
                b = Txt(ws.Cells(f, C_BANDEJA).Value)
            End If
            enc = Trim$(Txt(datos(i, C_ENCARGADO)))
            If b = B_POR_ASIGNAR Then
                MoverProyecto f, B_EN_PROCESO, "Migrado a En proceso"
                b = B_EN_PROCESO
            End If
            If EsBandejaAbierta(b) And EsFaseMonitoreo(Txt(datos(i, C_TAREA))) And _
               UCase$(Trim$(Txt(ws.Cells(f, C_ESTATUS_TAREA).Value))) = "C" Then
                MoverProyecto f, B_AVANZAR, "Monitoreo cerrado (C) -> Avanzar fase"
                b = B_AVANZAR
            End If
            ' Fase CPE: con CPE cotizado = No va a Avanzar fase.
            If NoRequiereSegCPE(f) Then
                If Txt(ws.Cells(f, C_BANDEJA).Value) <> B_AVANZAR Then
                    If Len(Trim$(Txt(ws.Cells(f, C_ESTATUS_TAREA).Value))) = 0 Then ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                    MoverProyecto f, B_AVANZAR, "CPE cotizado: No (no requiere seguridad CPE)"
                    b = B_AVANZAR
                End If
            ElseIf b = B_RESUELTOS And Len(enc) = 0 And VarType(datos(i, C_RESOLUCION)) <> vbDate And _
                   VarType(datos(i, C_FIN_PROY)) = vbDate And _
                   SinAcentos(LCase$(Trim$(Txt(datos(i, C_REVISADO_SN))))) <> "si" Then
                If EsFaseCoreProvision(Txt(datos(i, C_TAREA))) Then b = B_CERRADO_SIP Else b = B_AVANZAR
                ws.Cells(f, C_BANDEJA).Value = b
                ws.Cells(f, C_BANDEJA_PREV).Value = b
                ws.Cells(f, C_TIPO_CIERRE).Value = IIf(b = B_CERRADO_SIP, "Cerrado en SIP+", "Avanzar fase")
                ws.Cells(f, C_SEGCPE).ClearContents
                ws.Cells(f, C_ACTUALIZ).Value = Now
            ElseIf EsFaseCPE(Txt(datos(i, C_TAREA))) And EsProvisionada(datos, i) And Len(Txt(datos(i, C_SEGCPE))) = 0 Then
                If SinAcentos(LCase$(Trim$(Txt(datos(i, C_CPE))))) <> "no" Then MarcarSegCPE f
            End If
            If b = B_REVISADOS Then
                If Txt(datos(i, C_REVISADO_SN)) <> "Sí" Then ws.Cells(f, C_REVISADO_SN).Value = "Sí"
            Else
                If Txt(datos(i, C_REVISADO_SN)) <> "No" Then ws.Cells(f, C_REVISADO_SN).Value = "No"
            End If
            ' Asegurar Estatus_Tarea SOLO si está vacío (nunca sobrescribir A/C existente de fases_sip ni inventar C)
            If Len(Trim$(Txt(ws.Cells(f, C_ESTATUS_TAREA).Value))) = 0 Then
                If b = B_CERRADO_SIP Then
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "C"
                ElseIf b <> B_AVANZAR Then
                    ws.Cells(f, C_ESTATUS_TAREA).Value = "A"
                End If
            End If
            If SinAcentos(LCase$(Trim$(Txt(datos(i, C_CERT_OK))))) = "no" And Len(Txt(datos(i, C_CERT))) > 0 Then
                ws.Cells(f, C_CERT).ClearContents
            End If
        End If
    Next
End Sub

' ---- Funciones públicas usadas por los formularios ----

Public Sub MoverClave(ByVal clave As String, ByVal bandeja As String, Optional ByVal nota As String = "", _
                      Optional ByVal refrescar As Boolean = True, Optional ByVal fechaCierre As Variant = Empty)
    Dim f As Long
    f = FilaDeClave(clave)
    If f = 0 Then Exit Sub
    MoverProyecto f, bandeja, nota, fechaCierre
    If bandeja = B_RESUELTOS And EsFaseAnalisisAcceso(Txt(HojaBD.Cells(f, C_TAREA).Value)) And _
       Not EsSoloRevisarYAvanzar(Txt(HojaBD.Cells(f, C_TAREA).Value), Txt(HojaBD.Cells(f, C_OBS).Value), _
                                 Txt(HojaBD.Cells(f, C_TIPO).Value), Txt(HojaBD.Cells(f, C_SERVICIO).Value)) Then
        AsegurarParEjecucionProvision f, B_EN_PROCESO, Empty, "Fase par abierta tras Analisis Provision Acceso"
        mCambiosNube = True
    End If
    If refrescar Then RefrescarTodo
End Sub

' "Provisionado": va a Aprovisionamientos realizados (B_RESUELTOS).
' Excepciones: solo revisar/avanzar (cian) o CPE cotizado = No -> Avanzar fase.
Public Function ProvisionarClave(ByVal clave As String, Optional ByVal refrescar As Boolean = True, _
                                 Optional ByVal fechaCierre As Variant = Empty) As String
    Dim f As Long, tCur As String, tExec As String, fDest As Long, clvDest As String
    f = FilaDeClave(clave)
    If f = 0 Then Exit Function
    tCur = Txt(HojaBD.Cells(f, C_TAREA).Value)
    If NoRequiereSegCPE(f) Then
        MoverClave clave, B_AVANZAR, "No requiere seguridad CPE (CPE cotizado: No)", refrescar
        ProvisionarClave = B_AVANZAR
    ElseIf EsSoloRevisarYAvanzar(tCur, Txt(HojaBD.Cells(f, C_OBS).Value), _
                                 Txt(HojaBD.Cells(f, C_TIPO).Value), Txt(HojaBD.Cells(f, C_SERVICIO).Value)) Then
        MoverClave clave, B_AVANZAR, "Solo revisar y avanzar fase -> Avanzar fase", refrescar
        ProvisionarClave = B_AVANZAR
    ElseIf EsFaseAnalisisAcceso(tCur) Then
        MoverProyecto f, B_RESUELTOS, "Provisionado", fechaCierre
        AsegurarParEjecucionProvision f, B_EN_PROCESO, Empty, "Fase par abierta tras provisionar Analisis Provision Acceso"
        mCambiosNube = True
        If refrescar Then RefrescarTodo
        ProvisionarClave = B_RESUELTOS
    ElseIf EsFasePreguntaCore(tCur) Then
        tExec = FaseCoreDePregunta(tCur)
        If EsFasePreguntaCPE(tCur) Or EsFasePreguntaRouterCP(tCur) Then
            If Len(Trim$(Txt(HojaBD.Cells(f, C_CPE).Value))) = 0 Then HojaBD.Cells(f, C_CPE).Value = "Sí"
        End If
        fDest = AvanzarTareaFila(f, tExec, "Avance automático al provisionar -> " & tExec, B_EN_PROCESO)
        If fDest > 0 Then clvDest = Txt(HojaBD.Cells(fDest, C_CLAVE).Value) Else clvDest = clave
        If Len(clvDest) = 0 Then clvDest = clave
        MoverClave clvDest, B_RESUELTOS, "Provisionado", refrescar, fechaCierre
        ProvisionarClave = B_RESUELTOS
    ElseIf Not EsFaseCoreProvision(tCur) Then
        MoverClave clave, B_AVANZAR, "Fase no ejecutable / pregunta -> Avanzar fase", refrescar
        ProvisionarClave = B_AVANZAR
    Else
        MoverClave clave, B_RESUELTOS, "Provisionado", refrescar, fechaCierre
        ProvisionarClave = B_RESUELTOS
    End If
End Function

Public Function RevisarClave(ByVal clave As String, Optional ByVal refrescar As Boolean = True) As Boolean
    If BandejaDeClave(clave) <> B_RESUELTOS Then Exit Function
    MoverClave clave, B_REVISADOS, "Revisado", refrescar
    RevisarClave = True
End Function

' Marca un caso de "Requiere seg. CPE?" como Certificado = Sí -> cambia tarea a "Configurar CPE" y pasa a "En proceso".
Public Function CertificarClave(ByVal clave As String, Optional ByVal refrescar As Boolean = True) As Boolean
    Dim f As Long, ev As Boolean
    f = FilaDeClave(clave)
    If f = 0 Then Exit Function
    If Txt(HojaBD.Cells(f, C_BANDEJA).Value) <> B_ESPERA_CPE Then Exit Function
    ev = EventosOff()
    HojaBD.Cells(f, C_CERT_OK).Value = "Sí"
    AplicarRespuestaCert f
    Application.EnableEvents = ev
    If refrescar Then RefrescarTodo
    CertificarClave = True
End Function

Public Function SeguimientoClave(ByVal clave As String, ByVal nota As String, _
                                 Optional ByVal refrescar As Boolean = True) As Boolean
    Dim f As Long, ws As Worksheet, b As String, ev As Boolean
    f = FilaDeClave(clave)
    If f = 0 Then Exit Function
    Set ws = HojaBD
    b = Txt(ws.Cells(f, C_BANDEJA).Value)
    If b <> B_ESPERA And b <> B_ESPERA_CPE Then Exit Function
    ev = EventosOff()
    ws.Cells(f, C_ULT_SEG).Value = Date
    ws.Cells(f, C_PROX_SEG).Value = ProximoSeguimiento(Date)
    ws.Cells(f, C_ACTUALIZ).Value = Now
    RegistrarHistorial ws.Cells(f, C_PROYECTO).Value, ws.Cells(f, C_TAREA).Value, "Seguimiento", b, b, _
                       ws.Cells(f, C_ENCARGADO).Value, nota
    Application.EnableEvents = ev
    If refrescar Then RefrescarTodo
    SeguimientoClave = True
End Function

Public Sub AsignarClave(ByVal clave As String, ByVal recurso As String, Optional ByVal refrescar As Boolean = True)
    Dim f As Long
    f = FilaDeClave(clave)
    If f = 0 Then Exit Sub
    AsignarFila f, recurso
    If refrescar Then RefrescarTodo
End Sub

' Elimina por completo los proyectos de BD_Proyectos. Devuelve cuántos eliminó.
' Al no quedar el registro, el proyecto se puede volver a cargar más adelante.
Private Sub AsegurarDicEliminadosBD()
    If mDeletedRecordKeys Is Nothing Then Set mDeletedRecordKeys = NuevoDic()
End Sub

Public Function EliminarClaves(ByVal claves As Collection) As Long
    Dim ws As Worksheet, filas() As Long, n As Long, c As Variant, f As Long, i As Long, j As Long
    Dim tmp As Long, ev As Boolean, filtros As Variant, clvDel As String
    If claves.Count = 0 Then Exit Function
    AsegurarDicEliminadosBD
    Set ws = HojaBD
    ReDim filas(1 To claves.Count)
    For Each c In claves
        f = FilaDeClave(CStr(c))
        If f > 1 Then
            n = n + 1
            filas(n) = f
        End If
    Next
    If n = 0 Then Exit Function
    ' De la fila más baja a la más alta, para que las demás no se corran
    For i = 1 To n - 1
        For j = i + 1 To n
            If filas(j) > filas(i) Then
                tmp = filas(i): filas(i) = filas(j): filas(j) = tmp
            End If
        Next
    Next
    ev = EventosOff()
    filtros = GuardarYQuitarFiltros(ws)          ' Con filtro activo, borrar filas no es confiable
    For i = 1 To n
        clvDel = UCase$(Trim$(Txt(ws.Cells(filas(i), C_CLAVE).Value)))
        If Len(clvDel) > 0 Then mDeletedRecordKeys(clvDel) = True
        RegistrarHistorial ws.Cells(filas(i), C_PROYECTO).Value, ws.Cells(filas(i), C_TAREA).Value, "Eliminado", _
                           ws.Cells(filas(i), C_BANDEJA).Value, "", ws.Cells(filas(i), C_ENCARGADO).Value, _
                           "Registro eliminado de la base de datos"
        ws.Rows(filas(i)).Delete
    Next
    If IsArray(filtros) Then RestaurarFiltros ws, ws.Range(ws.Cells(1, 1), ws.Cells(UltimaFila(ws, C_CLAVE), N_COLS_BD)), filtros
    If Not ws.AutoFilterMode Then ws.Range("A1").Resize(1, N_COLS_BD).AutoFilter
    Application.EnableEvents = ev
    EliminarClaves = n
End Function

Public Function EliminarClave(ByVal clave As String) As Boolean
    Dim col As New Collection
    col.Add clave
    EliminarClave = (EliminarClaves(col) > 0)
    If EliminarClave Then
        mCambiosNube = True
        RefrescarTodo False
        CancelarSyncWebAuto
        SyncWebSilencioso True
    End If
End Function

Public Function EncargadoDeClave(ByVal clave As String) As String
    Dim f As Long
    f = FilaDeClave(clave)
    If f > 0 Then EncargadoDeClave = Trim$(Txt(HojaBD.Cells(f, C_ENCARGADO).Value))
End Function

' Carga activa por recurso (casos en proceso o en espera). Primero los recursos de Config.
Private Function DicCarga() As Object
    Dim d As Object, datos As Variant, n As Long, i As Long, rec As Variant, b As String, enc As String, fasesDC As Variant
    Set d = NuevoDic()
    rec = LeerRecursos()
    If IsArray(rec) Then
        For i = LBound(rec) To UBound(rec)
            d(rec(i)) = 0
        Next
    End If
    fasesDC = LeerFases()
    datos = LeerBD(n)
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        enc = Trim$(Txt(datos(i, C_ENCARGADO)))
        If Len(enc) > 0 And (b = B_EN_PROCESO Or b = B_ESPERA Or b = B_ESPERA_CPE) And _
           Not EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesDC) Then
            d(enc) = d(enc) + 1
        End If
    Next
    Set DicCarga = d
End Function

' Recurso sugerido: el de menor carga activa entre los de Config (empate: el primero de la lista).
Public Function RecursoSugerido() As String
    Dim d As Object, rec As Variant, i As Long, minimo As Long
    rec = LeerRecursos()
    If Not IsArray(rec) Then Exit Function
    Set d = DicCarga()
    minimo = -1
    For i = LBound(rec) To UBound(rec)
        If minimo < 0 Then
            minimo = CLng(d(rec(i)))
            RecursoSugerido = rec(i)
        ElseIf CLng(d(rec(i))) < minimo Then
            minimo = CLng(d(rec(i)))
            RecursoSugerido = rec(i)
        End If
    Next
End Function

' Texto corto con la carga de cada recurso, para mostrar en el Tablero.
Public Function TextoCarga() As String
    Dim d As Object, k As Variant
    Set d = DicCarga()
    For Each k In d.Keys
        If Len(TextoCarga) > 0 Then TextoCarga = TextoCarga & "   |   "
        TextoCarga = TextoCarga & k & ": " & d(k)
    Next
    TextoCarga = "Carga activa (en proceso + en espera):  " & TextoCarga
End Function

' Plan para repartir TODOS los casos de "Por asignar" entre los recursos de Config,
' equilibrando la carga. Los más urgentes se reparten primero: retrasados (más días de
' retraso primero) y luego al día (menos días restantes primero).
' Devuelve una matriz (0..n-1, 0..2) = clave, proyecto, recurso. En "resumen" deja el detalle.
Public Function PlanReparto(ByRef resumen As String) As Variant
    Dim rec As Variant, d As Object, nuevos As Object, datos As Variant, n As Long, i As Long, j As Long
    Dim idx() As Long, prio() As Double, m As Long, tmpL As Long, tmpD As Double
    Dim res() As Variant, elegido As String, minimo As Long, r As Long, fasesPR As Variant
    rec = LeerRecursos()
    If Not IsArray(rec) Then
        resumen = "No hay recursos en la hoja Config."
        Exit Function
    End If
    fasesPR = LeerFases()
    datos = LeerBD(n)
    For i = 1 To n
        If ((Txt(datos(i, C_BANDEJA)) = B_EN_PROCESO And Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0) Or _
            Txt(datos(i, C_BANDEJA)) = B_POR_ASIGNAR) And _
           Not EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesPR) Then m = m + 1
    Next
    If m = 0 Then
        resumen = "No hay casos asignables de provisión sin encargado en 'En proceso'."
        Exit Function
    End If
    ReDim idx(1 To m): ReDim prio(1 To m)
    m = 0
    For i = 1 To n
        If ((Txt(datos(i, C_BANDEJA)) = B_EN_PROCESO And Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0) Or _
            Txt(datos(i, C_BANDEJA)) = B_POR_ASIGNAR) And _
           Not EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesPR) Then
            m = m + 1
            idx(m) = i
            prio(m) = PrioridadCritica(datos, i)
        End If
    Next
    ' Orden por prioridad (mayor primero)
    For i = 1 To m - 1
        For j = i + 1 To m
            If prio(j) > prio(i) Then
                tmpD = prio(i): prio(i) = prio(j): prio(j) = tmpD
                tmpL = idx(i): idx(i) = idx(j): idx(j) = tmpL
            End If
        Next
    Next
    Set d = DicCarga()
    Set nuevos = NuevoDic()
    ReDim res(0 To m - 1, 0 To 2)
    For i = 1 To m
        minimo = -1
        For r = LBound(rec) To UBound(rec)
            If minimo < 0 Then
                minimo = CLng(d(rec(r)))
                elegido = rec(r)
            ElseIf CLng(d(rec(r))) < minimo Then
                minimo = CLng(d(rec(r)))
                elegido = rec(r)
            End If
        Next
        d(elegido) = d(elegido) + 1
        nuevos(elegido) = nuevos(elegido) + 1
        res(i - 1, 0) = Txt(datos(idx(i), C_CLAVE))
        res(i - 1, 1) = Txt(datos(idx(i), C_PROYECTO))
        res(i - 1, 2) = elegido
    Next
    resumen = m & " caso(s) por asignar se repartirán así (más urgentes primero):" & vbCrLf & vbCrLf
    For r = LBound(rec) To UBound(rec)
        resumen = resumen & "• " & rec(r) & ":  +" & CLng(nuevos(rec(r))) & "   (carga activa quedaría en " & d(rec(r)) & ")" & vbCrLf
    Next
    PlanReparto = res
End Function

Public Function AplicarReparto(ByVal plan As Variant) As Long
    Dim i As Long
    If Not IsArray(plan) Then Exit Function
    For i = LBound(plan, 1) To UBound(plan, 1)
        AsignarClave CStr(plan(i, 0)), CStr(plan(i, 2)), False
        AplicarReparto = AplicarReparto + 1
    Next
    RefrescarTodo
End Function

Public Function ListaRecursos() As Variant
    ListaRecursos = LeerRecursos()
End Function

Public Function ListaNombresBandejas() As Variant
    ListaNombresBandejas = Array(B_EN_PROCESO, B_AVANZAR, B_RESUELTOS, B_REVISADOS, _
                                 B_ESPERA, B_ESPERA_CPE, B_CERRADO_SIP)
End Function

' Lista para la ventana de asignación: Clave, Proyecto, Tarea, Cliente, Región, Progreso, Encargado.
Public Function ListaParaAsignar(ByVal incluirAsignados As Boolean) As Variant
    Dim datos As Variant, n As Long, i As Long, k As Long, b As String, ok() As Boolean, res() As Variant, fasesLA As Variant
    fasesLA = LeerFases()
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    ReDim ok(1 To n)
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        If (b = B_POR_ASIGNAR Or (b = B_EN_PROCESO And Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0)) Then
            If Not EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesLA) Then ok(i) = True
        ElseIf incluirAsignados Then
            ok(i) = (b = B_EN_PROCESO Or b = B_ESPERA Or b = B_ESPERA_CPE)
        End If
        If ok(i) Then k = k + 1
    Next
    If k = 0 Then Exit Function
    ReDim res(0 To k - 1, 0 To 6)
    k = 0
    For i = 1 To n
        If ok(i) Then
            res(k, 0) = Txt(datos(i, C_CLAVE))
            res(k, 1) = EtiquetaProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
            res(k, 2) = Txt(datos(i, C_TAREA))
            res(k, 3) = Txt(datos(i, C_CLIENTE))
            res(k, 4) = Txt(datos(i, C_REGION))
            If Len(Txt(datos(i, C_TARGET))) > 0 Then
                res(k, 5) = Txt(datos(i, C_TARGET))
            Else
                res(k, 5) = Txt(datos(i, C_TTM15))
            End If
            res(k, 6) = Txt(datos(i, C_ENCARGADO))
            k = k + 1
        End If
    Next
    ListaParaAsignar = res
End Function

' Carga activa por recurso = casos en proceso o en espera.
Public Function ListaCarga() As Variant
    Dim d As Object, res() As Variant, k As Variant, i As Long
    Set d = DicCarga()
    If d.Count = 0 Then Exit Function
    ReDim res(0 To d.Count - 1, 0 To 1)
    For Each k In d.Keys
        res(i, 0) = k
        res(i, 1) = d(k)
        i = i + 1
    Next
    ListaCarga = res
End Function

' Bandejas del tablero, en el orden en que se muestran (3 x 2).
Public Function ListaBandejasTablero() As Variant
    ' 6 paneles operativos (3 arriba + 3 abajo)
    ListaBandejasTablero = Array(B_EN_PROCESO, HOJA_APROV, B_ESPERA_CPE, _
                                 B_ESPERA, B_CERRADO_SIP, B_AVANZAR)
End Function

Public Function ListaBandeja(ByVal bandeja As String) As Variant
    ListaBandeja = ListaBandejaFiltrada(bandeja, "", "")
End Function

' Proyectos de una bandeja para el Tablero: Clave, Proyecto, Tarea, Encargado.
' Prefijos visuales: ! = seguimiento hoy/vencido, [OK] = revisado.
Public Function ListaBandejaFiltrada(ByVal bandeja As String, ByVal filtroTexto As String, ByVal filtroEnc As String) As Variant
    Dim datos As Variant, n As Long, i As Long, k As Long, ok() As Boolean, res() As Variant
    Dim v As Variant, b As String, q As String, encF As String, coincide As Boolean
    Dim ordIdx() As Long, ordPrio() As Double, p1 As Long, p2 As Long, tL As Long, tD As Double
    Dim gap As Long, necesitaOrden As Boolean
    Dim pref As String, tareaTxt As String
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    q = Trim$(filtroTexto)
    encF = Trim$(filtroEnc)
    If StrComp(encF, "(Todos)", vbTextCompare) = 0 Then encF = ""

    ReDim ok(1 To n)
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        coincide = False
        If bandeja = HOJA_APROV Then
            ' Aprovisionamientos realizados: todos los sin revisar + revisados del mes en curso
            If b = B_RESUELTOS Then
                coincide = True
            ElseIf b = B_REVISADOS Then
                coincide = EsDelMes(FechaCierreEfectiva(datos, i), Date) Or EsHoy(FechaRevision(datos, i))
            End If
        Else
            coincide = (b = bandeja)
        End If
        If coincide And Len(encF) > 0 Then
            If StrComp(Trim$(Txt(datos(i, C_ENCARGADO))), encF, vbTextCompare) <> 0 Then coincide = False
        End If
        If coincide And Len(q) > 0 Then
            If InStr(1, Txt(datos(i, C_ID_SIP)), q, vbTextCompare) = 0 And _
               InStr(1, Txt(datos(i, C_PROYECTO)), q, vbTextCompare) = 0 And _
               InStr(1, Txt(datos(i, C_CLIENTE)), q, vbTextCompare) = 0 And _
               InStr(1, Txt(datos(i, C_TAREA)), q, vbTextCompare) = 0 Then
                coincide = False
            End If
        End If
        ok(i) = coincide
        If ok(i) Then k = k + 1
    Next
    If k = 0 Then Exit Function

    ReDim ordIdx(1 To k): ReDim ordPrio(1 To k)
    p1 = 0
    For i = 1 To n
        If ok(i) Then
            p1 = p1 + 1
            ordIdx(p1) = i
            If bandeja = HOJA_APROV Then
                ' Sin revisar arriba, revisados abajo
                ordPrio(p1) = IIf(Txt(datos(i, C_BANDEJA)) = B_REVISADOS, 0, 100000)
            ElseIf bandeja = B_EN_PROCESO Or bandeja = B_POR_ASIGNAR Then
                ordPrio(p1) = PrioridadCritica(datos, i)
            ElseIf bandeja = B_ESPERA_CPE Then
                ordPrio(p1) = 10000 - GrupoCert(datos(i, C_CERT_OK), datos(i, C_CERT)) * 1000 + PrioridadCritica(datos, i) / 1000#
            Else
                ordPrio(p1) = n - i
            End If
        End If
    Next
    necesitaOrden = (bandeja = HOJA_APROV Or bandeja = B_EN_PROCESO Or bandeja = B_POR_ASIGNAR Or bandeja = B_ESPERA_CPE)
    If necesitaOrden And k > 1 Then
        gap = k \ 2
        Do While gap > 0
            For p1 = gap + 1 To k
                tD = ordPrio(p1): tL = ordIdx(p1)
                p2 = p1
                Do While p2 > gap
                    If ordPrio(p2 - gap) < tD Then
                        ordPrio(p2) = ordPrio(p2 - gap)
                        ordIdx(p2) = ordIdx(p2 - gap)
                        p2 = p2 - gap
                    Else
                        Exit Do
                    End If
                Loop
                ordPrio(p2) = tD: ordIdx(p2) = tL
            Next
            gap = gap \ 2
        Loop
    End If

    ReDim res(0 To k - 1, 0 To 3)
    For p1 = 1 To k
        i = ordIdx(p1)
        pref = ""
        If bandeja = HOJA_APROV Then
            If Txt(datos(i, C_BANDEJA)) = B_REVISADOS Then pref = "[OK] "
        Else
            If bandeja = B_EN_PROCESO And Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0 Then pref = "[S/A] "
            v = datos(i, C_PROX_SEG)
            If VarType(v) = vbDate Then
                If Int(v) <= Date Then pref = "! " & pref
            End If
        End If
        tareaTxt = Txt(datos(i, C_TAREA))
        If bandeja = HOJA_APROV And EsSegCPE(datos, i) Then tareaTxt = "[CPE] " & tareaTxt
        res(p1 - 1, 0) = Txt(datos(i, C_CLAVE))
        res(p1 - 1, 1) = pref & EtiquetaProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
        res(p1 - 1, 2) = tareaTxt
        res(p1 - 1, 3) = Txt(datos(i, C_ENCARGADO))
    Next
    ListaBandejaFiltrada = res
End Function

Public Function DetalleClave(ByVal clave As String) As String
    Dim f As Long, ws As Worksheet
    f = FilaDeClave(clave)
    If f = 0 Then Exit Function
    Set ws = HojaBD
    DetalleClave = "ID SIP+: " & Txt(ws.Cells(f, C_ID_SIP).Value) & "  |  Proyecto: " & Txt(ws.Cells(f, C_PROYECTO).Value) & vbCrLf & _
                   "Tarea: " & Txt(ws.Cells(f, C_TAREA).Value) & "  |  Estatus_Tarea: " & Txt(ws.Cells(f, C_ESTATUS_TAREA).Value) & vbCrLf & _
                   "Cliente: " & Txt(ws.Cells(f, C_CLIENTE).Value) & "  |  Región: " & Txt(ws.Cells(f, C_REGION).Value) & vbCrLf & _
                   "Encargado: " & Txt(ws.Cells(f, C_ENCARGADO).Value) & "  |  Bandeja: " & Txt(ws.Cells(f, C_BANDEJA).Value) & vbCrLf & _
                   "Inicio proyecto: " & Txt(ws.Cells(f, C_INI_PROY).Value) & "  |  Target: " & Txt(ws.Cells(f, C_TARGET).Value) & "  |  TTM 15d: " & Txt(ws.Cells(f, C_TTM15).Value) & vbCrLf & _
                   "Comentarios: " & Txt(ws.Cells(f, C_COMENT).Value)
End Function


'==============================================================================
'  CAMBIOS HECHOS A MANO EN LAS HOJAS (llamado desde clsEventos)
'==============================================================================

Public Sub CambioEnHoja(ByVal sh As Object, ByVal Target As Range)
    Dim ws As Worksheet, zona As Range, c As Range, f As Long, cambio As Boolean, cambioTexto As Boolean
    Dim filaMin As Long, esBD As Boolean, ev As Boolean, colBD As Long, colsV As Variant, ncV As Long
    Dim b As String, enc As String, flags As String, fConv As Variant, regNorm As String, estNorm As String, vDE As Variant

    If TypeName(sh) <> "Worksheet" Then Exit Sub
    Set ws = sh
    If ws.Name = HOJA_CONFIG Then
        Set mFeriados = Nothing
        mTargetSlaLoaded = False
        mDashboardSucio = True
        ProgramarSyncWebAuto
        Exit Sub
    End If
    If ws.Name = HOJA_ACT_MAN Then
        ProcesarCambioActManual ws, Target
        Exit Sub
    End If
    If ws.Name = HOJA_BD Then
        esBD = True
        filaMin = 2
        Set zona = ws.Range(ws.Columns(2), ws.Columns(N_COLS_BD))
    ElseIf IndiceVista(ws.Name) >= 0 Then
        filaMin = FILA_DATOS_VISTA
        flags = CStr(DefBandejas()(IndiceVista(ws.Name))(4))
        colsV = ColumnasVista(flags)
        ncV = UBound(colsV) + 1
        Set zona = ws.Range(ws.Columns(2), ws.Columns(ncV))
    Else
        Exit Sub
    End If
    Set zona = Intersect(Target, zona)
    If zona Is Nothing Then Exit Sub
    If zona.Cells.CountLarge > 500 Then Exit Sub

    ev = EventosOff()
    On Error GoTo Fin
    For Each c In zona.Cells
        If c.Row >= filaMin Then
            If esBD Then
                f = c.Row
                colBD = c.Column
                If Len(Txt(ws.Cells(f, C_CLAVE).Value)) > 0 Then
                    Select Case colBD
                        Case C_ID_SIP
                            Dim idRest As String
                            idRest = ExtraerIdSip(Txt(ws.Cells(f, C_PROYECTO).Value))
                            If Len(idRest) = 0 Then idRest = ExtraerIdSip(Split(Txt(ws.Cells(f, C_CLAVE).Value) & "|", "|")(0))
                            If Len(idRest) > 0 Then ws.Cells(f, C_ID_SIP).Value = idRest
                        Case C_TAREA
                            If EsFaseCoreProvision(Txt(c.Value)) Or EsFasePreguntaCore(Txt(c.Value)) Then c.Value = NormalizarTareaOficial(Txt(c.Value))
                        Case C_BANDEJA
                            If Len(Txt(c.Value)) = 0 Then
                                c.Value = ws.Cells(f, C_BANDEJA_PREV).Value
                            Else
                                MoverProyecto f, Txt(c.Value), "Cambio manual en BD_Proyectos"
                            End If
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_ENCARGADO
                            b = Txt(ws.Cells(f, C_BANDEJA).Value)
                            enc = Trim$(Txt(c.Value))
                            RegistrarHistorial EtiquetaProyecto(ws.Cells(f, C_ID_SIP).Value, ws.Cells(f, C_PROYECTO).Value), _
                                               ws.Cells(f, C_TAREA).Value, "Asignación", b, b, enc, "Cambio manual en BD_Proyectos"
                            If b = B_POR_ASIGNAR And Len(enc) > 0 Then
                                MoverProyecto f, B_EN_PROCESO, "Asignado a " & enc
                            End If
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_CPE
                            ActualizarEstadoCPE f
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_OBS, C_COMENT
                            RegistrarTexto f, colBD, Txt(c.Value)
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                        Case C_CERT_OK
                            AplicarRespuestaCert f
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_REVISADO_SN
                            AplicarRespuestaRevisado f, Txt(c.Value)
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_ATP
                            AplicarRespuestaATP f, Txt(c.Value)
                            cambio = True
                        Case C_INI_PROY
                            ActualizarInicioProyecto f, c.Value
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_ESTATUS_TAREA
                            estNorm = UCase$(Trim$(Txt(c.Value)))
                            If estNorm <> "A" And estNorm <> "C" And _
                               Not (estNorm = "D" And (Txt(ws.Cells(f, C_BANDEJA).Value) = B_ESPERA Or UCase$(Trim$(Txt(ws.Cells(f, C_STATUS_PROY).Value))) = "E")) Then
                                b = Txt(ws.Cells(f, C_BANDEJA).Value)
                                If b = B_CERRADO_SIP Then estNorm = "C" Else estNorm = "A"
                            End If
                            c.Value = estNorm
                            If estNorm = "A" Or estNorm = "D" Then ws.Cells(f, C_FIN_PROY).ClearContents
                            If estNorm = "C" And EsFaseMonitoreo(Txt(ws.Cells(f, C_TAREA).Value)) And _
                               EsBandejaAbierta(Txt(ws.Cells(f, C_BANDEJA).Value)) Then
                                MoverProyecto f, B_AVANZAR, "Monitoreo cerrado (C) -> Avanzar fase"
                            ElseIf estNorm = "A" And EsFaseMonitoreo(Txt(ws.Cells(f, C_TAREA).Value)) And _
                                   Txt(ws.Cells(f, C_BANDEJA).Value) = B_AVANZAR Then
                                MoverProyecto f, IIf(Len(Trim$(Txt(ws.Cells(f, C_DIAS_ESPERA).Value))) > 0, B_ESPERA, B_EN_PROCESO), _
                                              "Monitoreo reabierto (A) -> Casos Abiertos"
                            End If
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_FIN_PROY, C_INICIO, C_RESOLUCION
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_DIAS_ESPERA
                            vDE = ParseDiasEspera(Txt(c.Value))
                            If IsEmpty(vDE) Then c.ClearContents Else c.Value = CLng(vDE)
                            ws.Cells(f, C_FECHA_ESPERA_ACT).Value = Date
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_MOTIVO_ESPERA
                            Dim motBD As String
                            motBD = NormalizarMotivoEspera(c.Value)
                            If Len(motBD) > 0 Then
                                c.Value = motBD
                                If EsBandejaAbierta(Txt(ws.Cells(f, C_BANDEJA).Value)) And Txt(ws.Cells(f, C_BANDEJA).Value) <> B_ESPERA Then
                                    MoverProyecto f, B_ESPERA, "Espera (" & motBD & ")"
                                End If
                            ElseIf Txt(ws.Cells(f, C_BANDEJA).Value) = B_ESPERA Then
                                c.Value = "Cliente"
                            Else
                                c.ClearContents
                            End If
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_REGION
                            regNorm = NormalizarRegion(Txt(c.Value))
                            If Len(regNorm) > 0 Then c.Value = regNorm
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                        Case Else
                            ws.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                    End Select
                End If
            Else
                f = FilaDeClave(Txt(ws.Cells(c.Row, 1).Value))
                If f > 0 And c.Column >= 2 And c.Column <= ncV Then
                    colBD = CLng(colsV(c.Column - 1))
                    Select Case colBD
                        Case C_ID_SIP, C_TAREA, C_TTM15, C_TARGET
                            c.Value = HojaBD.Cells(f, colBD).Value
                        Case C_ESTATUS_TAREA
                            estNorm = UCase$(Trim$(Txt(c.Value)))
                            If estNorm <> "A" And estNorm <> "C" And _
                               Not (estNorm = "D" And (Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_ESPERA Or UCase$(Trim$(Txt(HojaBD.Cells(f, C_STATUS_PROY).Value))) = "E")) Then
                                b = Txt(HojaBD.Cells(f, C_BANDEJA).Value)
                                If b = B_CERRADO_SIP Then estNorm = "C" Else estNorm = "A"
                            End If
                            HojaBD.Cells(f, C_ESTATUS_TAREA).Value = estNorm
                            c.Value = estNorm
                            If estNorm = "A" Or estNorm = "D" Then HojaBD.Cells(f, C_FIN_PROY).ClearContents
                            If estNorm = "C" And EsFaseMonitoreo(Txt(HojaBD.Cells(f, C_TAREA).Value)) And _
                               EsBandejaAbierta(Txt(HojaBD.Cells(f, C_BANDEJA).Value)) Then
                                MoverProyecto f, B_AVANZAR, "Monitoreo cerrado (C) -> Avanzar fase"
                            ElseIf estNorm = "A" And EsFaseMonitoreo(Txt(HojaBD.Cells(f, C_TAREA).Value)) And _
                                   Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_AVANZAR Then
                                MoverProyecto f, IIf(Len(Trim$(Txt(HojaBD.Cells(f, C_DIAS_ESPERA).Value))) > 0, B_ESPERA, B_EN_PROCESO), _
                                              "Monitoreo reabierto (A) -> Casos Abiertos"
                            End If
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_ENCARGADO
                            AsignarFila f, Trim$(Txt(c.Value))
                            cambio = True
                        Case C_BANDEJA
                            If Len(Trim$(Txt(c.Value))) = 0 Then
                                c.Value = HojaBD.Cells(f, C_BANDEJA).Value
                            Else
                                MoverProyecto f, Trim$(Txt(c.Value)), "Cambio de bandeja en vista"
                                cambio = True
                            End If
                        Case C_CPE
                            HojaBD.Cells(f, C_CPE).Value = c.Value
                            ActualizarEstadoCPE f
                            cambio = True
                        Case C_CERT_OK
                            HojaBD.Cells(f, C_CERT_OK).Value = c.Value
                            AplicarRespuestaCert f
                            cambio = True
                        Case C_REVISADO_SN
                            AplicarRespuestaRevisado f, Txt(c.Value)
                            cambio = True
                        Case C_ATP
                            AplicarRespuestaATP f, Txt(c.Value)
                            c.Value = HojaBD.Cells(f, C_ATP).Value
                            cambio = True
                        Case C_INI_PROY
                            ActualizarInicioProyecto f, c.Value
                            cambio = True
                        Case C_FIN_PROY, C_INICIO, C_RESOLUCION
                            If IsEmpty(c.Value) Or Len(Trim$(Txt(c.Value))) = 0 Then
                                HojaBD.Cells(f, colBD).ClearContents
                            ElseIf VarType(c.Value) = vbDate Then
                                HojaBD.Cells(f, colBD).Value = Int(c.Value)
                            Else
                                fConv = ConvertirFecha(Trim$(Txt(c.Value)))
                                If VarType(fConv) = vbDate Then
                                    HojaBD.Cells(f, colBD).Value = Int(fConv)
                                    c.Value = Int(fConv)
                                Else
                                    c.Value = HojaBD.Cells(f, colBD).Value
                                End If
                            End If
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            If colBD = C_FIN_PROY Or colBD = C_INICIO Or colBD = C_RESOLUCION Then cambio = True Else cambioTexto = True
                        Case C_DIAS_ESPERA
                            vDE = ParseDiasEspera(Txt(c.Value))
                            If IsEmpty(vDE) Then
                                HojaBD.Cells(f, C_DIAS_ESPERA).ClearContents
                                c.ClearContents
                            Else
                                HojaBD.Cells(f, C_DIAS_ESPERA).Value = CLng(vDE)
                                c.Value = CLng(vDE)
                            End If
                            HojaBD.Cells(f, C_FECHA_ESPERA_ACT).Value = Date
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                        Case C_MOTIVO_ESPERA
                            Dim motV As String
                            motV = NormalizarMotivoEspera(c.Value)
                            If Len(motV) > 0 Then
                                HojaBD.Cells(f, C_MOTIVO_ESPERA).Value = motV
                                c.Value = motV
                                If EsBandejaAbierta(Txt(HojaBD.Cells(f, C_BANDEJA).Value)) And Txt(HojaBD.Cells(f, C_BANDEJA).Value) <> B_ESPERA Then
                                    MoverProyecto f, B_ESPERA, "Espera (" & motV & ")"
                                End If
                            ElseIf Txt(HojaBD.Cells(f, C_BANDEJA).Value) = B_ESPERA Then
                                HojaBD.Cells(f, C_MOTIVO_ESPERA).Value = "Cliente"
                                c.Value = "Cliente"
                            Else
                                HojaBD.Cells(f, C_MOTIVO_ESPERA).ClearContents
                                c.ClearContents
                            End If
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            cambio = True
                        Case C_REGION
                            regNorm = NormalizarRegion(Txt(c.Value))
                            If Len(regNorm) > 0 Then
                                HojaBD.Cells(f, C_REGION).Value = regNorm
                                c.Value = regNorm
                            Else
                                HojaBD.Cells(f, C_REGION).Value = ""
                            End If
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                        Case C_OBS, C_COMENT
                            HojaBD.Cells(f, colBD).Value = c.Value
                            RegistrarTexto f, colBD, Txt(c.Value)
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                        Case Else
                            HojaBD.Cells(f, colBD).Value = Trim$(Txt(c.Value))
                            HojaBD.Cells(f, C_ACTUALIZ).Value = Now
                            cambioTexto = True
                    End Select
                End If
            End If
        End If
    Next
    If cambio Then
        RefrescarTodo False
    ElseIf cambioTexto Then
        mDashboardSucio = True
        ProgramarSyncWebAuto
    End If
Fin:
    Application.EnableEvents = ev
End Sub

' Respuesta en "Certificación exitosa":
'   No -> se quita la planificación (deja de estar en amarillo y pasa al final de Requiere seg. CPE?).
'   Sí -> la fila se marca en rojo y pasa al inicio de Requiere seg. CPE?.
Private Sub AplicarRespuestaCert(ByVal fila As Long)
    Dim ws As Worksheet, resp As String, norm As String, b As String
    Set ws = HojaBD
    resp = Txt(ws.Cells(fila, C_CERT_OK).Value)
    norm = SinAcentos(LCase$(Trim$(resp)))
    b = Txt(ws.Cells(fila, C_BANDEJA).Value)
    If norm = "no" Then
        If b = B_ESPERA_CPE Then
            ws.Cells(fila, C_CERT).ClearContents
            ws.Cells(fila, C_ACTUALIZ).Value = Now
            RegistrarHistorial ws.Cells(fila, C_PROYECTO).Value, ws.Cells(fila, C_TAREA).Value, _
                               "Certificado: No", b, b, ws.Cells(fila, C_ENCARGADO).Value, ""
        Else
            ws.Cells(fila, C_CERT_OK).ClearContents
        End If
    ElseIf norm = "si" Then
        ' Solo aplica a casos en "Requiere seg. CPE?"
        If b = B_ESPERA_CPE Then
            Dim tCert As String, tDestCert As String
            tCert = Trim$(Txt(ws.Cells(fila, C_TAREA).Value))
            If Len(Trim$(Txt(ws.Cells(fila, C_CPE).Value))) = 0 Then ws.Cells(fila, C_CPE).Value = "Sí"
            If EsFasePreguntaRouterCP(tCert) Or EsFaseConfigurarRouterCP(tCert) Then
                tDestCert = TAREA_CONFIG_ROUTER_OFICIAL
            Else
                tDestCert = TAREA_CONFIG_CPE_OFICIAL
            End If
            AvanzarTareaFila fila, tDestCert, "Certificación exitosa -> " & tDestCert & " (En proceso)", B_EN_PROCESO
        Else
            ws.Cells(fila, C_CERT_OK).ClearContents
        End If
    Else
        RegistrarHistorial ws.Cells(fila, C_PROYECTO).Value, ws.Cells(fila, C_TAREA).Value, _
                           "Certificado: (vacío)", b, b, ws.Cells(fila, C_ENCARGADO).Value, ""
    End If
End Sub

Private Sub AplicarRespuestaRevisado(ByVal fila As Long, ByVal valor As String)
    Dim ws As Worksheet, norm As String, b As String
    Set ws = HojaBD
    norm = SinAcentos(LCase$(Trim$(valor)))
    b = Txt(ws.Cells(fila, C_BANDEJA).Value)
    If norm = "si" Then
        If b = B_RESUELTOS Then
            MoverProyecto fila, B_REVISADOS, "Revisado"
        ElseIf b = B_REVISADOS Then
            ws.Cells(fila, C_REVISADO_SN).Value = "Sí"
            ws.Cells(fila, C_ATP).Value = IIf(FilaAplicaATPBD(ws, fila), "Sí", "No")
        Else
            ' Solo se marcan como revisados casos ya provisionados
            ws.Cells(fila, C_REVISADO_SN).Value = "No"
        End If
    Else
        If b = B_REVISADOS Then
            MoverProyecto fila, B_RESUELTOS, "Marcado como sin revisar"
        Else
            ws.Cells(fila, C_REVISADO_SN).Value = "No"
        End If
    End If
End Sub

Private Sub AplicarRespuestaATP(ByVal fila As Long, ByVal valor As String)
    Dim ws As Worksheet, norm As String, b As String
    Set ws = HojaBD
    norm = SinAcentos(LCase$(Trim$(valor)))
    b = Txt(ws.Cells(fila, C_BANDEJA).Value)
    If Not FilaAplicaATPBD(ws, fila) Then
        ws.Cells(fila, C_ATP).Value = "No"
        If norm = "si" Then
            MsgBox "Las actividades ejecutadas antes de diciembre 2026 no llevan ATP (se mantiene en No).", vbExclamation, "ATP desde diciembre 2026"
        End If
        Exit Sub
    End If
    If norm = "si" Then
        ws.Cells(fila, C_ATP).Value = "Sí"
        ws.Cells(fila, C_ACTUALIZ).Value = Now
        RegistrarHistorial EtiquetaProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value), _
                           ws.Cells(fila, C_TAREA).Value, "ATP: Sí", b, b, ws.Cells(fila, C_ENCARGADO).Value, "ATP marcado como Sí"
    Else
        If b = B_REVISADOS Or SinAcentos(LCase$(Trim$(Txt(ws.Cells(fila, C_REVISADO_SN).Value)))) = "si" Then
            ws.Cells(fila, C_ATP).Value = "Sí"
            MsgBox "Las actividades marcadas como 'Revisado' deben tener obligatoriamente ATP = Sí.", vbExclamation, "ATP obligatorio"
        Else
            ws.Cells(fila, C_ATP).Value = "No"
            ws.Cells(fila, C_ACTUALIZ).Value = Now
            RegistrarHistorial EtiquetaProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value), _
                               ws.Cells(fila, C_TAREA).Value, "ATP: No", b, b, ws.Cells(fila, C_ENCARGADO).Value, "ATP marcado como No"
        End If
    End If
End Sub

' Procesa una lista de códigos de proyecto o IDs SIP+ desde el tablero frmCargaCert.
' Marca todas sus fases pendientes para certificación (resaltado lavanda en Casos Abiertos),
' reinicia "Certificado" cuando no está en "Sí", opcionalmente quita marcas de proyectos no listados
' y devuelve en resultados(0..m-1, 0..1) el detalle por código (Código | Resultado).
Public Function ProcesarCertificacionTexto(ByVal textoCodigos As String, ByVal quitarNoListados As Boolean, _
                                           ByRef resultados As Variant) As String
    Dim wsBD As Worksheet, datos As Variant, n As Long, i As Long
    Dim dProy As Object, dLista As Object, it As Variant, cod As String, codId As String, b As String
    Dim enEspera As Long, enOtra As String, resultado As String, ev As Boolean, su As Boolean
    Dim cMarc As Long, cOtra As Long, cNo As Long, cRep As Long, cQuit As Long
    Dim normTxt As String, tokens As Variant, cods As New Collection, m As Long, arrRes() As String
    Dim subTok As Variant, j As Long, tok As String

    IniciarEventos
    resultados = Empty

    ' Extraer códigos separados por salto de línea, tabulador, coma, punto y coma o espacio
    normTxt = Replace(Replace(Replace(Replace(Replace(Replace(textoCodigos, vbCrLf, vbLf), vbCr, vbLf), vbTab, vbLf), ",", vbLf), ";", vbLf), ChrW(160), " ")
    tokens = Split(normTxt, vbLf)
    For i = LBound(tokens) To UBound(tokens)
        subTok = Split(Trim$(CStr(tokens(i))), " ")
        For j = LBound(subTok) To UBound(subTok)
            tok = UCase$(Trim$(CStr(subTok(j))))
            If Len(tok) > 0 Then
                If SinAcentos(LCase$(tok)) <> "proyecto" And SinAcentos(LCase$(tok)) <> "codigo" And SinAcentos(LCase$(tok)) <> "id" Then
                    cods.Add tok
                End If
            End If
        Next
    Next

    m = cods.Count
    If m = 0 Then
        ProcesarCertificacionTexto = "Pegue al menos un código de proyecto o ID SIP+ antes de procesar."
        Exit Function
    End If

    ' Índice de la base: proyecto y/o ID SIP+ -> filas
    datos = LeerBD(n)
    Set dProy = NuevoDic()
    For i = 1 To n
        cod = UCase$(Trim$(Txt(datos(i, C_PROYECTO))))
        codId = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
        If Len(codId) = 0 And Len(cod) > 0 Then codId = ExtraerIdSip(cod)
        If Len(cod) > 0 Then
            If Not dProy.Exists(cod) Then dProy.Add cod, New Collection
            dProy(cod).Add i
        End If
        If Len(codId) > 0 And codId <> cod Then
            If Not dProy.Exists(codId) Then dProy.Add codId, New Collection
            dProy(codId).Add i
        End If
    Next

    ReDim arrRes(0 To m - 1, 0 To 1)
    ev = EventosOff()
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Set wsBD = HojaBD
    Set dLista = NuevoDic()

    For i = 1 To m
        cod = CStr(cods(i))
        If dLista.Exists(cod) Then
            resultado = "Repetido en la lista"
            cRep = cRep + 1
        ElseIf Not dProy.Exists(cod) Then
            dLista.Add cod, True
            resultado = "No está en la base"
            cNo = cNo + 1
        Else
            dLista.Add cod, True
            enEspera = 0
            enOtra = ""
            For Each it In dProy(cod)
                b = Txt(datos(it, C_BANDEJA))
                If b = B_ESPERA_CPE Then
                    wsBD.Cells(it + 1, C_CERT).Value = Date
                    wsBD.Cells(it + 1, C_CERT_OK).ClearContents
                    wsBD.Cells(it + 1, C_ACTUALIZ).Value = Now
                    RegistrarHistorial EtiquetaProyecto(datos(it, C_ID_SIP), datos(it, C_PROYECTO)), datos(it, C_TAREA), _
                                       "Planificada certificación", b, b, datos(it, C_ENCARGADO), ""
                    enEspera = enEspera + 1
                ElseIf EsPendiente(b) Then
                    If SinAcentos(LCase$(Trim$(Txt(datos(it, C_CERT_OK))))) <> "si" Then
                        wsBD.Cells(it + 1, C_CERT).Value = Date
                        wsBD.Cells(it + 1, C_CERT_OK).ClearContents
                        wsBD.Cells(it + 1, C_ACTUALIZ).Value = Now
                    End If
                    enOtra = b
                End If
            Next
            If enEspera > 0 Then
                resultado = "[OK] Marcado en Requiere seg. CPE?"
                cMarc = cMarc + 1
            ElseIf Len(enOtra) > 0 Then
                resultado = "[!] Marcado, pero está en: " & enOtra
                cOtra = cOtra + 1
            Else
                resultado = "Sin fases pendientes"
                cNo = cNo + 1
            End If
        End If
        arrRes(i - 1, 0) = cod
        arrRes(i - 1, 1) = resultado
    Next

    ' Opcional: quitar la marca lavanda a los que ya no vienen en la lista
    If quitarNoListados Then
        For i = 1 To n
            cod = UCase$(Trim$(Txt(datos(i, C_PROYECTO))))
            codId = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(codId) = 0 And Len(cod) > 0 Then codId = ExtraerIdSip(cod)
            If Len(Txt(datos(i, C_CERT))) > 0 And Not dLista.Exists(cod) And (Len(codId) = 0 Or Not dLista.Exists(codId)) Then
                If SinAcentos(LCase$(Trim$(Txt(datos(i, C_CERT_OK))))) <> "si" Then
                    wsBD.Cells(i + 1, C_CERT).ClearContents
                    wsBD.Cells(i + 1, C_ACTUALIZ).Value = Now
                    cQuit = cQuit + 1
                End If
            End If
        Next
    End If

    Application.ScreenUpdating = su
    Application.EnableEvents = ev

    resultados = arrRes
    RefrescarTodo
    ProcesarCertificacionTexto = "Certificación cargada:" & vbCrLf & vbCrLf & _
           "• Marcados en Requiere seg. CPE? (lavanda, en '" & HOJA_ABIERTOS & "'): " & cMarc & vbCrLf & _
           "• Marcados, pero en otra bandeja: " & cOtra & vbCrLf & _
           "• No encontrados o sin fases pendientes: " & cNo & vbCrLf & _
           "• Repetidos en la lista: " & cRep & _
           IIf(cQuit > 0, vbCrLf & "• Marcas quitadas: " & cQuit, "")
End Function

Public Sub ProcesarCertificacion()
    AbrirCargaCertificacion
End Sub

Public Sub LimpiarCertificacion()
    AbrirCargaCertificacion
End Sub

' Deja constancia en la Bitácora de una observación o comentario escrito a mano.
Private Sub RegistrarTexto(ByVal fila As Long, ByVal colBD As Long, ByVal texto As String)
    Dim ws As Worksheet, b As String, que As String
    Set ws = HojaBD
    b = Txt(ws.Cells(fila, C_BANDEJA).Value)
    If colBD = C_OBS Then
        que = "Observación editada"
    Else
        que = "Comentario"
    End If
    RegistrarHistorial EtiquetaProyecto(ws.Cells(fila, C_ID_SIP).Value, ws.Cells(fila, C_PROYECTO).Value), _
                       ws.Cells(fila, C_TAREA).Value, que, b, b, ws.Cells(fila, C_ENCARGADO).Value, texto
End Sub


'==============================================================================
'  BANDEJAS (vistas generadas desde BD_Proyectos)
'==============================================================================

' Cada bandeja: (0) hoja, (1) bandeja(s) separadas por |, (2) filtro:
'   0 = todos, 1 = aprovisionados hoy, 2 = histórico (lo que no está en las hojas del día),
'   3 = aprovisionados en el mes en curso, 4 = con seguridad CPE configurada, 5 = revisados hoy,
' (3) título ({MES} = mes en curso), (4) opciones.
' Opciones: ASIG, PROV, RESOL, AUD, SEG = botones ; SEG, RES, CPE = columnas visibles ;
Private Function DefBandejas() As Variant
    DefBandejas = Array( _
        Array(HOJA_ABIERTOS, B_POR_ASIGNAR & "|" & B_EN_PROCESO & "|" & B_ESPERA_CPE & "|" & B_ESPERA, _
              8, "Casos Abiertos", "ABIERTOS,PROV,SEG,CPE,CERT,TTM"), _
        Array(HOJA_APROV, B_RESUELTOS & "|" & B_REVISADOS, 6, "Aprovisionamientos realizados", "APROV,REV,CPE,TTM"), _
        Array(HOJA_AVANZAR, B_AVANZAR, 9, "Avanzar fase", "AVZ"))
End Function

Private Function IndiceVista(ByVal nombre As String) As Long
    Dim defs As Variant, i As Long
    IndiceVista = -1
    defs = DefBandejas()
    For i = 0 To UBound(defs)
        If StrComp(CStr(defs(i)(0)), nombre, vbTextCompare) = 0 Then
            IndiceVista = i
            Exit Function
        End If
    Next
End Function

' Orden exacto de columnas por hoja (V52 · sin Hora inicio / Hora fin · Target Fase + TTM 15d):
'   - Casos Abiertos (A..T): Clave | ID | Proyecto | Tarea | Estatus_Tarea | Servicio | Cliente | Tipo | Región |
'     Encargado | Inicio fase | Fin fase | Bandeja | Motivo espera | Target | TTM 15d | dias_en_espera |
'     Comentarios | CPE cotizado | Certificado
'   - Aprovisionamientos realizados (A..T): Clave | ID | Proyecto | Tarea | Estatus_Tarea | Servicio | Cliente |
'     Tipo | Región | Encargado | Inicio proyecto | Fin proyecto | Inicio fase | Fin fase |
'     Target | TTM 15d | Comentarios | CPE cotizado | Revisado | ATP
'   - Avanzar fase (A..M): Clave | ID | Proyecto | Tarea | Estatus_Tarea | Servicio | Cliente | Tipo |
'     Región | Bandeja | FECHA_INICIO | FECHA_FIN | Comentarios
Private Function ColumnasVista(Optional ByVal flags As String = "") As Variant
    If Tiene(flags, "ABIERTOS") Then
        ColumnasVista = Array(C_CLAVE, C_ID_SIP, C_PROYECTO, C_TAREA, C_ESTATUS_TAREA, C_SERVICIO, C_CLIENTE, _
                              C_TIPO, C_REGION, C_ENCARGADO, C_INICIO, C_RESOLUCION, _
                              C_BANDEJA, C_MOTIVO_ESPERA, C_TARGET, C_TTM15, C_DIAS_ESPERA, C_COMENT, C_CPE, C_CERT_OK)
    ElseIf Tiene(flags, "APROV") Then
        ColumnasVista = Array(C_CLAVE, C_ID_SIP, C_PROYECTO, C_TAREA, C_ESTATUS_TAREA, C_SERVICIO, C_CLIENTE, _
                              C_TIPO, C_REGION, C_ENCARGADO, C_INI_PROY, C_FIN_PROY, C_INICIO, C_RESOLUCION, _
                              C_TARGET, C_TTM15, C_COMENT, C_CPE, C_REVISADO_SN, C_ATP)
    Else
        ColumnasVista = Array(C_CLAVE, C_ID_SIP, C_PROYECTO, C_TAREA, C_ESTATUS_TAREA, C_SERVICIO, C_CLIENTE, _
                              C_TIPO, C_REGION, C_BANDEJA, C_INI_PROY, C_FIN_PROY, C_COMENT)
    End If
End Function

' Orden en "Requiere seg. CPE": 0 = certificación exitosa (rojo), 1 = planificada (amarillo),
' 2 = sin novedad, 3 = certificación no exitosa (al final).
Private Function GrupoCert(ByVal certOk As Variant, ByVal certPlan As Variant) As Long
    Select Case SinAcentos(LCase$(Trim$(Txt(certOk))))
        Case "si": GrupoCert = 0
        Case "no": GrupoCert = 3
        Case Else
            If Len(Txt(certPlan)) > 0 Then GrupoCert = 1 Else GrupoCert = 2
    End Select
End Function

' Ancho de cada columna en las bandejas, según la columna de BD_Proyectos.
Private Function AnchoVista(ByVal colBD As Long) As Double
    Select Case colBD
        Case C_CLAVE: AnchoVista = 4
        Case C_ID_SIP: AnchoVista = 11
        Case C_ESTATUS_TAREA: AnchoVista = 13
        Case C_PROYECTO, C_SERVICIO, C_TIPO, C_ENCARGADO: AnchoVista = 18
        Case C_TAREA, C_CLIENTE: AnchoVista = 28
        Case C_REGION: AnchoVista = 13
        Case C_INICIO, C_CPE, C_INGRESO: AnchoVista = 12
        Case C_OBS: AnchoVista = 60
        Case C_COMENT: AnchoVista = 40
        Case C_ULT_SEG, C_PROX_SEG: AnchoVista = 12
        Case C_CERT_OK, C_REVISADO_SN, C_ATP: AnchoVista = 12
        Case C_MOTIVO_ESPERA: AnchoVista = 14
        Case C_RESOLUCION, C_REVISION, C_SEGCPE: AnchoVista = 14
        Case C_CERT, C_INI_PROY, C_FIN_PROY: AnchoVista = 14
        Case C_DIAS_ESPERA: AnchoVista = 14
        Case C_BANDEJA: AnchoVista = 23
        Case C_TTM15, C_TARGET: AnchoVista = 23
        Case Else: AnchoVista = 16
    End Select
End Function

Private Function PosVista(ByVal colBD As Long, Optional ByVal flags As String = "") As Long
    Dim cols As Variant, j As Long
    cols = ColumnasVista(flags)
    For j = 0 To UBound(cols)
        If cols(j) = colBD Then
            PosVista = j + 1
            Exit Function
        End If
    Next
End Function

' Indica si la fila i de la base se muestra en una hoja, según sus bandejas y su filtro.
Private Function ModoPeriodoHoja(ByVal nombreHoja As String) As String
    Dim m As String
    If ExisteHoja(nombreHoja) Then m = UCase$(Trim$(Txt(Hoja(nombreHoja).Cells(1, COL_ESTADO_2).Value)))
    If m <> "DIA" And m <> "MES" And m <> "ANIO" And m <> "TODO" Then m = "TODO"
    ModoPeriodoHoja = m
End Function

Private Function EtiquetaPeriodo(ByVal modo As String) As String
    Select Case modo
        Case "DIA": EtiquetaPeriodo = Format$(Date, "dd/mm/yyyy")
        Case "MES": EtiquetaPeriodo = Application.WorksheetFunction.Proper(NombreMes(Date))
        Case "ANIO": EtiquetaPeriodo = "Año " & Year(Date)
        Case Else: EtiquetaPeriodo = "Todos"
    End Select
End Function

Private Function CumplePeriodoFecha(ByVal vFecha As Variant, ByVal modo As String) As Boolean
    If modo = "TODO" Then
        CumplePeriodoFecha = True
        Exit Function
    End If
    If VarType(vFecha) <> vbDate Then Exit Function
    Select Case modo
        Case "DIA": CumplePeriodoFecha = EsHoy(vFecha)
        Case "MES": CumplePeriodoFecha = EsDelMes(vFecha, Date)
        Case "ANIO": CumplePeriodoFecha = EsDelAnio(vFecha, Date)
        Case Else: CumplePeriodoFecha = True
    End Select
End Function

Private Function SubVistaAbiertos() As String
    Dim m As String
    If ExisteHoja(HOJA_ABIERTOS) Then m = UCase$(Trim$(Txt(Hoja(HOJA_ABIERTOS).Cells(1, COL_ESTADO_1).Value)))
    Select Case m
        Case "PROC", "MON", "CPE", "CLI": SubVistaAbiertos = m
        Case Else: SubVistaAbiertos = "TODOS"
    End Select
End Function

Private Function SubVistaAvanzar() As String
    Dim m As String
    If ExisteHoja(HOJA_AVANZAR) Then m = UCase$(Trim$(Txt(Hoja(HOJA_AVANZAR).Cells(1, COL_ESTADO_1).Value)))
    Select Case m
        Case "A", "C": SubVistaAvanzar = m
        Case Else: SubVistaAvanzar = "TODOS"
    End Select
End Function

' Prioridad de ordenamiento inteligente en "Casos Abiertos" (V47):
'   1) Core 4 / Requiere Provision? en proceso + Pregunta CPE/Router CP con CPE cotizado = Sí (arriba junto al resto de abiertos)
'   2) En espera por Cliente (seguimientos vencidos primero)
'   3) Requiere seg. CPE? sin CPE cotizado = Sí al final (abiertas/certificación por prioridad)
Private Function PrioridadAbiertos(ByRef datos As Variant, ByVal i As Long, Optional ByVal fases As Variant) As Double
    Dim b As String, g As Long, vProx As Variant, pCrit As Double, urgSeg As Double
    Dim tNom As String, cpeSi As Boolean, estU As String
    b = Txt(datos(i, C_BANDEJA))
    tNom = Txt(datos(i, C_TAREA))
    cpeSi = EsCpeCotizadoSi(datos(i, C_CPE))
    estU = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
    pCrit = PrioridadCritica(datos, i)

    ' Caso particular: CPE / Router CP con CPE cotizado = Sí -> arriba junto a casos abiertos
    If (b = B_ESPERA_CPE Or EsFaseCPE(tNom)) And cpeSi Then
        If b <> B_ESPERA And b <> B_AVANZAR Then
            PrioridadAbiertos = 5000000# + pCrit
            Exit Function
        End If
    End If

    Select Case b
        Case B_POR_ASIGNAR, B_EN_PROCESO
            If EsSoloRevisarYAvanzar(tNom, Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fases) Then
                PrioridadAbiertos = 4500000# + pCrit
            Else
                PrioridadAbiertos = 5000000# + pCrit
            End If
        Case B_ESPERA_CPE
            If estU = "C" Then
                PrioridadAbiertos = 200000# + pCrit
            Else
                g = GrupoCert(datos(i, C_CERT_OK), datos(i, C_CERT))
                Select Case g
                    Case 0: PrioridadAbiertos = 700000# + pCrit
                    Case 1: PrioridadAbiertos = 600000# + pCrit
                    Case 2: PrioridadAbiertos = 500000# + pCrit
                    Case Else: PrioridadAbiertos = 400000# + pCrit
                End Select
            End If
        Case B_ESPERA
            vProx = datos(i, C_PROX_SEG)
            If VarType(vProx) = vbDate Then
                If Int(vProx) < Date Then
                    urgSeg = 50000# + (Date - Int(vProx))
                ElseIf Int(vProx) = Date Then
                    urgSeg = 25000#
                End If
            End If
            PrioridadAbiertos = 2000000# + urgSeg + pCrit / 100#
        Case Else
            PrioridadAbiertos = pCrit
    End Select
End Function

Private Function EsDelAnio(ByVal v As Variant, ByVal referencia As Date) As Boolean
    If VarType(v) = vbDate Then EsDelAnio = (Year(v) = Year(referencia))
End Function

Private Function EsSegCPE(ByRef datos As Variant, ByVal i As Long) As Boolean
    EsSegCPE = (Len(Txt(datos(i, C_SEGCPE))) > 0) Or EsFaseCPE(Txt(datos(i, C_TAREA)))
End Function

' Prioridad de criticidad (mayor = más crítico): Target de fase (solo ejecución) y respaldo TTM 15d global (preguntas).
Private Function PrioridadCritica(ByRef datos As Variant, ByVal i As Long) As Double
    Dim vIniF As Variant, dNet As Long, pausa As Long, slaLim As Long, ratio As Double
    pausa = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausa < 0 Then pausa = 0
    slaLim = TargetDiasFase(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)))
    If slaLim > 0 Then
        vIniF = FechaInicioFaseTarget(datos, i)
        If VarType(vIniF) = vbDate Then
            dNet = DiasHabilesEntre(Int(vIniF), Date) - pausa: If dNet < 0 Then dNet = 0
            If dNet >= slaLim Then
                PrioridadCritica = 100000# + (dNet - slaLim + 1) * 100# + dNet
            Else
                ratio = dNet / slaLim
                PrioridadCritica = 50000# + ratio * 1000# + dNet
            End If
            Exit Function
        End If
    End If
    vIniF = datos(i, C_INI_PROY)
    If VarType(vIniF) = vbDate Then
        dNet = DiasHabilesEntre(Int(vIniF), Date) - pausa: If dNet < 0 Then dNet = 0
        If dNet >= TTM_DIAS_HABILES Then
            PrioridadCritica = 30000# + (dNet - TTM_DIAS_HABILES + 1) * 50# + dNet
        Else
            PrioridadCritica = 10000# + (dNet / TTM_DIAS_HABILES) * 500# + dNet
        End If
    Else
        PrioridadCritica = 0
    End If
End Function

' Evalúa los filtros rápidos de Encargado (F1) y Región (H1) de una hoja.
Private Function FilaEnVista(ByRef datos As Variant, ByVal i As Long, ByVal bandejas As String, _
                             ByVal filtro As Long, Optional ByVal nombreHoja As String = "") As Boolean
    Dim bandeja As String, fRef As Variant, m As String
    bandeja = Txt(datos(i, C_BANDEJA))
    If Len(bandeja) = 0 Then Exit Function
    If InStr(1, "|" & bandejas & "|", "|" & bandeja & "|", vbBinaryCompare) = 0 Then Exit Function
    m = ModoPeriodoHoja(nombreHoja)
    Select Case filtro
        Case 6
            ' Aprovisionamientos realizados: filtra la tabla por Fin fase / Fin proyecto (o Revisión)
            fRef = FechaCierreEfectiva(datos, i)
            FilaEnVista = CumplePeriodoFecha(fRef, m)
        Case 8
            ' Casos Abiertos: alterna entre Todos / En proceso / Monitoreo / Req. seg. CPE? / En espera Cliente + período
            Select Case SubVistaAbiertos()
                Case "PROC"
                    If (bandeja <> B_EN_PROCESO And bandeja <> B_POR_ASIGNAR) Or _
                       EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO))) Then Exit Function
                Case "MON"
                    If Not ((bandeja = B_EN_PROCESO Or bandeja = B_POR_ASIGNAR) And _
                            EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)))) Then Exit Function
                Case "CPE": If bandeja <> B_ESPERA_CPE Then Exit Function
                Case "CLI": If bandeja <> B_ESPERA Then Exit Function
            End Select
            If m = "TODO" Then
                FilaEnVista = True
            Else
                FilaEnVista = CumplePeriodoFecha(datos(i, C_INI_PROY), m) Or _
                              CumplePeriodoFecha(datos(i, C_INICIO), m) Or _
                              CumplePeriodoFecha(datos(i, C_CARGA), m) Or _
                              CumplePeriodoFecha(datos(i, C_INGRESO), m)
            End If
        Case 9
            ' Avanzar fase: alterna entre Pendientes (A), Cerradas (C) y Ver todo + período
            Dim estAvz As String
            estAvz = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
            Select Case SubVistaAvanzar()
                Case "A": If estAvz = "C" Then Exit Function
                Case "C": If estAvz <> "C" Then Exit Function
            End Select
            If m = "TODO" Then
                FilaEnVista = True
            Else
                FilaEnVista = CumplePeriodoFecha(datos(i, C_INI_PROY), m) Or _
                              CumplePeriodoFecha(datos(i, C_FIN_PROY), m) Or _
                              CumplePeriodoFecha(datos(i, C_CARGA), m) Or _
                              CumplePeriodoFecha(datos(i, C_INGRESO), m)
            End If
        Case Else
            ' No requiere provisión u otras vistas: considera FECHA_INICIO, FECHA_FIN, Carga o Ingreso
            If m = "TODO" Then
                FilaEnVista = True
            Else
                FilaEnVista = CumplePeriodoFecha(datos(i, C_INI_PROY), m) Or _
                              CumplePeriodoFecha(datos(i, C_FIN_PROY), m) Or _
                              CumplePeriodoFecha(datos(i, C_CARGA), m) Or _
                              CumplePeriodoFecha(datos(i, C_INGRESO), m)
            End If
    End Select
End Function

' Aprovisionado hoy (en su hoja del día) o revisado hoy.
Private Function EnHojaDelDia(ByRef datos As Variant, ByVal i As Long) As Boolean
    Select Case Txt(datos(i, C_BANDEJA))
        Case B_RESUELTOS: EnHojaDelDia = EsHoy(FechaCierreEfectiva(datos, i))
        Case B_REVISADOS: EnHojaDelDia = EsHoy(FechaRevision(datos, i))
    End Select
End Function

' Fecha de cierre efectiva: prioriza Fin fase (C_RESOLUCION) y cae a Fin proyecto (C_FIN_PROY) o Fecha revisión (C_REVISION).
Private Function FechaCierreEfectiva(ByRef datos As Variant, ByVal i As Long) As Variant
    If VarType(datos(i, C_RESOLUCION)) = vbDate Then
        FechaCierreEfectiva = datos(i, C_RESOLUCION)
    ElseIf VarType(datos(i, C_FIN_PROY)) = vbDate Then
        FechaCierreEfectiva = datos(i, C_FIN_PROY)
    ElseIf VarType(datos(i, C_REVISION)) = vbDate Then
        FechaCierreEfectiva = datos(i, C_REVISION)
    End If
End Function

' Fecha de revisión (si no tiene fecha de revisión, usa la de cierre efectiva).
Private Function FechaRevision(ByRef datos As Variant, ByVal i As Long) As Variant
    If VarType(datos(i, C_REVISION)) = vbDate Then
        FechaRevision = datos(i, C_REVISION)
    ElseIf VarType(datos(i, C_RESOLUCION)) = vbDate Then
        FechaRevision = datos(i, C_RESOLUCION)
    Else
        FechaRevision = datos(i, C_FIN_PROY)
    End If
End Function

Private Function EsDelMes(ByVal v As Variant, ByVal referencia As Date) As Boolean
    If VarType(v) = vbDate Then EsDelMes = (Year(v) = Year(referencia) And Month(v) = Month(referencia))
End Function

' "noviembre 2026" (siempre en español, sin depender de la configuración de Windows).
Public Function NombreMes(ByVal d As Date) As String
    NombreMes = Array("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", _
                      "septiembre", "octubre", "noviembre", "diciembre")(Month(d) - 1) & " " & Year(d)
End Function

' Una actividad provisionada = un registro en Aprovisionados o Revisados con Fin fase o Fin proyecto.
Private Function EsProvisionada(ByRef datos As Variant, ByVal i As Long) As Boolean
    Dim b As String
    b = Txt(datos(i, C_BANDEJA))
    If b = B_RESUELTOS Or b = B_REVISADOS Then
        EsProvisionada = (VarType(datos(i, C_RESOLUCION)) = vbDate Or VarType(datos(i, C_FIN_PROY)) = vbDate)
    End If
End Function

' Migración segura por encabezado de BD_Proyectos al esquema oficial V46 (conservando todos los datos).
Private Sub VerificarEstructuraBD()
    Dim ws As Worksheet, ev As Boolean, ultCol As Long, ultFila As Long, c As Long, r As Long
    Dim mapCol() As Long, hdr As String, viejo As Variant, nuevo() As Variant, destCol As Long, nFilas As Long
    If Not ExisteHoja(HOJA_BD) Then Exit Sub
    Set ws = HojaBD

    If Txt(ws.Cells(1, C_ID_SIP).Value) = "ID" And _
       Txt(ws.Cells(1, C_ESTATUS_TAREA).Value) = "Estatus_Tarea" And _
       Txt(ws.Cells(1, C_FIN_PROY).Value) = "Fin proyecto" And _
       Txt(ws.Cells(1, C_RESOLUCION).Value) = "Fin fase" And _
       Txt(ws.Cells(1, C_TTM15).Value) = "TTM 15d" And _
       Txt(ws.Cells(1, C_TARGET).Value) = "Target" And _
       Txt(ws.Cells(1, C_DIAS_ESPERA).Value) = "dias_en_espera" And _
       Txt(ws.Cells(1, C_ATP).Value) = "ATP" And _
       Txt(ws.Cells(1, C_MOTIVO_ESPERA).Value) = "Motivo espera" And _
       Txt(ws.Cells(1, C_FECHA_ESPERA_ACT).Value) = "Fecha act. espera" And _
       Txt(ws.Cells(1, C_STATUS_PROY).Value) = "Status proyecto" And _
       Txt(ws.Cells(1, C_FECHA_CIERRE_ING).Value) = "Fecha cierre ing" And _
       Txt(ws.Cells(1, C_MES_CIERRE_ING).Value) = "Mes cierre ing" And _
       Len(Trim$(Txt(ws.Cells(1, N_COLS_BD + 1).Value))) = 0 Then
        Exit Sub
    End If

    ' Hoja completamente vacía (instalación nueva)
    If Len(Trim$(Txt(ws.Cells(1, 1).Value))) = 0 Then Exit Sub

    ev = EventosOff()
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Columns.Hidden = False

    ultCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If ultCol < 1 Then ultCol = 1
    ReDim mapCol(1 To ultCol)
    For c = 1 To ultCol
        hdr = SinAcentos(LCase$(Trim$(Txt(ws.Cells(1, c).Value))))
        Select Case hdr
            Case "clave": mapCol(c) = C_CLAVE
            Case "id", "id sip+", "proyecto_id": mapCol(c) = C_ID_SIP
            Case "proyecto": mapCol(c) = C_PROYECTO
            Case "tarea": mapCol(c) = C_TAREA
            Case "estatus_tarea", "estatus tarea": mapCol(c) = C_ESTATUS_TAREA
            Case "servicio": mapCol(c) = C_SERVICIO
            Case "cliente": mapCol(c) = C_CLIENTE
            Case "tipo": mapCol(c) = C_TIPO
            Case "region": mapCol(c) = C_REGION
            Case "encargado": mapCol(c) = C_ENCARGADO
            Case "inicio proyecto", "fecha_inicio": mapCol(c) = C_INI_PROY
            Case "fin proyecto", "fecha_fin": mapCol(c) = C_FIN_PROY
            Case "inicio", "inicio fase": mapCol(c) = C_INICIO
            Case "fin fase", "fecha resolucion", "fecha cierre": mapCol(c) = C_RESOLUCION
            Case "bandeja": mapCol(c) = C_BANDEJA
            Case "tipo cierre": mapCol(c) = C_TIPO_CIERRE
            Case "ttm 15d", "sla 15d": mapCol(c) = C_TTM15
            Case "target", "target fase": mapCol(c) = C_TARGET
            Case "dias_en_espera", "dias en espera": mapCol(c) = C_DIAS_ESPERA
            Case "dias atencion": mapCol(c) = C_DIAS_ATENC
            Case "dias pausados cliente", "dias pausados": mapCol(c) = C_DIAS_PAUSA
            Case "proximo seguimiento": mapCol(c) = C_PROX_SEG
            Case "comentarios": mapCol(c) = C_COMENT
            Case "cpe cotizado": mapCol(c) = C_CPE
            Case "certificado": mapCol(c) = C_CERT_OK
            Case "revisado", "auditados": mapCol(c) = C_REVISADO_SN
            Case "atp": mapCol(c) = C_ATP
            Case "motivo espera", "motivo_espera": mapCol(c) = C_MOTIVO_ESPERA
            Case "observaciones": mapCol(c) = C_OBS
            Case "control bandeja": mapCol(c) = C_BANDEJA_PREV
            Case "ingreso a bandeja": mapCol(c) = C_INGRESO
            Case "ultimo seguimiento": mapCol(c) = C_ULT_SEG
            Case "fecha de carga": mapCol(c) = C_CARGA
            Case "ultima actualizacion": mapCol(c) = C_ACTUALIZ
            Case "planificada certificacion": mapCol(c) = C_CERT
            Case "seg. cpe configurada": mapCol(c) = C_SEGCPE
            Case "fecha revision", "fecha auditoria": mapCol(c) = C_REVISION
            Case "fecha act. espera", "fecha_espera_act": mapCol(c) = C_FECHA_ESPERA_ACT
            Case "status proyecto", "status_proyecto", "status": mapCol(c) = C_STATUS_PROY
            Case "fecha cierre ing", "fecha_cierre_ing": mapCol(c) = C_FECHA_CIERRE_ING
            Case "mes cierre ing", "mes_cierre_ing": mapCol(c) = C_MES_CIERRE_ING
            Case Else: mapCol(c) = 0   ' Progreso, Acción, Estado, Días y legados se descartan limpiamente
        End Select
    Next

    ultFila = UltimaFila(ws, 1)
    nFilas = ultFila - 1
    If nFilas >= 1 Then
        viejo = ws.Range(ws.Cells(2, 1), ws.Cells(ultFila, ultCol)).Value
        ReDim nuevo(1 To nFilas, 1 To N_COLS_BD)
        If IsArray(viejo) Then
            For c = 1 To ultCol
                destCol = mapCol(c)
                If destCol > 0 Then
                    For r = 1 To nFilas
                        nuevo(r, destCol) = viejo(r, c)
                    Next
                End If
            Next
        ElseIf mapCol(1) > 0 Then
            nuevo(1, mapCol(1)) = viejo
        End If
    End If

    ws.Cells.Clear
    On Error Resume Next
    ws.Cells.Validation.Delete
    On Error GoTo 0
    ' Primero aplica formatos de texto/fecha y encabezados V46, luego vuelca los datos para evitar auto-conversiones
    PrepararBD ws
    If nFilas >= 1 Then
        For r = 1 To nFilas
            If Len(Trim$(Txt(nuevo(r, C_ID_SIP)))) = 0 Then
                nuevo(r, C_ID_SIP) = ExtraerIdSip(Txt(nuevo(r, C_PROYECTO)))
                If Len(Trim$(Txt(nuevo(r, C_ID_SIP)))) = 0 Then
                    nuevo(r, C_ID_SIP) = ExtraerIdSip(Split(Txt(nuevo(r, C_CLAVE)) & "|", "|")(0))
                End If
            End If
            If Len(Trim$(Txt(nuevo(r, C_ESTATUS_TAREA)))) = 0 Then
                If Txt(nuevo(r, C_BANDEJA)) = B_RESUELTOS Or Txt(nuevo(r, C_BANDEJA)) = B_REVISADOS Or Txt(nuevo(r, C_BANDEJA)) = B_CERRADO_SIP Then
                    nuevo(r, C_ESTATUS_TAREA) = "C"
                ElseIf Txt(nuevo(r, C_BANDEJA)) <> B_AVANZAR Then
                    nuevo(r, C_ESTATUS_TAREA) = "A"
                End If
            End If
            If Txt(nuevo(r, C_BANDEJA)) = B_ESPERA And VarType(nuevo(r, C_FECHA_ESPERA_ACT)) <> vbDate Then
                If VarType(nuevo(r, C_INGRESO)) = vbDate Then
                    nuevo(r, C_FECHA_ESPERA_ACT) = Int(nuevo(r, C_INGRESO))
                Else
                    nuevo(r, C_FECHA_ESPERA_ACT) = Date
                End If
            End If
            Dim vDtMigAtp As Variant, bMigAtp As String, estMigAtp As String
            bMigAtp = Txt(nuevo(r, C_BANDEJA))
            estMigAtp = UCase$(Trim$(Txt(nuevo(r, C_ESTATUS_TAREA))))
            vDtMigAtp = Empty
            If (estMigAtp = "C" Or bMigAtp = B_CERRADO_SIP) And VarType(nuevo(r, C_FIN_PROY)) = vbDate Then
                vDtMigAtp = nuevo(r, C_FIN_PROY)
            ElseIf VarType(nuevo(r, C_RESOLUCION)) = vbDate Then
                vDtMigAtp = nuevo(r, C_RESOLUCION)
            ElseIf VarType(nuevo(r, C_FIN_PROY)) = vbDate Then
                vDtMigAtp = nuevo(r, C_FIN_PROY)
            ElseIf VarType(nuevo(r, C_REVISION)) = vbDate Then
                vDtMigAtp = nuevo(r, C_REVISION)
            End If
            If Not FechaAplicaATP(vDtMigAtp) Then
                nuevo(r, C_ATP) = "No"
            ElseIf bMigAtp = B_REVISADOS Or _
               SinAcentos(LCase$(Trim$(Txt(nuevo(r, C_REVISADO_SN))))) = "si" Then
                nuevo(r, C_ATP) = "Sí"
            ElseIf EsATPSi(nuevo(r, C_ATP)) Then
                nuevo(r, C_ATP) = "Sí"
            Else
                nuevo(r, C_ATP) = "No"
            End If
            If Txt(nuevo(r, C_BANDEJA)) = B_ESPERA And Len(Trim$(Txt(nuevo(r, C_MOTIVO_ESPERA)))) = 0 Then
                nuevo(r, C_MOTIVO_ESPERA) = "Cliente"
            ElseIf Len(Trim$(Txt(nuevo(r, C_MOTIVO_ESPERA)))) > 0 Then
                nuevo(r, C_MOTIVO_ESPERA) = NormalizarMotivoEspera(nuevo(r, C_MOTIVO_ESPERA))
            End If
        Next
        ws.Range("A2").Resize(nFilas, N_COLS_BD).Value = nuevo
        AjustarFormatosBD ws
    End If
    Application.EnableEvents = ev
End Sub

' Prioridad de ordenamiento por estado en BD_Proyectos:
'   En proceso (+ Req. seg. CPE? con CPE cotizado=Sí) -> En espera Cliente -> Req. seg. CPE? ->
'   Provisionados -> Revisados -> Cerrado en SIP+ -> Avanzar fase
Private Function PrioridadOrdenBD(ByRef datos As Variant, ByVal i As Long) As Double
    Dim b As String, g As Long, tNom As String, cpeSi As Boolean, estU As String
    b = Txt(datos(i, C_BANDEJA))
    tNom = Txt(datos(i, C_TAREA))
    cpeSi = EsCpeCotizadoSi(datos(i, C_CPE))
    estU = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))

    If (b = B_ESPERA_CPE Or EsFaseCPE(tNom)) And cpeSi Then
        If b <> B_ESPERA And b <> B_AVANZAR And b <> B_RESUELTOS And b <> B_REVISADOS And b <> B_CERRADO_SIP Then
            PrioridadOrdenBD = 1000000# - PrioridadCritica(datos, i) / 1000#
            Exit Function
        End If
    End If

    Select Case b
        Case B_POR_ASIGNAR, B_EN_PROCESO
            PrioridadOrdenBD = 1000000# - PrioridadCritica(datos, i) / 1000#
        Case B_ESPERA: PrioridadOrdenBD = 2000000#
        Case B_ESPERA_CPE
            If estU = "C" Then
                PrioridadOrdenBD = 4600000# - PrioridadCritica(datos, i) / 1000#
            Else
                g = GrupoCert(datos(i, C_CERT_OK), datos(i, C_CERT))
                PrioridadOrdenBD = 4200000# + g * 1000# - PrioridadCritica(datos, i) / 1000#
            End If
        Case B_RESUELTOS: PrioridadOrdenBD = 5000000#
        Case B_REVISADOS: PrioridadOrdenBD = 6000000#
        Case B_CERRADO_SIP: PrioridadOrdenBD = 6500000#
        Case B_AVANZAR: PrioridadOrdenBD = 7000000#
        Case Else: PrioridadOrdenBD = 8000000#
    End Select
End Function

' Actualiza columnas derivadas (Tipo cierre y Días atención), ordena BD_Proyectos por estado
' (preservando filtros activos del usuario) y aplica formato visual limpio estilo Actividades.
Private Sub ActualizarYFormatearBD()
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, j As Long, ev As Boolean
    Dim b As String, tipoC As String, vIni As Variant, vFin As Variant, dAt As Variant, pausaAt As Long
    Dim filtros As Variant, ordIdx() As Long, ordPrio() As Double
    Dim ordenado() As Variant, cambioOrden As Boolean, r As Long, ttmTxt As String, vProx As Variant
    Dim fZebra() As Long, cZebra As Long
    Dim fEncAmb() As Long, cEncAmb As Long
    Dim fTcCpe() As Long, cTcCpe As Long, fTcApr() As Long, cTcApr As Long, fTcNa() As Long, cTcNa As Long
    Dim fRevSi() As Long, cRevSi As Long
    Dim fTtmQ() As Long, cTtmQ As Long, fTtmR() As Long, cTtmR As Long, fTtmP() As Long, cTtmP As Long, fTtmOk() As Long, cTtmOk As Long
    Dim fSegV() As Long, cSegV As Long, fSegH() As Long, cSegH As Long

    Set ws = HojaBD
    ev = EventosOff()
    filtros = GuardarYQuitarFiltros(ws)
    datos = LeerBD(n)
    If n = 0 Then
        RestaurarFiltros ws, ws.Range("A1").Resize(1, N_COLS_BD), filtros
        Application.EnableEvents = ev
        Exit Sub
    End If

    ' 1) Calcular Tipo cierre y Días atención en memoria
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        If EsCargaManual(Txt(datos(i, C_TIPO_CIERRE))) Then
            tipoC = "Carga manual"
        ElseIf EsProvisionada(datos, i) Then
            tipoC = IIf(EsSegCPE(datos, i), "Seguridad CPE", "Aprovisionamiento")
        ElseIf b = B_CERRADO_SIP Then
            tipoC = "Cerrado en SIP+"
        ElseIf b = B_AVANZAR Then
            If Txt(datos(i, C_TIPO_CIERRE)) = "Avanzada manualmente" Then
                tipoC = "Avanzada manualmente"
            Else
                tipoC = "Avanzar fase"
            End If
        Else
            tipoC = "Abierta"
        End If
        datos(i, C_TIPO_CIERRE) = tipoC

        dAt = Empty
        vIni = FechaInicioFaseTarget(datos, i)
        If VarType(vIni) = vbDate And b <> B_AVANZAR Then
            pausaAt = CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))): If pausaAt < 0 Then pausaAt = 0
            If b = B_RESUELTOS Or b = B_REVISADOS Or b = B_CERRADO_SIP Then
                vFin = FechaCierreUnificada(datos, i)
                If VarType(vFin) = vbDate Then
                    dAt = DiasHabilesEntre(Int(vIni), Int(vFin)) - pausaAt
                    If dAt < 0 Then dAt = 0
                End If
            ElseIf b = B_ESPERA Then
                If VarType(datos(i, C_INGRESO)) = vbDate Then vFin = Int(datos(i, C_INGRESO)) Else vFin = Date
                dAt = DiasHabilesEntre(Int(vIni), Int(vFin)) - pausaAt
                If dAt < 0 Then dAt = 0
            Else
                dAt = DiasHabilesEntre(Int(vIni), Date) - pausaAt
                If dAt < 0 Then dAt = 0
            End If
        End If
        datos(i, C_DIAS_ATENC) = dAt
    Next

    ' 2) Ordenamiento estable QuickSort O(n log n) por estado (En proceso -> En espera -> Provisionados -> NRP)
    ReDim ordIdx(1 To n): ReDim ordPrio(1 To n)
    For i = 1 To n
        ordIdx(i) = i
        ordPrio(i) = PrioridadOrdenBD(datos, i)
    Next
    OrdenarIndicesRapido ordIdx, ordPrio, n, False
    For i = 1 To n
        If ordIdx(i) <> i Then
            cambioOrden = True
            Exit For
        End If
    Next

    If cambioOrden Then
        ReDim ordenado(1 To n, 1 To N_COLS_BD)
        For i = 1 To n
            For j = 1 To N_COLS_BD
                ordenado(i, j) = datos(ordIdx(i), j)
            Next
        Next
        ws.Range("A2").Resize(n, N_COLS_BD).Value = ordenado
        datos = ordenado
    Else
        ReDim ordenado(1 To n, 1 To 1)
        For i = 1 To n
            ordenado(i, 1) = datos(i, C_TIPO_CIERRE)
        Next
        ws.Cells(2, C_TIPO_CIERRE).Resize(n, 1).Value = ordenado
        For i = 1 To n
            ordenado(i, 1) = datos(i, C_DIAS_ATENC)
        Next
        ws.Cells(2, C_DIAS_ATENC).Resize(n, 1).Value = ordenado
    End If

    ' 3) Estética limpia estilo Actividades por bloques (optimizado para miles de filas)
    With ws.Range(ws.Cells(2, 2), ws.Cells(n + 1, FIRST_HIDDEN_BD - 1))
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = False
        .Font.Italic = False
        .Font.Color = RGB(30, 41, 59)
        .Interior.Pattern = xlNone
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlNone
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlHairline
        .Borders(xlEdgeBottom).Color = RGB(216, 224, 234)
    End With
    With ws.Range(ws.Cells(2, C_ID_SIP), ws.Cells(n + 1, C_ID_SIP))
        .HorizontalAlignment = xlCenter
        .Font.Color = RGB(5, 99, 193)
        .Font.Underline = xlUnderlineStyleSingle
        .Font.Bold = True
    End With
    With ws.Range(ws.Cells(2, C_PROYECTO), ws.Cells(n + 1, C_PROYECTO)).Font
        .Color = RGB(5, 99, 193)
        .Underline = xlUnderlineStyleSingle
        .Bold = True
    End With
    ws.Range(ws.Cells(2, C_ESTATUS_TAREA), ws.Cells(n + 1, C_ESTATUS_TAREA)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(2, C_INI_PROY), ws.Cells(n + 1, C_PROX_SEG)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(2, C_CPE), ws.Cells(n + 1, C_MOTIVO_ESPERA)).HorizontalAlignment = xlCenter

    ReDim fZebra(1 To n): ReDim fEncAmb(1 To n)
    ReDim fTcCpe(1 To n): ReDim fTcApr(1 To n): ReDim fTcNa(1 To n)
    Dim fTcMan() As Long, cTcMan As Long
    ReDim fTcMan(1 To n)
    ReDim fRevSi(1 To n)
    Dim fAtpSi() As Long, cAtpSi As Long
    ReDim fAtpSi(1 To n)
    ReDim fTtmQ(1 To n): ReDim fTtmR(1 To n): ReDim fTtmP(1 To n): ReDim fTtmOk(1 To n)
    Dim fTgtQ() As Long, cTgtQ As Long, fTgtR() As Long, cTgtR As Long, fTgtP() As Long, cTgtP As Long, fTgtOk() As Long, cTgtOk As Long
    Dim tgtTxt As String
    ReDim fTgtQ(1 To n): ReDim fTgtR(1 To n): ReDim fTgtP(1 To n): ReDim fTgtOk(1 To n)
    ReDim fSegV(1 To n): ReDim fSegH(1 To n)

    For i = 1 To n
        r = i + 1
        If r Mod 2 = 0 Then cZebra = cZebra + 1: fZebra(cZebra) = r
        b = Txt(datos(i, C_BANDEJA))
        If (b = B_EN_PROCESO Or b = B_POR_ASIGNAR) And Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0 Then
            cEncAmb = cEncAmb + 1: fEncAmb(cEncAmb) = r
        End If
        Select Case Txt(datos(i, C_TIPO_CIERRE))
            Case "Seguridad CPE": cTcCpe = cTcCpe + 1: fTcCpe(cTcCpe) = r
            Case "Aprovisionamiento": cTcApr = cTcApr + 1: fTcApr(cTcApr) = r
            Case "Carga manual": cTcMan = cTcMan + 1: fTcMan(cTcMan) = r
            Case "No aplica": cTcNa = cTcNa + 1: fTcNa(cTcNa) = r
        End Select
        If Txt(datos(i, C_REVISADO_SN)) = "Sí" Then cRevSi = cRevSi + 1: fRevSi(cRevSi) = r
        If EsATPSi(datos(i, C_ATP)) Then cAtpSi = cAtpSi + 1: fAtpSi(cAtpSi) = r
        ttmTxt = Txt(datos(i, C_TTM15))
        If Left$(ttmTxt, 15) = "Fuera de tiempo" Then
            cTtmQ = cTtmQ + 1: fTtmQ(cTtmQ) = r
        ElseIf Left$(ttmTxt, 9) = "En espera" Or ttmTxt = "Pausado (Cliente)" Then
            cTtmP = cTtmP + 1: fTtmP(cTtmP) = r
        ElseIf Left$(ttmTxt, 9) = "En tiempo" Or Left$(ttmTxt, 6) = "En TTM" Or Left$(ttmTxt, 6) = "Faltan" Or Left$(ttmTxt, 5) = "Falta" Then
            If EsFaseAbiertaTTM(b) And InStr(1, ttmTxt, "Quedan", vbTextCompare) > 0 Then
                cTtmR = cTtmR + 1: fTtmR(cTtmR) = r
            Else
                cTtmOk = cTtmOk + 1: fTtmOk(cTtmOk) = r
            End If
        End If
        tgtTxt = Txt(datos(i, C_TARGET))
        If Left$(tgtTxt, 15) = "Fuera de tiempo" Then
            cTgtQ = cTgtQ + 1: fTgtQ(cTgtQ) = r
        ElseIf Left$(tgtTxt, 9) = "En espera" Then
            cTgtP = cTgtP + 1: fTgtP(cTgtP) = r
        ElseIf Left$(tgtTxt, 9) = "En tiempo" Then
            If EsFaseAbiertaTTM(b) And InStr(1, tgtTxt, "Quedan 0 ", vbTextCompare) > 0 Then
                cTgtR = cTgtR + 1: fTgtR(cTgtR) = r
            Else
                cTgtOk = cTgtOk + 1: fTgtOk(cTgtOk) = r
            End If
        End If
        If b = B_ESPERA Or b = B_ESPERA_CPE Then
            vProx = datos(i, C_PROX_SEG)
            If VarType(vProx) = vbDate Then
                If Int(vProx) < Date Then
                    cSegV = cSegV + 1: fSegV(cSegV) = r
                ElseIf Int(vProx) = Date Then
                    cSegH = cSegH + 1: fSegH(cSegH) = r
                End If
            End If
        End If
    Next

    AplicarEstiloPorFilas ws, fZebra, cZebra, 2, FIRST_HIDDEN_BD - 1, RGB(248, 250, 252)
    AplicarEstiloPorFilas ws, fEncAmb, cEncAmb, C_ENCARGADO, C_ENCARGADO, RGB(255, 217, 102)
    AplicarEstiloPorFilas ws, fTcCpe, cTcCpe, C_TIPO_CIERRE, C_TIPO_CIERRE, RGB(217, 225, 242), RGB(27, 54, 93), 1
    AplicarEstiloPorFilas ws, fTcApr, cTcApr, C_TIPO_CIERRE, C_TIPO_CIERRE, RGB(232, 245, 233), RGB(46, 125, 50), 1
    AplicarEstiloPorFilas ws, fTcMan, cTcMan, C_TIPO_CIERRE, C_TIPO_CIERRE, RGB(224, 231, 255), RGB(55, 48, 163), 1
    AplicarEstiloPorFilas ws, fTcNa, cTcNa, C_TIPO_CIERRE, C_TIPO_CIERRE, -1, RGB(120, 130, 145), -1, 1
    AplicarEstiloPorFilas ws, fRevSi, cRevSi, C_REVISADO_SN, C_REVISADO_SN, RGB(198, 239, 206), RGB(0, 97, 0), 1
    AplicarEstiloPorFilas ws, fAtpSi, cAtpSi, C_ATP, C_ATP, RGB(220, 245, 232), RGB(0, 97, 0), 1
    AplicarEstiloPorFilas ws, fTtmQ, cTtmQ, C_TTM15, C_TTM15, RGB(192, 0, 0), vbWhite, 1
    AplicarEstiloPorFilas ws, fTtmR, cTtmR, C_TTM15, C_TTM15, RGB(255, 235, 156), RGB(156, 101, 0), 1
    AplicarEstiloPorFilas ws, fTtmP, cTtmP, C_TTM15, C_TTM15, RGB(230, 234, 240), RGB(89, 89, 89), -1, 1
    AplicarEstiloPorFilas ws, fTtmOk, cTtmOk, C_TTM15, C_TTM15, -1, RGB(0, 97, 0), 1
    AplicarEstiloPorFilas ws, fTgtQ, cTgtQ, C_TARGET, C_TARGET, RGB(192, 0, 0), vbWhite, 1
    AplicarEstiloPorFilas ws, fTgtR, cTgtR, C_TARGET, C_TARGET, RGB(255, 235, 156), RGB(156, 101, 0), 1
    AplicarEstiloPorFilas ws, fTgtP, cTgtP, C_TARGET, C_TARGET, RGB(230, 234, 240), RGB(89, 89, 89), -1, 1
    AplicarEstiloPorFilas ws, fTgtOk, cTgtOk, C_TARGET, C_TARGET, -1, RGB(0, 97, 0), 1
    AplicarEstiloPorFilas ws, fSegV, cSegV, C_PROX_SEG, C_PROX_SEG, RGB(255, 199, 206), RGB(156, 0, 6), 1
    AplicarEstiloPorFilas ws, fSegH, cSegH, C_PROX_SEG, C_PROX_SEG, RGB(255, 235, 156), RGB(156, 101, 0), 1

    RestaurarFiltros ws, ws.Range(ws.Cells(1, 1), ws.Cells(n + 1, N_COLS_BD)), filtros
    Application.EnableEvents = ev
End Sub

Private Function LeerBD(ByRef n As Long) As Variant
    Dim ws As Worksheet, ultima As Long
    Set ws = HojaBD
    ultima = UltimaFila(ws, C_CLAVE)
    n = ultima - 1
    If n < 1 Then
        n = 0
        Exit Function
    End If
    LeerBD = ws.Range(ws.Cells(2, 1), ws.Cells(ultima, N_COLS_BD)).Value
End Function

' Regenera todas las bandejas, el resumen y el estado de Inicio.
Public Sub RefrescarTodo(Optional ByVal forzarDashboard As Boolean = False)
    Dim datos As Variant, n As Long, defs As Variant, i As Long, ev As Boolean, su As Boolean, msg As String
    Dim calcPrev As XlCalculation, actNom As String
    If Not ExisteHoja(HOJA_BD) Then Exit Sub
    If Not mInstalando And ExisteHoja(HOJA_INICIO) Then
        If Txt(Hoja(HOJA_INICIO).Cells(1, COL_MARCA_RES).Value) <> VERSION_LIBRO Then
            If InstalarNucleo(msg) Then
                MsgBox "Las hojas se actualizaron a la nueva versión." & vbCrLf & vbCrLf & msg, vbInformation, "Actualización"
            End If
            Exit Sub
        End If
    End If
    ev = EventosOff()
    su = Application.ScreenUpdating
    calcPrev = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Fallo
    Set mFeriados = Nothing
    Set mRecMapa = Nothing
    AsegurarListaEstatusTarea
    AsegurarListaMotivosEspera
    VerificarEstructuraBD
    SincronizarCambios
    SincronizarFasesPreguntaAvanzar
    ActualizarDiasEnEspera
    ActualizarTTM15
    ActualizarYFormatearBD
    datos = LeerBD(n)
    defs = DefBandejas()
    For i = 0 To UBound(defs)
        If ExisteHoja(CStr(defs(i)(0))) Then EscribirVista Hoja(CStr(defs(i)(0))), defs(i), datos, n
    Next
    On Error Resume Next
    actNom = ActiveSheet.Name
    On Error GoTo Fallo
    If forzarDashboard Or mInstalando Or actNom = HOJA_RESUMEN Or actNom = HOJA_CONCILIACION Then
        ActualizarResumen datos, n
        mDashboardSucio = False
    Else
        mDashboardSucio = True
    End If
    ActualizarEstadoInicio
    If Not mSincronizandoWeb And Not mInstalando Then ProgramarSyncWebAuto
Salir:
    On Error Resume Next
    If TypeName(ActiveSheet) = "Worksheet" Then
        If IndiceVista(ActiveSheet.Name) >= 0 Then RestaurarScrollVista ActiveSheet
    End If
    If Not mInstalando Then
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    Else
        Application.Calculation = calcPrev
        Application.ScreenUpdating = su
        Application.EnableEvents = ev
    End If
    On Error GoTo 0
    Exit Sub
Fallo:
    MsgBox "Error al actualizar las bandejas: " & Err.Description, vbExclamation
    Resume Salir
End Sub

' Refresco instantáneo de una sola bandeja (usado por los botones de filtro y período).
' Evita reordenar/formatear BD_Proyectos ni tocar las demás hojas.
Private Sub RefrescarVistaUnica(ByVal nombreHoja As String)
    Dim idx As Long, datos As Variant, n As Long, defs As Variant
    Dim ev As Boolean, su As Boolean, calcPrev As XlCalculation, msg As String, ws As Worksheet
    If Not ExisteHoja(HOJA_BD) Or Not ExisteHoja(nombreHoja) Then Exit Sub
    If Not mInstalando And ExisteHoja(HOJA_INICIO) Then
        If Txt(Hoja(HOJA_INICIO).Cells(1, COL_MARCA_RES).Value) <> VERSION_LIBRO Then
            If InstalarNucleo(msg) Then
                MsgBox "Las hojas se actualizaron a la nueva versión." & vbCrLf & vbCrLf & msg, vbInformation, "Actualización"
            End If
            Exit Sub
        End If
    End If
    idx = IndiceVista(nombreHoja)
    If idx < 0 Then Exit Sub

    ev = EventosOff()
    su = Application.ScreenUpdating
    calcPrev = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo FalloV

    datos = LeerBD(n)
    defs = DefBandejas()
    Set ws = Hoja(nombreHoja)
    EscribirVista ws, defs(idx), datos, n

SalirV:
    On Error Resume Next
    If Not ws Is Nothing Then RestaurarScrollVista ws
    If Not mInstalando Then
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    Else
        Application.Calculation = calcPrev
        Application.ScreenUpdating = su
        Application.EnableEvents = ev
    End If
    On Error GoTo 0
    Exit Sub
FalloV:
    MsgBox "Error al filtrar la vista: " & Err.Description, vbExclamation
    Resume SalirV
End Sub

Private Sub EscribirVista(ByVal ws As Worksheet, ByVal def As Variant, ByRef datos As Variant, ByVal n As Long)
    Dim cols As Variant, nc As Long, i As Long, j As Long, k As Long, r As Long, ultima As Long
    Dim salida() As Variant, ok() As Boolean, flags As String, g As Long, filtros As Variant
    Dim idxBD() As Long, titulo As String
    Dim encV As Variant, hdrExp As String, hdrDesfasado As Boolean, cLimClr As Long
    flags = CStr(def(4))
    cols = ColumnasVista(flags)
    nc = UBound(cols) + 1

    filtros = GuardarYQuitarFiltros(ws)
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1

    ' Auto-curación V53: verificar que los encabezados de Fila 3 coincidan con el esquema actual y no queden columnas viejas
    encV = EncabezadosBD()
    For j = 0 To nc - 1
        hdrExp = CStr(encV(CLng(cols(j)) - 1))
        If Tiene(flags, "AVZ") Then
            If CLng(cols(j)) = C_INI_PROY Then hdrExp = "FECHA_INICIO"
            If CLng(cols(j)) = C_FIN_PROY Then hdrExp = "FECHA_FIN"
        End If
        If StrComp(Trim$(Txt(ws.Cells(3, j + 1).Value)), hdrExp, vbBinaryCompare) <> 0 Then
            hdrDesfasado = True
            Exit For
        End If
    Next
    If Not hdrDesfasado Then
        For j = nc + 1 To COL_ESTADO_1 - 1
            If Len(Trim$(Txt(ws.Cells(3, j).Value))) > 0 Then
                hdrDesfasado = True
                Exit For
            End If
        Next
    End If
    If hdrDesfasado Then
        ws.Range(ws.Columns(2), ws.Columns(nc)).Hidden = False
        For j = 0 To nc - 1
            hdrExp = CStr(encV(CLng(cols(j)) - 1))
            If Tiene(flags, "AVZ") Then
                If CLng(cols(j)) = C_INI_PROY Then hdrExp = "FECHA_INICIO"
                If CLng(cols(j)) = C_FIN_PROY Then hdrExp = "FECHA_FIN"
            End If
            ws.Cells(3, j + 1).Value = hdrExp
            ws.Columns(j + 1).ColumnWidth = AnchoVista(CLng(cols(j)))
        Next
        FormatoEncabezado ws.Range(ws.Cells(3, 1), ws.Cells(3, nc))
        For j = 1 To nc - 1
            If CLng(cols(j)) <> C_ID_SIP And CLng(cols(j)) <> C_TAREA Then
                ws.Cells(3, j + 1).Interior.Color = RGB(84, 130, 53)
            End If
        Next
        If nc + 1 <= COL_ESTADO_1 - 1 Then
            cLimClr = Application.Max(ultima, FILA_DATOS_VISTA)
            With ws.Range(ws.Cells(3, nc + 1), ws.Cells(cLimClr, COL_ESTADO_1 - 1))
                .Clear
                On Error Resume Next
                .Validation.Delete
                On Error GoTo 0
            End With
        End If
        ws.Columns(1).Hidden = True
        ws.Range(ws.Cells(1, COL_ESTADO_1), ws.Cells(1, COL_ESTADO_2)).EntireColumn.Hidden = True
    End If

    If ultima >= FILA_DATOS_VISTA Then
        With ws.Range(ws.Rows(FILA_DATOS_VISTA), ws.Rows(ultima))
            .EntireRow.Hidden = False
            .Clear
            On Error Resume Next
            .Validation.Delete
            On Error GoTo 0
        End With
    End If

    If n > 0 Then
        ReDim ok(1 To n)
        For i = 1 To n
            ok(i) = FilaEnVista(datos, i, CStr(def(1)), CLng(def(2)), ws.Name)
            If ok(i) Then k = k + 1
        Next
    End If

    Dim modoPer As String
    modoPer = ModoPeriodoHoja(ws.Name)
    titulo = Replace(CStr(def(3)), "{MES}", NombreMes(Date))
    If Tiene(flags, "APROV") Then
        titulo = "Aprovisionamientos realizados · " & IIf(modoPer = "TODO", "Histórico completo", EtiquetaPeriodo(modoPer))
        ActualizarBannerAprov ws, datos, n
    ElseIf Tiene(flags, "ABIERTOS") Then
        Dim fasesAb As Variant
        fasesAb = LeerFases()
        Select Case SubVistaAbiertos()
            Case "PROC": titulo = "Casos Abiertos · En proceso"
            Case "MON": titulo = "Casos Abiertos · Monitoreo / Revisar"
            Case "CPE": titulo = "Casos Abiertos · Requiere seg. CPE?"
            Case "CLI": titulo = "Casos Abiertos · En espera"
            Case Else: titulo = "Casos Abiertos · Todos"
        End Select
        If modoPer <> "TODO" Then titulo = titulo & " · " & EtiquetaPeriodo(modoPer)
        ActualizarBannerAbiertos ws, datos, n, ok, k, fasesAb
    ElseIf Tiene(flags, "AVZ") Then
        Select Case SubVistaAvanzar()
            Case "A": titulo = "Avanzar fase · Pendientes (A)"
            Case "C": titulo = "Avanzar fase · Cerradas (C)"
            Case Else: titulo = "Avanzar fase · Todas"
        End Select
        If modoPer <> "TODO" Then titulo = titulo & " · " & EtiquetaPeriodo(modoPer)
        ActualizarBannerGeneral ws, flags, datos, n, ok, k
    Else
        If modoPer <> "TODO" Then titulo = titulo & " · " & EtiquetaPeriodo(modoPer)
        ActualizarBannerGeneral ws, flags, datos, n, ok, k
    End If
    ws.Range("B1").Value = titulo & "   (" & k & ")"
    ActualizarBotonesVista ws, flags
    If Tiene(flags, "ABIERTOS") Then
        If PosVista(C_CERT_OK, flags) > 0 Then
            ws.Columns(PosVista(C_CERT_OK, flags)).Hidden = (SubVistaAbiertos() <> "TODOS" And SubVistaAbiertos() <> "CPE")
        End If
        If PosVista(C_DIAS_ESPERA, flags) > 0 Then
            ws.Columns(PosVista(C_DIAS_ESPERA, flags)).Hidden = (SubVistaAbiertos() <> "CLI")
        End If
        If PosVista(C_MOTIVO_ESPERA, flags) > 0 Then
            ws.Columns(PosVista(C_MOTIVO_ESPERA, flags)).Hidden = (SubVistaAbiertos() = "PROC" Or SubVistaAbiertos() = "CPE" Or SubVistaAbiertos() = "MON")
        End If
    End If

    If k = 0 Then
        RestaurarFiltros ws, ws.Range(ws.Cells(3, 1), ws.Cells(4, nc)), filtros
        Exit Sub
    End If

    ReDim salida(1 To k, 1 To nc)
    ReDim idxBD(1 To k)
    If Tiene(flags, "APROV") Then
        ' Sin revisar arriba; revisados (en verde) debajo
        For g = 0 To 1
            For i = 1 To n
                If ok(i) Then
                    If ((Txt(datos(i, C_BANDEJA)) = B_REVISADOS) And g = 1) Or _
                       ((Txt(datos(i, C_BANDEJA)) <> B_REVISADOS) And g = 0) Then
                        r = r + 1
                        idxBD(r) = i
                        For j = 0 To nc - 1
                            salida(r, j + 1) = datos(i, cols(j))
                        Next
                    End If
                End If
            Next
        Next
    ElseIf Tiene(flags, "ABIERTOS") Then
        ' Orden inteligente en Casos Abiertos con QuickSort O(k log k):
        ' En proceso (criticidad) -> Req. seg. CPE? en certificación (lavanda) -> Resto Req. CPE -> En espera Cliente -> Solo avanzar
        Dim ordIdx() As Long, ordPrio() As Double
        ReDim ordIdx(1 To k): ReDim ordPrio(1 To k)
        r = 0
        For i = 1 To n
            If ok(i) Then
                r = r + 1
                ordIdx(r) = i
                ordPrio(r) = PrioridadAbiertos(datos, i, fasesAb)
            End If
        Next
        OrdenarIndicesRapido ordIdx, ordPrio, k, True
        For r = 1 To k
            idxBD(r) = ordIdx(r)
            For j = 0 To nc - 1
                salida(r, j + 1) = datos(ordIdx(r), cols(j))
            Next
        Next
    ElseIf Tiene(flags, "AVZ") Then
        ' Avanzar fase: estatus A primero, luego C; dentro de cada grupo por fecha más reciente primero
        Dim ordAvzIdx() As Long, ordAvzPrio() As Double, fAvzDt As Variant, scAvz As Double
        ReDim ordAvzIdx(1 To k): ReDim ordAvzPrio(1 To k)
        r = 0
        For i = 1 To n
            If ok(i) Then
                r = r + 1
                ordAvzIdx(r) = i
                fAvzDt = datos(i, C_INI_PROY)
                If VarType(fAvzDt) <> vbDate Then fAvzDt = datos(i, C_FIN_PROY)
                If VarType(fAvzDt) <> vbDate Then fAvzDt = datos(i, C_CARGA)
                If VarType(fAvzDt) = vbDate Then scAvz = CDbl(Int(fAvzDt)) Else scAvz = 0#
                If UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA)))) <> "C" Then scAvz = scAvz + 1000000#
                ordAvzPrio(r) = scAvz
            End If
        Next
        OrdenarIndicesRapido ordAvzIdx, ordAvzPrio, k, True
        For r = 1 To k
            idxBD(r) = ordAvzIdx(r)
            For j = 0 To nc - 1
                salida(r, j + 1) = datos(ordAvzIdx(r), cols(j))
            Next
        Next
    Else
        For i = 1 To n
            If ok(i) Then
                r = r + 1
                idxBD(r) = i
                For j = 0 To nc - 1
                    salida(r, j + 1) = datos(i, cols(j))
                Next
            End If
        Next
    End If

    For j = 0 To nc - 1
        If Not EsColFecha(CLng(cols(j))) Then
            ws.Range(ws.Cells(FILA_DATOS_VISTA, j + 1), ws.Cells(FILA_DATOS_VISTA + k - 1, j + 1)).NumberFormat = "@"
        End If
    Next
    ws.Cells(FILA_DATOS_VISTA, 1).Resize(k, nc).Value = salida
    DarFormatoVista ws, k, nc, flags, datos, idxBD
    RestaurarFiltros ws, ws.Range(ws.Cells(3, 1), ws.Cells(FILA_DATOS_VISTA + k - 1, nc)), filtros
End Sub

Private Sub ActualizarBannerAprov(ByVal ws As Worksheet, ByRef datos As Variant, ByVal n As Long)
    Dim m As String, i As Long, fRes As Variant
    Dim tot As Long, seg As Long, rev As Long, etq As String
    m = ModoPeriodoHoja(HOJA_APROV)
    For i = 1 To n
        If EsProvisionada(datos, i) Then
            fRes = FechaCierreEfectiva(datos, i)
            If CumplePeriodoFecha(fRes, m) Then
                tot = tot + 1
                If EsSegCPE(datos, i) Then seg = seg + 1
                If Txt(datos(i, C_BANDEJA)) = B_REVISADOS Then rev = rev + 1
            End If
        End If
    Next
    etq = IIf(m = "TODO", "Histórico", EtiquetaPeriodo(m))
    With ws.Range("G1")
        .Value = etq & ":  " & tot & " actividades aprovisionadas (" & seg & " Seguridad CPE)   |   Revisados: " & rev & "   |   Sin revisar: " & (tot - rev)
        .Font.Bold = True
        .Font.Size = 10
        .Font.Color = RGB(31, 78, 121)
    End With
End Sub

Private Sub ActualizarBannerAbiertos(ByVal ws As Worksheet, ByRef datos As Variant, ByVal n As Long, _
                                     ByRef ok() As Boolean, ByVal k As Long, Optional ByVal fases As Variant)
    Dim subV As String, m As String, i As Long, b As String, vProx As Variant, etq As String
    Dim nProc As Long, nCpe As Long, nCli As Long, sinAsig As Long, nRevAvz As Long
    Dim hoySeg As Long, vencSeg As Long, certPlan As Long, quem As Long, txtBanner As String
    Dim fasesBn As Variant
    If IsMissing(fases) Or Not IsArray(fases) Then fasesBn = LeerFases() Else fasesBn = fases
    subV = SubVistaAbiertos()
    m = ModoPeriodoHoja(HOJA_ABIERTOS)
    If n > 0 And k > 0 Then
        For i = 1 To n
            If ok(i) Then
                b = Txt(datos(i, C_BANDEJA))
                If (b = B_EN_PROCESO Or b = B_POR_ASIGNAR) And EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesBn) Then
                    nRevAvz = nRevAvz + 1
                End If
                Select Case b
                    Case B_POR_ASIGNAR, B_EN_PROCESO
                        If Not EsSoloRevisarYAvanzar(Txt(datos(i, C_TAREA)), Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesBn) Then
                            nProc = nProc + 1
                            If Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0 Then sinAsig = sinAsig + 1
                        End If
                    Case B_ESPERA_CPE
                        nCpe = nCpe + 1
                        If GrupoCert(datos(i, C_CERT_OK), datos(i, C_CERT)) = 1 Then certPlan = certPlan + 1
                    Case B_ESPERA: nCli = nCli + 1
                End Select
                If b = B_ESPERA Or b = B_ESPERA_CPE Then
                    vProx = datos(i, C_PROX_SEG)
                    If VarType(vProx) = vbDate Then
                        If Int(vProx) = Date Then hoySeg = hoySeg + 1
                        If Int(vProx) < Date Then vencSeg = vencSeg + 1
                    End If
                End If
                If Left$(Txt(datos(i, C_TARGET)), 15) = "Fuera de tiempo" Then quem = quem + 1
            End If
        Next
    End If
    etq = EtiquetaPeriodo(m)
    Select Case subV
        Case "PROC"
            txtBanner = etq & ":  " & k & " en proceso   |   Sin asignar: " & sinAsig & _
                        IIf(quem > 0, "   |   Fuera Target: " & quem, "")
        Case "MON"
            txtBanner = etq & ":  " & k & " Monitoreo / Revisar (cian)" & _
                        IIf(nCli > 0, "   |   En espera: " & nCli, "")
        Case "CPE"
            txtBanner = etq & ":  " & k & " Req. seg. CPE?   |   Por certificar (lavanda): " & certPlan & _
                        "   |   Seg. vencidos: " & vencSeg
        Case "CLI"
            txtBanner = etq & ":  " & k & " en espera   |   Seg. hoy: " & hoySeg & "   |   Vencidos: " & vencSeg
        Case Else
            txtBanner = etq & ":  En proceso: " & nProc & _
                        IIf(nRevAvz > 0, "   |   Revisar/Avanzar (cian): " & nRevAvz, "") & _
                        IIf(certPlan > 0, "   |   Por certificar: " & certPlan, "") & _
                        "   |   Req. CPE: " & nCpe & "   |   En espera: " & nCli & _
                        IIf(quem > 0, "   |   Fuera Target: " & quem, "")
    End Select
    With ws.Range("G1")
        .Value = txtBanner
        .Font.Bold = True
        .Font.Size = 10
        .Font.Color = RGB(31, 78, 121)
    End With
End Sub

Private Sub ActualizarBannerGeneral(ByVal ws As Worksheet, ByVal flags As String, ByRef datos As Variant, _
                                    ByVal n As Long, ByRef ok() As Boolean, ByVal k As Long)
    Dim m As String, i As Long, sinAsig As Long, quem As Long, etq As String
    m = ModoPeriodoHoja(ws.Name)
    etq = EtiquetaPeriodo(m)
    If Tiene(flags, "CRIT") Then
        If n > 0 And k > 0 Then
            For i = 1 To n
                If ok(i) Then
                    If Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0 Then sinAsig = sinAsig + 1
                    If Left$(Txt(datos(i, C_TARGET)), 15) = "Fuera de tiempo" Then quem = quem + 1
                End If
            Next
        End If
        With ws.Range("G1")
            .Value = etq & ":  " & k & " proyectos   |   Sin asignar: " & sinAsig & _
                     IIf(quem > 0, "   |   Fuera Target: " & quem, "")
            .Font.Bold = True
            .Font.Size = 10
            .Font.Color = RGB(31, 78, 121)
        End With
    ElseIf Tiene(flags, "AVZ") Then
        Dim cAvzA As Long, cAvzC As Long
        If n > 0 And k > 0 Then
            For i = 1 To n
                If ok(i) Then
                    If UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA)))) = "C" Then
                        cAvzC = cAvzC + 1
                    Else
                        cAvzA = cAvzA + 1
                    End If
                End If
            Next
        End If
        With ws.Range("G1")
            .Value = etq & ":  " & k & " fase(s)   |   Pendientes (A): " & cAvzA & "   |   Cerradas (C): " & cAvzC
            .Font.Bold = True
            .Font.Size = 10
            .Font.Color = RGB(31, 78, 121)
        End With
    Else
        With ws.Range("G1")
            .Value = etq & ":  " & k & " proyecto(s)"
            .Font.Bold = True
            .Font.Size = 10
            .Font.Color = RGB(31, 78, 121)
        End With
    End If
End Sub

' Guarda los filtros activos de la hoja (columna absoluta, criterios y operador) y los quita.
Private Function GuardarYQuitarFiltros(ByVal ws As Worksheet) As Variant
    Dim res() As Variant, n As Long, i As Long, flt As Object, col0 As Long, op As Long, c1 As Variant, c2 As Variant
    If Not ws.AutoFilterMode Then Exit Function
    On Error Resume Next
    col0 = ws.AutoFilter.Range.Column
    For i = 1 To ws.AutoFilter.Filters.Count
        Set flt = ws.AutoFilter.Filters(i)
        If flt.On Then
            op = 0: c1 = Empty: c2 = Empty
            op = flt.Operator
            c1 = flt.Criteria1
            If op = xlAnd Or op = xlOr Then c2 = flt.Criteria2
            n = n + 1
            ReDim Preserve res(1 To n)
            res(n) = Array(col0 + i - 1, c1, op, c2)
        End If
    Next
    If ws.FilterMode Then ws.ShowAllData
    ws.AutoFilterMode = False
    On Error GoTo 0
    If n > 0 Then GuardarYQuitarFiltros = res
End Function

' Pone el filtro en la fila de encabezados y vuelve a aplicar los criterios guardados.
Private Sub RestaurarFiltros(ByVal ws As Worksheet, ByVal rng As Range, ByVal filtros As Variant)
    Dim i As Long, f As Variant, campo As Long
    On Error Resume Next
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    rng.AutoFilter
    If Not IsArray(filtros) Then Exit Sub
    For i = LBound(filtros) To UBound(filtros)
        f = filtros(i)
        campo = f(0) - rng.Column + 1
        If campo >= 1 And campo <= rng.Columns.Count Then
            If f(2) = 0 Then
                rng.AutoFilter Field:=campo, Criteria1:=f(1)
            ElseIf IsEmpty(f(3)) Then
                rng.AutoFilter Field:=campo, Criteria1:=f(1), Operator:=f(2)
            Else
                rng.AutoFilter Field:=campo, Criteria1:=f(1), Operator:=f(2), Criteria2:=f(3)
            End If
        End If
    Next
End Sub

' Última fila con datos en una columna, INCLUIDAS las filas ocultas por un filtro
' (End(xlUp) se salta las filas filtradas y haría que se pisen o se pierdan datos).
Private Function UltimaFila(ByVal ws As Worksheet, ByVal col As Long) As Long
    Dim c As Range
    Set c = ws.Columns(col).Find(What:="*", After:=ws.Cells(1, col), LookIn:=xlFormulas, _
                                 LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If c Is Nothing Then UltimaFila = 1 Else UltimaFila = c.Row
End Function

Private Sub DarFormatoVista(ByVal ws As Worksheet, ByVal k As Long, ByVal nc As Long, ByVal flags As String, _
                            ByRef datos As Variant, ByRef idxBD() As Long)
    Dim r As Long, f1 As Long, f2 As Long, iBD As Long, v As Variant
    Dim pTarea As Long, pCertOk As Long, pRevSn As Long, pAtp As Long, pIniProy As Long, pFinProy As Long, pIniFase As Long, pFinFase As Long
    Dim pTtm15 As Long, pTargetCol As Long, pEstT As Long, pDiasEsp As Long, pEncCol As Long, pProyCol As Long
    Dim pMotEsp As Long
    Dim esAprov As Boolean, esAbiertos As Boolean, esSeg As Boolean, esRev As Boolean
    Dim bFila As String, grupo As Long, ttmTxt As String, tgtTxt As String, dTgV As Long
    Dim fAprRev() As Long, cAprRev As Long, fAprSeg() As Long, cAprSeg As Long, fAprSegT() As Long, cAprSegT As Long
    Dim fSinAsig() As Long, cSinAsig As Long, fRevAvz() As Long, cRevAvz As Long, esRevAvz As Boolean, fasesV As Variant
    Dim fCertG0() As Long, cCertG0 As Long, fCertLav() As Long, cCertLav As Long
    Dim fCertVal() As Long, cCertVal As Long
    Dim fSegV() As Long, cSegV As Long, fSegH() As Long, cSegH As Long
    Dim fTtmQ() As Long, cTtmQ As Long, fTtmR() As Long, cTtmR As Long, fTtmP() As Long, cTtmP As Long, fTtmOk() As Long, cTtmOk As Long
    Dim fTgtQ() As Long, cTgtQ As Long, fTgtR() As Long, cTgtR As Long, fTgtP() As Long, cTgtP As Long, fTgtOk() As Long, cTgtOk As Long

    esAprov = Tiene(flags, "APROV")
    esAbiertos = Tiene(flags, "ABIERTOS")
    pCertOk = PosVista(C_CERT_OK, flags)
    pRevSn = PosVista(C_REVISADO_SN, flags)
    pAtp = PosVista(C_ATP, flags)
    pTarea = PosVista(C_TAREA, flags)
    pEstT = PosVista(C_ESTATUS_TAREA, flags)
    pIniProy = PosVista(C_INI_PROY, flags)
    pFinProy = PosVista(C_FIN_PROY, flags)
    pIniFase = PosVista(C_INICIO, flags)
    pFinFase = PosVista(C_RESOLUCION, flags)
    pTtm15 = PosVista(C_TTM15, flags)
    pTargetCol = PosVista(C_TARGET, flags)
    pDiasEsp = PosVista(C_DIAS_ESPERA, flags)
    pEncCol = PosVista(C_ENCARGADO, flags)
    pProyCol = PosVista(C_PROYECTO, flags)
    pMotEsp = PosVista(C_MOTIVO_ESPERA, flags)

    f1 = FILA_DATOS_VISTA
    f2 = f1 + k - 1

    With ws.Range(ws.Cells(f1, 1), ws.Cells(f2, nc))
        .Font.Size = 10
        .VerticalAlignment = xlTop
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(217, 217, 217)
    End With
    If PosVista(C_ID_SIP, flags) > 0 Then
        With ws.Range(ws.Cells(f1, PosVista(C_ID_SIP, flags)), ws.Cells(f2, PosVista(C_ID_SIP, flags)))
            .HorizontalAlignment = xlCenter
            .Font.Color = RGB(5, 99, 193)
            .Font.Underline = xlUnderlineStyleSingle
            .Font.Bold = True
        End With
    End If
    If pProyCol > 0 Then
        With ws.Range(ws.Cells(f1, pProyCol), ws.Cells(f2, pProyCol)).Font
            .Color = RGB(5, 99, 193)
            .Underline = xlUnderlineStyleSingle
        End With
    End If
    If pEstT > 0 Then
        ws.Range(ws.Cells(f1, pEstT), ws.Cells(f2, pEstT)).HorizontalAlignment = xlCenter
    End If
    If pIniProy > 0 Then
        ws.Range(ws.Cells(f1, pIniProy), ws.Cells(f2, pIniProy)).NumberFormat = "dd/mm/yyyy"
        ws.Range(ws.Cells(f1, pIniProy), ws.Cells(f2, pIniProy)).HorizontalAlignment = xlCenter
    End If
    If pFinProy > 0 Then
        ws.Range(ws.Cells(f1, pFinProy), ws.Cells(f2, pFinProy)).NumberFormat = "dd/mm/yyyy"
        ws.Range(ws.Cells(f1, pFinProy), ws.Cells(f2, pFinProy)).HorizontalAlignment = xlCenter
    End If
    If pIniFase > 0 Then
        ws.Range(ws.Cells(f1, pIniFase), ws.Cells(f2, pIniFase)).NumberFormat = "dd/mm/yyyy"
        ws.Range(ws.Cells(f1, pIniFase), ws.Cells(f2, pIniFase)).HorizontalAlignment = xlCenter
    End If
    If pFinFase > 0 Then
        ws.Range(ws.Cells(f1, pFinFase), ws.Cells(f2, pFinFase)).NumberFormat = "dd/mm/yyyy"
        ws.Range(ws.Cells(f1, pFinFase), ws.Cells(f2, pFinFase)).HorizontalAlignment = xlCenter
    End If
    If pTtm15 > 0 Then
        ws.Range(ws.Cells(f1, pTtm15), ws.Cells(f2, pTtm15)).HorizontalAlignment = xlCenter
    End If
    If pTargetCol > 0 Then
        ws.Range(ws.Cells(f1, pTargetCol), ws.Cells(f2, pTargetCol)).HorizontalAlignment = xlCenter
    End If
    If pDiasEsp > 0 Then
        ws.Range(ws.Cells(f1, pDiasEsp), ws.Cells(f2, pDiasEsp)).NumberFormat = "0"
        ws.Range(ws.Cells(f1, pDiasEsp), ws.Cells(f2, pDiasEsp)).HorizontalAlignment = xlCenter
    End If
    If pMotEsp > 0 Then
        AsegurarListaMotivosEspera
        AplicarLista ws.Range(ws.Cells(f1, pMotEsp), ws.Cells(f2, pMotEsp)), "=ListaMotivosEspera", False
        ws.Range(ws.Cells(f1, pMotEsp), ws.Cells(f2, pMotEsp)).HorizontalAlignment = xlCenter
    End If

    ReDim fAprRev(1 To k): ReDim fAprSeg(1 To k): ReDim fAprSegT(1 To k)
    ReDim fSinAsig(1 To k): ReDim fRevAvz(1 To k)
    If esAbiertos Then fasesV = LeerFases()
    ReDim fCertG0(1 To k): ReDim fCertLav(1 To k): ReDim fCertVal(1 To k)
    ReDim fSegV(1 To k): ReDim fSegH(1 To k)
    ReDim fTtmQ(1 To k): ReDim fTtmR(1 To k): ReDim fTtmP(1 To k): ReDim fTtmOk(1 To k)
    ReDim fTgtQ(1 To k): ReDim fTgtR(1 To k): ReDim fTgtP(1 To k): ReDim fTgtOk(1 To k)

    ' Clasificar todas las filas en memoria (cero lecturas COM a celdas)
    For r = f1 To f2
        iBD = idxBD(r - f1 + 1)

        If esAprov Then
            esRev = (Txt(datos(iBD, C_BANDEJA)) = B_REVISADOS)
            esSeg = EsSegCPE(datos, iBD)
            If esRev Then
                cAprRev = cAprRev + 1: fAprRev(cAprRev) = r
                If esSeg Then cAprSegT = cAprSegT + 1: fAprSegT(cAprSegT) = r
            ElseIf esSeg Then
                cAprSeg = cAprSeg + 1: fAprSeg(cAprSeg) = r
                cAprSegT = cAprSegT + 1: fAprSegT(cAprSegT) = r
            End If
        ElseIf esAbiertos Then
            bFila = Txt(datos(iBD, C_BANDEJA))
            esRevAvz = (bFila <> B_ESPERA_CPE) And _
                       EsSoloRevisarYAvanzar(Txt(datos(iBD, C_TAREA)), Txt(datos(iBD, C_OBS)), Txt(datos(iBD, C_TIPO)), Txt(datos(iBD, C_SERVICIO)), fasesV)
            Select Case bFila
                Case B_POR_ASIGNAR, B_EN_PROCESO
                    If esRevAvz Then
                        cRevAvz = cRevAvz + 1: fRevAvz(cRevAvz) = r
                    ElseIf Len(Trim$(Txt(datos(iBD, C_ENCARGADO)))) = 0 Then
                        cSinAsig = cSinAsig + 1: fSinAsig(cSinAsig) = r
                    End If
                Case B_ESPERA_CPE
                    grupo = GrupoCert(datos(iBD, C_CERT_OK), datos(iBD, C_CERT))
                    Select Case grupo
                        Case 0
                            cCertG0 = cCertG0 + 1: fCertG0(cCertG0) = r
                        Case 1
                            cCertLav = cCertLav + 1: fCertLav(cCertLav) = r
                        Case Else
                            v = datos(iBD, C_PROX_SEG)
                            If VarType(v) = vbDate Then
                                If Int(v) < Date Then
                                    cSegV = cSegV + 1: fSegV(cSegV) = r
                                ElseIf Int(v) = Date Then
                                    cSegH = cSegH + 1: fSegH(cSegH) = r
                                End If
                            End If
                    End Select
                    If pCertOk > 0 Then cCertVal = cCertVal + 1: fCertVal(cCertVal) = r
                Case B_ESPERA
                    v = datos(iBD, C_PROX_SEG)
                    If VarType(v) = vbDate Then
                        If Int(v) < Date Then
                            cSegV = cSegV + 1: fSegV(cSegV) = r
                        ElseIf Int(v) = Date Then
                            cSegH = cSegH + 1: fSegH(cSegH) = r
                        ElseIf esRevAvz Then
                            cRevAvz = cRevAvz + 1: fRevAvz(cRevAvz) = r
                        End If
                    ElseIf esRevAvz Then
                        cRevAvz = cRevAvz + 1: fRevAvz(cRevAvz) = r
                    End If
            End Select
        End If

        If pTtm15 > 0 Then
            ttmTxt = Txt(datos(iBD, C_TTM15))
            If Left$(ttmTxt, 15) = "Fuera de tiempo" Then
                cTtmQ = cTtmQ + 1: fTtmQ(cTtmQ) = r
            ElseIf Left$(ttmTxt, 9) = "En espera" Or ttmTxt = "Pausado (Cliente)" Then
                cTtmP = cTtmP + 1: fTtmP(cTtmP) = r
            ElseIf Left$(ttmTxt, 9) = "En tiempo" Or Left$(ttmTxt, 6) = "En TTM" Or Left$(ttmTxt, 6) = "Faltan" Or Left$(ttmTxt, 5) = "Falta" Then
                If EsFaseAbiertaTTM(Txt(datos(iBD, C_BANDEJA))) And InStr(1, ttmTxt, "Quedan", vbTextCompare) > 0 Then
                    cTtmR = cTtmR + 1: fTtmR(cTtmR) = r
                Else
                    cTtmOk = cTtmOk + 1: fTtmOk(cTtmOk) = r
                End If
            End If
        End If
        If pTargetCol > 0 Then
            tgtTxt = Txt(datos(iBD, C_TARGET))
            If Left$(tgtTxt, 15) = "Fuera de tiempo" Then
                cTgtQ = cTgtQ + 1: fTgtQ(cTgtQ) = r
            ElseIf Left$(tgtTxt, 9) = "En espera" Then
                cTgtP = cTgtP + 1: fTgtP(cTgtP) = r
            ElseIf Left$(tgtTxt, 9) = "En tiempo" Then
                If EsFaseAbiertaTTM(Txt(datos(iBD, C_BANDEJA))) And InStr(1, tgtTxt, "Quedan 0 ", vbTextCompare) > 0 Then
                    cTgtR = cTgtR + 1: fTgtR(cTgtR) = r
                Else
                    cTgtOk = cTgtOk + 1: fTgtOk(cTgtOk) = r
                End If
            End If
        End If
    Next

    ' Aplicar todos los estilos por bloques contiguos + Union (instantáneo incluso con miles de filas)
    If esAprov Then
        AplicarEstiloPorFilas ws, fAprRev, cAprRev, 2, nc, RGB(198, 239, 206), RGB(0, 97, 0)
        AplicarEstiloPorFilas ws, fAprSeg, cAprSeg, 2, nc, RGB(217, 225, 242)
        If pTarea > 0 Then AplicarEstiloPorFilas ws, fAprSegT, cAprSegT, pTarea, pTarea, -1, RGB(31, 78, 121), 1
    ElseIf esAbiertos Then
        AplicarEstiloPorFilas ws, fSinAsig, cSinAsig, 2, nc, RGB(255, 242, 204)
        If pEncCol > 0 Then AplicarEstiloPorFilas ws, fSinAsig, cSinAsig, pEncCol, pEncCol, RGB(255, 217, 102)
        AplicarEstiloPorFilas ws, fRevAvz, cRevAvz, 2, nc, RGB(217, 242, 246), RGB(0, 96, 114)
        If pTarea > 0 Then AplicarEstiloPorFilas ws, fRevAvz, cRevAvz, pTarea, pTarea, -1, RGB(0, 96, 114), 1
        AplicarEstiloPorFilas ws, fCertG0, cCertG0, 2, nc, RGB(192, 0, 0), vbWhite, 1
        AplicarEstiloPorFilas ws, fCertLav, cCertLav, 2, nc, RGB(235, 224, 255), RGB(74, 20, 140)
        If pProyCol > 0 Then AplicarEstiloPorFilas ws, fCertLav, cCertLav, pProyCol, pProyCol, -1, -1, 1
        If pTarea > 0 Then AplicarEstiloPorFilas ws, fCertLav, cCertLav, pTarea, pTarea, -1, -1, 1
        AplicarEstiloPorFilas ws, fSegV, cSegV, 2, nc, RGB(255, 199, 206)
        AplicarEstiloPorFilas ws, fSegH, cSegH, 2, nc, RGB(255, 235, 156)
        If pCertOk > 0 Then AplicarListaPorFilas ws, fCertVal, cCertVal, pCertOk, "=ListaSiNo", True, True
    End If

    If pTtm15 > 0 Then
        AplicarEstiloPorFilas ws, fTtmQ, cTtmQ, pTtm15, pTtm15, RGB(192, 0, 0), vbWhite, 1
        AplicarEstiloPorFilas ws, fTtmR, cTtmR, pTtm15, pTtm15, RGB(255, 235, 156), RGB(156, 101, 0), 1
        AplicarEstiloPorFilas ws, fTtmP, cTtmP, pTtm15, pTtm15, RGB(230, 234, 240), RGB(89, 89, 89), -1, 1
        AplicarEstiloPorFilas ws, fTtmOk, cTtmOk, pTtm15, pTtm15, -1, RGB(0, 97, 0), 1
    End If
    If pTargetCol > 0 Then
        AplicarEstiloPorFilas ws, fTgtQ, cTgtQ, pTargetCol, pTargetCol, RGB(192, 0, 0), vbWhite, 1
        AplicarEstiloPorFilas ws, fTgtR, cTgtR, pTargetCol, pTargetCol, RGB(255, 235, 156), RGB(156, 101, 0), 1
        AplicarEstiloPorFilas ws, fTgtP, cTgtP, pTargetCol, pTargetCol, RGB(230, 234, 240), RGB(89, 89, 89), -1, 1
        AplicarEstiloPorFilas ws, fTgtOk, cTgtOk, pTargetCol, pTargetCol, -1, RGB(0, 97, 0), 1
    End If

    If pEstT > 0 Then
        AplicarLista ws.Range(ws.Cells(f1, pEstT), ws.Cells(f2, pEstT)), "=ListaEstatusTarea", True
        ws.Range(ws.Cells(f1, pEstT), ws.Cells(f2, pEstT)).HorizontalAlignment = xlCenter
    End If
    If pRevSn > 0 Then
        AplicarLista ws.Range(ws.Cells(f1, pRevSn), ws.Cells(f2, pRevSn)), "=ListaSiNo", True
        ws.Range(ws.Cells(f1, pRevSn), ws.Cells(f2, pRevSn)).HorizontalAlignment = xlCenter
    End If
    If pAtp > 0 Then
        AplicarLista ws.Range(ws.Cells(f1, pAtp), ws.Cells(f2, pAtp)), "=ListaSiNo", True
        ws.Range(ws.Cells(f1, pAtp), ws.Cells(f2, pAtp)).HorizontalAlignment = xlCenter
    End If
    If pEncCol > 0 Then
        AplicarLista ws.Range(ws.Cells(f1, pEncCol), ws.Cells(f2, pEncCol)), "=ListaRecursos", False
    End If
    If PosVista(C_BANDEJA, flags) > 0 Then
        AplicarLista ws.Range(ws.Cells(f1, PosVista(C_BANDEJA, flags)), ws.Cells(f2, PosVista(C_BANDEJA, flags))), "=ListaBandejas", True
    End If
    If PosVista(C_CPE, flags) > 0 Then
        AplicarLista ws.Range(ws.Cells(f1, PosVista(C_CPE, flags)), ws.Cells(f2, PosVista(C_CPE, flags))), "=ListaSiNo", True
    End If
End Sub

' QuickSort iterativo estable O(n log n) sin riesgo de desbordamiento de pila.
' Desempata por índice original (ordIdx) para preservar orden relativo idéntico.
Private Sub OrdenarIndicesRapido(ByRef ordIdx() As Long, ByRef ordPrio() As Double, ByVal n As Long, ByVal descendente As Boolean)
    Dim stL(1 To 64) As Long, stR(1 To 64) As Long, top As Long
    Dim l As Long, r As Long, i As Long, j As Long, mid As Long
    Dim pivP As Double, pivI As Long, tP As Double, tI As Long
    Dim k As Long, keyP As Double, keyI As Long, menor As Boolean

    If n <= 1 Then Exit Sub
    top = 1
    stL(1) = 1
    stR(1) = n

    Do While top > 0
        l = stL(top): r = stR(top): top = top - 1
        Do While r - l > 16
            mid = l + (r - l) \ 2
            ' Mediana de tres para evitar peor caso en datos ya ordenados
            If descendente Then
                If (ordPrio(mid) > ordPrio(l)) Or (ordPrio(mid) = ordPrio(l) And ordIdx(mid) < ordIdx(l)) Then
                    tP = ordPrio(l): ordPrio(l) = ordPrio(mid): ordPrio(mid) = tP
                    tI = ordIdx(l): ordIdx(l) = ordIdx(mid): ordIdx(mid) = tI
                End If
                If (ordPrio(r) > ordPrio(l)) Or (ordPrio(r) = ordPrio(l) And ordIdx(r) < ordIdx(l)) Then
                    tP = ordPrio(l): ordPrio(l) = ordPrio(r): ordPrio(r) = tP
                    tI = ordIdx(l): ordIdx(l) = ordIdx(r): ordIdx(r) = tI
                End If
                If (ordPrio(r) > ordPrio(mid)) Or (ordPrio(r) = ordPrio(mid) And ordIdx(r) < ordIdx(mid)) Then
                    tP = ordPrio(mid): ordPrio(mid) = ordPrio(r): ordPrio(r) = tP
                    tI = ordIdx(mid): ordIdx(mid) = ordIdx(r): ordIdx(r) = tI
                End If
            Else
                If (ordPrio(mid) < ordPrio(l)) Or (ordPrio(mid) = ordPrio(l) And ordIdx(mid) < ordIdx(l)) Then
                    tP = ordPrio(l): ordPrio(l) = ordPrio(mid): ordPrio(mid) = tP
                    tI = ordIdx(l): ordIdx(l) = ordIdx(mid): ordIdx(mid) = tI
                End If
                If (ordPrio(r) < ordPrio(l)) Or (ordPrio(r) = ordPrio(l) And ordIdx(r) < ordIdx(l)) Then
                    tP = ordPrio(l): ordPrio(l) = ordPrio(r): ordPrio(r) = tP
                    tI = ordIdx(l): ordIdx(l) = ordIdx(r): ordIdx(r) = tI
                End If
                If (ordPrio(r) < ordPrio(mid)) Or (ordPrio(r) = ordPrio(mid) And ordIdx(r) < ordIdx(mid)) Then
                    tP = ordPrio(mid): ordPrio(mid) = ordPrio(r): ordPrio(r) = tP
                    tI = ordIdx(mid): ordIdx(mid) = ordIdx(r): ordIdx(r) = tI
                End If
            End If

            pivP = ordPrio(mid): pivI = ordIdx(mid)
            i = l: j = r
            Do
                If descendente Then
                    Do While (ordPrio(i) > pivP) Or (ordPrio(i) = pivP And ordIdx(i) < pivI)
                        i = i + 1
                    Loop
                    Do While (ordPrio(j) < pivP) Or (ordPrio(j) = pivP And ordIdx(j) > pivI)
                        j = j - 1
                    Loop
                Else
                    Do While (ordPrio(i) < pivP) Or (ordPrio(i) = pivP And ordIdx(i) < pivI)
                        i = i + 1
                    Loop
                    Do While (ordPrio(j) > pivP) Or (ordPrio(j) = pivP And ordIdx(j) > pivI)
                        j = j - 1
                    Loop
                End If
                If i <= j Then
                    tP = ordPrio(i): ordPrio(i) = ordPrio(j): ordPrio(j) = tP
                    tI = ordIdx(i): ordIdx(i) = ordIdx(j): ordIdx(j) = tI
                    i = i + 1: j = j - 1
                End If
            Loop Until i > j

            ' Empujar la partición más grande primero (profundidad máxima <= log2(n))
            If (j - l) > (r - i) Then
                If l < j Then
                    top = top + 1: stL(top) = l: stR(top) = j
                End If
                l = i
            Else
                If i < r Then
                    top = top + 1: stL(top) = i: stR(top) = r
                End If
                r = j
            End If
        Loop

        ' Insertion sort para subarreglos pequeños (<= 16)
        For i = l + 1 To r
            keyP = ordPrio(i): keyI = ordIdx(i)
            k = i - 1
            Do While k >= l
                If descendente Then
                    menor = (keyP > ordPrio(k)) Or (keyP = ordPrio(k) And keyI < ordIdx(k))
                Else
                    menor = (keyP < ordPrio(k)) Or (keyP = ordPrio(k) And keyI < ordIdx(k))
                End If
                If menor Then
                    ordPrio(k + 1) = ordPrio(k)
                    ordIdx(k + 1) = ordIdx(k)
                    k = k - 1
                Else
                    Exit Do
                End If
            Loop
            ordPrio(k + 1) = keyP
            ordIdx(k + 1) = keyI
        Next
    Loop
End Sub

' Aplica formato por bloques contiguos + Union en lotes de 40 áreas (reduce miles de llamadas COM a decenas).
Private Sub AplicarEstiloPorFilas(ByVal ws As Worksheet, ByRef filas() As Long, ByVal cnt As Long, _
                                  ByVal colIni As Long, ByVal colFin As Long, _
                                  Optional ByVal bgColor As Long = -1, Optional ByVal fgColor As Long = -1, _
                                  Optional ByVal esBold As Long = -1, Optional ByVal esItalic As Long = -1)
    Dim idx As Long, rIni As Long, rFin As Long, seg As Range, rng As Range, nAreas As Long
    If cnt <= 0 Then Exit Sub
    idx = 1
    Do While idx <= cnt
        rIni = filas(idx)
        rFin = rIni
        Do While idx < cnt
            If filas(idx + 1) = rFin + 1 Then
                idx = idx + 1
                rFin = filas(idx)
            Else
                Exit Do
            End If
        Loop
        Set seg = ws.Range(ws.Cells(rIni, colIni), ws.Cells(rFin, colFin))
        If rng Is Nothing Then
            Set rng = seg
        Else
            Set rng = Union(rng, seg)
        End If
        nAreas = nAreas + 1
        If nAreas >= 40 Or idx = cnt Then
            If bgColor >= 0 Then rng.Interior.Color = bgColor
            If fgColor >= 0 Then rng.Font.Color = fgColor
            If esBold = 1 Then rng.Font.Bold = True
            If esItalic = 1 Then rng.Font.Italic = True
            Set rng = Nothing
            nAreas = 0
        End If
        idx = idx + 1
    Loop
End Sub

' Aplica validación de lista desplegable por bloques contiguos + Union en lotes de 40 áreas.
Private Sub AplicarListaPorFilas(ByVal ws As Worksheet, ByRef filas() As Long, ByVal cnt As Long, _
                                 ByVal col As Long, ByVal formula As String, ByVal estricta As Boolean, _
                                 Optional ByVal centrar As Boolean = False)
    Dim idx As Long, rIni As Long, rFin As Long, seg As Range, rng As Range, nAreas As Long
    If cnt <= 0 Then Exit Sub
    idx = 1
    Do While idx <= cnt
        rIni = filas(idx)
        rFin = rIni
        Do While idx < cnt
            If filas(idx + 1) = rFin + 1 Then
                idx = idx + 1
                rFin = filas(idx)
            Else
                Exit Do
            End If
        Loop
        Set seg = ws.Range(ws.Cells(rIni, col), ws.Cells(rFin, col))
        If rng Is Nothing Then
            Set rng = seg
        Else
            Set rng = Union(rng, seg)
        End If
        nAreas = nAreas + 1
        If nAreas >= 40 Or idx = cnt Then
            AplicarLista rng, formula, estricta
            If centrar Then rng.HorizontalAlignment = xlCenter
            Set rng = Nothing
            nAreas = 0
        End If
        idx = idx + 1
    Loop
End Sub

' Sincroniza UsedRange, barra de desplazamiento y panel inmovilizado (evita scroll bloqueado tras filtrar).
Private Sub RestaurarScrollVista(ByVal ws As Worksheet)
    Dim dummy As Long
    On Error Resume Next
    ws.ScrollArea = ""
    dummy = ws.UsedRange.Rows.Count
    If ws Is ActiveSheet And Not ActiveWindow Is Nothing Then
        With ActiveWindow
            If Not .FreezePanes Or .SplitRow <> 3 Or .SplitColumn <> 0 Then
                .FreezePanes = False
                .SplitColumn = 0
                .SplitRow = 3
                .FreezePanes = True
            End If
            .ScrollRow = FILA_DATOS_VISTA
            .ScrollColumn = 2
        End With
        If Not ActiveCell Is Nothing Then
            If ActiveCell.Row < FILA_DATOS_VISTA Or ActiveCell.EntireRow.Hidden Then
                ws.Cells(FILA_DATOS_VISTA, 2).Select
            End If
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub AplicarLista(ByVal rng As Range, ByVal formula As String, ByVal estricta As Boolean)
    On Error Resume Next
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=formula
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = estricta
    End With
End Sub

Private Sub ContarSeguimientos(ByRef paraHoy As Long, ByRef vencidos As Long)
    Dim datos As Variant, n As Long, i As Long, b As String, v As Variant
    datos = LeerBD(n)
    For i = 1 To n
        b = Txt(datos(i, C_BANDEJA))
        If b = B_ESPERA Or b = B_ESPERA_CPE Then
            v = datos(i, C_PROX_SEG)
            If VarType(v) = vbDate Then
                If Int(v) = Date Then
                    paraHoy = paraHoy + 1
                ElseIf Int(v) < Date Then
                    vencidos = vencidos + 1
                End If
            End If
        End If
    Next
End Sub

Private Sub ActualizarEstadoInicio()
    Dim paraHoy As Long, vencidos As Long
    If Not ExisteHoja(HOJA_INICIO) Then Exit Sub
    ContarSeguimientos paraHoy, vencidos
    Hoja(HOJA_INICIO).Range("B3").Value = "Última actualización: " & Format$(Now, "dd/mm/yyyy hh:mm") & _
        "     |     Seguimientos para hoy: " & paraHoy & "     |     Seguimientos vencidos: " & vencidos
End Sub


'==============================================================================
'  DASHBOARD EJECUTIVO & RESULTADOS MENSUALES (V39 - TTM Mensual + Total)
'==============================================================================

Private Function EncabezadosHistorialMensual() As Variant
    EncabezadosHistorialMensual = Array( _
        "Mes_YM", "Aprov_Normal", "Seg_CPE", "Total_Prod", "Dias_Habiles", _
        "En_Proceso", "Req_CPE", "Pausados_Cliente", "Solo_Avanzar", "Cartera_Activa", _
        "TTM_En", "TTM_Riesgo", "TTM_Quemados", "TTM_Pausados_Fecha", _
        "At_Prov_Suma", "At_Prov_Cnt", "E2E_Suma", "E2E_Cnt", "Ultima_Actualizacion")
End Function

Private Sub PrepararHistorialMensual(ByVal ws As Worksheet)
    ws.Visible = xlSheetVisible
    ws.Range("A1").Resize(1, N_COLS_HM).Value = EncabezadosHistorialMensual()
    FormatoEncabezado ws.Range("A1").Resize(1, N_COLS_HM)
    ws.Columns(1).NumberFormat = "@"
    ws.Columns(N_COLS_HM).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns.AutoFit
    ws.Visible = xlSheetHidden
End Sub

Private Function EsFaseBandejaProvision(ByVal tarea As String) As Boolean
    EsFaseBandejaProvision = EsFaseCoreProvision(tarea) Or EsFasePreguntaCore(tarea)
End Function

' Calcula y persiste el historial mensual completo (V49: Cerradas En Target vs Fuera Target + Días en Provisión).
' Conserva las 19 columnas ocultas de Historial_Mensual para compatibilidad Excel/Firebase.
Private Function ActualizarHistorialMensual(ByRef datos As Variant, ByVal n As Long, _
                                            ByVal dProy As Object, ByVal hoy As Date, _
                                            ByVal kEnProc As Long, ByVal kEspCpe As Long, _
                                            ByVal kEspCli As Long, ByVal kSoloAvz As Long, _
                                            ByVal kPend As Long, _
                                            ByVal curTtmEn As Long, ByVal curTtmRiesgo As Long, _
                                            ByVal curTtmQuem As Long, ByVal curTtmPausa As Long) As Variant
    Dim wsH As Worksheet, ultH As Long, r As Long, i As Long, j As Long, p As Long, q As Long
    Dim curYM As String, ym As String, dSaved As Object, dLive As Object, dAllYM As Object, dIniProv As Object
    Dim rowS() As Variant, a As Variant, v As Variant, dIniF As Variant, dIniProyRow As Variant, dAt As Long, pKeyM As String
    Dim pausaRow As Long, dNetRow As Long
    Dim pInfo As Variant, dIniP As Variant, dFinP As Variant, pausaP As Long, dNetP As Long
    Dim yms() As String, nM As Long, tmpS As String, res() As Variant
    Dim yVal As Long, mVal As Long, fIniM As Date, fFinM As Date, dHabM As Long
    Dim apNorm As Long, sgCpe As Long, totP As Long
    Dim enP As Long, rqCpe As Long, pauCli As Long, sAvz As Long, cartA As Long
    Dim tEn As Long, tRies As Long, tQuem As Long, tPau As Long
    Dim atSum As Long, atCnt As Long, e2Sum As Long, e2Cnt As Long
    Dim k As Variant, esSeg As Boolean, sRow As Variant, c As Long, dProyTipoHm As Object, fasesHm As Variant

    curYM = Format$(hoy, "yyyy-mm")
    Set dProyTipoHm = ConstruirMapaTipoProyecto(datos, n)
    fasesHm = LeerFases()
    Set dSaved = NuevoDic()
    Set dLive = NuevoDic()
    Set dAllYM = NuevoDic()
    Set dIniProv = NuevoDic()
    dAllYM(curYM) = True
    If MES_INICIO_TTM <= curYM Then dAllYM(MES_INICIO_TTM) = True

    ' 0) Mapear primer Inicio fase en bandeja de provisión (pregunta o ejecución) por proyecto
    For j = 1 To n
        If EsFaseBandejaProvision(Txt(datos(j, C_TAREA))) Then
            pKeyM = ClaveProyecto(datos(j, C_ID_SIP), datos(j, C_PROYECTO))
            dIniF = datos(j, C_INICIO)
            If Len(pKeyM) > 0 And VarType(dIniF) = vbDate Then
                If Not dIniProv.Exists(pKeyM) Then
                    dIniProv(pKeyM) = Int(dIniF)
                ElseIf Int(dIniF) < CDate(dIniProv(pKeyM)) Then
                    dIniProv(pKeyM) = Int(dIniF)
                End If
            End If
        End If
    Next

    ' 1) Leer snapshots previos guardados en Historial_Mensual
    If ExisteHoja(HOJA_HIST_MES) Then
        Set wsH = Hoja(HOJA_HIST_MES)
        ultH = UltimaFila(wsH, 1)
        For r = 2 To ultH
            ym = Trim$(Txt(wsH.Cells(r, 1).Value))
            If Len(ym) = 7 And Mid$(ym, 5, 1) = "-" Then
                ReDim rowS(1 To N_COLS_HM)
                For c = 1 To N_COLS_HM
                    rowS(c) = wsH.Cells(r, c).Value
                Next
                dSaved(ym) = rowS
                dAllYM(ym) = True
            End If
        Next
    End If

    ' 2) Agregar producción unificada cerradas conciliables (C), Target por fase y Días en Provisión por mes
    ' dLive(ym) = Array(0:apNorm, 1:segCpe, 2:provSum, 3:provCnt, 4:e2eSum, 5:e2eCnt, 6:closedEnTgt, 7:closedFueraTgt)
    For j = 1 To n
        If EsCerradaDash(datos, j, dProyTipoHm, fasesHm) Then
            v = FechaCierreUnificada(datos, j)
            If VarType(v) = vbDate Then
                ym = Format$(v, "yyyy-mm")
                dAllYM(ym) = True
                If Not dLive.Exists(ym) Then dLive(ym) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&)
                a = dLive(ym)
                esSeg = EsSegCPE(datos, j)
                If esSeg Then a(1) = CLng(a(1)) + 1 Else a(0) = CLng(a(0)) + 1

                pKeyM = ClaveProyecto(datos(j, C_ID_SIP), datos(j, C_PROYECTO))
                pausaRow = CLng(Val(Txt(datos(j, C_DIAS_PAUSA)))): If pausaRow < 0 Then pausaRow = 0

                ' Días en Provisión (desde caída de pregunta / 1ra fase en Provisión -> cierre)
                dIniF = Empty
                If Len(pKeyM) > 0 And dIniProv.Exists(pKeyM) Then
                    dIniF = dIniProv(pKeyM)
                Else
                    dIniF = FechaInicioFaseTarget(datos, j)
                End If
                If VarType(dIniF) = vbDate Then
                    dAt = DiasHabilesEntre(Int(dIniF), Int(v)) - pausaRow
                    If dAt < 0 Then dAt = 0
                    a(2) = CLng(a(2)) + dAt
                    a(3) = CLng(a(3)) + 1
                End If

                ' Control Target real de actividades cerradas (SOLO fases de ejecución; no preguntas)
                Dim slaLimH As Long
                slaLimH = TargetDiasFase(Txt(datos(j, C_TAREA)), Txt(datos(j, C_TIPO)))
                dIniProyRow = FechaInicioFaseTarget(datos, j)
                If slaLimH > 0 And VarType(dIniProyRow) = vbDate And Txt(datos(j, C_BANDEJA)) <> B_AVANZAR Then
                    dNetRow = DiasHabilesEntre(Int(dIniProyRow), Int(v)) - pausaRow
                    If dNetRow < 0 Then dNetRow = 0
                    If dNetRow < slaLimH Then
                        a(6) = CLng(a(6)) + 1
                    Else
                        a(7) = CLng(a(7)) + 1
                    End If
                End If
                dLive(ym) = a
            End If
        End If
    Next

    ' 3) Mantener referencia E2E real por proyecto cerrado
    For Each k In dProy.Keys
        pInfo = dProy(k)
        dIniP = pInfo(0)
        If VarType(dIniP) = vbDate Then
            pausaP = CLng(pInfo(1))
            If Not CBool(pInfo(2)) And Not CBool(pInfo(3)) And CBool(pInfo(4)) Then
                dFinP = pInfo(5)
                If VarType(dFinP) <> vbDate Then dFinP = hoy
                ym = Format$(dFinP, "yyyy-mm")
                dAllYM(ym) = True
                If Not dLive.Exists(ym) Then dLive(ym) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&)
                a = dLive(ym)
                dNetP = DiasHabilesEntre(Int(dIniP), Int(dFinP)) - pausaP
                If dNetP < 0 Then dNetP = 0
                a(4) = CLng(a(4)) + dNetP
                a(5) = CLng(a(5)) + 1
                dLive(ym) = a
            End If
        End If
    Next

    ' 4) Ordenar todos los meses cronológicamente
    nM = dAllYM.Count
    If nM = 0 Then Exit Function
    ReDim yms(0 To nM - 1)
    i = 0
    For Each k In dAllYM.Keys
        yms(i) = CStr(k)
        i = i + 1
    Next
    For p = 0 To nM - 2
        For q = p + 1 To nM - 1
            If yms(q) < yms(p) Then
                tmpS = yms(p): yms(p) = yms(q): yms(q) = tmpS
            End If
        Next
    Next

    ' 5) Consolidar filas (col 11 = Cerradas En Target, col 12 = 0, col 13 = Cerradas Fuera de Target, col 15..16 = Días Prov.)
    ReDim res(0 To nM - 1)
    For p = 0 To nM - 1
        ym = yms(p)
        yVal = CLng(Left$(ym, 4))
        mVal = CLng(Right$(ym, 2))
        fIniM = DateSerial(yVal, mVal, 1)
        If ym = curYM Then fFinM = hoy Else fFinM = DateSerial(yVal, mVal + 1, 0)
        dHabM = DiasHabilesMes(fIniM, fFinM)
        If dHabM < 1 Then dHabM = 1

        If dLive.Exists(ym) Then
            a = dLive(ym)
            apNorm = CLng(a(0)): sgCpe = CLng(a(1))
            atSum = CLng(a(2)): atCnt = CLng(a(3))
            e2Sum = CLng(a(4)): e2Cnt = CLng(a(5))
            tEn = CLng(a(6)): tRies = 0: tQuem = CLng(a(7))
        Else
            apNorm = 0: sgCpe = 0: atSum = 0: atCnt = 0: e2Sum = 0: e2Cnt = 0: tEn = 0: tRies = 0: tQuem = 0
        End If
        totP = apNorm + sgCpe

        If ym = curYM Then
            enP = kEnProc: rqCpe = kEspCpe: pauCli = kEspCli: sAvz = kSoloAvz: cartA = kPend
            tPau = kEspCli
        Else
            If dSaved.Exists(ym) Then
                sRow = dSaved(ym)
                enP = CLng(Val(Txt(sRow(6))))
                rqCpe = CLng(Val(Txt(sRow(7))))
                pauCli = CLng(Val(Txt(sRow(8))))
                sAvz = CLng(Val(Txt(sRow(9))))
                cartA = CLng(Val(Txt(sRow(10))))
                tPau = pauCli
            Else
                enP = 0: rqCpe = 0: pauCli = 0: sAvz = 0: cartA = 0: tPau = 0
            End If
        End If

        res(p) = Array(ym, apNorm, sgCpe, totP, dHabM, enP, rqCpe, pauCli, sAvz, cartA, _
                       tEn, tRies, tQuem, tPau, atSum, atCnt, e2Sum, e2Cnt, Now)
    Next

    If ExisteHoja(HOJA_HIST_MES) Then
        Set wsH = Hoja(HOJA_HIST_MES)
        ultH = UltimaFila(wsH, 1)
        If ultH >= 2 Then wsH.Range(wsH.Cells(2, 1), wsH.Cells(ultH, N_COLS_HM)).ClearContents
        wsH.Range(wsH.Cells(2, 1), wsH.Cells(nM + 1, 1)).NumberFormat = "@"
        For p = 0 To nM - 1
            wsH.Cells(p + 2, 1).Resize(1, N_COLS_HM).Value = res(p)
        Next
        wsH.Range(wsH.Cells(2, N_COLS_HM), wsH.Cells(nM + 1, N_COLS_HM)).NumberFormat = "dd/mm/yyyy hh:mm"
    End If

    ActualizarHistorialMensual = res
End Function

'==============================================================================
'  CONCILIACIÓN MENSUAL Y CONTROL DE ACTIVIDADES CORE (V47)
'==============================================================================

Public Sub BotonConcDia(): CambiarPeriodoConciliacion "DIA": End Sub
Public Sub BotonConcMesAct(): CambiarPeriodoConciliacion "MES_ACT": End Sub
Public Sub BotonConcMesAnt(): CambiarPeriodoConciliacion "MES_ANT": End Sub
Public Sub BotonConcAnio(): CambiarPeriodoConciliacion "ANIO": End Sub
Public Sub BotonConcTodo(): CambiarPeriodoConciliacion "TODO": End Sub
Public Sub BotonConcVistaAmbos(): CambiarVistaConciliacion "AMBOS": End Sub
Public Sub BotonConcVistaCerrados(): CambiarVistaConciliacion "CERRADOS": End Sub
Public Sub BotonConcVistaAbiertos(): CambiarVistaConciliacion "ABIERTOS": End Sub

Private Sub CambiarPeriodoConciliacion(ByVal modo As String)
    Dim ev As Boolean
    IniciarEventos
    If Not ExisteHoja(HOJA_CONCILIACION) Then
        RefrescarTodo
        Exit Sub
    End If
    ev = EventosOff()
    Hoja(HOJA_CONCILIACION).Cells(1, COL_ESTADO_1).Value = modo
    Application.EnableEvents = ev
    RefrescarConciliacionSolo
End Sub

Private Sub CambiarVistaConciliacion(ByVal vista As String)
    Dim ev As Boolean
    IniciarEventos
    If Not ExisteHoja(HOJA_CONCILIACION) Then
        RefrescarTodo
        Exit Sub
    End If
    ev = EventosOff()
    Hoja(HOJA_CONCILIACION).Cells(1, COL_ESTADO_2).Value = vista
    Application.EnableEvents = ev
    RefrescarConciliacionSolo
End Sub

Private Sub RefrescarConciliacionSolo()
    Dim datos As Variant, n As Long, ev As Boolean, su As Boolean, calcPrev As XlCalculation
    If Not ExisteHoja(HOJA_BD) Then Exit Sub
    ev = EventosOff()
    su = Application.ScreenUpdating
    calcPrev = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo SalirC
    datos = LeerBD(n)
    ActualizarConciliacion datos, n
SalirC:
    On Error Resume Next
    If Not mInstalando Then
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    Else
        Application.Calculation = calcPrev
        Application.ScreenUpdating = su
        Application.EnableEvents = ev
    End If
    On Error GoTo 0
End Sub

Private Function ModoConciliacion() As String
    Dim m As String
    If ExisteHoja(HOJA_CONCILIACION) Then m = UCase$(Trim$(Txt(Hoja(HOJA_CONCILIACION).Cells(1, COL_ESTADO_1).Value)))
    If m <> "DIA" And m <> "MES_ACT" And m <> "MES_ANT" And m <> "ANIO" And m <> "TODO" Then m = "MES_ACT"
    ModoConciliacion = m
End Function

Private Function VistaConciliacion() As String
    Dim v As String
    If ExisteHoja(HOJA_CONCILIACION) Then v = UCase$(Trim$(Txt(Hoja(HOJA_CONCILIACION).Cells(1, COL_ESTADO_2).Value)))
    If v <> "AMBOS" And v <> "CERRADOS" And v <> "ABIERTOS" Then v = "AMBOS"
    VistaConciliacion = v
End Function

Private Function LabelPeriodoConciliacion(ByVal modo As String) As String
    Dim dtRef As Date
    Select Case modo
        Case "DIA"
            LabelPeriodoConciliacion = "Hoy (" & Format$(Date, "dd/mm/yyyy") & ")"
        Case "MES_ANT"
            dtRef = DateSerial(Year(Date), Month(Date) - 1, 1)
            LabelPeriodoConciliacion = Application.WorksheetFunction.Proper(NombreMes(dtRef))
        Case "ANIO"
            LabelPeriodoConciliacion = "Año " & Year(Date)
        Case "TODO"
            LabelPeriodoConciliacion = "Todo el historial"
        Case Else
            dtRef = DateSerial(Year(Date), Month(Date), 1)
            LabelPeriodoConciliacion = Application.WorksheetFunction.Proper(NombreMes(dtRef))
    End Select
End Function

Private Function CumplePeriodoConciliacion(ByVal dtRef As Variant, ByVal modo As String) As Boolean
    Dim dtAnt As Date
    If modo = "TODO" Then
        CumplePeriodoConciliacion = True
        Exit Function
    End If
    If VarType(dtRef) <> vbDate Then Exit Function
    Select Case modo
        Case "DIA"
            CumplePeriodoConciliacion = (Int(dtRef) = Date)
        Case "MES_ANT"
            dtAnt = DateSerial(Year(Date), Month(Date) - 1, 1)
            CumplePeriodoConciliacion = (Year(dtRef) = Year(dtAnt) And Month(dtRef) = Month(dtAnt))
        Case "ANIO"
            CumplePeriodoConciliacion = (Year(dtRef) = Year(Date))
        Case Else
            CumplePeriodoConciliacion = (Year(dtRef) = Year(Date) And Month(dtRef) = Month(Date))
    End Select
End Function

Private Function FechaCierreConciliacion(ByRef datos As Variant, ByVal i As Long) As Variant
    FechaCierreConciliacion = FechaCierreUnificada(datos, i)
End Function

Private Function EsCargaProyectoInstalacion(ByVal valTxt As String) As Boolean
    Dim s As String
    s = SinAcentos(LCase$(Trim$(Replace(valTxt, ChrW(160), " "))))
    If InStr(1, s, "instalacion", vbBinaryCompare) > 0 Then
        EsCargaProyectoInstalacion = True
    ElseIf Left$(s, 2) = "si" And InStr(1, s, "proyecto", vbBinaryCompare) > 0 Then
        EsCargaProyectoInstalacion = True
    End If
End Function

Private Function DepurarDuplicadosActManual() As Long
    Dim wsMan As Worksheet, ult As Long, r As Long, idM As String
    Dim dBestRow As Object, dBestTs As Object, tsCur As Variant, tsPrev As Variant
    Dim delRows() As Long, nDel As Long, tomar As Boolean, prevRow As Long
    If Not ExisteHoja(HOJA_ACT_MAN) Then Exit Function
    Set wsMan = Hoja(HOJA_ACT_MAN)
    ult = UltimaFilaActManual(wsMan)
    If ult < FILA_ACT_MAN Then Exit Function
    Set dBestRow = NuevoDic()
    Set dBestTs = NuevoDic()
    For r = FILA_ACT_MAN To ult
        idM = UCase$(Trim$(Txt(wsMan.Cells(r, CM_ID).Value)))
        If Len(idM) > 0 Then
            tsCur = LeerFechaHoraCelda(wsMan.Cells(r, CM_ACTUALIZ).Value)
            If Not dBestRow.Exists(idM) Then
                dBestRow(idM) = r
                dBestTs(idM) = tsCur
            Else
                tomar = False
                tsPrev = dBestTs(idM)
                If VarType(tsCur) = vbDate And VarType(tsPrev) = vbDate Then
                    If CDbl(tsCur) >= CDbl(tsPrev) Then tomar = True
                ElseIf VarType(tsCur) = vbDate And VarType(tsPrev) <> vbDate Then
                    tomar = True
                End If
                If tomar Then
                    dBestRow(idM) = r
                    dBestTs(idM) = tsCur
                End If
            End If
        End If
    Next
    ReDim delRows(1 To ult - FILA_ACT_MAN + 1)
    For r = FILA_ACT_MAN To ult
        idM = UCase$(Trim$(Txt(wsMan.Cells(r, CM_ID).Value)))
        If Len(idM) > 0 Then
            prevRow = CLng(dBestRow(idM))
            If r <> prevRow Then
                nDel = nDel + 1
                delRows(nDel) = r
            End If
        End If
    Next
    If nDel > 0 Then
        EliminarFilasEnLote wsMan, delRows, nDel
        mCambiosNube = True
        DepurarDuplicadosActManual = nDel
    End If
End Function

Private Sub LeerManualesCobrables(ByRef outRows() As Variant, ByRef outCnt As Long)
    Dim wsMan As Worksheet, ult As Long, r As Long, dSeen As Object, idM As String
    Dim cobroNorm As String, estNorm As String, tNom As String, enc As String
    Dim vFec As Variant, dtF As Variant, ym As String, pts As Double
    outCnt = 0
    If Not ExisteHoja(HOJA_ACT_MAN) Then Exit Sub
    Set wsMan = Hoja(HOJA_ACT_MAN)
    ult = UltimaFilaActManual(wsMan)
    If ult < FILA_ACT_MAN Then Exit Sub
    Set dSeen = NuevoDic()
    ReDim outRows(1 To ult - FILA_ACT_MAN + 1)
    For r = ult To FILA_ACT_MAN Step -1
        If FilaActManualConDatos(wsMan, r) Then
            idM = UCase$(Trim$(Txt(wsMan.Cells(r, CM_ID).Value)))
            If Len(idM) = 0 Then idM = "ROW_" & CStr(r)
            If Not dSeen.Exists(idM) Then
                dSeen(idM) = True
                cobroNorm = SinAcentos(LCase$(Trim$(Txt(wsMan.Cells(r, CM_COBRO).Value))))
                estNorm = SinAcentos(LCase$(Trim$(Txt(wsMan.Cells(r, CM_ESTADO).Value))))
                If cobroNorm = "cobro manual" And estNorm = "completada" And _
                   Not EsCargaProyectoInstalacion(Txt(wsMan.Cells(r, CM_CARGA_PROY).Value)) Then
                    tNom = Trim$(Txt(wsMan.Cells(r, CM_TAREA).Value))
                    If Len(tNom) = 0 Then tNom = "Actividad manual"
                    enc = Trim$(Txt(wsMan.Cells(r, CM_ASIG).Value))
                    If Len(enc) = 0 Then enc = "(en blanco)"
                    vFec = LeerFechaHoraCelda(wsMan.Cells(r, CM_FECHA).Value)
                    If VarType(vFec) = vbDate Then
                        dtF = Int(vFec)
                        ym = Format$(dtF, "yyyy-mm")
                    Else
                        dtF = Empty
                        ym = ""
                    End If
                    pts = ValorTareaManualConciliacion(tNom)
                    outCnt = outCnt + 1
                    outRows(outCnt) = Array( _
                        Trim$(Txt(wsMan.Cells(r, CM_PROY).Value)), _
                        tNom, _
                        enc, _
                        dtF, _
                        ym, _
                        Trim$(Txt(wsMan.Cells(r, CM_CLIENTE).Value)), _
                        Trim$(Txt(wsMan.Cells(r, CM_SERVICIO).Value)), _
                        Trim$(Txt(wsMan.Cells(r, CM_REGION).Value)), _
                        pts, _
                        Trim$(Txt(wsMan.Cells(r, CM_COMENT).Value)))
                End If
            End If
        End If
    Next
End Sub

Private Sub LeerManualesDescuento(ByRef outRows() As Variant, ByRef outCnt As Long)
    Dim emptyDatos As Variant
    EvaluarManualesDescuento emptyDatos, 0, Nothing, Empty, outRows, outCnt
End Sub

Private Function ConstruirMapaCerradasConciliables(ByRef datos As Variant, ByVal n As Long, _
                                                   ByVal dProyTipo As Object, ByVal fases As Variant) As Object
    Dim d As Object, i As Long, tNom As String, pKey As String, kSig As String
    Dim dtC As Variant, ym As String, enc As String, idxC As Long, valF As Double
    Set d = NuevoDic()
    If n <= 0 Then
        Set ConstruirMapaCerradasConciliables = d
        Exit Function
    End If
    For i = 1 To n
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            If EsCerradaConciliable(datos, i, dProyTipo, fases) Then
                tNom = Txt(datos(i, C_TAREA))
                pKey = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
                If Len(pKey) = 0 Then pKey = UCase$(Trim$(Txt(datos(i, C_PROYECTO))))
                kSig = UCase$(pKey & "|" & Esqueleto(NormalizarTareaOficial(tNom)))
                If Len(pKey) > 0 And Not d.Exists(kSig) Then
                    dtC = FechaCierreConciliacion(datos, i)
                    If VarType(dtC) = vbDate Then ym = Format$(dtC, "yyyy-mm") Else ym = ""
                    enc = Trim$(Txt(datos(i, C_ENCARGADO)))
                    If Len(enc) = 0 Then enc = "(en blanco)"
                    idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(i, C_TIPO)), dProyTipo, pKey)
                    valF = ValorActividadConciliacion(IIf(idxC = 4, TAREA_DESINC_OFICIAL, tNom))
                    d(kSig) = Array(dtC, ym, enc, valF, i)
                End If
            End If
        End If
    Next
    Set ConstruirMapaCerradasConciliables = d
End Function

' Opción A: solo descuenta "No cobrar en conciliación" cuando esa fase ya cerró en SIP+ y entró en EsCerradaConciliable.
Private Sub EvaluarManualesDescuento(ByRef datos As Variant, ByVal n As Long, _
                                     ByVal dProyTipo As Object, ByVal fases As Variant, _
                                     ByRef outRows() As Variant, ByRef outCnt As Long)
    Dim wsMan As Worksheet, ult As Long, r As Long, dSeen As Object, idM As String
    Dim cobroNorm As String, estNorm As String, proyM As String, pkM As String, kSig As String
    Dim tNom As String, enc As String, vFec As Variant, dtF As Variant, ym As String, pts As Double
    Dim dCerrConc As Object, dUsedMatch As Object, hit As Variant, aplicaDesc As Boolean, estTxt As String
    outCnt = 0
    If Not ExisteHoja(HOJA_ACT_MAN) Then Exit Sub
    Set wsMan = Hoja(HOJA_ACT_MAN)
    ult = UltimaFilaActManual(wsMan)
    If ult < FILA_ACT_MAN Then Exit Sub
    Set dCerrConc = ConstruirMapaCerradasConciliables(datos, n, dProyTipo, fases)
    Set dUsedMatch = NuevoDic()
    Set dSeen = NuevoDic()
    ReDim outRows(1 To ult - FILA_ACT_MAN + 1)
    For r = ult To FILA_ACT_MAN Step -1
        If FilaActManualConDatos(wsMan, r) Then
            idM = UCase$(Trim$(Txt(wsMan.Cells(r, CM_ID).Value)))
            If Len(idM) = 0 Then idM = "ROW_" & CStr(r)
            If Not dSeen.Exists(idM) Then
                dSeen(idM) = True
                cobroNorm = SinAcentos(LCase$(Trim$(Txt(wsMan.Cells(r, CM_COBRO).Value))))
                estNorm = SinAcentos(LCase$(Trim$(Txt(wsMan.Cells(r, CM_ESTADO).Value))))
                If InStr(1, cobroNorm, "no cobrar", vbBinaryCompare) > 0 And estNorm <> "descartada" Then
                    proyM = Trim$(Txt(wsMan.Cells(r, CM_PROY).Value))
                    tNom = Trim$(Txt(wsMan.Cells(r, CM_TAREA).Value))
                    If Len(tNom) = 0 Then tNom = "Actividad manual"
                    enc = Trim$(Txt(wsMan.Cells(r, CM_ASIG).Value))
                    If Len(enc) = 0 Then enc = "(en blanco)"
                    vFec = LeerFechaHoraCelda(wsMan.Cells(r, CM_FECHA).Value)
                    If VarType(vFec) = vbDate Then
                        dtF = Int(vFec)
                        ym = Format$(dtF, "yyyy-mm")
                    Else
                        dtF = Empty
                        ym = ""
                    End If
                    aplicaDesc = False
                    pts = 0#
                    estTxt = "Ya excluida (0 pts)"
                    pkM = ClaveProyecto("", proyM)
                    If Len(pkM) = 0 Then pkM = UCase$(proyM)
                    If Len(pkM) > 0 Then
                        kSig = UCase$(pkM & "|" & Esqueleto(NormalizarTareaOficial(tNom)))
                        If dCerrConc.Exists(kSig) And Not dUsedMatch.Exists(kSig) Then
                            hit = dCerrConc(kSig)
                            dUsedMatch(kSig) = True
                            aplicaDesc = True
                            dtF = hit(0)
                            ym = CStr(hit(1))
                            enc = CStr(hit(2))
                            pts = CDbl(hit(3))
                            estTxt = "Aplicado (Cerrado SIP+)"
                        End If
                    End If
                    outCnt = outCnt + 1
                    outRows(outCnt) = Array( _
                        proyM, _
                        tNom, _
                        enc, _
                        dtF, _
                        ym, _
                        Trim$(Txt(wsMan.Cells(r, CM_CLIENTE).Value)), _
                        Trim$(Txt(wsMan.Cells(r, CM_SERVICIO).Value)), _
                        Trim$(Txt(wsMan.Cells(r, CM_REGION).Value)), _
                        pts, _
                        Trim$(Txt(wsMan.Cells(r, CM_COMENT).Value)), _
                        aplicaDesc, _
                        estTxt)
                End If
            End If
        End If
    Next
End Sub

Private Function ValorActividadConciliacion(ByVal tarea As String) As Double
    Dim wsCfg As Worksheet, r As Long, vNum As Double, tCfg As String, esqT As String, defVal As Double
    If EsFaseEjecucionProvision(tarea) Then
        defVal = 3#
    ElseIf EsFaseConfiguraCPE(tarea) Then
        defVal = 3#
    ElseIf EsFaseActualizarBDD(tarea) Then
        defVal = 2#
    Else
        defVal = 1#
    End If
    ValorActividadConciliacion = defVal
    If Not ExisteHoja(HOJA_CONFIG) Then Exit Function
    Set wsCfg = Hoja(HOJA_CONFIG)
    esqT = Esqueleto(tarea)
    For r = 2 To 10
        tCfg = Trim$(Txt(wsCfg.Cells(r, 24).Value))
        If Len(tCfg) > 0 Then
            If Esqueleto(tCfg) = esqT Or _
               (EsFaseAnalisisAcceso(tarea) And EsFaseAnalisisAcceso(tCfg)) Or _
               (EsFaseEjecucionProvision(tarea) And EsFaseEjecucionProvision(tCfg)) Or _
               (EsFaseConfiguraCPE(tarea) And EsFaseConfiguraCPE(tCfg)) Or _
               (EsFaseConfigurarRouterCP(tarea) And EsFaseConfigurarRouterCP(tCfg)) Or _
               ((EsFaseDesincRecursos(tarea) Or EsFaseDesincRedReing(tarea)) And EsFaseDesincRecursos(tCfg)) Or _
               (EsFaseActualizarBDD(tarea) And EsFaseActualizarBDD(tCfg)) Then
                vNum = Val(Replace(Trim$(Txt(wsCfg.Cells(r, 25).Value)), ",", "."))
                If vNum > 0 Then ValorActividadConciliacion = vNum
                Exit Function
            End If
        End If
    Next
End Function

' V61: El ATP se mantiene como requisito operativo y de monitoreo, pero ya NO suma actividades en Conciliación.
Private Function ValorATPConciliacion() As Double
    ValorATPConciliacion = 0#
End Function

Private Function ValorManualOtraConciliacion() As Double
    Dim wsCfg As Worksheet, vNum As Double, r As Long
    ValorManualOtraConciliacion = 1#
    If Not ExisteHoja(HOJA_CONFIG) Then Exit Function
    Set wsCfg = Hoja(HOJA_CONFIG)
    For r = 2 To 10
        If InStr(1, SinAcentos(LCase$(Trim$(Txt(wsCfg.Cells(r, 24).Value)))), "manual", vbBinaryCompare) > 0 Then
            If IsNumeric(wsCfg.Cells(r, 25).Value) And Len(Trim$(Txt(wsCfg.Cells(r, 25).Value))) > 0 Then
                vNum = Val(Replace(Trim$(Txt(wsCfg.Cells(r, 25).Value)), ",", "."))
                If vNum >= 0 Then ValorManualOtraConciliacion = vNum
            End If
            Exit Function
        End If
    Next
End Function

Private Function ValorTareaManualConciliacion(ByVal tarea As String) As Double
    Dim esqT As String
    esqT = Esqueleto(tarea)
    If EsFaseEjecucionProvision(tarea) Then
        ValorTareaManualConciliacion = ValorActividadConciliacion(TAREA_EJECUCION_OFICIAL)
    ElseIf EsFaseAnalisisAcceso(tarea) Then
        ValorTareaManualConciliacion = ValorActividadConciliacion(TAREA_ANALISIS_OFICIAL)
    ElseIf EsFaseConfiguraCPE(tarea) Then
        ValorTareaManualConciliacion = ValorActividadConciliacion(TAREA_CONFIG_CPE_OFICIAL)
    ElseIf EsFaseConfigurarRouterCP(tarea) Then
        ValorTareaManualConciliacion = ValorActividadConciliacion(TAREA_CONFIG_ROUTER_OFICIAL)
    ElseIf EsFaseDesincRecursos(tarea) Then
        ValorTareaManualConciliacion = ValorActividadConciliacion(TAREA_DESINC_OFICIAL)
    ElseIf EsFaseActualizarBDD(tarea) Then
        ValorTareaManualConciliacion = ValorActividadConciliacion(TAREA_ACT_BDD_OFICIAL)
    ElseIf esqT = "atp" Then
        ValorTareaManualConciliacion = ValorATPConciliacion()
    Else
        ValorTareaManualConciliacion = ValorManualOtraConciliacion()
    End If
End Function

Private Function MesCierreEfectivo(ByRef datos As Variant, ByVal i As Long) As String
    Dim vF As Variant
    vF = datos(i, C_FIN_PROY)
    If VarType(vF) <> vbDate Then vF = FechaCierreEfectiva(datos, i)
    If VarType(vF) = vbDate Then MesCierreEfectivo = Format$(vF, "yyyy-mm")
End Function

Private Function EstadoTiempoConciliacion(ByRef datos As Variant, ByVal i As Long, ByVal esCerrada As Boolean) As String
    Dim vIni As Variant, vFin As Variant, pausa As Long, dNet As Long, slaLim As Long
    If Not esCerrada And Txt(datos(i, C_BANDEJA)) = B_ESPERA Then
        EstadoTiempoConciliacion = "En espera"
        Exit Function
    End If
    slaLim = TargetDiasFase(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)))
    If slaLim <= 0 Then
        EstadoTiempoConciliacion = "(en blanco)"
        Exit Function
    End If
    vIni = FechaInicioFaseTarget(datos, i)
    If VarType(vIni) <> vbDate Then
        EstadoTiempoConciliacion = "(en blanco)"
        Exit Function
    End If
    If esCerrada Then
        vFin = FechaCierreUnificada(datos, i)
        If VarType(vFin) <> vbDate Then
            EstadoTiempoConciliacion = "(en blanco)"
            Exit Function
        End If
    Else
        vFin = Date
    End If
    pausa = CLng(Val(Txt(datos(i, C_DIAS_PAUSA))))
    If pausa < 0 Then pausa = 0
    dNet = DiasHabilesEntre(Int(vIni), Int(vFin)) - pausa
    If dNet < 0 Then dNet = 0
    If dNet < slaLim Then
        EstadoTiempoConciliacion = "En Target"
    Else
        EstadoTiempoConciliacion = "Fuera Target"
    End If
End Function

Public Sub BotonExportarConciliacion()
    Dim wsSrc As Worksheet, ruta As Variant, sugerido As String, carp As String
    Dim wbNew As Workbook, wsExp As Worksheet, i As Long, ev As Boolean, su As Boolean
    IniciarEventos
    If Not ExisteHoja(HOJA_CONCILIACION) Then RefrescarTodo
    If Not ExisteHoja(HOJA_CONCILIACION) Then Exit Sub
    RefrescarConciliacionSolo
    Set wsSrc = Hoja(HOJA_CONCILIACION)
    carp = RutaCarpetaLocal()
    If Len(carp) > 0 Then
        If Right$(carp, 1) <> "\" Then carp = carp & "\"
    End If
    sugerido = carp & "Conciliacion_Provision_" & Format$(Date, "yyyy-mm-dd") & ".xlsx"
    ruta = Application.GetSaveAsFilename(InitialFileName:=sugerido, _
                                         FileFilter:="Libro de Excel (*.xlsx), *.xlsx", _
                                         Title:="Exportar Conciliación (.xlsx)")
    If VarType(ruta) = vbBoolean Then Exit Sub

    ev = EventosOff()
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo FalloExp
    wsSrc.Copy
    Set wbNew = ActiveWorkbook
    Set wsExp = wbNew.Worksheets(1)
    wsExp.Name = "Conciliación"
    For i = wsExp.Shapes.Count To 1 Step -1
        If Left$(wsExp.Shapes(i).Name, 4) = "btn_" Then wsExp.Shapes(i).Delete
    Next
    wsExp.Columns(COL_ESTADO_1).ClearContents
    wsExp.Columns(COL_ESTADO_2).ClearContents
    Application.DisplayAlerts = False
    wbNew.SaveAs Filename:=CStr(ruta), FileFormat:=51
    Application.DisplayAlerts = True
    wbNew.Close SaveChanges:=False
    Application.ScreenUpdating = su
    Application.EnableEvents = ev
    MsgBox "Conciliación exportada correctamente:" & vbCrLf & CStr(ruta), vbInformation, "Exportar Conciliación"
    Exit Sub
FalloExp:
    On Error Resume Next
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = su
    Application.EnableEvents = ev
    MsgBox "No se pudo exportar la conciliación: " & Err.Description, vbExclamation, "Exportar Conciliación"
End Sub

Private Sub PrepararConciliacion(ByVal ws As Worksheet)
    Dim previa As Object, x As Double, anchos As Variant, j As Long
    BorrarBotones ws
    ws.Cells.UnMerge
    ws.Cells.FormatConditions.Delete
    ws.Cells.Clear
    ws.Columns.Hidden = False
    ws.Cells.Font.Name = "Segoe UI"

    ws.Columns("A").ColumnWidth = 2.5
    anchos = Array(32, 22, 18, 16, 18, 16, 16, 18, 16, 14, 14, 14, 12, 18, 16, 12, 12, 12, 18)
    For j = 0 To UBound(anchos)
        ws.Columns(2 + j).ColumnWidth = anchos(j)
    Next
    ws.Range(ws.Columns(COL_ESTADO_1), ws.Columns(COL_AUX + 8)).Hidden = True

    With ws.Range("B1")
        .Value = "Conciliación Provisión · Global Mensual + Ponderación Core + Manuales/ATP"
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = RGB(27, 54, 93)
    End With
    With ws.Range("B3")
        .Font.Size = 9
        .Font.Italic = True
        .Font.Color = RGB(110, 118, 129)
    End With
    ws.Rows(1).RowHeight = 30
    ws.Rows(2).RowHeight = 30
    ws.Rows(3).RowHeight = 20
    ws.Rows(4).RowHeight = 8

    x = ws.Range("B2").Left + 2
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 72, "Hoy (Día)", "BotonConcDia", 24, "NEUTRAL", "btn_conc_dia")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 84, "Mes actual", "BotonConcMesAct", 24, "PRIMARY", "btn_conc_mesact")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 88, "Mes anterior", "BotonConcMesAnt", 24, "NEUTRAL", "btn_conc_mesant")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 78, "Año actual", "BotonConcAnio", 24, "NEUTRAL", "btn_conc_anio")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 62, "Todo", "BotonConcTodo", 24, "NEUTRAL", "btn_conc_todo")
    x = x + 8
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 102, "Exportar (.xlsx)", "BotonExportarConciliacion", 24, "SUCCESS", "btn_conc_exp")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 78, "Dashboard", "IrADashboard", 24, "ACCENT", "btn_rsl_dash")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 3, 74, "Actualizar", "BotonActualizar", 24, "NEUTRAL", "btn_rsl_act")

    On Error Resume Next
    Set previa = ActiveSheet
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    With ActiveWindow
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = 3
        .FreezePanes = True
    End With
    If Not previa Is Nothing Then previa.Activate
    On Error GoTo 0
End Sub

Private Sub ConcEncabezadoTabla(ByVal ws As Worksheet, ByVal fila As Long, ByVal c1 As Long, ByVal titulos As Variant)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c1 + UBound(titulos)))
    rng.Value = titulos
    With rng
        .Font.Name = "Segoe UI"
        .Font.Bold = True
        .Font.Size = 8.5
        .Font.Color = vbWhite
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Interior.Color = RGB(27, 54, 93)
    End With
    ws.Cells(fila, c1).HorizontalAlignment = xlLeft
    ws.Cells(fila, c1).IndentLevel = 1
    ws.Rows(fila).RowHeight = 26
End Sub

Private Sub ConcFilaTabla(ByVal ws As Worksheet, ByVal fila As Long, ByVal c1 As Long, ByVal c2 As Long, _
                          ByVal valores As Variant, Optional ByVal esTotal As Boolean = False)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c2))
    rng.Value = valores
    With rng
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Color = RGB(38, 38, 38)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        If esTotal Then
            .Font.Bold = True
            .Interior.Color = RGB(230, 238, 248)
            .Font.Color = RGB(27, 54, 93)
            With .Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlMedium
                .Color = RGB(27, 54, 93)
            End With
            With .Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlMedium
                .Color = RGB(27, 54, 93)
            End With
        Else
            If fila Mod 2 = 0 Then .Interior.Color = RGB(248, 250, 252)
            With .Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlHairline
                .Color = RGB(217, 224, 232)
            End With
        End If
    End With
    ws.Cells(fila, c1).HorizontalAlignment = xlLeft
    ws.Cells(fila, c1).IndentLevel = 1
    ws.Rows(fila).RowHeight = IIf(esTotal, 24, 21)
End Sub

Private Function IndiceCoreConciliacion(ByVal tarea As String) As Long
    If EsFaseAnalisisAcceso(tarea) Then
        IndiceCoreConciliacion = 0
    ElseIf EsFaseEjecucionProvision(tarea) Then
        IndiceCoreConciliacion = 1
    ElseIf EsFaseConfiguraCPE(tarea) Then
        IndiceCoreConciliacion = 2
    ElseIf EsFaseConfigurarRouterCP(tarea) Then
        IndiceCoreConciliacion = 3
    ElseIf EsFaseDesincRecursos(tarea) Then
        IndiceCoreConciliacion = 4
    ElseIf EsFaseActualizarBDD(tarea) Then
        IndiceCoreConciliacion = 5
    Else
        IndiceCoreConciliacion = -1
    End If
End Function

Private Function ConstruirMapaTipoProyecto(ByRef datos As Variant, ByVal n As Long) As Object
    Dim d As Object, i As Long, pk As String, tp As String
    Set d = NuevoDic()
    For i = 1 To n
        pk = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
        tp = Trim$(Txt(datos(i, C_TIPO)))
        If Len(pk) > 0 And Len(tp) > 0 Then
            If Not d.Exists(pk) Then
                d(pk) = tp
            ElseIf EsTipoReingenieria(tp) Then
                d(pk) = tp
            End If
        End If
    Next
    Set ConstruirMapaTipoProyecto = d
End Function

Private Function IndiceCoreConciliacionProy(ByVal tarea As String, ByVal tipoFila As String, _
                                            ByVal dProyTipo As Object, ByVal pKey As String) As Long
    Dim idx As Long, tipoEff As String
    idx = IndiceCoreConciliacion(tarea)
    If idx >= 0 And idx <> 4 Then
        IndiceCoreConciliacionProy = idx
        Exit Function
    End If
    tipoEff = Trim$(tipoFila)
    If Not EsTipoReingenieria(tipoEff) And Not dProyTipo Is Nothing And Len(pKey) > 0 Then
        If dProyTipo.Exists(pKey) Then tipoEff = CStr(dProyTipo(pKey))
    End If
    If idx = 4 Then
        If Len(tipoEff) = 0 Or EsTipoReingenieria(tipoEff) Then
            IndiceCoreConciliacionProy = 4
        Else
            IndiceCoreConciliacionProy = -1
        End If
    ElseIf EsFaseDesincRedReing(tarea) And EsTipoReingenieria(tipoEff) Then
        IndiceCoreConciliacionProy = 4
    Else
        IndiceCoreConciliacionProy = -1
    End If
End Function

Private Function PrioridadFilaATP(ByVal idxC As Long, ByVal tieneEnc As Boolean) As Long
    Dim p As Long
    Select Case idxC
        Case 1: p = 50   ' Ejecucion Provision (máxima prioridad para ATP +2 pts)
        Case 2: p = 40   ' Configura CPE
        Case 3: p = 30   ' Configurar Router CP
        Case 0: p = 20   ' Analisis Provision Acceso
        Case 5: p = 15   ' Actualizar BDD, Plantilla Flotante y Diagrama del Servicio
        Case 4: p = 10   ' Desinscorporacion de los Recursos Anteriores
        Case Else: p = 0
    End Select
    If tieneEnc Then p = p + 1
    PrioridadFilaATP = p
End Function

' Renderiza en la hoja "Conciliación" la vista V50: Global Mensual primero + KPIs Target/Manuales + Ponderación Core (5 fases)/ATP/Manuales + Especialistas + Detalle y Abiertos (A).
Private Sub ActualizarConciliacion(ByRef datos As Variant, ByVal n As Long)
    Dim ws As Worksheet, ult As Long, ultGraf As Long, modo As String, vista As String, lblPer As String
    Dim wCore(0 To 5) As Double, wAtp As Double, wManDef As Double, coreCnt(0 To 5) As Long
    Dim dEsp As Object, dMes As Object, dOpen As Object, dAtpWin As Object, dAtpMesWin As Object, dManT As Object, dProyTipo As Object
    Dim rec As Variant, i As Long, idxC As Long, estU As String, b As String, tNom As String
    Dim enc As String, dtCierre As Variant, ym As String, estTiempo As String, a As Variant, vPts As Double, vAtpFila As Double
    Dim pKeyC As String, pKeyRow As String, prAtp As Long, esWinAtp As Boolean, esWinAtpMes As Boolean, atpTxtDet As String
    Dim idxDetC() As Long, detAtpWin() As Boolean, nDetC As Long, idxDetA() As Long, nDetA As Long, nPendSipA As Long
    Dim manRows() As Variant, nManAll As Long, idxDetMan() As Long, nDetMan As Long, manRow As Variant
    Dim descRows() As Variant, nDescAll As Long, idxDetDesc() As Long, nDetDesc As Long, descRow As Variant
    Dim f As Long, k As Variant, fGrafTop As Long, fSec0Top As Long, fSec0Bot As Long
    Dim fEsp() As String, nEsp As Long, p As Long, q As Long, tmpS As String, keySwap As Boolean
    Dim yms() As String, nMes As Long, openKeys() As String, nOpen As Long, manKeys() As String, nManT As Long
    Dim cTot(0 To 13) As Double, mTot(0 To 15) As Double, oTot(0 To 3) As Long
    Dim tEnB As Long, tFuB As Long, tBlB As Long, efPorc As Variant, mmYyyy As String
    Dim catOp As String, sitSip As String, bDet As String, encDet As String
    Dim fasesConc As Variant, kOpen As String
    Dim ch As Object, chCore As Object, gx As Double, gy As Double, gw As Double, gh As Double
    Dim esBlP As Boolean, esBlQ As Boolean, ptsP As Double, ptsQ As Double, cP As Long, cQ As Long
    Dim isCoreP As Boolean, isCoreQ As Boolean, tTotP As Long, tTotQ As Long
    Dim shpBtnChk As Object, rChartAux As Long
    Dim totCoreCnt As Long, totCorePts As Double, totAtpProy As Long, totAtpPts As Double
    Dim totManCnt As Long, totManPts As Double, totDescCnt As Long, totDescPts As Double
    Dim totEnTgt As Long, totFueraTgt As Long, totSinTgt As Long
    Dim ptsManFila As Double, tManFila As String, ymMan As String
    Dim ptsDescFila As Double, tDescFila As String, ymDesc As String, avgDescW As Double
    Dim audTxt As String, nSinCruce As Long

    If Not ExisteHoja(HOJA_CONCILIACION) Then Exit Sub
    Set ws = Hoja(HOJA_CONCILIACION)
    On Error Resume Next
    Set shpBtnChk = ws.Shapes("btn_conc_dia")
    On Error GoTo 0
    If shpBtnChk Is Nothing Or InStr(1, Txt(ws.Range("B1").Value), "Conciliación", vbTextCompare) = 0 Then PrepararConciliacion ws

    modo = ModoConciliacion()
    vista = "CERRADOS"
    lblPer = LabelPeriodoConciliacion(modo)
    On Error Resume Next
    ActualizarBoton ws, "btn_conc_dia", IIf(modo = "DIA", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_conc_mesact", IIf(modo = "MES_ACT", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_conc_mesant", IIf(modo = "MES_ANT", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_conc_anio", IIf(modo = "ANIO", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_conc_todo", IIf(modo = "TODO", "PRIMARY", "NEUTRAL")
    ws.ChartObjects("grfConcTareas").Delete
    ws.ChartObjects("grfConcAbiertos").Delete
    ws.Shapes("btn_conc_v_ambos").Delete
    ws.Shapes("btn_conc_v_cerr").Delete
    ws.Shapes("btn_conc_v_ab").Delete
    On Error GoTo 0

    wCore(0) = ValorActividadConciliacion(TAREA_ANALISIS_OFICIAL)
    wCore(1) = ValorActividadConciliacion(TAREA_EJECUCION_OFICIAL)
    wCore(2) = ValorActividadConciliacion(TAREA_CONFIG_CPE_OFICIAL)
    wCore(3) = ValorActividadConciliacion(TAREA_CONFIG_ROUTER_OFICIAL)
    wCore(4) = ValorActividadConciliacion(TAREA_DESINC_OFICIAL)
    wCore(5) = ValorActividadConciliacion(TAREA_ACT_BDD_OFICIAL)
    wAtp = ValorATPConciliacion()
    wManDef = ValorManualOtraConciliacion()
    fasesConc = LeerFases()

    ws.Range("B3").Value = "Período (Proyectos Cerrados C + Manuales): " & lblPer & _
        "   ·   Ponderación Config!X2:Y9 (Ejecucion=" & wCore(1) & ", Analisis=" & wCore(0) & _
        ", CPE=" & wCore(2) & ", Router=" & wCore(3) & ", Desinc=" & wCore(4) & ", ActBDD=" & wCore(5) & ", ATP=0 (monitoreo), Manual=" & wManDef & _
        ")   ·   Actualizado: " & Format$(Now, "dd/mm/yyyy hh:mm")

    ult = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ult < 80 Then ult = 80
    With ws.Range(ws.Cells(5, 1), ws.Cells(ult, 22))
        .UnMerge
        .FormatConditions.Delete
        .Clear
    End With
    ultGraf = Application.Max(UltimaFila(ws, COL_AUX + 1), UltimaFila(ws, COL_AUX + 6))
    If ultGraf < 50 Then ultGraf = 50
    ws.Range(ws.Cells(1, COL_AUX + 1), ws.Cells(ultGraf, COL_AUX + 8)).Clear
    ws.Range(ws.Columns(COL_ESTADO_1), ws.Columns(COL_AUX + 8)).Hidden = True

    Set mRecMapa = Nothing
    Set dProyTipo = ConstruirMapaTipoProyecto(datos, n)
    LeerManualesCobrables manRows, nManAll
    EvaluarManualesDescuento datos, n, dProyTipo, fasesConc, descRows, nDescAll
    If n = 0 And nManAll = 0 And nDescAll = 0 Then
        ws.Range("B5").Value = "No hay registros cargados en BD_Proyectos ni Actividades Manuales."
        Exit Sub
    End If

    Set dEsp = NuevoDic()
    Set dMes = NuevoDic()
    Set dOpen = NuevoDic()
    Set dAtpWin = NuevoDic()
    Set dAtpMesWin = NuevoDic()
    Set dManT = NuevoDic()

    rec = LeerRecursos()
    If IsArray(rec) Then
        For i = LBound(rec) To UBound(rec)
            dEsp(Trim$(CStr(rec(i)))) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0#, 0&, 0#, 0&, 0#)
        Next
    End If

    ' Pasada 1: elegir 1 única fila ganadora global en toda la historia del proyecto con ATP = Sí entre las 6 fases Core cerradas conciliables (C)
    For i = 1 To n
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            b = Txt(datos(i, C_BANDEJA))
            tNom = Txt(datos(i, C_TAREA))
            pKeyRow = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
            If EsCerradaConciliable(datos, i, dProyTipo, fasesConc) Then
                If FilaTieneATPEfectivo(datos, i) Then
                    idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(i, C_TIPO)), dProyTipo, pKeyRow)
                    pKeyC = pKeyRow
                    If Len(pKeyC) = 0 Then pKeyC = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
                    enc = Trim$(Txt(datos(i, C_ENCARGADO)))
                    prAtp = PrioridadFilaATP(idxC, Len(enc) > 0)
                    If Not dAtpWin.Exists(pKeyC) Then
                        dAtpWin(pKeyC) = Array(i, prAtp)
                    ElseIf prAtp > CLng(dAtpWin(pKeyC)(1)) Then
                        dAtpWin(pKeyC) = Array(i, prAtp)
                    End If
                End If
            End If
        End If
    Next

    If n > 0 Then
        ReDim idxDetC(1 To n)
        ReDim detAtpWin(1 To n)
        ReDim idxDetA(1 To n)
    End If
    If nManAll > 0 Then ReDim idxDetMan(1 To nManAll)
    If nDescAll > 0 Then ReDim idxDetDesc(1 To nDescAll)

    ' Pasada 2: acumular métricas de Cerrados (C) + ATP único global por proyecto y Abiertos (A)
    For i = 1 To n
        If Len(Txt(datos(i, C_CLAVE))) > 0 Then
            b = Txt(datos(i, C_BANDEJA))
            tNom = Txt(datos(i, C_TAREA))
            estU = UCase$(Trim$(Txt(datos(i, C_ESTATUS_TAREA))))
            If Len(estU) = 0 Then
                If b = B_CERRADO_SIP Then estU = "C" Else estU = "A"
            End If
            pKeyRow = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
            idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(i, C_TIPO)), dProyTipo, pKeyRow)

            If EsCerradaConciliable(datos, i, dProyTipo, fasesConc) Then
                If idxC >= 0 Then
                    enc = Trim$(Txt(datos(i, C_ENCARGADO)))
                    If Len(enc) = 0 Then enc = "(en blanco)"
                    dtCierre = FechaCierreConciliacion(datos, i)
                    If VarType(dtCierre) = vbDate Then ym = Format$(dtCierre, "yyyy-mm") Else ym = ""
                    estTiempo = EstadoTiempoConciliacion(datos, i, True)
                    pKeyC = pKeyRow
                    If Len(pKeyC) = 0 Then pKeyC = UCase$(Trim$(Txt(datos(i, C_CLAVE))))

                    esWinAtp = False
                    If dAtpWin.Exists(pKeyC) Then
                        If CLng(dAtpWin(pKeyC)(0)) = i Then esWinAtp = True
                    End If
                    esWinAtpMes = esWinAtp

                    If Len(ym) = 7 Then
                        If Not dMes.Exists(ym) Then dMes(ym) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0&, 0#, 0&, 0#)
                        a = dMes(ym)
                        a(idxC) = CLng(a(idxC)) + 1
                        Select Case estTiempo
                            Case "En Target": a(6) = CLng(a(6)) + 1
                            Case "Fuera Target": a(7) = CLng(a(7)) + 1
                            Case Else: a(8) = CLng(a(8)) + 1
                        End Select
                        a(9) = CLng(a(9)) + 1
                        If esWinAtpMes Then
                            a(10) = CLng(a(10)) + 1
                            a(11) = CDbl(a(11)) + wCore(idxC) + wAtp
                        Else
                            a(11) = CDbl(a(11)) + wCore(idxC)
                        End If
                        dMes(ym) = a
                    End If

                    If CumplePeriodoConciliacion(dtCierre, modo) Then
                        coreCnt(idxC) = coreCnt(idxC) + 1
                        If esWinAtp Then totAtpProy = totAtpProy + 1
                        Select Case estTiempo
                            Case "En Target": totEnTgt = totEnTgt + 1
                            Case "Fuera Target": totFueraTgt = totFueraTgt + 1
                            Case Else: totSinTgt = totSinTgt + 1
                        End Select

                        If Not dEsp.Exists(enc) Then dEsp(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0#, 0&, 0#, 0&, 0#)
                        a = dEsp(enc)
                        a(idxC) = CLng(a(idxC)) + 1
                        a(6) = CLng(a(6)) + 1
                        a(8) = CDbl(a(8)) + wCore(idxC)
                        If esWinAtp Then
                            a(7) = CLng(a(7)) + 1
                            a(9) = CDbl(a(9)) + wCore(idxC) + wAtp
                        Else
                            a(9) = CDbl(a(9)) + wCore(idxC)
                        End If
                        dEsp(enc) = a
                        nDetC = nDetC + 1
                        idxDetC(nDetC) = i
                        detAtpWin(nDetC) = esWinAtp
                    End If
                End If
            ElseIf estU <> "C" Then
                ' BLOQUE B (ABIERTOS ESTATUS A): 6 fases Core + Requiere configurar CPE? (monitoreo) + Monitoreo/Requiere Provision? abiertos
                If b <> B_AVANZAR And (idxC >= 0 Or EsFasePreguntaCPE(tNom) Or EsFaseMonitoreo(tNom) Or EsFasePreguntaProvision(tNom)) Then
                    estTiempo = EstadoTiempoConciliacion(datos, i, False)
                    If idxC >= 0 Then
                        catOp = "Provisión (Core)"
                    ElseIf EsSoloRevisarYAvanzar(tNom, Txt(datos(i, C_OBS)), Txt(datos(i, C_TIPO)), Txt(datos(i, C_SERVICIO)), fasesConc) Then
                        catOp = "Revisar / Avanzar (SLA)"
                    ElseIf EsFasePreguntaCPE(tNom) Then
                        catOp = "Monitoreo CPE (Validar)"
                    Else
                        catOp = "Pregunta Provisión (Abierta)"
                    End If
                    kOpen = tNom & "|" & catOp
                    If Not dOpen.Exists(kOpen) Then
                        dOpen(kOpen) = Array(tNom, catOp, 0&, 0&, 0&, 0&, (idxC >= 0))
                    End If
                    a = dOpen(kOpen)
                    Select Case estTiempo
                        Case "En Target": a(2) = CLng(a(2)) + 1
                        Case "Fuera Target": a(3) = CLng(a(3)) + 1
                        Case Else: a(4) = CLng(a(4)) + 1
                    End Select
                    a(5) = CLng(a(5)) + 1
                    dOpen(kOpen) = a

                    If idxC >= 0 Then
                        nDetA = nDetA + 1
                        idxDetA(nDetA) = i
                        If b = B_RESUELTOS Or b = B_REVISADOS Then nPendSipA = nPendSipA + 1
                    End If
                End If
            End If
        End If
    Next

    ' Pasada 3: integrar Actividades Manuales cobrables completadas ("Cobro manual" + "Completada", excluyendo Carga proyecto instalación)
    For i = 1 To nManAll
        manRow = manRows(i)
        tManFila = CStr(manRow(1))
        enc = CStr(manRow(2))
        dtCierre = manRow(3)
        ymMan = CStr(manRow(4))
        ptsManFila = CDbl(manRow(8))

        If Len(ymMan) = 7 Then
            If Not dMes.Exists(ymMan) Then dMes(ymMan) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0&, 0#, 0&, 0#)
            a = dMes(ymMan)
            a(12) = CLng(a(12)) + 1
            a(13) = CDbl(a(13)) + ptsManFila
            a(11) = CDbl(a(11)) + ptsManFila
            dMes(ymMan) = a
        End If

        If CumplePeriodoConciliacion(dtCierre, modo) Then
            totManCnt = totManCnt + 1
            totManPts = totManPts + ptsManFila
            If Not dManT.Exists(tManFila) Then dManT(tManFila) = Array(0&, ptsManFila / 1#, 0#)
            a = dManT(tManFila)
            a(0) = CLng(a(0)) + 1
            a(2) = CDbl(a(2)) + ptsManFila
            If CLng(a(0)) > 0 Then a(1) = Round(CDbl(a(2)) / CDbl(a(0)), 2)
            dManT(tManFila) = a

            If EsRecursoProvisionOBlanco(enc) Then
                If Not dEsp.Exists(enc) Then dEsp(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0#, 0&, 0#, 0&, 0#)
                a = dEsp(enc)
                a(10) = CLng(a(10)) + 1
                a(11) = CDbl(a(11)) + ptsManFila
                a(9) = CDbl(a(9)) + ptsManFila
                dEsp(enc) = a
            End If

            nDetMan = nDetMan + 1
            idxDetMan(nDetMan) = i
        End If
    Next

    ' Pasada 3B: descontar Actividades Manuales "No cobrar en conciliación" (Opción A: solo si cerró en SIP+ conciliable)
    For i = 1 To nDescAll
        descRow = descRows(i)
        tDescFila = CStr(descRow(1))
        enc = CStr(descRow(2))
        dtCierre = descRow(3)
        ymDesc = CStr(descRow(4))
        ptsDescFila = CDbl(descRow(8))

        If CBool(descRow(10)) Then
            If Len(ymDesc) = 7 Then
                If Not dMes.Exists(ymDesc) Then dMes(ymDesc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0&, 0#, 0&, 0#)
                a = dMes(ymDesc)
                a(14) = CLng(a(14)) + 1
                a(15) = CDbl(a(15)) + ptsDescFila
                a(11) = CDbl(a(11)) - ptsDescFila
                dMes(ymDesc) = a
            End If

            If CumplePeriodoConciliacion(dtCierre, modo) Then
                totDescCnt = totDescCnt + 1
                totDescPts = totDescPts + ptsDescFila

                If Not dEsp.Exists(enc) Then dEsp(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#, 0#, 0&, 0#, 0&, 0#)
                a = dEsp(enc)
                a(12) = CLng(a(12)) + 1
                a(13) = CDbl(a(13)) + ptsDescFila
                a(9) = CDbl(a(9)) - ptsDescFila
                dEsp(enc) = a

                nDetDesc = nDetDesc + 1
                idxDetDesc(nDetDesc) = i
            End If
        ElseIf CumplePeriodoConciliacion(dtCierre, modo) Then
            nDetDesc = nDetDesc + 1
            idxDetDesc(nDetDesc) = i
        End If
    Next

    f = 5

    ' ==============================================================================
    '  BLOQUE A: GLOBAL MENSUAL PRIMERO + RESUMEN PONDERADO V61 (C + MANUALES, ATP=0)
    ' ==============================================================================
    If vista = "AMBOS" Or vista = "CERRADOS" Then
        totCoreCnt = coreCnt(0) + coreCnt(1) + coreCnt(2) + coreCnt(3) + coreCnt(4) + coreCnt(5)
        totCorePts = coreCnt(1) * wCore(1) + coreCnt(0) * wCore(0) + coreCnt(2) * wCore(2) + coreCnt(3) * wCore(3) + coreCnt(4) * wCore(4) + coreCnt(5) * wCore(5)
        totAtpPts = 0#

        ' --- TIRA KPI CONCILIACIÓN DEL PERÍODO ---
        TituloSeccion ws, f, 2, 14, "RESUMEN EJECUTIVO DE CONCILIACIÓN · " & UCase$(lblPer), _
                      "Global de actividades, efectividad Target por fase, Manuales (+) y Descuentos (-) · ATP solo monitoreo (0 pts)", 8
        f = f + 1
        ConcEncabezadoTabla ws, f, 2, Array("Proyectos Cerrados", "Actividades (Neto)", "En Target", _
                                              "Fuera Target", "% Efectividad Target", "ATP (Monitoreo)", _
                                              "Manuales (+)", "Descuentos (No cobrar)", "Abiertos Core (A)")
        If (totEnTgt + totFueraTgt) > 0 Then efPorc = Proporcion(totEnTgt, totEnTgt + totFueraTgt) Else efPorc = "—"
        f = f + 1
        ConcFilaTabla ws, f, 2, 10, Array(totCoreCnt, Round(totCorePts + totAtpPts + totManPts - totDescPts, 2), totEnTgt, totFueraTgt, _
                                          efPorc, totAtpProy, totManCnt, IIf(totDescCnt > 0, -totDescCnt, 0), nDetA)
        ws.Cells(f, 2).HorizontalAlignment = xlCenter: ws.Cells(f, 2).IndentLevel = 0: ws.Cells(f, 2).Font.Bold = True
        ws.Cells(f, 3).Font.Bold = True: ws.Cells(f, 3).NumberFormat = "0.##": ws.Cells(f, 3).Font.Color = RGB(27, 54, 93)
        ws.Cells(f, 4).Font.Bold = True: ws.Cells(f, 4).Font.Color = RGB(0, 97, 0)
        ws.Cells(f, 5).Font.Bold = True: ws.Cells(f, 5).Font.Color = RGB(156, 0, 6)
        ws.Cells(f, 6).Font.Bold = True: If (totEnTgt + totFueraTgt) > 0 Then ws.Cells(f, 6).NumberFormat = "0.0%"
        ws.Cells(f, 7).Font.Bold = True: ws.Cells(f, 8).Font.Bold = True
        ws.Cells(f, 9).Font.Bold = True: If totDescCnt > 0 Then ws.Cells(f, 9).Font.Color = RGB(156, 0, 6)

        ' ---------------- SECCIÓN 0A: GLOBAL DE ACTIVIDADES POR MES (PRIMERO) ----------------
        f = f + 2
        TituloSeccion ws, f, 2, 17, "0A. GLOBAL DE ACTIVIDADES POR MES (MM/YYYY)", _
                      "Resumen mensual primero: proyectos cerrados, cumplimiento Target, ATP (monitoreo), Manuales (+), Descuentos (-) y Neto Actividades", 10
        f = f + 1
        ConcEncabezadoTabla ws, f, 2, Array("Mes Cierre", "Proyectos Cerrados", "Analisis", "Ejecucion", "Config. CPE", "Router CP", "Desinc. Rec.", "Act. BDD", _
                                              "En Target", "Fuera Target", "(en blanco)", "% En Target", "ATP (Mon.)", "Manuales (+)", "Descuentos (-)", "Actividades")

        nMes = dMes.Count
        If nMes > 0 Then
            ReDim yms(1 To nMes)
            i = 0
            For Each k In dMes.Keys
                i = i + 1
                yms(i) = CStr(k)
            Next
            For p = 1 To nMes - 1
                For q = p + 1 To nMes
                    If yms(q) < yms(p) Then
                        tmpS = yms(p): yms(p) = yms(q): yms(q) = tmpS
                    End If
                Next
            Next
            For i = 1 To nMes
                a = dMes(yms(i))
                mmYyyy = Right$(yms(i), 2) & "/" & Left$(yms(i), 4)
                tEnB = CLng(a(6)): tFuB = CLng(a(7)): tBlB = CLng(a(8))
                If (tEnB + tFuB) > 0 Then efPorc = Proporcion(tEnB, tEnB + tFuB) Else efPorc = "—"
                f = f + 1
                ws.Cells(f, 2).NumberFormat = "@"
                ConcFilaTabla ws, f, 2, 17, Array(mmYyyy, a(9), a(0), a(1), a(2), a(3), a(4), a(5), tEnB, tFuB, tBlB, efPorc, a(10), a(12), _
                                                  IIf(CLng(a(14)) > 0, -CLng(a(14)), 0), Round(CDbl(a(11)), 2))
                ws.Cells(f, 2).Value = CStr(mmYyyy)
                ws.Cells(f, 3).Font.Bold = True
                If (tEnB + tFuB) > 0 Then ws.Cells(f, 13).NumberFormat = "0.0%"
                If CLng(a(14)) > 0 Then ws.Cells(f, 16).Font.Color = RGB(156, 0, 6): ws.Cells(f, 16).Font.Bold = True
                ws.Cells(f, 17).Font.Bold = True
                ws.Cells(f, 17).NumberFormat = "0.##"
                For p = 0 To 15
                    mTot(p) = mTot(p) + CDbl(a(p))
                Next
            Next
        End If
        If (mTot(6) + mTot(7)) > 0 Then efPorc = Proporcion(CLng(mTot(6)), CLng(mTot(6)) + CLng(mTot(7))) Else efPorc = "—"
        f = f + 1
        ConcFilaTabla ws, f, 2, 17, Array("Total general", CLng(mTot(9)), CLng(mTot(0)), CLng(mTot(1)), CLng(mTot(2)), CLng(mTot(3)), CLng(mTot(4)), CLng(mTot(5)), _
                                          CLng(mTot(6)), CLng(mTot(7)), CLng(mTot(8)), efPorc, CLng(mTot(10)), CLng(mTot(12)), _
                                          IIf(CLng(mTot(14)) > 0, -CLng(mTot(14)), 0), Round(mTot(11), 2)), True
        If CLng(mTot(14)) > 0 Then ws.Cells(f, 16).Font.Color = RGB(156, 0, 6)
        ws.Cells(f, 17).NumberFormat = "0.##"
        If (mTot(6) + mTot(7)) > 0 Then ws.Cells(f, 13).NumberFormat = "0.0%"

        ' ---------------- SECCIÓN 0B: DESGLOSE PONDERADO + MANUALES + GRÁFICA ----------------
        f = f + 2
        fSec0Top = f

        With ws.Range(ws.Cells(f, 2), ws.Cells(f, 5))
            .Merge
            .Value = "0B. Conciliación Provisión · " & UCase$(lblPer)
            .Font.Name = "Segoe UI"
            .Font.Size = 10.5
            .Font.Bold = True
            .Font.Color = vbWhite
            .Interior.Color = RGB(27, 54, 93)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        ws.Rows(f).RowHeight = 24
        f = f + 1

        ConcEncabezadoTabla ws, f, 2, Array("NOMBRE_TAREA", "Recuento", "Ponderación", "Actividades")
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array(TAREA_EJECUCION_OFICIAL, coreCnt(1), wCore(1), Round(coreCnt(1) * wCore(1), 2))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array(TAREA_ANALISIS_OFICIAL, coreCnt(0), wCore(0), Round(coreCnt(0) * wCore(0), 2))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array(TAREA_CONFIG_CPE_OFICIAL, coreCnt(2), wCore(2), Round(coreCnt(2) * wCore(2), 2))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array(TAREA_CONFIG_ROUTER_OFICIAL, coreCnt(3), wCore(3), Round(coreCnt(3) * wCore(3), 2))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array(TAREA_DESINC_OFICIAL, coreCnt(4), wCore(4), Round(coreCnt(4) * wCore(4), 2))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array(TAREA_ACT_BDD_OFICIAL, coreCnt(5), wCore(5), Round(coreCnt(5) * wCore(5), 2))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array("Subtotal Provisión (Core)", totCoreCnt, "", Round(totCorePts, 2)), True
        ws.Cells(f, 5).NumberFormat = "0.##"

        f = f + 2
        With ws.Range(ws.Cells(f, 2), ws.Cells(f, 5))
            .Merge
            .Value = "Actividades Manuales (Cobro manual · Descuentos)"
            .Font.Name = "Segoe UI"
            .Font.Size = 10
            .Font.Bold = True
            .Font.Color = vbWhite
            .Interior.Color = RGB(27, 54, 93)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        ws.Rows(f).RowHeight = 22
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array("ATP (Solo monitoreo · 0 pts)", totAtpProy, 0, 0)
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##"

        nManT = dManT.Count
        If nManT > 0 Then
            ReDim manKeys(1 To nManT)
            i = 0
            For Each k In dManT.Keys
                i = i + 1
                manKeys(i) = CStr(k)
            Next
            For p = 1 To nManT - 1
                For q = p + 1 To nManT
                    If CDbl(dManT(manKeys(q))(2)) > CDbl(dManT(manKeys(p))(2)) Then
                        tmpS = manKeys(p): manKeys(p) = manKeys(q): manKeys(q) = tmpS
                    End If
                Next
            Next
            For i = 1 To nManT
                a = dManT(manKeys(i))
                f = f + 1
                ConcFilaTabla ws, f, 2, 5, Array("Manual · " & manKeys(i), CLng(a(0)), Round(CDbl(a(1)), 2), Round(CDbl(a(2)), 2))
                ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##": ws.Cells(f, 5).Font.Bold = True
            Next
        Else
            f = f + 1
            ConcFilaTabla ws, f, 2, 5, Array("Manuales (Cobro manual · Completadas)", 0, wManDef, 0)
            ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##"
        End If
        f = f + 1
        If totDescCnt > 0 Then avgDescW = Round(totDescPts / totDescCnt, 2) Else avgDescW = wCore(1)
        ConcFilaTabla ws, f, 2, 5, Array("Descuento · No cobrar en conciliación", IIf(totDescCnt > 0, -totDescCnt, 0), _
                                          -avgDescW, IIf(totDescPts > 0, -Round(totDescPts, 2), 0))
        ws.Cells(f, 4).NumberFormat = "0.##": ws.Cells(f, 5).NumberFormat = "0.##"
        If totDescCnt > 0 Then
            ws.Range(ws.Cells(f, 2), ws.Cells(f, 5)).Interior.Color = RGB(254, 226, 226)
            ws.Range(ws.Cells(f, 2), ws.Cells(f, 5)).Font.Color = RGB(156, 0, 6)
            ws.Range(ws.Cells(f, 2), ws.Cells(f, 5)).Font.Bold = True
        End If
        f = f + 1
        ConcFilaTabla ws, f, 2, 5, Array("Subtotal Manuales - Descuentos", totManCnt - totDescCnt, "", Round(totManPts - totDescPts, 2)), True
        ws.Cells(f, 5).NumberFormat = "0.##"

        f = f + 2
        ConcFilaTabla ws, f, 2, 5, Array("", "", "Total Actividades", Round(totCorePts + totManPts - totDescPts, 2)), True
        ws.Cells(f, 4).HorizontalAlignment = xlCenter
        ws.Cells(f, 4).IndentLevel = 0
        ws.Cells(f, 5).NumberFormat = "0.##"
        fSec0Bot = f

        ' Gráfica horizontal "Recuento por Nombre de Tarea" a la derecha
        ws.Cells(1, COL_AUX + 6).Value = "Nombre de Tarea"
        ws.Cells(1, COL_AUX + 7).Value = "Recuento"
        ws.Cells(2, COL_AUX + 6).Value = "Manuales cobrables":         ws.Cells(2, COL_AUX + 7).Value = totManCnt
        ws.Cells(3, COL_AUX + 6).Value = TAREA_DESINC_OFICIAL:         ws.Cells(3, COL_AUX + 7).Value = coreCnt(4)
        ws.Cells(4, COL_AUX + 6).Value = TAREA_ACT_BDD_OFICIAL:        ws.Cells(4, COL_AUX + 7).Value = coreCnt(5)
        ws.Cells(5, COL_AUX + 6).Value = TAREA_CONFIG_ROUTER_OFICIAL:  ws.Cells(5, COL_AUX + 7).Value = coreCnt(3)
        ws.Cells(6, COL_AUX + 6).Value = TAREA_CONFIG_CPE_OFICIAL:     ws.Cells(6, COL_AUX + 7).Value = coreCnt(2)
        ws.Cells(7, COL_AUX + 6).Value = TAREA_ANALISIS_OFICIAL:       ws.Cells(7, COL_AUX + 7).Value = coreCnt(0)
        ws.Cells(8, COL_AUX + 6).Value = TAREA_EJECUCION_OFICIAL:      ws.Cells(8, COL_AUX + 7).Value = coreCnt(1)
        rChartAux = 8

        On Error Resume Next
        gx = ws.Range("G" & fSec0Top).Left
        gy = ws.Range("G" & fSec0Top).Top
        gw = ws.Range("G" & fSec0Top & ":N" & fSec0Top).Width
        gh = ws.Range("B" & fSec0Top & ":B" & fSec0Bot).Height
        If gh < 230 Then gh = 230
        Set chCore = Grafico(ws, "grfConcTareas", xlBarClustered, _
                             ws.Range(ws.Cells(1, COL_AUX + 6), ws.Cells(rChartAux, COL_AUX + 7)), _
                             gx, gy, gw, gh, False)
        If Not chCore Is Nothing Then
            ColoresSeries chCore, RGB(68, 114, 196)
            chCore.HasTitle = True
            chCore.ChartTitle.Text = "Recuento por Actividad · " & lblPer
            chCore.ChartTitle.Font.Size = 11
            chCore.ChartTitle.Font.Bold = True
            chCore.ChartTitle.Font.Color = RGB(27, 54, 93)
            chCore.Axes(xlCategory).ReversePlotOrder = False
        End If
        Do While ws.Cells(f + 1, 2).Top < gy + gh + 10 And f < fSec0Top + 30
            f = f + 1
        Loop
        On Error GoTo 0

        ' ---------------- SECCIÓN 1: CONCILIACIÓN POR ESPECIALISTA (CERRADOS C + MANUALES - DESCUENTOS) ----------------
        f = f + 2
        TituloSeccion ws, f, 2, 13, "1. CONCILIACIÓN POR ESPECIALISTA · PROYECTOS CERRADOS (C) + MANUALES · " & UCase$(lblPer), _
                      "6 fases Core en Estatus C (recursos Provisión) + Manuales cobrables - Descuentos No cobrar (ATP solo monitoreo)", 8
        f = f + 1
        ConcEncabezadoTabla ws, f, 2, Array("Especialista", "Analisis Prov.", "Ejecucion Prov.", _
                                              "Configura CPE", "Router CP", "Desinc. Rec.", "Act. BDD", "Proyectos Cerrados", "ATP (Mon.)", "Manuales (+)", "Descuentos (-)", "Actividades")

        nEsp = dEsp.Count
        If nEsp > 0 Then
            ReDim fEsp(1 To nEsp)
            i = 0
            For Each k In dEsp.Keys
                i = i + 1
                fEsp(i) = CStr(k)
            Next
            For p = 1 To nEsp - 1
                For q = p + 1 To nEsp
                    esBlP = (fEsp(p) = "(en blanco)"): esBlQ = (fEsp(q) = "(en blanco)")
                    ptsP = CDbl(dEsp(fEsp(p))(9)): ptsQ = CDbl(dEsp(fEsp(q))(9))
                    cP = CLng(dEsp(fEsp(p))(6)) + CLng(dEsp(fEsp(p))(10)) - CLng(dEsp(fEsp(p))(12))
                    cQ = CLng(dEsp(fEsp(q))(6)) + CLng(dEsp(fEsp(q))(10)) - CLng(dEsp(fEsp(q))(12))
                    If (esBlP And Not esBlQ) Or ((esBlP = esBlQ) And (ptsQ > ptsP Or (ptsQ = ptsP And (cQ > cP Or (cQ = cP And StrComp(fEsp(q), fEsp(p), vbTextCompare) < 0))))) Then
                        tmpS = fEsp(p): fEsp(p) = fEsp(q): fEsp(q) = tmpS
                    End If
                Next
            Next

            For i = 1 To nEsp
                a = dEsp(fEsp(i))
                If CLng(a(6)) > 0 Or CLng(a(10)) > 0 Or CLng(a(12)) > 0 Or fEsp(i) <> "(en blanco)" Then
                    f = f + 1
                    ConcFilaTabla ws, f, 2, 13, Array(fEsp(i), a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(10), _
                                                      IIf(CLng(a(12)) > 0, -CLng(a(12)), 0), Round(CDbl(a(9)), 2))
                    ws.Cells(f, 9).Font.Bold = True
                    ws.Cells(f, 10).Font.Bold = True
                    ws.Cells(f, 11).Font.Bold = True
                    ws.Cells(f, 12).Font.Bold = True
                    If CLng(a(12)) > 0 Then ws.Cells(f, 12).Font.Color = RGB(156, 0, 6)
                    ws.Cells(f, 13).Font.Bold = True
                    ws.Cells(f, 13).NumberFormat = "0.##"
                    For p = 0 To 13
                        cTot(p) = cTot(p) + CDbl(a(p))
                    Next
                End If
            Next
        End If
        f = f + 1
        ConcFilaTabla ws, f, 2, 13, Array("Total general", CLng(cTot(0)), CLng(cTot(1)), CLng(cTot(2)), CLng(cTot(3)), CLng(cTot(4)), CLng(cTot(5)), _
                                          CLng(cTot(6)), CLng(cTot(7)), CLng(cTot(10)), IIf(CLng(cTot(12)) > 0, -CLng(cTot(12)), 0), Round(cTot(9), 2)), True
        If CLng(cTot(12)) > 0 Then ws.Cells(f, 12).Font.Color = RGB(156, 0, 6)
        ws.Cells(f, 13).NumberFormat = "0.##"

        ' ---------------- SECCIÓN 2: DETALLE DE PROYECTOS CERRADOS CONCILIABLES ----------------
        f = f + 2
        nSinCruce = 0
        For p = 1 To nDetC
            i = idxDetC(p)
            If Not EsCargaManual(Txt(datos(i, C_TIPO_CIERRE))) And _
               (Len(Trim$(Txt(datos(i, C_TIPO)))) = 0 Or Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0) Then
                nSinCruce = nSinCruce + 1
            End If
        Next
        TituloSeccion ws, f, 2, 20, "2. DETALLE DE PROYECTOS CERRADOS CONCILIABLES · " & UCase$(lblPer) & " (" & nDetC & " REGISTRO(S))", _
                      "Actividades Core cerradas (ESTATUS_TAREA = C) filtradas por Día/Mes/Año + Auditoría BANDEJA/Manual" & _
                      IIf(nSinCruce > 0, "   ·   " & nSinCruce & " sin cruce BANDEJA/Tipo", ""), 9
        f = f + 1
        ConcEncabezadoTabla ws, f, 2, Array("ID", "Proyecto", "Tarea", "Especialista", "Cliente", _
                                              "Servicio", "Región", "Bandeja", "Inicio proyecto", "Fin proyecto", _
                                              "Fin fase", "Mes Cierre", "Target", "Estado Target", "ATP (Mon.)", "Valor Fase", "Valor ATP", "Actividades", "Auditoría")

        If nDetC > 0 Then
            For p = 1 To nDetC
                i = idxDetC(p)
                dtCierre = FechaCierreConciliacion(datos, i)
                If VarType(dtCierre) = vbDate Then ym = Format$(dtCierre, "yyyy-mm") Else ym = ""
                If Len(ym) = 7 Then mmYyyy = Right$(ym, 2) & "/" & Left$(ym, 4) Else mmYyyy = ""
                estTiempo = EstadoTiempoConciliacion(datos, i, True)
                pKeyRow = ClaveProyecto(Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)))
                idxC = IndiceCoreConciliacionProy(Txt(datos(i, C_TAREA)), Txt(datos(i, C_TIPO)), dProyTipo, pKeyRow)
                If idxC >= 0 Then vPts = wCore(idxC) Else vPts = 0#
                If detAtpWin(p) Then
                    vAtpFila = wAtp
                    atpTxtDet = "Sí"
                Else
                    vAtpFila = 0#
                    If FilaTieneATPEfectivo(datos, i) Then
                        atpTxtDet = "Sí (en proy.)"
                    Else
                        atpTxtDet = "No"
                    End If
                End If
                encDet = Trim$(Txt(datos(i, C_ENCARGADO)))
                If Len(encDet) = 0 Then encDet = "(en blanco)"
                If EsCargaManual(Txt(datos(i, C_TIPO_CIERRE))) Then
                    audTxt = "Carga manual"
                ElseIf Len(Trim$(Txt(datos(i, C_TIPO)))) = 0 Or Len(Trim$(Txt(datos(i, C_ENCARGADO)))) = 0 Then
                    audTxt = "Sin cruce BANDEJA"
                Else
                    audTxt = "Validado"
                End If
                f = f + 1
                ws.Cells(f, 13).NumberFormat = "@"
                ConcFilaTabla ws, f, 2, 20, Array( _
                    Txt(datos(i, C_ID_SIP)), Txt(datos(i, C_PROYECTO)), Txt(datos(i, C_TAREA)), _
                    encDet, Txt(datos(i, C_CLIENTE)), Txt(datos(i, C_SERVICIO)), Txt(datos(i, C_REGION)), _
                    Txt(datos(i, C_BANDEJA)), datos(i, C_INI_PROY), datos(i, C_FIN_PROY), datos(i, C_RESOLUCION), _
                    mmYyyy, Txt(datos(i, C_TARGET)), estTiempo, atpTxtDet, vPts, vAtpFila, Round(vPts + vAtpFila, 2), audTxt)
                ws.Cells(f, 13).Value = CStr(mmYyyy)
                ws.Cells(f, 10).NumberFormat = "dd/mm/yyyy"
                ws.Cells(f, 11).NumberFormat = "dd/mm/yyyy"
                ws.Cells(f, 12).NumberFormat = "dd/mm/yyyy"
                ws.Cells(f, 17).NumberFormat = "0.##"
                ws.Cells(f, 18).NumberFormat = "0.##"
                ws.Cells(f, 19).NumberFormat = "0.##"
                ws.Cells(f, 19).Font.Bold = True
                If audTxt = "Carga manual" Then
                    ws.Cells(f, 20).Interior.Color = RGB(224, 231, 255)
                    ws.Cells(f, 20).Font.Color = RGB(55, 48, 163)
                    ws.Cells(f, 20).Font.Bold = True
                ElseIf audTxt = "Sin cruce BANDEJA" Then
                    ws.Cells(f, 20).Interior.Color = RGB(254, 243, 199)
                    ws.Cells(f, 20).Font.Color = RGB(146, 64, 14)
                    ws.Cells(f, 20).Font.Bold = True
                Else
                    ws.Cells(f, 20).Font.Color = RGB(0, 97, 0)
                    ws.Cells(f, 20).Font.Bold = True
                End If
                If detAtpWin(p) Then
                    ws.Cells(f, 16).Font.Color = RGB(0, 97, 0)
                    ws.Cells(f, 16).Font.Bold = True
                ElseIf atpTxtDet = "Sí (en proy.)" Then
                    ws.Cells(f, 16).Font.Italic = True
                    ws.Cells(f, 16).Font.Color = RGB(100, 116, 139)
                End If
                If estTiempo = "Fuera Target" Then
                    ws.Cells(f, 15).Font.Color = RGB(192, 57, 43)
                    ws.Cells(f, 15).Font.Bold = True
                ElseIf estTiempo = "En Target" Then
                    ws.Cells(f, 15).Font.Color = RGB(0, 97, 0)
                    ws.Cells(f, 15).Font.Bold = True
                End If
            Next
        End If

        ' ---------------- SECCIÓN 2B: DETALLE DE ACTIVIDADES MANUALES COBRABLES DEL PERÍODO ----------------
        If nDetMan > 0 Then
            f = f + 2
            TituloSeccion ws, f, 2, 11, "2B. ACTIVIDADES MANUALES COBRABLES · " & UCase$(lblPer) & " (" & nDetMan & " REGISTRO(S))", _
                          "Registros en 'Actividades Manuales' con Tipo cobro = 'Cobro manual', Estado = 'Completada' y sin Proyecto instalación", 7
            f = f + 1
            ConcEncabezadoTabla ws, f, 2, Array("Proyecto", "Tarea / Actividad", "Especialista", "Fecha", "Mes", _
                                                  "Cliente", "Servicio", "Región", "Ponderación", "Comentarios")
            For p = 1 To nDetMan
                manRow = manRows(idxDetMan(p))
                ymMan = CStr(manRow(4))
                If Len(ymMan) = 7 Then mmYyyy = Right$(ymMan, 2) & "/" & Left$(ymMan, 4) Else mmYyyy = ""
                f = f + 1
                ws.Cells(f, 6).NumberFormat = "@"
                ConcFilaTabla ws, f, 2, 11, Array( _
                    CStr(manRow(0)), CStr(manRow(1)), CStr(manRow(2)), manRow(3), mmYyyy, _
                    CStr(manRow(5)), CStr(manRow(6)), CStr(manRow(7)), Round(CDbl(manRow(8)), 2), CStr(manRow(9)))
                ws.Cells(f, 6).Value = CStr(mmYyyy)
                If VarType(manRow(3)) = vbDate Then ws.Cells(f, 5).NumberFormat = "dd/mm/yyyy"
                ws.Cells(f, 10).NumberFormat = "0.##": ws.Cells(f, 10).Font.Bold = True
            Next
        End If

        ' ---------------- SECCIÓN 2C: DESCUENTOS Y EXCLUSIONES · NO COBRAR EN CONCILIACIÓN ----------------
        If nDetDesc > 0 Then
            f = f + 2
            TituloSeccion ws, f, 2, 12, "2C. DESCUENTOS Y EXCLUSIONES · NO COBRAR EN CONCILIACIÓN · " & UCase$(lblPer) & " (" & nDetDesc & " REGISTRO(S))", _
                          "Solo descuenta cuando el proyecto+fase cerró en SIP+ y entró en conciliación (evita doble resta)", 7
            f = f + 1
            ConcEncabezadoTabla ws, f, 2, Array("Proyecto", "Tarea / Actividad", "Especialista", "Fecha", "Mes", _
                                                  "Cliente", "Servicio", "Región", "Aplicación", "Descuento", "Comentarios")
            For p = 1 To nDetDesc
                descRow = descRows(idxDetDesc(p))
                ymDesc = CStr(descRow(4))
                If Len(ymDesc) = 7 Then mmYyyy = Right$(ymDesc, 2) & "/" & Left$(ymDesc, 4) Else mmYyyy = ""
                f = f + 1
                ws.Cells(f, 6).NumberFormat = "@"
                ConcFilaTabla ws, f, 2, 12, Array( _
                    CStr(descRow(0)), CStr(descRow(1)), CStr(descRow(2)), descRow(3), mmYyyy, _
                    CStr(descRow(5)), CStr(descRow(6)), CStr(descRow(7)), CStr(descRow(11)), _
                    IIf(CBool(descRow(10)), -Round(CDbl(descRow(8)), 2), 0#), CStr(descRow(9)))
                ws.Cells(f, 6).Value = CStr(mmYyyy)
                If VarType(descRow(3)) = vbDate Then ws.Cells(f, 5).NumberFormat = "dd/mm/yyyy"
                ws.Cells(f, 11).NumberFormat = "0.##": ws.Cells(f, 11).Font.Bold = True
                If CBool(descRow(10)) Then
                    ws.Cells(f, 10).Font.Color = RGB(156, 0, 6): ws.Cells(f, 10).Font.Bold = True
                    ws.Cells(f, 11).Font.Color = RGB(156, 0, 6)
                Else
                    ws.Cells(f, 10).Font.Color = RGB(100, 116, 139)
                    ws.Cells(f, 11).Font.Color = RGB(100, 116, 139)
                End If
            Next
        End If
    End If

    ' V61: El bloque de Proyectos Abiertos se movió a "Casos Abiertos"; Conciliación muestra solo Cerrados (C) + Manuales - Descuentos.
End Sub

' Dashboard ejecutivo orientado a resultados (V39):
'   - Prioridad mensual en Producción y Control TTM (15d) con referencia Total alineada.
'   - 9 gráficos limpios incluyendo evolución mensual de TTM, Cartera/Pausados y E2E Real.
'   - Tabla Especialistas con % TTM Mes y % TTM Total (sin tabla de regiones).
'   - Actualiza automáticamente Historial_Mensual y la hoja dedicada "Resultados".
Public Sub BotonDashDia(): CambiarPeriodoDashboard "DIA": End Sub
Public Sub BotonDashMes(): CambiarPeriodoDashboard "MES": End Sub
Public Sub BotonDashAnio(): CambiarPeriodoDashboard "ANIO": End Sub
Public Sub BotonDashTodo(): CambiarPeriodoDashboard "TODO": End Sub

Private Sub CambiarPeriodoDashboard(ByVal modo As String)
    Dim ev As Boolean
    IniciarEventos
    If Not ExisteHoja(HOJA_RESUMEN) Then
        RefrescarTodo
        Exit Sub
    End If
    ev = EventosOff()
    Hoja(HOJA_RESUMEN).Cells(1, COL_ESTADO_1).Value = modo
    Application.EnableEvents = ev
    RefrescarDashboardSolo
End Sub

Private Function ModoPeriodoDashboard() As String
    Dim m As String
    If ExisteHoja(HOJA_RESUMEN) Then m = UCase$(Trim$(Txt(Hoja(HOJA_RESUMEN).Cells(1, COL_ESTADO_1).Value)))
    If m <> "DIA" And m <> "MES" And m <> "ANIO" And m <> "TODO" Then m = "MES"
    ModoPeriodoDashboard = m
End Function

Private Function CumplePeriodoDash(ByVal dtRef As Variant, ByVal modo As String, ByVal hoy As Date) As Boolean
    If modo = "TODO" Then
        CumplePeriodoDash = True
        Exit Function
    End If
    If VarType(dtRef) <> vbDate Then Exit Function
    Select Case modo
        Case "DIA": CumplePeriodoDash = (Int(dtRef) = hoy)
        Case "ANIO": CumplePeriodoDash = (Year(dtRef) = Year(hoy))
        Case Else: CumplePeriodoDash = (Year(dtRef) = Year(hoy) And Month(dtRef) = Month(hoy))
    End Select
End Function

Private Function EtiquetaPeriodoDash(ByVal modo As String, ByVal hoy As Date) As String
    Select Case modo
        Case "DIA": EtiquetaPeriodoDash = "Hoy (" & Format$(hoy, "dd/mm/yyyy") & ")"
        Case "ANIO": EtiquetaPeriodoDash = "Año " & Year(hoy)
        Case "TODO": EtiquetaPeriodoDash = "Todo el historial"
        Case Else: EtiquetaPeriodoDash = Application.WorksheetFunction.Proper(NombreMes(hoy))
    End Select
End Function

' Dashboard ejecutivo V51: Target por fase (Config!Z2:Z6 desde caída en Provisión),
' Cerradas unificadas (Aprov. + Revisados + Cerrado SIP+), Conciliadas, Promedio Diario Hábil,
' % Cumplimiento real, Días en Provisión y Cartera Abierta viva en 8 gráficas ordenadas.
Private Sub ActualizarResumen(ByRef datos As Variant, ByVal n As Long)
    Dim ws As Worksheet, rec As Variant, a As Variant, v As Variant, k As Variant
    Dim dRec As Object, dServCerr As Object, dServAb As Object, dAbFases As Object, dMotEsp As Object
    Dim dProy As Object, dIniProv As Object, dAtpWin As Object, dConcMes As Object, dProyTipo As Object
    Dim i As Long, j As Long, f As Long, p As Long, q As Long, m As Long
    Dim b As String, enc As String, srv As String, tNom As String, pKey As String, modoPer As String, lblPer As String
    Dim hoy As Date, iniMes As Date, diasHab As Long, diasHabPer As Long, iniAnio As Date, fIniMesTTM As Date, esSeg As Boolean
    Dim perCerr As Long, perAprov As Long, perSeg As Long, perSip As Long, totCerrHist As Long
    Dim perCerrEnTgt As Long, perCerrFuTgt As Long, perManCnt As Long, perManPts As Double, perDescCnt As Long, perDescPts As Double
    Dim perAtpCnt As Long, perAtpPts As Double, perConcPts As Double
    Dim abTot As Long, abEnTgt As Long, abRiesgo As Long, abFuTgt As Long, abSinFecha As Long
    Dim kEnProc As Long, kMonRev As Long, kEspCli As Long, kEspCpe As Long, kSoloAvz As Long, kPend As Long
    Dim perFinalizados As Long, perProyAbiertos As Long, dCommMes As Object, cMesA As Variant, ymComm As String, esCommFin As Boolean, esMonRevRow As Boolean
    Dim provSumPer As Long, provCntPer As Long, hoyPlanCnt As Long, hoyAprovPlanCnt As Long
    Dim diario(1 To 31, 0 To 1) As Long, promDiarioMes As Double, promDiarioPer As Double, mesCntProm As Long
    Dim recs() As Variant, nRec As Long, tmp As Variant
    Dim mesesHist As Variant, rowH As Variant, curYearH As String, yrRow As String
    Dim yrSum(0 To 11) As Double, gtSum(0 To 11) As Double, hasYrRows As Boolean
    Dim dTtm15Mes As Object, perTtm15En As Long, perTtm15Fu As Long, perE2ESum As Long, perE2ECnt As Long, abFuTtm15 As Long
    Dim dFinP As Variant, dNet15 As Long, ym15 As String, t15A As Variant, dIniTtm As Variant
    Dim pInfo As Variant, dIniP As Variant, dIniFaseProv As Variant, pausaP As Long, dNetP As Long, dAt As Long, slaLim As Long
    Dim idxC As Long, wAtp As Double, prAtp As Long, pKeyC As String, ymConc As String, ptsRow As Double
    Dim manRows() As Variant, nManAll As Long, manRow As Variant
    Dim descRows() As Variant, nDescAll As Long, descRow As Variant
    Dim avgE2eKpi As Double, avgProvKpi As Double, txtSubKpi6 As String
    Dim totEsp(0 To 10) As Double, unEnc As Variant, espHasUn As Boolean
    Dim efInd As Variant, cumInd As Variant, promInd As Variant, provInd As Variant
    Dim efEq As Variant, cumEq As Variant, promEq As Variant, provEq As Variant
    Dim ultClear As Long, cPtsEsp As Double, cumNum As Long, cumDen As Long
    Dim dSinEsp As Variant, fasesRes As Variant, dPlanHoy As Object, planIt As Variant, pPlanKey As Variant, esWinAtpR As Boolean

    If Not ExisteHoja(HOJA_RESUMEN) Then Exit Sub
    Set ws = Hoja(HOJA_RESUMEN)
    If Txt(ws.Cells(1, COL_MARCA_RES).Value) <> RES_MARCA Then PrepararResumen ws

    mTargetSlaLoaded = False
    Set mRecMapa = Nothing
    hoy = Date
    iniMes = DateSerial(Year(hoy), Month(hoy), 1)
    diasHab = DiasHabilesMes(iniMes, hoy)
    If diasHab < 1 Then diasHab = 1
    modoPer = ModoPeriodoDashboard()
    lblPer = EtiquetaPeriodoDash(modoPer, hoy)

    On Error Resume Next
    ActualizarBoton ws, "btn_dash_dia", IIf(modoPer = "DIA", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_dash_mes", IIf(modoPer = "MES", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_dash_anio", IIf(modoPer = "ANIO", "PRIMARY", "NEUTRAL")
    ActualizarBoton ws, "btn_dash_todo", IIf(modoPer = "TODO", "PRIMARY", "NEUTRAL")
    On Error GoTo 0

    Set dRec = NuevoDic(): Set dServCerr = NuevoDic(): Set dServAb = NuevoDic()
    Set dAbFases = NuevoDic(): Set dMotEsp = NuevoDic(): Set dProy = NuevoDic(): Set dTtm15Mes = NuevoDic()
    Set dIniProv = NuevoDic(): Set dAtpWin = NuevoDic(): Set dConcMes = NuevoDic(): Set dCommMes = NuevoDic()
    Set dProyTipo = ConstruirMapaTipoProyecto(datos, n)
    fasesRes = LeerFases()

    For i = 0 To 4
        Select Case i
            Case 0: dMotEsp("Cliente") = 0&
            Case 1: dMotEsp("TX") = 0&
            Case 2: dMotEsp("Contratista") = 0&
            Case 3: dMotEsp("FoA") = 0&
            Case 4: dMotEsp("Lider GDP") = 0&
        End Select
    Next

    ' dRec(nombre) = Array(0:cerrPer, 1:cerrEnTgt, 2:cerrFuTgt, 3:enProceso, 4:enEspera,
    '                      5:hoyAprovPlan, 6:hoyPlan, 7:provDiasSum, 8:provDiasCnt, 9:concPts)
    dSinEsp = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
    rec = LeerRecursos()
    If IsArray(rec) Then
        For i = LBound(rec) To UBound(rec)
            dRec(rec(i)) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
        Next
    End If

    ' Pre-pasada: primer Inicio fase en Provisión + único ganador global ATP por proyecto
    wAtp = ValorATPConciliacion()
    For j = 1 To n
        b = Txt(datos(j, C_BANDEJA))
        tNom = Txt(datos(j, C_TAREA))
        pKey = ClaveProyecto(datos(j, C_ID_SIP), datos(j, C_PROYECTO))
        If Len(pKey) > 0 And EsFaseBandejaProvision(tNom) Then
            dIniFaseProv = datos(j, C_INICIO)
            If VarType(dIniFaseProv) = vbDate Then
                If Not dIniProv.Exists(pKey) Then
                    dIniProv(pKey) = Int(dIniFaseProv)
                ElseIf Int(dIniFaseProv) < CDate(dIniProv(pKey)) Then
                    dIniProv(pKey) = Int(dIniFaseProv)
                End If
            End If
        End If
        idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(j, C_TIPO)), dProyTipo, pKey)
        If EsCerradaConciliable(datos, j, dProyTipo, fasesRes) Then
            If FilaTieneATPEfectivo(datos, j) Then
                pKeyC = pKey: If Len(pKeyC) = 0 Then pKeyC = UCase$(Trim$(Txt(datos(j, C_CLAVE))))
                prAtp = PrioridadFilaATP(idxC, Len(Trim$(Txt(datos(j, C_ENCARGADO)))) > 0)
                If Not dAtpWin.Exists(pKeyC) Then
                    dAtpWin(pKeyC) = Array(j, prAtp)
                ElseIf prAtp > CLng(dAtpWin(pKeyC)(1)) Then
                    dAtpWin(pKeyC) = Array(j, prAtp)
                End If
            End If
        End If
    Next

    ' Planificación del día hábil actual (para % Cumplimiento real cuando Período = HOY, deduplicado por proyecto)
    Set dPlanHoy = RecolectarAsignadasDelDia(datos, n, hoy, dProyTipo, fasesRes)
    For Each pPlanKey In dPlanHoy.Keys
        planIt = dPlanHoy(pPlanKey)
        hoyPlanCnt = hoyPlanCnt + 1
        If CBool(planIt(2)) Then hoyAprovPlanCnt = hoyAprovPlanCnt + 1
        enc = CStr(planIt(3))
        If Len(enc) > 0 Then
            If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
            a = dRec(enc)
            a(6) = CLng(a(6)) + 1
            If CBool(planIt(2)) Then a(5) = CLng(a(5)) + 1
            dRec(enc) = a
        End If
    Next

    ' ---------------- Recorrido principal de BD_Proyectos ----------------
    For j = 1 To n
        b = Txt(datos(j, C_BANDEJA))
        tNom = Txt(datos(j, C_TAREA))
        enc = Trim$(Txt(datos(j, C_ENCARGADO)))
        pKey = ClaveProyecto(datos(j, C_ID_SIP), datos(j, C_PROYECTO))

      If EsRecursoProvisionOBlanco(enc) Then
        If EsCerradaDash(datos, j, dProyTipo, fasesRes) Then
            totCerrHist = totCerrHist + 1
            v = FechaCierreUnificada(datos, j)
            esSeg = EsSegCPE(datos, j)
            If EsDelMes(v, hoy) Then
                mesCntProm = mesCntProm + 1
                If esSeg Then diario(Day(v), 1) = diario(Day(v), 1) + 1 Else diario(Day(v), 0) = diario(Day(v), 0) + 1
            End If
            If VarType(v) = vbDate Then
                ymComm = Format$(v, "yyyy-mm")
                If Not dCommMes.Exists(ymComm) Then dCommMes(ymComm) = Array(0&, 0&)
                cMesA = dCommMes(ymComm)
                If EsProyectoCerradoComercial(Txt(datos(j, C_STATUS_PROY)), datos(j, C_FECHA_CIERRE_ING), Txt(datos(j, C_MES_CIERRE_ING))) Then
                    cMesA(0) = CLng(cMesA(0)) + 1
                Else
                    cMesA(1) = CLng(cMesA(1)) + 1
                End If
                dCommMes(ymComm) = cMesA
            End If

            If CumplePeriodoDash(v, modoPer, hoy) Then
                perCerr = perCerr + 1
                esCommFin = EsProyectoCerradoComercial(Txt(datos(j, C_STATUS_PROY)), datos(j, C_FECHA_CIERRE_ING), Txt(datos(j, C_MES_CIERRE_ING)))
                If esCommFin Then perFinalizados = perFinalizados + 1 Else perProyAbiertos = perProyAbiertos + 1
                If b = B_CERRADO_SIP Then
                    perSip = perSip + 1
                ElseIf esSeg Then
                    perSeg = perSeg + 1
                Else
                    perAprov = perAprov + 1
                End If

                srv = Trim$(Txt(datos(j, C_SERVICIO))): If Len(srv) = 0 Then srv = "(Sin servicio)"
                dServCerr(srv) = CLng(dServCerr(srv)) + 1

                pausaP = CLng(Val(Txt(datos(j, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
                dIniP = FechaInicioFaseTarget(datos, j)
                slaLim = TargetDiasFase(tNom, Txt(datos(j, C_TIPO)))
                If slaLim > 0 And VarType(dIniP) = vbDate And VarType(v) = vbDate And b <> B_AVANZAR Then
                    dNetP = DiasHabilesEntre(Int(dIniP), Int(v)) - pausaP: If dNetP < 0 Then dNetP = 0
                    If dNetP < slaLim Then perCerrEnTgt = perCerrEnTgt + 1 Else perCerrFuTgt = perCerrFuTgt + 1
                End If

                ' Días en Provisión (desde caída 1ra fase/pregunta en Provisión -> cierre)
                dIniFaseProv = Empty
                If Len(pKey) > 0 And dIniProv.Exists(pKey) Then
                    dIniFaseProv = dIniProv(pKey)
                Else
                    dIniFaseProv = dIniP
                End If
                dAt = -1
                If VarType(dIniFaseProv) = vbDate And VarType(v) = vbDate Then
                    dAt = DiasHabilesEntre(Int(dIniFaseProv), Int(v)) - pausaP: If dAt < 0 Then dAt = 0
                    provSumPer = provSumPer + dAt
                    provCntPer = provCntPer + 1
                End If

                If Len(enc) > 0 Then
                    If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                    a = dRec(enc)
                Else
                    a = dSinEsp
                    espHasUn = True
                End If
                a(0) = CLng(a(0)) + 1
                If slaLim > 0 And VarType(dIniP) = vbDate And VarType(v) = vbDate And b <> B_AVANZAR Then
                    If dNetP < slaLim Then a(1) = CLng(a(1)) + 1 Else a(2) = CLng(a(2)) + 1
                End If
                If dAt >= 0 Then
                    a(7) = CLng(a(7)) + dAt
                    a(8) = CLng(a(8)) + 1
                End If
                If Len(enc) > 0 Then dRec(enc) = a Else dSinEsp = a
            End If
        End If

        ' Conciliadas ponderadas (Core C + Manuales cobrables; ATP=0) usando la misma fecha unificada
        idxC = IndiceCoreConciliacionProy(tNom, Txt(datos(j, C_TIPO)), dProyTipo, pKey)
        If EsCerradaConciliable(datos, j, dProyTipo, fasesRes) Then
            v = FechaCierreConciliacion(datos, j)
            pKeyC = pKey: If Len(pKeyC) = 0 Then pKeyC = UCase$(Trim$(Txt(datos(j, C_CLAVE))))
            esWinAtpR = False
            If dAtpWin.Exists(pKeyC) Then
                If CLng(dAtpWin(pKeyC)(0)) = j Then esWinAtpR = True
            End If
            ptsRow = ValorActividadConciliacion(IIf(idxC = 4, TAREA_DESINC_OFICIAL, tNom))
            If VarType(v) = vbDate Then
                ymConc = Format$(v, "yyyy-mm")
                dConcMes(ymConc) = CDbl(dConcMes(ymConc)) + ptsRow + IIf(esWinAtpR, wAtp, 0#)
            End If
            If CumplePeriodoDash(v, modoPer, hoy) Then
                perConcPts = perConcPts + ptsRow
                If Len(enc) > 0 Then
                    If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                    a = dRec(enc): a(9) = CDbl(a(9)) + ptsRow: dRec(enc) = a
                Else
                    dSinEsp(9) = CDbl(dSinEsp(9)) + ptsRow: espHasUn = True
                End If
                If esWinAtpR Then
                    perAtpCnt = perAtpCnt + 1
                    perAtpPts = perAtpPts + wAtp
                    perConcPts = perConcPts + wAtp
                    If Len(enc) > 0 Then
                        If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                        a = dRec(enc): a(9) = CDbl(a(9)) + wAtp: dRec(enc) = a
                    Else
                        dSinEsp(9) = CDbl(dSinEsp(9)) + wAtp: espHasUn = True
                    End If
                End If
            End If
        End If

        ' Acumulación dProy para Historial_Mensual
        If Len(pKey) > 0 And b <> B_AVANZAR Then
            If Not dProy.Exists(pKey) Then dProy(pKey) = Array(Empty, 0&, False, False, False, Empty, "")
            pInfo = dProy(pKey)
            If VarType(datos(j, C_INI_PROY)) = vbDate Then
                If VarType(pInfo(0)) <> vbDate Then
                    pInfo(0) = Int(datos(j, C_INI_PROY))
                ElseIf Int(datos(j, C_INI_PROY)) < pInfo(0) Then
                    pInfo(0) = Int(datos(j, C_INI_PROY))
                End If
            End If
            pInfo(1) = CLng(pInfo(1)) + CLng(Val(Txt(datos(j, C_DIAS_PAUSA))))
            If EsFaseAbiertaTTM(b) Then pInfo(2) = True
            If b = B_ESPERA Then pInfo(3) = True
            If EsCerradaDash(datos, j, dProyTipo, fasesRes) Then
                pInfo(4) = True
                If VarType(datos(j, C_FIN_PROY)) = vbDate Then
                    v = Int(datos(j, C_FIN_PROY))
                Else
                    v = FechaCierreUnificada(datos, j)
                End If
                If VarType(v) = vbDate Then
                    If VarType(pInfo(5)) <> vbDate Then
                        pInfo(5) = Int(v)
                    ElseIf Int(v) > pInfo(5) Then
                        pInfo(5) = Int(v)
                    End If
                End If
            End If
            If Len(enc) > 0 Then pInfo(6) = enc
            dProy(pKey) = pInfo
        End If
      End If

      ' V61: Cartera Abierta incluye TODAS las fases abiertas de Provisión (sin excluir por encargado), separando Monitoreo / Revisar
      If EsPendiente(b) Then
          kPend = kPend + 1
          abTot = abTot + 1
          srv = Trim$(Txt(datos(j, C_SERVICIO))): If Len(srv) = 0 Then srv = "(Sin servicio)"
          dServAb(srv) = CLng(dServAb(srv)) + 1

          esMonRevRow = False
          If b = B_POR_ASIGNAR Or b = B_EN_PROCESO Then
              esMonRevRow = EsSoloRevisarYAvanzar(tNom, Txt(datos(j, C_OBS)), Txt(datos(j, C_TIPO)), Txt(datos(j, C_SERVICIO)), fasesRes)
          End If

          Select Case b
              Case B_POR_ASIGNAR, B_EN_PROCESO
                  If esMonRevRow Then
                      kMonRev = kMonRev + 1
                  Else
                      kEnProc = kEnProc + 1
                      If EsRecursoProvisionOBlanco(enc) Then
                          If Len(enc) > 0 Then
                              If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                              Sumar dRec, enc, 3
                          Else
                              dSinEsp(3) = CLng(dSinEsp(3)) + 1: espHasUn = True
                          End If
                      End If
                  End If
              Case B_ESPERA
                  kEspCli = kEspCli + 1
                  If EsRecursoProvisionOBlanco(enc) Then
                      If Len(enc) > 0 Then
                          If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                          Sumar dRec, enc, 4
                      Else
                          dSinEsp(4) = CLng(dSinEsp(4)) + 1: espHasUn = True
                      End If
                  End If
                  tmp = NormalizarMotivoEspera(datos(j, C_MOTIVO_ESPERA))
                  If Len(CStr(tmp)) = 0 Then tmp = "Cliente"
                  dMotEsp(CStr(tmp)) = CLng(dMotEsp(CStr(tmp))) + 1
              Case B_ESPERA_CPE
                  kEspCpe = kEspCpe + 1
                  If EsRecursoProvisionOBlanco(enc) Then
                      If Len(enc) > 0 Then
                          If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                          Sumar dRec, enc, 4
                      Else
                          dSinEsp(4) = CLng(dSinEsp(4)) + 1: espHasUn = True
                      End If
                  End If
          End Select

          If Not dAbFases.Exists(tNom) Then dAbFases(tNom) = Array(0&, 0&, 0&, 0&, 0&)
          a = dAbFases(tNom)
          If b = B_ESPERA Then
              a(2) = CLng(a(2)) + 1
          Else
              slaLim = TargetDiasFase(tNom, Txt(datos(j, C_TIPO)))
              dIniP = FechaInicioFaseTarget(datos, j)
              pausaP = CLng(Val(Txt(datos(j, C_DIAS_PAUSA)))): If pausaP < 0 Then pausaP = 0
              If slaLim <= 0 Or VarType(dIniP) <> vbDate Then
                  a(3) = CLng(a(3)) + 1
                  abSinFecha = abSinFecha + 1
              Else
                  dNetP = DiasHabilesEntre(Int(dIniP), hoy) - pausaP: If dNetP < 0 Then dNetP = 0
                  If dNetP >= slaLim Then
                      a(1) = CLng(a(1)) + 1
                      abFuTgt = abFuTgt + 1
                  Else
                      a(0) = CLng(a(0)) + 1
                      abEnTgt = abEnTgt + 1
                      If dNetP >= slaLim - 1 Then abRiesgo = abRiesgo + 1
                  End If
              End If
              dIniTtm = datos(j, C_INI_PROY)
              If VarType(dIniTtm) = vbDate Then
                  dNet15 = DiasHabilesEntre(Int(dIniTtm), hoy) - pausaP: If dNet15 < 0 Then dNet15 = 0
                  If dNet15 >= TTM_DIAS_HABILES Then abFuTtm15 = abFuTtm15 + 1
              End If
          End If
          a(4) = CLng(a(4)) + 1
          dAbFases(tNom) = a
      End If
    Next

    ' Integrar Actividades Manuales cobrables completadas y descontar "No cobrar en conciliación"
    LeerManualesCobrables manRows, nManAll
    For i = 1 To nManAll
        manRow = manRows(i)
        ymConc = CStr(manRow(4))
        If Len(ymConc) = 7 Then dConcMes(ymConc) = CDbl(dConcMes(ymConc)) + CDbl(manRow(8))
        If CumplePeriodoDash(manRow(3), modoPer, hoy) Then
            perManCnt = perManCnt + 1
            perManPts = perManPts + CDbl(manRow(8))
            perConcPts = perConcPts + CDbl(manRow(8))
            enc = Trim$(CStr(manRow(2)))
            If Len(enc) > 0 And enc <> "(en blanco)" And EsRecursoProvisionOBlanco(enc) Then
                If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                a = dRec(enc): a(9) = CDbl(a(9)) + CDbl(manRow(8)): dRec(enc) = a
            Else
                dSinEsp(9) = CDbl(dSinEsp(9)) + CDbl(manRow(8)): espHasUn = True
            End If
        End If
    Next
    EvaluarManualesDescuento datos, n, dProyTipo, fasesRes, descRows, nDescAll
    For i = 1 To nDescAll
        descRow = descRows(i)
        If CBool(descRow(10)) Then
            ymConc = CStr(descRow(4))
            If Len(ymConc) = 7 Then dConcMes(ymConc) = CDbl(dConcMes(ymConc)) - CDbl(descRow(8))
            If CumplePeriodoDash(descRow(3), modoPer, hoy) Then
                perDescCnt = perDescCnt + 1
                perDescPts = perDescPts + CDbl(descRow(8))
                perConcPts = perConcPts - CDbl(descRow(8))
                enc = Trim$(CStr(descRow(2)))
                If Len(enc) > 0 And enc <> "(en blanco)" And EsRecursoProvisionOBlanco(enc) Then
                    If Not dRec.Exists(enc) Then dRec(enc) = Array(0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0&, 0#)
                    a = dRec(enc): a(9) = CDbl(a(9)) - CDbl(descRow(8)): dRec(enc) = a
                Else
                    dSinEsp(9) = CDbl(dSinEsp(9)) - CDbl(descRow(8)): espHasUn = True
                End If
            End If
        End If
    Next

    ' ---------------- Consolidado TTM 15d global por proyecto (dProy) ----------------
    For Each k In dProy.Keys
        pInfo = dProy(k)
        dIniP = pInfo(0)
        If VarType(dIniP) = vbDate Then
            pausaP = CLng(pInfo(1)): If pausaP < 0 Then pausaP = 0
            If Not CBool(pInfo(2)) And Not CBool(pInfo(3)) And CBool(pInfo(4)) Then
                dFinP = pInfo(5)
                If VarType(dFinP) <> vbDate Then dFinP = hoy
                dNet15 = DiasHabilesEntre(Int(dIniP), Int(dFinP)) - pausaP
                If dNet15 < 0 Then dNet15 = 0
                ym15 = Format$(dFinP, "yyyy-mm")
                If Not dTtm15Mes.Exists(ym15) Then dTtm15Mes(ym15) = Array(0&, 0&)
                t15A = dTtm15Mes(ym15)
                If dNet15 < TTM_DIAS_HABILES Then t15A(0) = CLng(t15A(0)) + 1 Else t15A(1) = CLng(t15A(1)) + 1
                dTtm15Mes(ym15) = t15A
                If CumplePeriodoDash(dFinP, modoPer, hoy) Then
                    perE2ESum = perE2ESum + dNet15
                    perE2ECnt = perE2ECnt + 1
                    If dNet15 < TTM_DIAS_HABILES Then perTtm15En = perTtm15En + 1 Else perTtm15Fu = perTtm15Fu + 1
                End If
            End If
        End If
    Next

    ' ---------------- Persistir Historial_Mensual y actualizar hoja "Conciliación" ----------------
    mesesHist = ActualizarHistorialMensual(datos, n, dProy, hoy, kEnProc, kEspCpe, kEspCli, kSoloAvz, kPend, _
                                           perCerrEnTgt, 0&, perCerrFuTgt, kEspCli)
    ActualizarConciliacion datos, n

    ' Días hábiles efectivos del período seleccionado para Promedio Diario Hábil
    Select Case modoPer
        Case "DIA"
            diasHabPer = 1
        Case "ANIO"
            iniAnio = DateSerial(Year(hoy), 1, 1)
            fIniMesTTM = DateSerial(CLng(Left$(MES_INICIO_TTM, 4)), CLng(Right$(MES_INICIO_TTM, 2)), 1)
            If fIniMesTTM > iniAnio And fIniMesTTM <= hoy Then iniAnio = fIniMesTTM
            diasHabPer = DiasHabilesMes(iniAnio, hoy)
            If diasHabPer < 1 Then diasHabPer = 1
        Case "TODO"
            diasHabPer = 0
            If IsArray(mesesHist) Then
                For p = LBound(mesesHist) To UBound(mesesHist)
                    diasHabPer = diasHabPer + CLng(mesesHist(p)(4))
                Next
            End If
            If diasHabPer < 1 Then diasHabPer = diasHab
        Case Else
            diasHabPer = diasHab
    End Select

    If diasHab > 0 Then promDiarioMes = mesCntProm / diasHab Else promDiarioMes = 0
    If diasHabPer > 0 Then promDiarioPer = perCerr / diasHabPer Else promDiarioPer = 0

    If modoPer = "DIA" Then
        cumNum = hoyAprovPlanCnt: cumDen = hoyPlanCnt
    Else
        cumNum = perCerr: cumDen = perCerr + kEnProc
    End If

    ws.Range("G2").Value = "Corte: " & Format$(Now, "dd/mm/yyyy hh:mm") & "   ·   Período: " & lblPer & "   ·   Hist. cerradas: " & totCerrHist

    ' ---------------- BLOQUE 1 KPIs: PROYECTOS CERRADOS, ACTIVIDADES Y TARGET ----------------
    ws.Range("B3").Value = "BLOQUE 1 · PROYECTOS CERRADOS, ACTIVIDADES Y CONTROL TARGET POR FASE (" & UCase$(lblPer) & ")"
    KpiTile ws, 4, 2, "PROYECTOS CERRADOS (" & UCase$(modoPer) & ")", perCerr, _
            perAprov & " Aprov. · " & perSeg & " CPE · " & perSip & " SIP+", RGB(27, 54, 93)
    KpiTile ws, 4, 4, "ACTIVIDADES (" & UCase$(modoPer) & ")", Round(perConcPts, 2), _
            "Man: +" & perManCnt & IIf(perDescCnt > 0, " / -" & perDescCnt, "") & " · ATP mon.: " & perAtpCnt, RGB(37, 99, 235), "0.##"
    KpiTile ws, 4, 6, "CERRADOS EN TARGET", perCerrEnTgt, _
            IIf((perCerrEnTgt + perCerrFuTgt) > 0, Porcentaje(perCerrEnTgt, perCerrEnTgt + perCerrFuTgt) & " efectividad", "sin eval."), RGB(46, 125, 50)
    KpiTile ws, 4, 8, "CERRADOS FUERA TARGET", perCerrFuTgt, _
            IIf((perCerrEnTgt + perCerrFuTgt) > 0, Porcentaje(perCerrFuTgt, perCerrEnTgt + perCerrFuTgt) & " vencidas en fase", "0 eval."), IIf(perCerrFuTgt > 0, RGB(192, 57, 43), RGB(46, 125, 50))
    KpiTile ws, 4, 10, "PROMEDIO DIARIO HÁBIL", promDiarioPer, _
            perCerr & " cerr. en " & diasHabPer & " d. háb.", RGB(27, 54, 93), "0.0"
    If perCerr > 0 Then
        KpiTile ws, 4, 12, "% PROY. FINALIZADOS", Proporcion(perFinalizados, perCerr), _
                perFinalizados & " Activ. Com. · " & perProyAbiertos & " Proy. Ab.", _
                IIf(Proporcion(perFinalizados, perCerr) >= 0.6, RGB(46, 125, 50), RGB(27, 54, 93)), "0.0%"
    Else
        KpiTile ws, 4, 12, "% PROY. FINALIZADOS", "—", "sin cierres", RGB(132, 151, 176), "@"
    End If

    ' ---------------- BLOQUE 2 KPIs: CARTERA ABIERTA VIVA Y PROYECTOS EN ESPERA ----------------
    ws.Range("B8").Value = "BLOQUE 2 · CARTERA ABIERTA ACTUAL, TARGET POR FASE (EJEC.) Y PROYECTOS EN ESPERA (VIVO)"
    KpiTile ws, 9, 2, "TOTAL ABIERTOS (VIVO)", abTot, _
            "Proc:" & kEnProc & " · Mon:" & kMonRev & " · CPE?:" & kEspCpe & " · Esp:" & kEspCli, RGB(27, 54, 93)
    KpiTile ws, 9, 4, "ABIERTOS EN TARGET", abEnTgt, _
            "Últ.día: " & abRiesgo & " · No apl./Sin f.: " & abSinFecha, RGB(46, 125, 50)
    KpiTile ws, 9, 6, "ABIERTOS FUERA TARGET", abFuTgt, _
            "Vencidas fase (solo ejecución)", IIf(abFuTgt > 0, RGB(192, 57, 43), RGB(46, 125, 50))
    KpiTile ws, 9, 8, "PROYECTOS EN ESPERA", kEspCli, _
            "Cli:" & CLng(dMotEsp("Cliente")) & " TX:" & CLng(dMotEsp("TX")) & " Contr:" & CLng(dMotEsp("Contratista")) & " FoA:" & CLng(dMotEsp("FoA")) & " GDP:" & CLng(dMotEsp("Lider GDP")), RGB(102, 117, 140)
    If cumDen > 0 Then
        KpiTile ws, 9, 10, IIf(modoPer = "DIA", "% CUMPL. HOY", "% AVANCE PERÍODO"), Proporcion(cumNum, cumDen), _
                cumNum & "/" & cumDen & IIf(modoPer = "DIA", " asignadas hoy", " cerr./(cerr.+proc.)"), IIf(Proporcion(cumNum, cumDen) >= 0.7, RGB(46, 125, 50), RGB(27, 54, 93)), "0.0%"
    Else
        KpiTile ws, 9, 10, IIf(modoPer = "DIA", "% CUMPL. HOY", "% AVANCE PERÍODO"), "—", "sin actividad", RGB(132, 151, 176), "@"
    End If
    KpiTile ws, 9, 12, "MANUALES (+)", perManCnt, _
            Round(perManPts, 2) & " act. · ATP mon.: " & perAtpCnt, RGB(74, 144, 217)

    ' ---------------- Ordenar especialistas por Cerradas + Conciliadas desc (+ fila SIP+ si hay sin especialista) ----------------
    nRec = dRec.Count
    ReDim recs(0 To nRec)
    i = 0
    If nRec > 0 Then
        For Each k In dRec.Keys
            a = dRec(k)
            recs(i) = Array(CStr(k), CLng(a(0)), CLng(a(1)), CLng(a(2)), CLng(a(3)), CLng(a(4)), _
                            CLng(a(5)), CLng(a(6)), CLng(a(7)), CLng(a(8)), CDbl(a(9)))
            i = i + 1
        Next
        For p = 0 To nRec - 2
            For q = p + 1 To nRec - 1
                If (CLng(recs(q)(1)) > CLng(recs(p)(1))) Or (CLng(recs(q)(1)) = CLng(recs(p)(1)) And CDbl(recs(q)(10)) > CDbl(recs(p)(10))) Then
                    tmp = recs(p): recs(p) = recs(q): recs(q) = tmp
                End If
            Next
        Next
    End If
    If espHasUn And (CLng(dSinEsp(0)) > 0 Or CDbl(dSinEsp(9)) > 0 Or CLng(dSinEsp(3)) > 0 Or CLng(dSinEsp(4)) > 0) Then
        recs(nRec) = Array("(Sin especialista / SIP+)", CLng(dSinEsp(0)), CLng(dSinEsp(1)), CLng(dSinEsp(2)), CLng(dSinEsp(3)), CLng(dSinEsp(4)), _
                           CLng(dSinEsp(5)), CLng(dSinEsp(6)), CLng(dSinEsp(7)), CLng(dSinEsp(8)), CDbl(dSinEsp(9)))
        nRec = nRec + 1
    End If
    If nRec > 0 Then ReDim Preserve recs(0 To nRec - 1)

    ' ---------------- Escribir auxiliares y construir los 9 gráficos ordenados V61 ----------------
    EscribirGraficosDashboard ws, hoy, iniMes, diario, promDiarioMes, mesCntProm, lblPer, _
                              recs, nRec, mesesHist, dServCerr, dServAb, dAbFases, dMotEsp, dCommMes

    ' ---------------- TABLA 1: INDICADORES INDIVIDUALES POR ESPECIALISTA (SIN HORA INICIO/FIN) ----------------
    ultClear = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ultClear < 165 Then ultClear = 165
    With ws.Range(ws.Cells(95, 1), ws.Cells(ultClear, 26))
        .UnMerge
        .FormatConditions.Delete
        .Clear
    End With

    f = 95
    TituloSeccion ws, f, 2, 13, "Indicadores individuales por especialista · " & lblPer, _
                  "Proyectos Cerrados, Actividades, Promedio diario hábil, % Cumplimiento/Avance y Target por fase", 8
    f = f + 1
    ConcEncabezadoTabla ws, f, 2, Array("Especialista", "Proy. Cerrados", "Actividades", "Prom./d.háb.", _
                                          IIf(modoPer = "DIA", "Planif. Hoy", "Cerr.+Proc."), "% Cumplim.", _
                                          "En Target", "Fuera Target", "% Efect.", "Días Prov.", "En Proceso", "En Espera")
    If nRec > 0 Then
        For p = 0 To nRec - 1
            f = f + 1
            cPtsEsp = CDbl(recs(p)(10))
            If diasHabPer > 0 Then promInd = Round(CLng(recs(p)(1)) / diasHabPer, 1) Else promInd = 0
            If modoPer = "DIA" Then
                If CLng(recs(p)(7)) > 0 Then cumInd = Proporcion(CLng(recs(p)(6)), CLng(recs(p)(7))) Else cumInd = "—"
            Else
                If (CLng(recs(p)(1)) + CLng(recs(p)(4))) > 0 Then cumInd = Proporcion(CLng(recs(p)(1)), CLng(recs(p)(1)) + CLng(recs(p)(4))) Else cumInd = "—"
            End If
            If (CLng(recs(p)(2)) + CLng(recs(p)(3))) > 0 Then efInd = Proporcion(CLng(recs(p)(2)), CLng(recs(p)(2)) + CLng(recs(p)(3))) Else efInd = "—"
            If CLng(recs(p)(9)) > 0 Then provInd = Round(CLng(recs(p)(8)) / CLng(recs(p)(9)), 1) Else provInd = "—"

            ConcFilaTabla ws, f, 2, 13, Array(recs(p)(0), recs(p)(1), Round(cPtsEsp, 2), promInd, _
                                              IIf(modoPer = "DIA", CLng(recs(p)(7)), CLng(recs(p)(1)) + CLng(recs(p)(4))), _
                                              cumInd, recs(p)(2), recs(p)(3), efInd, provInd, recs(p)(4), recs(p)(5))
            ws.Cells(f, 4).NumberFormat = "0.##"
            ws.Cells(f, 5).NumberFormat = "0.0"
            If VarType(cumInd) <> vbString Then ws.Cells(f, 7).NumberFormat = "0.0%"
            If (CLng(recs(p)(2)) + CLng(recs(p)(3))) > 0 Then ws.Cells(f, 10).NumberFormat = "0.0%"
            If CLng(recs(p)(9)) > 0 Then ws.Cells(f, 11).NumberFormat = "0.0"
            If CLng(recs(p)(3)) > 0 Then ws.Cells(f, 9).Font.Color = RGB(192, 57, 43): ws.Cells(f, 9).Font.Bold = True

            totEsp(0) = totEsp(0) + CLng(recs(p)(1))
            totEsp(1) = totEsp(1) + cPtsEsp
            totEsp(2) = totEsp(2) + IIf(modoPer = "DIA", CLng(recs(p)(7)), CLng(recs(p)(1)) + CLng(recs(p)(4)))
            totEsp(3) = totEsp(3) + CLng(recs(p)(6))
            totEsp(4) = totEsp(4) + CLng(recs(p)(7))
            totEsp(5) = totEsp(5) + CLng(recs(p)(2))
            totEsp(6) = totEsp(6) + CLng(recs(p)(3))
            totEsp(7) = totEsp(7) + CLng(recs(p)(8))
            totEsp(8) = totEsp(8) + CLng(recs(p)(9))
            totEsp(9) = totEsp(9) + CLng(recs(p)(4))
            totEsp(10) = totEsp(10) + CLng(recs(p)(5))
        Next
    End If
    f = f + 1
    If diasHabPer > 0 Then promEq = Round(totEsp(0) / diasHabPer, 1) Else promEq = 0
    If modoPer = "DIA" Then
        If totEsp(4) > 0 Then cumEq = Proporcion(totEsp(3), totEsp(4)) Else cumEq = "—"
    Else
        If totEsp(2) > 0 Then cumEq = Proporcion(totEsp(0), totEsp(2)) Else cumEq = "—"
    End If
    If (totEsp(5) + totEsp(6)) > 0 Then efEq = Proporcion(totEsp(5), totEsp(5) + totEsp(6)) Else efEq = "—"
    If totEsp(8) > 0 Then provEq = Round(totEsp(7) / totEsp(8), 1) Else provEq = "—"
    ConcFilaTabla ws, f, 2, 13, Array("Total Equipo", CLng(totEsp(0)), Round(totEsp(1), 2), promEq, CLng(totEsp(2)), cumEq, _
                                      CLng(totEsp(5)), CLng(totEsp(6)), efEq, provEq, CLng(totEsp(9)), CLng(totEsp(10))), True
    ws.Cells(f, 4).NumberFormat = "0.##"
    ws.Cells(f, 5).NumberFormat = "0.0"
    If VarType(cumEq) <> vbString Then ws.Cells(f, 7).NumberFormat = "0.0%"
    If (totEsp(5) + totEsp(6)) > 0 Then ws.Cells(f, 10).NumberFormat = "0.0%"
    If totEsp(8) > 0 Then ws.Cells(f, 11).NumberFormat = "0.0"

    ' ---------------- TABLA 2: RESULTADOS MENSUALES Y SUMATORIA ANUAL ----------------
    Dim vFinRow As Long, vAbRow As Long, vFinPct As Variant, vProvTxtRow As String
    Dim vProvD As Double, totFinYr As Long, totAbYr As Long, totFinGt As Long, totAbGt As Long
    f = f + 3
    TituloSeccion ws, f, 2, 13, "Resultados Mensuales y Sumatoria Anual · Producción, Target (Ejec.) y Finalización", _
                  "Proyectos Cerrados, Actividades, Prom./Día hábil, Target fase, Días en Provisión (d. háb.) y % Finalizados (Activ. Com.)", 9
    f = f + 1
    ConcEncabezadoTabla ws, f, 2, Array("Mes", "Proy. Cerrados", "Actividades", "Días Háb.", "Prom./Día", _
                                          "En Target", "Fuera Target", "% Target", "Días Prov. (d)", "Finaliz. Com.", "Proy. Abierto", "% Finaliz.")
    If IsArray(mesesHist) Then
        curYearH = ""
        For p = LBound(mesesHist) To UBound(mesesHist)
            rowH = mesesHist(p)
            ymConc = CStr(rowH(0))
            yrRow = Left$(ymConc, 4)
            If Len(curYearH) > 0 And yrRow <> curYearH And hasYrRows Then
                f = f + 1
                If yrSum(7) > 0 Then vProvTxtRow = Format$(yrSum(6) / yrSum(7), "0.0") Else vProvTxtRow = "—"
                If (totFinYr + totAbYr) > 0 Then vFinPct = Proporcion(totFinYr, totFinYr + totAbYr) Else vFinPct = "—"
                ws.Cells(f, 10).NumberFormat = "@"
                ConcFilaTabla ws, f, 2, 13, Array("Subtotal " & curYearH, CLng(yrSum(0)), Round(yrSum(1), 2), CLng(yrSum(2)), _
                    IIf(yrSum(2) > 0, Round(yrSum(0) / yrSum(2), 1), 0), CLng(yrSum(3)), CLng(yrSum(4)), _
                    IIf((yrSum(3) + yrSum(4)) > 0, Proporcion(yrSum(3), yrSum(3) + yrSum(4)), "—"), _
                    vProvTxtRow, totFinYr, totAbYr, vFinPct), True
                ws.Cells(f, 4).NumberFormat = "0.##"
                ws.Cells(f, 6).NumberFormat = "0.0"
                If (yrSum(3) + yrSum(4)) > 0 Then ws.Cells(f, 9).NumberFormat = "0.0%"
                If (totFinYr + totAbYr) > 0 Then ws.Cells(f, 13).NumberFormat = "0.0%"
                For q = 0 To 11: yrSum(q) = 0: Next
                totFinYr = 0: totAbYr = 0
            End If
            curYearH = yrRow
            hasYrRows = True
            cPtsEsp = IIf(dConcMes.Exists(ymConc), CDbl(dConcMes(ymConc)), 0#)
            vFinRow = 0: vAbRow = 0
            If dCommMes.Exists(ymConc) Then
                vFinRow = CLng(dCommMes(ymConc)(0))
                vAbRow = CLng(dCommMes(ymConc)(1))
            End If
            If (vFinRow + vAbRow) > 0 Then vFinPct = Proporcion(vFinRow, vFinRow + vAbRow) Else vFinPct = "—"
            If CLng(rowH(15)) > 0 Then vProvTxtRow = Format$(CLng(rowH(14)) / CLng(rowH(15)), "0.0") Else vProvTxtRow = "—"
            f = f + 1
            ws.Cells(f, 2).NumberFormat = "@"
            ws.Cells(f, 10).NumberFormat = "@"
            ConcFilaTabla ws, f, 2, 13, Array(Right$(ymConc, 2) & "/" & yrRow, CLng(rowH(3)), Round(cPtsEsp, 2), CLng(rowH(4)), _
                IIf(CLng(rowH(4)) > 0, Round(CLng(rowH(3)) / CLng(rowH(4)), 1), 0), CLng(rowH(10)), CLng(rowH(12)), _
                IIf((CLng(rowH(10)) + CLng(rowH(12))) > 0, Proporcion(CLng(rowH(10)), CLng(rowH(10)) + CLng(rowH(12))), "—"), _
                vProvTxtRow, vFinRow, vAbRow, vFinPct)
            ws.Cells(f, 4).NumberFormat = "0.##"
            ws.Cells(f, 6).NumberFormat = "0.0"
            If (CLng(rowH(10)) + CLng(rowH(12))) > 0 Then ws.Cells(f, 9).NumberFormat = "0.0%"
            If (vFinRow + vAbRow) > 0 Then ws.Cells(f, 13).NumberFormat = "0.0%"
            yrSum(0) = yrSum(0) + CLng(rowH(3)): yrSum(1) = yrSum(1) + cPtsEsp: yrSum(2) = yrSum(2) + CLng(rowH(4))
            yrSum(3) = yrSum(3) + CLng(rowH(10)): yrSum(4) = yrSum(4) + CLng(rowH(12))
            yrSum(6) = yrSum(6) + CLng(rowH(14)): yrSum(7) = yrSum(7) + CLng(rowH(15))
            totFinYr = totFinYr + vFinRow: totAbYr = totAbYr + vAbRow
            gtSum(0) = gtSum(0) + CLng(rowH(3)): gtSum(1) = gtSum(1) + cPtsEsp: gtSum(2) = gtSum(2) + CLng(rowH(4))
            gtSum(3) = gtSum(3) + CLng(rowH(10)): gtSum(4) = gtSum(4) + CLng(rowH(12))
            gtSum(6) = gtSum(6) + CLng(rowH(14)): gtSum(7) = gtSum(7) + CLng(rowH(15))
            totFinGt = totFinGt + vFinRow: totAbGt = totAbGt + vAbRow
        Next
        If Len(curYearH) > 0 And hasYrRows Then
            f = f + 1
            If yrSum(7) > 0 Then vProvTxtRow = Format$(yrSum(6) / yrSum(7), "0.0") Else vProvTxtRow = "—"
            If (totFinYr + totAbYr) > 0 Then vFinPct = Proporcion(totFinYr, totFinYr + totAbYr) Else vFinPct = "—"
            ws.Cells(f, 10).NumberFormat = "@"
            ConcFilaTabla ws, f, 2, 13, Array("Subtotal " & curYearH, CLng(yrSum(0)), Round(yrSum(1), 2), CLng(yrSum(2)), _
                IIf(yrSum(2) > 0, Round(yrSum(0) / yrSum(2), 1), 0), CLng(yrSum(3)), CLng(yrSum(4)), _
                IIf((yrSum(3) + yrSum(4)) > 0, Proporcion(yrSum(3), yrSum(3) + yrSum(4)), "—"), _
                vProvTxtRow, totFinYr, totAbYr, vFinPct), True
            ws.Cells(f, 4).NumberFormat = "0.##"
            ws.Cells(f, 6).NumberFormat = "0.0"
            If (yrSum(3) + yrSum(4)) > 0 Then ws.Cells(f, 9).NumberFormat = "0.0%"
            If (totFinYr + totAbYr) > 0 Then ws.Cells(f, 13).NumberFormat = "0.0%"
        End If
        f = f + 1
        If gtSum(7) > 0 Then vProvTxtRow = Format$(gtSum(6) / gtSum(7), "0.0") Else vProvTxtRow = "—"
        If (totFinGt + totAbGt) > 0 Then vFinPct = Proporcion(totFinGt, totFinGt + totAbGt) Else vFinPct = "—"
        ws.Cells(f, 10).NumberFormat = "@"
        ConcFilaTabla ws, f, 2, 13, Array("Total General", CLng(gtSum(0)), Round(gtSum(1), 2), CLng(gtSum(2)), _
            IIf(gtSum(2) > 0, Round(gtSum(0) / gtSum(2), 1), 0), CLng(gtSum(3)), CLng(gtSum(4)), _
            IIf((gtSum(3) + gtSum(4)) > 0, Proporcion(gtSum(3), gtSum(3) + gtSum(4)), "—"), _
            vProvTxtRow, totFinGt, totAbGt, vFinPct), True
        ws.Cells(f, 4).NumberFormat = "0.##"
        ws.Cells(f, 6).NumberFormat = "0.0"
        If (gtSum(3) + gtSum(4)) > 0 Then ws.Cells(f, 9).NumberFormat = "0.0%"
        If (totFinGt + totAbGt) > 0 Then ws.Cells(f, 13).NumberFormat = "0.0%"
    End If

    EscribirTablaPlanificacionResumen ws, f + 3, datos, n, dProyTipo, fasesRes, hoy
End Sub

Private Function SiguienteDiaHabil(ByVal d As Date) As Date
    Dim guard As Long
    d = Int(d)
    Do While Not EsDiaHabil(d) And guard < 30
        d = d + 1
        guard = guard + 1
    Loop
    SiguienteDiaHabil = d
End Function

' Tabla 3 del Dashboard Excel: Control de Planificación (Semana / Mes / Año · Planificadas vs Ejecutadas · Target).
Private Sub EscribirTablaPlanificacionResumen(ByVal ws As Worksheet, ByVal fIni As Long, _
                                              ByRef datos As Variant, ByVal n As Long, _
                                              ByVal dProyTipo As Object, ByVal fases As Variant, ByVal hoy As Date)
    Dim f As Long, dSemIni As Date, dSemFin As Date, dMesIni As Date, dMesFin As Date, dAnioIni As Date, dAnioFin As Date
    Dim dow As Long, wsH As Worksheet, ultH As Long, evVals As Variant, r As Long
    Dim dtEv As Variant, dHab As Date, dHabKey As Long, acc As String, evEnc As String
    Dim evProy As String, evTar As String, idEv As String, dEvDay As Object, dSubEv As Object
    Dim dDayMap As Object, dBest As Object, prioT As Long, i As Long, b As String, tNom As String
    Dim esDone As Boolean, pKey As String, estTgt As String
    Dim fRef As Variant, dMatch As Date, idS As String, tEsq As String, kE1 As String, kE2 As String
    Dim dMatchSet As Object, dmK As Variant, cur As Variant, tomar As Boolean, idxCur As Long
    Dim tsNew As Variant, tsCur As Variant, isEnT As Boolean, isFuT As Boolean
    Dim perNames As Variant, perLo(0 To 2) As Date, perHi(0 To 2) As Date, idxP As Long
    Dim planCnt(0 To 2) As Long, ejecCnt(0 To 2) As Long, enTgt(0 To 2) As Long, fuTgt(0 To 2) As Long
    Dim manPlus(0 To 2) As Long, manPlusPlan(0 To 2) As Long, manDesc(0 To 2) As Long
    Dim wsMan As Worksheet, ultM As Long, dSeenM As Object, idM As String, cobroM As String, estM As String
    Dim dtM As Variant, dDateM As Date, pctC As Variant, pctT As Variant, subK As Variant
    Dim pNet As Long, eNet As Long

    dow = Weekday(hoy, vbMonday)
    dSemIni = Int(hoy) - (dow - 1)
    dSemFin = dSemIni + 4
    dMesIni = DateSerial(Year(hoy), Month(hoy), 1)
    dMesFin = DateSerial(Year(hoy), Month(hoy) + 1, 0)
    If dSemFin > dMesFin Then dMesFin = dSemFin
    dAnioIni = DateSerial(Year(hoy), 1, 1)
    dAnioFin = DateSerial(Year(hoy), 12, 31)

    Set dEvDay = NuevoDic()
    If ExisteHoja(HOJA_HIST) Then
        Set wsH = Hoja(HOJA_HIST)
        ultH = UltimaFila(wsH, 1)
        If ultH >= 2 Then
            evVals = wsH.Range(wsH.Cells(2, 1), wsH.Cells(ultH, 8)).Value
            For r = 1 To UBound(evVals, 1)
                dtEv = LeerFechaHoraCelda(evVals(r, 1))
                If VarType(dtEv) = vbDate Then
                    acc = SinAcentos(LCase$(Trim$(Txt(evVals(r, 4)))))
                    evEnc = Trim$(Txt(evVals(r, 7)))
                    If acc = "asignacion" And Len(evEnc) > 0 Then
                        dHab = SiguienteDiaHabil(Int(dtEv))
                        If dHab >= dAnioIni And dHab <= dAnioFin Then
                            dHabKey = CLng(dHab)
                            If Not dEvDay.Exists(dHabKey) Then Set dEvDay(dHabKey) = NuevoDic()
                            Set dSubEv = dEvDay(dHabKey)
                            evProy = Trim$(Txt(evVals(r, 2)))
                            evTar = Esqueleto(NormalizarTareaOficial(Txt(evVals(r, 3))))
                            idEv = ExtraerIdSip(evProy)
                            If Len(idEv) > 0 Then dSubEv(UCase$(idEv & "|" & evTar)) = True
                            If Len(evProy) > 0 Then dSubEv(UCase$(evProy & "|" & evTar)) = True
                        End If
                    End If
                End If
            Next
        End If
    End If

    Set dDayMap = NuevoDic()
    For i = 1 To n
        prioT = TipoElegibleAsignadasDelDia(datos, i, dProyTipo, fases)
        If prioT > 0 Then
            b = Txt(datos(i, C_BANDEJA))
            tNom = Txt(datos(i, C_TAREA))
            esDone = EsProvisionada(datos, i) Or EsCerradaConciliable(datos, i, dProyTipo, fases)
            pKey = ClaveProyecto(datos(i, C_ID_SIP), datos(i, C_PROYECTO))
            If Len(pKey) = 0 Then pKey = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
            Set dMatchSet = NuevoDic()

            If esDone Then
                fRef = FechaCierreEfectiva(datos, i)
                If VarType(fRef) <> vbDate Then fRef = FechaCierreUnificada(datos, i)
                If VarType(fRef) = vbDate Then
                    dMatch = Int(fRef)
                    If EsDiaHabil(dMatch) And dMatch >= dAnioIni And dMatch <= dAnioFin Then
                        dMatchSet(CLng(dMatch)) = True
                    End If
                End If
            ElseIf b = B_EN_PROCESO Or b = B_POR_ASIGNAR Then
                fRef = datos(i, C_INGRESO)
                If VarType(fRef) <> vbDate Then fRef = datos(i, C_CARGA)
                If VarType(fRef) = vbDate Then
                    dMatch = SiguienteDiaHabil(Int(fRef))
                    If dMatch >= dAnioIni And dMatch <= dAnioFin Then dMatchSet(CLng(dMatch)) = True
                End If
                idS = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
                If Len(idS) = 0 Then idS = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
                tEsq = Esqueleto(NormalizarTareaOficial(tNom))
                kE1 = IIf(Len(idS) > 0, UCase$(idS & "|" & tEsq), "")
                kE2 = UCase$(Trim$(Txt(datos(i, C_PROYECTO))) & "|" & tEsq)
                For Each dmK In dEvDay.Keys
                    Set dSubEv = dEvDay(dmK)
                    If (Len(kE1) > 0 And dSubEv.Exists(kE1)) Or dSubEv.Exists(kE2) Then
                        dMatchSet(CLng(dmK)) = True
                    End If
                Next
            End If

            If dMatchSet.Count > 0 Then
                estTgt = EstadoTiempoConciliacion(datos, i, esDone)
                isEnT = (estTgt = "En Target")
                isFuT = (estTgt = "Fuera Target")
                For Each dmK In dMatchSet.Keys
                    dHabKey = CLng(dmK)
                    If Not dDayMap.Exists(dHabKey) Then Set dDayMap(dHabKey) = NuevoDic()
                    Set dBest = dDayMap(dHabKey)
                    If Not dBest.Exists(pKey) Then
                        dBest(pKey) = Array(i, prioT, esDone, isEnT, isFuT)
                    Else
                        cur = dBest(pKey)
                        tomar = False
                        If prioT > CLng(cur(1)) Then
                            tomar = True
                        ElseIf prioT = CLng(cur(1)) Then
                            If esDone And Not CBool(cur(2)) Then
                                tomar = True
                            ElseIf esDone = CBool(cur(2)) Then
                                idxCur = CLng(cur(0))
                                tsNew = LeerFechaHoraCelda(datos(i, C_ACTUALIZ))
                                tsCur = LeerFechaHoraCelda(datos(idxCur, C_ACTUALIZ))
                                If VarType(tsNew) = vbDate And VarType(tsCur) = vbDate Then
                                    If CDbl(tsNew) > CDbl(tsCur) Then tomar = True
                                ElseIf VarType(tsNew) = vbDate And VarType(tsCur) <> vbDate Then
                                    tomar = True
                                End If
                            End If
                        End If
                        If tomar Then dBest(pKey) = Array(i, prioT, esDone, isEnT, isFuT)
                    End If
                Next
            End If
        End If
    Next

    perLo(0) = dSemIni: perHi(0) = dSemFin
    perLo(1) = dMesIni: perHi(1) = dMesFin
    perLo(2) = dAnioIni: perHi(2) = dAnioFin

    Dim dPlanPk(0 To 2) As Object, pkMan As String
    For idxP = 0 To 2
        Set dPlanPk(idxP) = NuevoDic()
    Next

    For Each dmK In dDayMap.Keys
        dHabKey = CLng(dmK)
        Set dBest = dDayMap(dmK)
        For idxP = 0 To 2
            If dHabKey >= CLng(perLo(idxP)) And dHabKey <= CLng(perHi(idxP)) Then
                For Each subK In dBest.Keys
                    cur = dBest(subK)
                    dPlanPk(idxP)(UCase$(CStr(subK))) = True
                    planCnt(idxP) = planCnt(idxP) + 1
                    If CBool(cur(2)) Then ejecCnt(idxP) = ejecCnt(idxP) + 1
                    If CBool(cur(3)) Then enTgt(idxP) = enTgt(idxP) + 1
                    If CBool(cur(4)) Then fuTgt(idxP) = fuTgt(idxP) + 1
                Next
            End If
        Next
    Next

    If ExisteHoja(HOJA_ACT_MAN) Then
        Set wsMan = Hoja(HOJA_ACT_MAN)
        ultM = UltimaFilaActManual(wsMan)
        If ultM >= FILA_ACT_MAN Then
            Set dSeenM = NuevoDic()
            For r = ultM To FILA_ACT_MAN Step -1
                If FilaActManualConDatos(wsMan, r) Then
                    idM = UCase$(Trim$(Txt(wsMan.Cells(r, CM_ID).Value)))
                    If Len(idM) = 0 Then idM = "ROW_" & CStr(r)
                    If Not dSeenM.Exists(idM) Then
                        dSeenM(idM) = True
                        cobroM = SinAcentos(LCase$(Trim$(Txt(wsMan.Cells(r, CM_COBRO).Value))))
                        estM = SinAcentos(LCase$(Trim$(Txt(wsMan.Cells(r, CM_ESTADO).Value))))
                        If estM <> "descartada" Then
                            dtM = LeerFechaHoraCelda(wsMan.Cells(r, CM_FECHA).Value)
                            If VarType(dtM) = vbDate Then
                                dDateM = Int(dtM)
                                pkMan = UCase$(ClaveProyecto("", Trim$(Txt(wsMan.Cells(r, CM_PROY).Value))))
                                If Len(pkMan) = 0 Then pkMan = UCase$(Trim$(Txt(wsMan.Cells(r, CM_PROY).Value)))
                                For idxP = 0 To 2
                                    If dDateM >= perLo(idxP) And dDateM <= perHi(idxP) Then
                                        If InStr(1, cobroM, "no cobrar", vbBinaryCompare) > 0 Then
                                            If Len(pkMan) > 0 And dPlanPk(idxP).Exists(pkMan) Then
                                                manDesc(idxP) = manDesc(idxP) + 1
                                            End If
                                        ElseIf cobroM = "cobro manual" And Not EsCargaProyectoInstalacion(Txt(wsMan.Cells(r, CM_CARGA_PROY).Value)) Then
                                            manPlusPlan(idxP) = manPlusPlan(idxP) + 1
                                            If estM = "completada" Then manPlus(idxP) = manPlus(idxP) + 1
                                        End If
                                    End If
                                Next
                            End If
                        End If
                    End If
                End If
            Next
        End If
    End If

    f = fIni
    TituloSeccion ws, f, 2, 11, "Control de Planificación · Semana, Mes y Año (Planificadas vs. Ejecutadas · Target)", _
                  "Incluye cobro manual (+), excluye proyectos con instalación y descuenta 'No cobrar en conciliación' (-)", 8
    f = f + 1
    ConcEncabezadoTabla ws, f, 2, Array("Período", "Planificadas (Neto)", "Ejecutadas (Neto)", "% Cumplim.", _
                                          "En Target", "Fuera Target", "% En Target", "Manual (+)", "No cobrar (-)", "Rango")
    perNames = Array("Semana actual (Lun-Vie)", "Mes actual (" & NombreMes(hoy) & ")", "Año " & Year(hoy))
    For idxP = 0 To 2
        pNet = Application.Max(0, planCnt(idxP) + manPlusPlan(idxP) - manDesc(idxP))
        eNet = Application.Max(0, ejecCnt(idxP) + manPlus(idxP) - manDesc(idxP))
        If pNet > 0 Then pctC = Proporcion(eNet, pNet) Else pctC = "—"
        If (enTgt(idxP) + fuTgt(idxP)) > 0 Then pctT = Proporcion(enTgt(idxP), enTgt(idxP) + fuTgt(idxP)) Else pctT = "—"
        f = f + 1
        ConcFilaTabla ws, f, 2, 11, Array( _
            perNames(idxP), pNet, eNet, pctC, enTgt(idxP), fuTgt(idxP), pctT, manPlus(idxP), _
            IIf(manDesc(idxP) > 0, -manDesc(idxP), 0), _
            Format$(perLo(idxP), "dd/mm") & " - " & Format$(perHi(idxP), "dd/mm"))
        If VarType(pctC) <> vbString Then ws.Cells(f, 5).NumberFormat = "0.0%"
        If VarType(pctT) <> vbString Then ws.Cells(f, 8).NumberFormat = "0.0%"
        If fuTgt(idxP) > 0 Then ws.Cells(f, 7).Font.Color = RGB(192, 57, 43): ws.Cells(f, 7).Font.Bold = True
        If manDesc(idxP) > 0 Then ws.Cells(f, 10).Font.Color = RGB(156, 0, 6): ws.Cells(f, 10).Font.Bold = True
    Next
End Sub

' Escribe los datos auxiliares (cols ocultas AA..BA, debajo de COL_MARCA_RES=65) y actualiza los 9 gráficos ordenados V61.
Private Sub EscribirGraficosDashboard(ByVal ws As Worksheet, ByVal hoy As Date, ByVal iniMes As Date, _
                                      ByRef diario() As Long, ByVal promDiarioMes As Double, _
                                      ByVal mesTot As Long, ByVal lblPer As String, _
                                      ByRef recs As Variant, ByVal nRec As Long, _
                                      ByVal mesesHist As Variant, ByVal dServCerr As Object, _
                                      ByVal dServAb As Object, ByVal dAbFases As Object, _
                                      ByVal dMotEsp As Object, ByVal dCommMes As Object)
    Dim dCur As Date, nDiasGraf As Long, p As Long, q As Long, i As Long, f As Long, fAbSrv As Long, nFasesAb As Long, m As Long, idxStart As Long
    Dim rowH As Variant, ym As String, dtM As Date, mesShort As String
    Dim servs() As Variant, k As Variant, a As Variant, tmp As Variant
    Dim x As Double, y As Double, w As Double, h As Double, ch As Object, vProv As Double, vE2E As Double

    ws.Range(ws.Cells(1, COL_AUX), ws.Cells(65, COL_MARCA_RES - 1)).Clear

    ' 1) Producción diaria hábil + Promedio (+0..+3)
    ws.Cells(1, COL_AUX).Resize(1, 4).Value = Array("Día", "Aprovisionamiento", "Seg. CPE", "Promedio")
    dCur = iniMes
    Do While dCur <= hoy
        If EsDiaHabil(dCur) Or (diario(Day(dCur), 0) + diario(Day(dCur), 1) > 0) Then
            nDiasGraf = nDiasGraf + 1
            ws.Cells(nDiasGraf + 1, COL_AUX).NumberFormat = "@"
            ws.Cells(nDiasGraf + 1, COL_AUX).Value = Format$(dCur, "dd/mm")
            ws.Cells(nDiasGraf + 1, COL_AUX + 1).Value = diario(Day(dCur), 0)
            ws.Cells(nDiasGraf + 1, COL_AUX + 2).Value = diario(Day(dCur), 1)
            ws.Cells(nDiasGraf + 1, COL_AUX + 3).Value = Round(promDiarioMes, 2)
        End If
        dCur = dCur + 1
    Loop
    If nDiasGraf = 0 Then
        nDiasGraf = 1
        ws.Cells(2, COL_AUX).Resize(1, 4).Value = Array(Format$(hoy, "dd/mm"), 0, 0, 0)
    End If

    ' 2) 01 · Producción por Especialista: Proyectos Cerrados vs Actividades vs Fuera Target (+30..+33, cols 57..60 < COL_MARCA_RES=65)
    ws.Cells(1, COL_AUX + 30).Resize(1, 4).Value = Array("Especialista", "Proy. Cerrados", "Actividades", "Fuera Target")
    If nRec > 0 Then
        For p = 0 To nRec - 1
            ws.Cells(p + 2, COL_AUX + 30).Resize(1, 4).Value = Array(recs(p)(0), recs(p)(1), Round(CDbl(recs(p)(10)), 2), recs(p)(3))
        Next
    Else
        ws.Cells(2, COL_AUX + 30).Resize(1, 4).Value = Array("(Sin especialistas)", 0, 0, 0)
    End If

    ' 3) 06 · Actividades Abiertas por Fase / Tarea (+7..+11) con serie separada En Espera
    ws.Cells(1, COL_AUX + 7).Resize(1, 5).Value = Array("Fase / Tarea", "En Target", "Fuera Target", "En Espera", "No aplica / Sin fecha")
    If dAbFases.Count > 0 Then
        ReDim servs(0 To dAbFases.Count - 1)
        i = 0
        For Each k In dAbFases.Keys
            a = dAbFases(k)
            servs(i) = Array(CStr(k), CLng(a(0)), CLng(a(1)), CLng(a(2)), CLng(a(3)), CLng(a(4)))
            i = i + 1
        Next
        For p = 0 To UBound(servs) - 1
            For q = p + 1 To UBound(servs)
                If CLng(servs(q)(5)) > CLng(servs(p)(5)) Then tmp = servs(p): servs(p) = servs(q): servs(q) = tmp
            Next
        Next
        For p = 0 To UBound(servs)
            ws.Cells(p + 2, COL_AUX + 7).Resize(1, 5).Value = Array(servs(p)(0), servs(p)(1), servs(p)(2), servs(p)(3), servs(p)(4))
        Next
        nFasesAb = UBound(servs) + 2
    Else
        ws.Cells(2, COL_AUX + 7).Resize(1, 5).Value = Array("(Sin abiertas)", 0, 0, 0, 0)
        nFasesAb = 2
    End If

    ' 4) Evolución mensual: Control Target Cerradas (+12..+14), Días en Provisión (+24..+25) y Finalizados vs Proy. Abiertos (+26..+28)
    ws.Cells(1, COL_AUX + 12).Resize(1, 3).Value = Array("Mes", "En Target", "Fuera Target")
    ws.Cells(1, COL_AUX + 24).Resize(1, 2).Value = Array("Mes", "Días en Provisión (d. háb.)")
    ws.Cells(1, COL_AUX + 26).Resize(1, 3).Value = Array("Mes", "Finalizados (Activ. Com.)", "Tarea C / Proy. Abierto")
    If IsArray(mesesHist) Then
        Dim finM As Long, abM As Long
        m = UBound(mesesHist) - LBound(mesesHist) + 1
        If m > 12 Then idxStart = UBound(mesesHist) - 11: m = 12 Else idxStart = LBound(mesesHist)
        For p = 0 To m - 1
            rowH = mesesHist(idxStart + p)
            ym = CStr(rowH(0))
            dtM = DateSerial(CLng(Left$(ym, 4)), CLng(Right$(ym, 2)), 1)
            mesShort = Application.WorksheetFunction.Proper(Left$(NombreMes(dtM), 3)) & " " & Year(dtM)

            ws.Cells(p + 2, COL_AUX + 12).NumberFormat = "@"
            ws.Cells(p + 2, COL_AUX + 12).Resize(1, 3).Value = Array(mesShort, CLng(rowH(10)), CLng(rowH(12)))

            If CLng(rowH(15)) > 0 Then vProv = Round(CLng(rowH(14)) / CLng(rowH(15)), 1) Else vProv = 0#
            ws.Cells(p + 2, COL_AUX + 24).NumberFormat = "@"
            ws.Cells(p + 2, COL_AUX + 24).Resize(1, 2).Value = Array(mesShort, vProv)

            finM = 0: abM = 0
            If dCommMes.Exists(ym) Then
                finM = CLng(dCommMes(ym)(0))
                abM = CLng(dCommMes(ym)(1))
            End If
            ws.Cells(p + 2, COL_AUX + 26).NumberFormat = "@"
            ws.Cells(p + 2, COL_AUX + 26).Resize(1, 3).Value = Array(mesShort, finM, abM)
        Next
    Else
        m = 1
        ws.Cells(2, COL_AUX + 12).Resize(1, 3).Value = Array(Left$(NombreMes(hoy), 3), 0, 0)
        ws.Cells(2, COL_AUX + 24).NumberFormat = "@"
        ws.Cells(2, COL_AUX + 24).Resize(1, 2).Value = Array(Left$(NombreMes(hoy), 3), 0#)
        ws.Cells(2, COL_AUX + 26).NumberFormat = "@"
        ws.Cells(2, COL_AUX + 26).Resize(1, 3).Value = Array(Left$(NombreMes(hoy), 3), 0, 0)
    End If
    ws.Range(ws.Cells(2, COL_AUX + 25), ws.Cells(m + 1, COL_AUX + 25)).NumberFormat = "0.0"

    ' 5) Servicios Cerrados (+18..+19) y Servicios Abiertos (+20..+21)
    ws.Cells(1, COL_AUX + 18).Resize(1, 2).Value = Array("Servicio", "Proy. Cerrados")
    If dServCerr.Count > 0 Then
        ReDim servs(0 To dServCerr.Count - 1)
        i = 0
        For Each k In dServCerr.Keys
            servs(i) = Array(CStr(k), CLng(dServCerr(k))): i = i + 1
        Next
        For p = 0 To UBound(servs) - 1
            For q = p + 1 To UBound(servs)
                If CLng(servs(q)(1)) > CLng(servs(p)(1)) Then tmp = servs(p): servs(p) = servs(q): servs(q) = tmp
            Next
        Next
        For p = 0 To UBound(servs)
            ws.Cells(p + 2, COL_AUX + 18).Resize(1, 2).Value = Array(servs(p)(0), servs(p)(1))
        Next
        f = UBound(servs) + 2
    Else
        ws.Cells(2, COL_AUX + 18).Resize(1, 2).Value = Array("(Sin cerradas)", 0)
        f = 2
    End If

    ws.Cells(1, COL_AUX + 20).Resize(1, 2).Value = Array("Servicio", "Abiertos")
    If dServAb.Count > 0 Then
        ReDim servs(0 To dServAb.Count - 1)
        i = 0
        For Each k In dServAb.Keys
            servs(i) = Array(CStr(k), CLng(dServAb(k))): i = i + 1
        Next
        For p = 0 To UBound(servs) - 1
            For q = p + 1 To UBound(servs)
                If CLng(servs(q)(1)) > CLng(servs(p)(1)) Then tmp = servs(p): servs(p) = servs(q): servs(q) = tmp
            Next
        Next
        For p = 0 To UBound(servs)
            ws.Cells(p + 2, COL_AUX + 20).Resize(1, 2).Value = Array(servs(p)(0), servs(p)(1))
        Next
        fAbSrv = UBound(servs) + 2
    Else
        ws.Cells(2, COL_AUX + 20).Resize(1, 2).Value = Array("(Sin abiertas)", 0)
        fAbSrv = 2
    End If

    ' 6) Proyectos en Espera por Motivo (+22..+23)
    ws.Cells(1, COL_AUX + 22).Resize(1, 2).Value = Array("Motivo Espera", "Proyectos")
    ws.Cells(2, COL_AUX + 22).Resize(1, 2).Value = Array("Cliente", CLng(dMotEsp("Cliente")))
    ws.Cells(3, COL_AUX + 22).Resize(1, 2).Value = Array("TX", CLng(dMotEsp("TX")))
    ws.Cells(4, COL_AUX + 22).Resize(1, 2).Value = Array("Contratista", CLng(dMotEsp("Contratista")))
    ws.Cells(5, COL_AUX + 22).Resize(1, 2).Value = Array("FoA", CLng(dMotEsp("FoA")))
    ws.Cells(6, COL_AUX + 22).Resize(1, 2).Value = Array("Lider GDP", CLng(dMotEsp("Lider GDP")))

    ' ---------------- 9 GRÁFICOS EJECUTIVOS ORDENADOS V61 (5 bandas: 01..05 Cerrados · 06..08 Abiertos) ----------------
    On Error Resume Next
    ws.ChartObjects("grfCommMes").Delete
    ws.ChartObjects("grfE2EMes").Delete
    On Error GoTo 0
    On Error Resume Next
    h = ws.Range("B14:B27").Height

    ' Banda 1: 01) Especialistas Proy. Cerrados vs Actividades vs Fuera Target (izq) | 02) Producción Diaria Hábil (der)
    x = ws.Range("B14").Left: y = ws.Range("B14").Top
    w = ws.Range("B14:G14").Width - 10
    Set ch = Grafico(ws, "grfEspMes", xlBarClustered, _
                     ws.Range(ws.Cells(1, COL_AUX + 30), ws.Cells(Application.Max(nRec, 1) + 1, COL_AUX + 33)), _
                     x, y, w, h, True)
    ColoresSeries ch, RGB(27, 54, 93), RGB(37, 99, 235), RGB(220, 38, 38)
    ch.Legend.Position = xlLegendPositionTop
    ch.ChartGroups(1).GapWidth = 45

    x = ws.Range("H14").Left + 10
    w = ws.Range("H14:M14").Width - 14
    Set ch = Grafico(ws, "grfDia", xlColumnStacked, _
                     ws.Range(ws.Cells(1, COL_AUX), ws.Cells(nDiasGraf + 1, COL_AUX + 3)), _
                     x, y, w, h, True)
    ColoresSeries ch, RGB(27, 54, 93), RGB(74, 144, 217)
    ch.Legend.Position = xlLegendPositionTop
    ch.SeriesCollection(1).DataLabels.Font.Color = vbWhite
    ch.SeriesCollection(2).DataLabels.Font.Color = vbWhite
    With ch.SeriesCollection(3)
        .ChartType = xlLine
        .HasDataLabels = False
        .MarkerStyle = xlMarkerStyleNone
        .Format.Line.ForeColor.RGB = RGB(217, 130, 15)
        .Format.Line.Weight = 2
        .Format.Line.DashStyle = 4
    End With
    ch.ChartGroups(1).GapWidth = 42

    ' Banda 2: 03) Control Target Mensual Cerrados (izq) | 04A) Días Hábiles Promedio en Provisión (der)
    x = ws.Range("B30").Left: y = ws.Range("B30").Top
    w = ws.Range("B30:G30").Width - 10
    Set ch = Grafico(ws, "grfTTMMes", xlColumnClustered, _
                     ws.Range(ws.Cells(1, COL_AUX + 12), ws.Cells(m + 1, COL_AUX + 14)), _
                     x, y, w, h, True)
    ColoresSeries ch, RGB(46, 125, 50), RGB(192, 57, 43)
    ch.Legend.Position = xlLegendPositionTop
    ch.SeriesCollection(1).DataLabels.Font.Bold = True
    ch.SeriesCollection(2).DataLabels.Font.Bold = True
    ch.SeriesCollection(2).DataLabels.Font.Color = RGB(192, 57, 43)

    x = ws.Range("H30").Left + 10
    w = ws.Range("H30:M30").Width - 14
    Set ch = Grafico(ws, "grfE2EMes", xlColumnClustered, _
                     ws.Range(ws.Cells(1, COL_AUX + 24), ws.Cells(m + 1, COL_AUX + 25)), _
                     x, y, w, h, False)
    ColoresSeries ch, RGB(37, 99, 235)
    ch.Axes(xlValue, xlPrimary).MinimumScale = 0
    ch.SeriesCollection(1).HasDataLabels = True
    ch.SeriesCollection(1).DataLabels.NumberFormatLinked = True
    ch.SeriesCollection(1).DataLabels.Font.Bold = True

    ' Banda 3: 04B) Finalizados Activ. Com. vs Tareas Cerradas Proy. Abierto (izq) | 05) Cerrados por Servicio (der)
    x = ws.Range("B46").Left: y = ws.Range("B46").Top
    w = ws.Range("B46:G46").Width - 10
    Set ch = Grafico(ws, "grfCommMes", xlColumnStacked, _
                     ws.Range(ws.Cells(1, COL_AUX + 26), ws.Cells(m + 1, COL_AUX + 28)), _
                     x, y, w, h, True)
    ColoresSeries ch, RGB(46, 125, 50), RGB(217, 130, 15)
    ch.Legend.Position = xlLegendPositionTop
    ch.SeriesCollection(1).DataLabels.Font.Bold = True
    ch.SeriesCollection(2).DataLabels.Font.Bold = True

    x = ws.Range("H46").Left + 10
    w = ws.Range("H46:M46").Width - 14
    Set ch = Grafico(ws, "grfServ", xlBarClustered, _
                     ws.Range(ws.Cells(1, COL_AUX + 18), ws.Cells(f, COL_AUX + 19)), _
                     x, y, w, h, False)
    ColoresSeries ch, RGB(27, 54, 93)
    ch.SeriesCollection(1).DataLabels.Font.Bold = True

    ' Banda 4: 06) Cartera Abierta por Fase / Tarea (izq) | 07) Abiertos por Servicio (der)
    x = ws.Range("B62").Left: y = ws.Range("B62").Top
    w = ws.Range("B62:G62").Width - 10
    Set ch = Grafico(ws, "grfAbFases", xlBarStacked, _
                     ws.Range(ws.Cells(1, COL_AUX + 7), ws.Cells(nFasesAb, COL_AUX + 11)), _
                     x, y, w, h, True)
    ColoresSeries ch, RGB(46, 125, 50), RGB(192, 57, 43), RGB(100, 116, 139), RGB(175, 186, 202)
    ch.Legend.Position = xlLegendPositionTop
    ch.ChartGroups(1).GapWidth = 45

    x = ws.Range("H62").Left + 10
    w = ws.Range("H62:M62").Width - 14
    Set ch = Grafico(ws, "grfAbServ", xlBarClustered, _
                     ws.Range(ws.Cells(1, COL_AUX + 20), ws.Cells(fAbSrv, COL_AUX + 21)), _
                     x, y, w, h, False)
    ColoresSeries ch, RGB(217, 130, 15)
    ch.SeriesCollection(1).DataLabels.Font.Bold = True

    ' Banda 5: 08) Proyectos en Espera por Motivo (ancho completo)
    x = ws.Range("B78").Left: y = ws.Range("B78").Top
    w = ws.Range("B78:M78").Width - 10
    Set ch = Grafico(ws, "grfEspMotivo", xlBarClustered, _
                     ws.Range(ws.Cells(1, COL_AUX + 22), ws.Cells(6, COL_AUX + 23)), _
                     x, y, w, h, False)
    ColoresSeries ch, RGB(102, 117, 140)
    ch.SeriesCollection(1).DataLabels.Font.Bold = True
    On Error GoTo 0

    ' Títulos dinámicos secuenciales 01..08
    ws.Range("B13").Value = "01 · Producción por Especialista (Proyectos Cerrados vs Actividades · Fuera Target) · " & lblPer
    ws.Range("H13").Value = "02 · Producción Diaria Hábil (" & Application.WorksheetFunction.Proper(NombreMes(hoy)) & ": " & mesTot & " · Prom. " & Format$(promDiarioMes, "0.0") & "/d.h.)"
    ws.Range("B29").Value = "03 · Control Target Mensual (Fases Ejecución: En Target vs Fuera)"
    ws.Range("H29").Value = "04A · Días Hábiles Promedio en Provisión (Mensual)"
    ws.Range("B45").Value = "04B · Proyectos Finalizados (Activ. Com.) vs Tareas Cerradas (Proy. Abierto)"
    ws.Range("H45").Value = "05 · Proyectos Cerrados por Servicio · " & lblPer
    ws.Range("B61").Value = "06 · Cartera Abierta por Fase / Tarea (Todas las fases de Provisión)"
    ws.Range("H61").Value = "07 · Cartera Abierta por Servicio (Vivo)"
    ws.Range("B77").Value = "08 · Proyectos en Espera por Motivo (Cliente / TX / Contr. / FoA / Lider GDP)"
End Sub

' Colores de las series de un gráfico (en orden).
Private Sub ColoresSeries(ByVal ch As Object, ParamArray colores() As Variant)
    Dim i As Long
    On Error Resume Next
    For i = 0 To UBound(colores)
        If i + 1 <= ch.SeriesCollection.Count Then ch.SeriesCollection(i + 1).Format.Fill.ForeColor.RGB = colores(i)
    Next
End Sub

' Tarjeta de indicador: 2 columnas x 3 filas (ya combinadas en PrepararResumen).
Private Sub KpiTile(ByVal ws As Worksheet, ByVal fila As Long, ByVal col As Long, ByVal titulo As String, _
                    ByVal valor As Variant, ByVal detalle As String, ByVal color As Long, _
                    Optional ByVal formato As String = "0")
    ws.Cells(fila, col).Value = titulo
    ws.Cells(fila + 1, col).Value = valor
    ws.Cells(fila + 1, col).NumberFormat = formato
    ws.Cells(fila + 1, col).Font.Color = color
    ws.Cells(fila + 2, col).Value = detalle
    With ws.Range(ws.Cells(fila, col), ws.Cells(fila, col + 1)).Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = color
    End With
End Sub

' Prepara la hoja Dashboard V51 desde cero con selector de período, 2 bandas KPI, 4 bandas (8 gráficos ordenados) y tablas.
Private Sub PrepararResumen(ByVal ws As Worksheet)
    Dim c As Long, r As Long, x As Double, previa As Object, banda As Variant
    BorrarBotones ws
    If ws.ChartObjects.Count > 0 Then ws.ChartObjects.Delete
    ws.Cells.UnMerge
    ws.Cells.FormatConditions.Delete
    ws.Cells.Clear
    ws.Columns.Hidden = False
    ws.Rows.RowHeight = 15
    ws.Cells.Font.Name = "Segoe UI"
    ws.Columns("A").ColumnWidth = 2.5
    ws.Columns("B:M").ColumnWidth = 13
    ws.Columns("N").ColumnWidth = 2.5
    ws.Range(ws.Cells(1, COL_ESTADO_1), ws.Cells(1, COL_MARCA_RES)).EntireColumn.Hidden = True

    With ws.Range("B1")
        .Value = "Dashboard Ejecutivo · Provisión, Target (Ejec.) y Conciliación"
        .Font.Name = "Segoe UI"
        .Font.Size = 17
        .Font.Bold = True
        .Font.Color = RGB(27, 54, 93)
    End With
    With ws.Range("G2")
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Color = RGB(118, 118, 118)
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 32
    ws.Rows(2).RowHeight = 28

    x = ws.Range("B2").Left + 2
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 2, 72, "Hoy (Día)", "BotonDashDia", 22, "NEUTRAL", "btn_dash_dia")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 2, 82, "Mes actual", "BotonDashMes", 22, "PRIMARY", "btn_dash_mes")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 2, 78, "Año actual", "BotonDashAnio", 22, "NEUTRAL", "btn_dash_anio")
    x = AgregarBoton(ws, x, ws.Range("B2").Top + 2, 62, "Todo", "BotonDashTodo", 22, "NEUTRAL", "btn_dash_todo")

    For Each banda In Array(3, 8)
        With ws.Cells(banda, 2)
            .Font.Name = "Segoe UI"
            .Font.Size = 9
            .Font.Bold = True
            .Font.Color = RGB(89, 89, 89)
        End With
        ws.Rows(banda).RowHeight = 19
    Next
    ws.Rows(7).RowHeight = 10
    For Each banda In Array(4, 9)
        ws.Rows(banda).RowHeight = 24
        ws.Rows(banda + 1).RowHeight = 38
        ws.Rows(banda + 2).RowHeight = 19
        For c = 2 To 12 Step 2
            For r = banda To banda + 2
                ws.Range(ws.Cells(r, c), ws.Cells(r, c + 1)).Merge
            Next
            With ws.Range(ws.Cells(banda, c), ws.Cells(banda + 2, c + 1))
                .Interior.Color = RGB(246, 248, 251)
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .WrapText = True
                .Borders(xlEdgeLeft).LineStyle = xlContinuous
                .Borders(xlEdgeLeft).Weight = xlThick
                .Borders(xlEdgeLeft).Color = vbWhite
                .Borders(xlEdgeRight).LineStyle = xlContinuous
                .Borders(xlEdgeRight).Weight = xlThick
                .Borders(xlEdgeRight).Color = vbWhite
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Weight = xlThin
                .Borders(xlEdgeBottom).Color = RGB(224, 230, 238)
            End With
            ws.Cells(banda, c).Font.Size = 8
            ws.Cells(banda, c).Font.Bold = True
            ws.Cells(banda, c).Font.Color = RGB(89, 89, 89)
            ws.Cells(banda + 1, c).Font.Size = 22
            ws.Cells(banda + 1, c).Font.Bold = True
            ws.Cells(banda + 2, c).Font.Size = 8
            ws.Cells(banda + 2, c).Font.Color = RGB(110, 118, 129)
        Next
    Next
    ws.Rows(12).RowHeight = 12

    ' Títulos de las 5 bandas de gráficos (9 gráficos secuenciales V61)
    TituloSeccion ws, 13, 2, 7, "01 · Producción por Especialista (Proyectos Cerrados vs Actividades)", "", 5
    TituloSeccion ws, 13, 8, 13, "02 · Producción Diaria Hábil y Promedio", "Aprovisionamiento, Seg. CPE y promedio", 11
    TituloSeccion ws, 29, 2, 7, "03 · Control Target Mensual (Fases de Ejecución)", "Solo fases de ejecución (sin preguntas)", 5
    TituloSeccion ws, 29, 8, 13, "04A · Días Hábiles Promedio en Provisión", "Promedio mensual en días hábiles", 11
    TituloSeccion ws, 45, 2, 7, "04B · Finalizados (Activ. Com.) vs Proy. Abierto", "Tareas cerradas con cierre comercial vs abiertas", 5
    TituloSeccion ws, 45, 8, 13, "05 · Proyectos Cerrados por Servicio", "Volumen cerrado del período", 11
    TituloSeccion ws, 61, 2, 7, "06 · Cartera Abierta por Fase / Tarea", "Todas las fases abiertas de Provisión", 5
    TituloSeccion ws, 61, 8, 13, "07 · Cartera Abierta por Servicio", "Cartera abierta viva por servicio", 11
    TituloSeccion ws, 77, 2, 13, "08 · Proyectos en Espera por Motivo", "Cliente / TX / Contratista / FoA / Lider GDP", 8

    Dim ultU As Long
    ultU = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ultU > 240 Then ws.Rows("241:" & ultU).Delete

    With ws.Range("B93")
        .Value = "Dashboard V61 · Target por fase (solo ejecución) + Proyectos Cerrados / Actividades + ATP monitoreo (0 pts) + STATUS E (En Espera)."
        .Font.Name = "Segoe UI"
        .Font.Size = 8
        .Font.Italic = True
        .Font.Color = RGB(118, 118, 118)
    End With

    ' Botones superiores: Ver Conciliación | Copiar resumen | Actualizar
    x = ws.Range("J1").Left
    x = AgregarBoton(ws, x, ws.Range("B1").Top + 4, 116, "Ver Conciliación", "IrAConciliacion", 24, "PRIMARY", "btn_res_rsl")
    x = AgregarBoton(ws, x, ws.Range("B1").Top + 4, 114, "Copiar resumen", "BotonCopiarResumen", 24, "ACCENT", "btn_res_copiar")
    x = AgregarBoton(ws, x, ws.Range("B1").Top + 4, 84, "Actualizar", "BotonActualizar", 24, "NEUTRAL", "btn_res_act")

    ws.Cells(1, COL_MARCA_RES).Value = RES_MARCA

    On Error Resume Next
    Set previa = ActiveSheet
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    If Not previa Is Nothing Then previa.Activate
    On Error GoTo 0
End Sub

Private Function EsPendiente(ByVal b As String) As Boolean
    Select Case b
        Case B_POR_ASIGNAR, B_EN_PROCESO, B_ESPERA, B_ESPERA_CPE
            EsPendiente = True
    End Select
End Function

' Suma 1 en la posición indicada del arreglo guardado en el diccionario.
Private Sub Sumar(ByVal d As Object, ByVal clave As Variant, ByVal pos As Long)
    Dim a As Variant
    a = d(clave)
    a(pos) = a(pos) + 1
    d(clave) = a
End Sub

Private Function Proporcion(ByVal parte As Double, ByVal total As Double) As Double
    If total > 0 Then Proporcion = parte / total
End Function

Private Function Porcentaje(ByVal parte As Double, ByVal total As Double) As String
    Porcentaje = Format$(Proporcion(parte, total), "0%")
End Function

' colSub = columna del subtítulo (por defecto, 3 columnas a la derecha del título).
Private Sub TituloSeccion(ByVal ws As Worksheet, ByVal fila As Long, ByVal c1 As Long, ByVal c2 As Long, _
                          ByVal titulo As String, ByVal subtitulo As String, Optional ByVal colSub As Long = 0)
    With ws.Cells(fila, c1)
        .Value = titulo
        .Font.Name = "Segoe UI"
        .Font.Bold = True
        .Font.Size = 10.5
        .Font.Color = RGB(27, 54, 93)
    End With
    If colSub = 0 Then colSub = c1 + 3
    If Len(subtitulo) > 0 Then
        With ws.Cells(fila, colSub)
            .Value = subtitulo
            .Font.Name = "Segoe UI"
            .Font.Size = 8
            .Font.Italic = True
            .Font.Color = RGB(118, 118, 118)
        End With
    End If
    With ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c2)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(180, 194, 212)
    End With
    ws.Rows(fila).RowHeight = 22
End Sub

Private Sub EncabezadoTabla(ByVal ws As Worksheet, ByVal fila As Long, ByVal titulos As Variant)
    EncabezadoTablaEn ws, fila, 2, titulos
End Sub

' Encabezado de tabla: la primera columna (nombre) ocupa 2 celdas combinadas.
Private Sub EncabezadoTablaEn(ByVal ws As Worksheet, ByVal fila As Long, ByVal c1 As Long, ByVal titulos As Variant)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c1 + UBound(titulos)))
    rng.Value = titulos
    ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c1 + 1)).Merge
    With rng
        .Font.Name = "Segoe UI"
        .Font.Bold = True
        .Font.Size = 8.5
        .Font.Color = vbWhite
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Interior.Color = RGB(27, 54, 93)
    End With
    ws.Cells(fila, c1).HorizontalAlignment = xlLeft
    ws.Cells(fila, c1).IndentLevel = 1
    ws.Rows(fila).RowHeight = 26
End Sub

Private Sub FilaTabla(ByVal ws As Worksheet, ByVal fila As Long, ByVal c1 As Long, ByVal c2 As Long, ByVal valores As Variant)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c2))
    rng.Value = valores
    ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c1 + 1)).Merge
    With rng
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Color = RGB(38, 38, 38)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        If fila Mod 2 = 0 Then .Interior.Color = RGB(248, 250, 252)
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlHairline
            .Color = RGB(217, 224, 232)
        End With
    End With
    ws.Cells(fila, c1).HorizontalAlignment = xlLeft
    ws.Cells(fila, c1).IndentLevel = 1
    ws.Rows(fila).RowHeight = 20
End Sub

Private Sub FilaTotal(ByVal ws As Worksheet, ByVal fila As Long, ByVal c1 As Long, ByVal c2 As Long, ByVal valores As Variant)
    FilaTabla ws, fila, c1, c2, valores
    With ws.Range(ws.Cells(fila, c1), ws.Cells(fila, c2))
        .Font.Bold = True
        .Interior.Color = RGB(236, 241, 248)
        With .Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(27, 54, 93)
        End With
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(27, 54, 93)
        End With
    End With
    ws.Cells(fila, c1).IndentLevel = 0
    ws.Rows(fila).RowHeight = 22
End Sub

Private Sub BarrasDatos(ByVal rng As Range, ByVal color As Long)
    Dim db As Object
    On Error Resume Next
    rng.FormatConditions.Delete
    Set db = rng.FormatConditions.AddDatabar
    db.BarColor.Color = color
    db.BarFillType = xlDataBarFillSolid
    db.MinPoint.Modify newtype:=xlConditionValueNumber, newvalue:=0
End Sub

' Crea (o actualiza) un gráfico ejecutivo limpio sin bordes ni título redundante.
Private Function Grafico(ByVal ws As Worksheet, ByVal nombre As String, ByVal tipo As Long, ByVal fuente As Range, _
                         ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                         ByVal leyenda As Boolean) As Object
    Dim co As Object, s As Long
    On Error Resume Next
    Set co = ws.ChartObjects(nombre)
    On Error GoTo 0
    If co Is Nothing Then
        Set co = ws.ChartObjects.Add(x, y, w, h)
        co.Name = nombre
    End If
    co.Left = x: co.Top = y: co.Width = w: co.Height = h
    On Error Resume Next
    With co.Chart
        .SetSourceData Source:=fuente, PlotBy:=xlColumns
        .ChartType = tipo
        .PlotVisibleOnly = False                 ' Los datos están en columnas ocultas
        .HasTitle = False
        .HasLegend = leyenda
        .ChartArea.Format.Line.Visible = 0
        .ChartArea.Format.Fill.ForeColor.RGB = vbWhite
        .PlotArea.Format.Fill.Visible = 0
        .PlotArea.Format.Line.Visible = 0
        .ChartArea.Font.Name = "Segoe UI"
        .ChartArea.Font.Size = 9
        .ChartArea.Font.Color = RGB(75, 85, 99)
        .HasAxis(xlValue, xlPrimary) = False
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(203, 213, 225)
        .Axes(xlCategory).MajorTickMark = xlNone
        .Axes(xlCategory).HasMajorGridlines = False
        .ChartGroups(1).GapWidth = 48
        If tipo = xlBarStacked Or tipo = xlBarClustered Then .Axes(xlCategory).ReversePlotOrder = True
        For s = 1 To .SeriesCollection.Count
            .SeriesCollection(s).HasDataLabels = True
            .SeriesCollection(s).DataLabels.NumberFormat = "0;;;"   ' Oculta los ceros
            .SeriesCollection(s).DataLabels.Font.Name = "Segoe UI"
            .SeriesCollection(s).DataLabels.Font.Size = 9
        Next
    End With
    On Error GoTo 0
    Set Grafico = co.Chart
End Function

Private Sub FormatoTabla(ByVal encabezado As Range, ByVal nFilas As Long)
    FormatoEncabezado encabezado
    If nFilas > 0 Then
        With encabezado.Offset(1, 0).Resize(nFilas)
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(217, 217, 217)
        End With
    End If
End Sub

Private Sub FormatoEncabezado(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(27, 54, 93)
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
End Sub


'==============================================================================
'  INSTALACIÓN DEL LIBRO
'==============================================================================

' Crea o repara todas las hojas. Se puede ejecutar de nuevo sin perder datos.
Public Sub InstalarLibro()
    Dim msg As String
    If MsgBox("Se crearán o actualizarán las hojas del sistema." & vbCrLf & _
              "Los datos de BD_Proyectos y Config se conservan." & vbCrLf & vbCrLf & _
              "¿Continuar?", vbQuestion + vbYesNo, "Instalar") = vbNo Then Exit Sub
    If InstalarNucleo(msg) Then MsgBox msg, vbInformation, "Instalación terminada"
End Sub

' Crea o repara todas las hojas sin preguntar. Devuelve True si terminó bien y en msg el detalle.
Private Function InstalarNucleo(ByRef msg As String) As Boolean
    Dim defs As Variant, i As Long, ws As Worksheet, nueva As Boolean, ev As Boolean, nReclas As Long, nSaneados As Long
    Dim nRevisar As Long, nReparados As Long, nReclasObs As Long, dQuitados As Object, viejas As Variant

    mInstalando = True
    ev = EventosOff()
    Application.ScreenUpdating = False
    On Error GoTo Fallo

    ' Reordena BD_Proyectos al esquema V29 por nombre de encabezado ANTES de operar sobre columnas
    VerificarEstructuraBD
    MigrarNombres                       ' Hojas y bandejas con los nombres de versiones anteriores

    ' Hojas consolidadas/eliminadas ("En proceso", "En espera" y "Solo avanzar fase" -> "Casos Abiertos")
    For Each viejas In Array(HOJA_PEGAR_ANTIGUA, "Revisar", "Por asignar", _
                             "En proceso", HOJA_ESPERA, "Solo avanzar fase", _
                             "Aprovisionados del día", "Auditados", HOJA_HISTORICO, _
                             "Provisionadas del mes", "Se config. Seg CPE", "Requiere seg. CPE", _
                             HOJA_MANUAL, HOJA_CERT)
        If ExisteHoja(CStr(viejas)) Then
            Application.DisplayAlerts = False
            ThisWorkbook.Worksheets(CStr(viejas)).Delete
            Application.DisplayAlerts = True
        End If
    Next

    Set ws = ObtenerHoja(HOJA_INICIO, nueva)
    Set ws = ObtenerHoja(HOJA_ACT_MAN, nueva)
    defs = DefBandejas()
    For i = 0 To UBound(defs)
        Set ws = ObtenerHoja(CStr(defs(i)(0)), nueva)
    Next
    Set ws = ObtenerHoja(HOJA_BD, nueva)
    Set ws = ObtenerHoja(HOJA_RESUMEN, nueva)
    Set ws = ObtenerHoja(HOJA_CONCILIACION, nueva)
    Set ws = ObtenerHoja(HOJA_HIST_MES, nueva)
    Set ws = ObtenerHoja(HOJA_CONFIG, nueva)
    If nueva Then PrepararConfig ws        ' Config solo se llena la primera vez
    Set ws = ObtenerHoja(HOJA_HIST, nueva)

    PrepararNombres
    AplicarLista Hoja(HOJA_CONFIG).Range("J3"), "=ListaTipoDias", True
    VerificarEstructuraBD
    PrepararBD Hoja(HOJA_BD)
    PrepararHistorialMensual Hoja(HOJA_HIST_MES)
    PrepararResumen Hoja(HOJA_RESUMEN)
    PrepararConciliacion Hoja(HOJA_CONCILIACION)
    For i = 0 To UBound(defs)
        PrepararVista Hoja(CStr(defs(i)(0))), defs(i)
    Next
    PrepararInicio Hoja(HOJA_INICIO)
    ActualizarConfig
    PrepararNombres
    PrepararActManuales Hoja(HOJA_ACT_MAN)
    PrepararBitacora Hoja(HOJA_HIST)
    EliminarHojasVacias
    nReparados = RepararBD()            ' Repara filas con columnas corridas, región o fecha revisión faltante
    nSaneados = SanearEncargados()      ' Encargados que en realidad eran texto de Observaciones
    nReclas = ReclasificarPorTipo()     ' Casos ya cargados cuyo Tipo es una fase que no se toca
    nReclasObs = ReclasificarPorObservaciones() ' Casos abiertos LDI o Migración de tarjeta/SAR -> NRP
    Dim nReclasMon As Long, nDepPreNov As Long
    nReclasMon = ReclasificarMonitoreo() ' Todas las fases de Monitoreo -> Solo avanzar fase
    nDepPreNov = DepurarAnterioresANoviembre() ' Fases abiertas o cerradas antes del 01/11/2026 -> eliminadas
    CompletarSegCPE                     ' Seg. CPE de casos aprovisionados antes de esta versión
    RecalcularSeguimientosHabiles       ' Ajusta próximos seguimientos a días hábiles (sin sábados ni domingos)
    Set dQuitados = NuevoDic()
    nRevisar = MigrarRevisar(dQuitados) ' La bandeja REVISAR ya no existe
    OrdenarHojas
    With Hoja(HOJA_INICIO).Cells(1, COL_MARCA_RES)
        .Value = VERSION_LIBRO
        .Font.Color = vbWhite
    End With

    Application.EnableEvents = ev
    mInstalando = False
    IniciarEventos
    RefrescarTodo True
    CancelarSyncWebAuto
    SyncWebSilencioso
    Hoja(HOJA_INICIO).Activate
    Application.ScreenUpdating = True
    msg = "Libro preparado." & vbCrLf & vbCrLf & _
          "Guarde el archivo (formato .xlsm). Desde la hoja Inicio puede cargar, asignar y mover proyectos."
    If nReparados > 0 Then msg = msg & vbCrLf & vbCrLf & nReparados & _
          " ajuste(s) reparado(s) automáticamente en BD_Proyectos."
    If nReclas > 0 Then msg = msg & vbCrLf & vbCrLf & nReclas & _
          " caso(s) ajustado(s) por campo Tipo (cerrados C -> '" & B_AVANZAR & "', abiertos A -> Casos Abiertos cian)."
    If nReclasObs > 0 Then msg = msg & vbCrLf & vbCrLf & nReclasObs & _
          " caso(s) ajustado(s) por Observaciones LDI / Migración tarjeta-SAR (cerrados C -> '" & B_AVANZAR & "', abiertos A -> Casos Abiertos)."
    If nReclasMon > 0 Then msg = msg & vbCrLf & vbCrLf & nReclasMon & _
          " fase(s) de Monitoreo ajustadas (abiertas A -> Casos Abiertos/Dashboard; cerradas C -> Avanzar fase)."
    If nDepPreNov > 0 Then msg = msg & vbCrLf & vbCrLf & nDepPreNov & _
          " fase(s) abierta(s) o cerrada(s) antes del " & Format$(FechaCorteFases(), "dd/mm/yyyy") & " se eliminaron de BD_Proyectos."
    If nSaneados > 0 Then msg = msg & vbCrLf & vbCrLf & nSaneados & _
          " caso(s) tenían texto de Observaciones en Encargado: se corrigió."
    If nRevisar > 0 Then msg = msg & vbCrLf & vbCrLf & nRevisar & _
          " caso(s) de la antigua bandeja REVISAR se clasificaron con la tabla de Config."
    If dQuitados.Count > 0 Then
        msg = msg & vbCrLf & vbCrLf & "Se quitaron de la base los casos de REVISAR cuya fase no está en Config " & _
              "(se pueden volver a cargar después de agregar la fase)."
        MsgBox msg, vbInformation, "Actualización"
        msg = ""
        OfrecerAgregarFases dQuitados
        msg = "Revise Config y vuelva a cargar los proyectos."
    End If
    InstalarNucleo = True
    Exit Function
Fallo:
    mInstalando = False
    Application.DisplayAlerts = True
    Application.EnableEvents = ev
    Application.ScreenUpdating = True
    MsgBox "Error durante la instalación: " & Err.Description, vbCritical
End Function

Private Function ObtenerHoja(ByVal nombre As String, ByRef nueva As Boolean) As Worksheet
    nueva = Not ExisteHoja(nombre)
    If nueva Then
        Set ObtenerHoja = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ObtenerHoja.Name = nombre
    Else
        Set ObtenerHoja = ThisWorkbook.Worksheets(nombre)
    End If
End Function

Private Sub EliminarHojasVacias()
    Dim nombres As String, defs As Variant, i As Long, ws As Worksheet
    nombres = "|" & HOJA_INICIO & "|" & HOJA_ACT_MAN & "|" & HOJA_BD & "|" & HOJA_RESUMEN & "|" & _
              HOJA_CONCILIACION & "|" & HOJA_HIST_MES & "|" & HOJA_CONFIG & "|" & HOJA_HIST & "|"
    defs = DefBandejas()
    For i = 0 To UBound(defs)
        nombres = nombres & defs(i)(0) & "|"
    Next
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set ws = ThisWorkbook.Worksheets(i)
        If InStr(1, nombres, "|" & ws.Name & "|", vbTextCompare) = 0 Then
            If Application.WorksheetFunction.CountA(ws.Cells) = 0 And ws.Shapes.Count = 0 Then ws.Delete
        End If
    Next
    Application.DisplayAlerts = True
End Sub

' Garantiza que Config!P5:P8 (A/C/D) y el nombre ListaEstatusTarea existan incluso si solo se pulsa Actualizar.
Private Sub AsegurarListaEstatusTarea()
    Dim wsCfg As Worksheet, nm As Name
    If Not ExisteHoja(HOJA_CONFIG) Then Exit Sub
    Set wsCfg = Hoja(HOJA_CONFIG)
    If Trim$(Txt(wsCfg.Range("P6").Value)) <> "A" Or Trim$(Txt(wsCfg.Range("P7").Value)) <> "C" Or Trim$(Txt(wsCfg.Range("P8").Value)) <> "D" Then
        wsCfg.Range("P5").Value = "Estatus_Tarea"
        FormatoEncabezado wsCfg.Range("P5")
        wsCfg.Range("P6:P8").NumberFormat = "@"
        wsCfg.Range("P6").Value = "A"
        wsCfg.Range("P7").Value = "C"
        wsCfg.Range("P8").Value = "D"
    End If
    On Error Resume Next
    ThisWorkbook.Names("ListaEstatusTarea").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="ListaEstatusTarea", RefersTo:="=Config!$P$6:$P$8"
End Sub

Private Sub AsegurarListaMotivosEspera()
    Dim wsCfg As Worksheet, nm As Name
    If Not ExisteHoja(HOJA_CONFIG) Then Exit Sub
    Set wsCfg = Hoja(HOJA_CONFIG)
    If Trim$(Txt(wsCfg.Range("N11").Value)) <> "Cliente" Or Trim$(Txt(wsCfg.Range("N15").Value)) <> "Lider GDP" Then
        wsCfg.Range("N10").Value = "Motivo espera"
        FormatoEncabezado wsCfg.Range("N10")
        wsCfg.Range("N11:N15").NumberFormat = "@"
        wsCfg.Range("N11:N15").Value = Application.WorksheetFunction.Transpose( _
            Array("Cliente", "TX", "Contratista", "FoA", "Lider GDP"))
    End If
    On Error Resume Next
    Set nm = ThisWorkbook.Names("ListaMotivosEspera")
    On Error GoTo 0
    If nm Is Nothing Then
        ThisWorkbook.Names.Add Name:="ListaMotivosEspera", RefersTo:="=Config!$N$11:$N$15"
    End If
End Sub

Private Sub PrepararNombres()
    On Error Resume Next
    ThisWorkbook.Names("ListaRecursos").Delete
    ThisWorkbook.Names("ListaBandejas").Delete
    ThisWorkbook.Names("ListaSiNo").Delete
    ThisWorkbook.Names("ListaTipoDias").Delete
    ThisWorkbook.Names("ListaEstatusTarea").Delete
    ThisWorkbook.Names("ListaMotivosEspera").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="ListaRecursos", _
        RefersTo:="=OFFSET(Config!$A$2,0,0,MAX(1,COUNTA(Config!$A$2:$A$60)),1)"
    ThisWorkbook.Names.Add Name:="ListaBandejas", RefersTo:="=Config!$L$2:$L$8"
    ThisWorkbook.Names.Add Name:="ListaSiNo", RefersTo:="=Config!$N$2:$N$3"
    ThisWorkbook.Names.Add Name:="ListaTipoDias", RefersTo:="=Config!$P$2:$P$3"
    ThisWorkbook.Names.Add Name:="ListaEstatusTarea", RefersTo:="=Config!$P$6:$P$7"
    ThisWorkbook.Names.Add Name:="ListaMotivosEspera", RefersTo:="=Config!$N$11:$N$15"
    On Error Resume Next
    ThisWorkbook.Names("ListaCobroManual").Delete
    ThisWorkbook.Names("ListaCargaProyManual").Delete
    ThisWorkbook.Names("ListaEstadoManual").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="ListaCobroManual", RefersTo:="=Config!$T$2:$T$3"
    ThisWorkbook.Names.Add Name:="ListaCargaProyManual", RefersTo:="=Config!$U$2:$U$6"
    ThisWorkbook.Names.Add Name:="ListaEstadoManual", RefersTo:="=Config!$V$2:$V$4"
    On Error Resume Next
    ThisWorkbook.Names("ListaFiltroEncargado").Delete
    ThisWorkbook.Names("ListaFiltroRegion").Delete
    On Error GoTo 0
End Sub

Private Sub PrepararConfig(ByVal ws As Worksheet)
    Dim fases As Variant, i As Long
    ws.Cells.Clear

    ws.Range("A1").Value = "Recursos"
    ws.Range("A2:A6").Value = Application.WorksheetFunction.Transpose( _
        Array("Zarai Torres", "Elvis Perez", "Daniela Pozzobon", "Antony Fernandez", "Jorge Guerra"))

    ws.Range("C1:G1").Value = Array("Letra", "Fase (tarea)", "Texto para reconocer", "Categoría", "Acción")
    fases = FasesOficialesConfig()
    For i = 0 To UBound(fases)
        ws.Cells(i + 2, 3).Resize(1, 5).Value = fases(i)
    Next

    ws.Range("I1:J1").Value = Array("Parámetro", "Valor")
    ws.Range("I2").Value = "Días entre seguimientos"
    ws.Range("J2").Value = 2
    ws.Range("I3").Value = "Tipo de días (Calendario / Hábiles)"
    ws.Range("J3").Value = "Hábiles"

    ws.Range("L1").Value = "Bandejas"
    ws.Range("L2:L10").ClearContents
    ws.Range("L2:L8").Value = Application.WorksheetFunction.Transpose(ListaNombresBandejas())
    ws.Range("N1").Value = "Sí / No"
    ws.Range("N2").Value = "Sí"
    ws.Range("N3").Value = "No"
    ws.Range("P1").Value = "Tipos de días"
    ws.Range("P2").Value = "Calendario"
    ws.Range("P3").Value = "Hábiles"
    ws.Range("P5").Value = "Estatus_Tarea"
    ws.Range("P6:P7").NumberFormat = "@"
    ws.Range("P6").Value = "A"
    ws.Range("P7").Value = "C"

    ws.Range("R1").Value = "Notas"
    ws.Range("R2").Value = "• Recursos (columna A): agregue o quite nombres sin dejar filas vacías en medio."
    ws.Range("R3").Value = "• Fases (columnas C a G): puede agregar filas debajo. 'Texto para reconocer' es una parte distintiva del nombre de la fase."
    ws.Range("R4").Value = "   Se ignoran acentos, mayúsculas, signos y caracteres dañados. Coincidencia exacta tiene prioridad."
    ws.Range("R5").Value = "• Categorías válidas: Provisión, Pregunta Provisión, Avanzar fase."
    ws.Range("R6").Value = "• No cambie los nombres de la columna L (bandejas) ni X1:Y5 (pesos de Conciliación)."

    FormatoEncabezado ws.Range("A1")
    FormatoEncabezado ws.Range("C1:G1")
    FormatoEncabezado ws.Range("I1:J1")
    FormatoEncabezado ws.Range("L1")
    FormatoEncabezado ws.Range("N1")
    FormatoEncabezado ws.Range("P1")
    ws.Range("R1").Font.Bold = True
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B").ColumnWidth = 3
    ws.Columns("C").ColumnWidth = 6
    ws.Columns("D").ColumnWidth = 45
    ws.Columns("E").ColumnWidth = 30
    ws.Columns("F").ColumnWidth = 20
    ws.Columns("G").ColumnWidth = 60
    ws.Columns("H").ColumnWidth = 3
    ws.Columns("I").ColumnWidth = 32
    ws.Columns("J").ColumnWidth = 12
    ws.Columns("K").ColumnWidth = 3
    ws.Columns("L").ColumnWidth = 34
    ws.Columns("M").ColumnWidth = 3
    ws.Columns("N").ColumnWidth = 8
    ws.Columns("O").ColumnWidth = 3
    ws.Columns("P").ColumnWidth = 12
    ws.Columns("Q").ColumnWidth = 3
End Sub

' Cambia los nombres usados por versiones anteriores (hojas, valores de bandeja en la base,
' la Bitácora y la lista de bandejas de Config) por los nombres actuales.
' Casos que estaban en la bandeja REVISAR (ya no existe): se clasifican con la tabla de Config.
' Los que siguen sin fase reconocida se quitan de la base (se anotan en dQuitados) para
' volver a cargarlos después de agregar su fase en Config. Devuelve cuántos se clasificaron.
Private Function MigrarRevisar(ByVal dQuitados As Object) As Long
    Dim ws As Worksheet, datos As Variant, n As Long, i As Long, fases As Variant, idx As Long, idxTipo As Long
    Dim codigo As String, destino As String, tarea As String, enc As String, ev As Boolean
    datos = LeerBD(n)
    If n = 0 Then Exit Function
    Set mRecMapa = Nothing
    fases = LeerFases()
    Set ws = HojaBD
    ev = EventosOff()
    For i = n To 1 Step -1                    ' De abajo hacia arriba para poder borrar filas
        If Txt(datos(i, C_BANDEJA)) = B_REVISAR Then
            tarea = Txt(datos(i, C_TAREA))
            idx = BuscarFase(fases, tarea)
            idxTipo = BuscarFaseDescarte(fases, Txt(datos(i, C_TIPO)))
            If idxTipo >= 0 Then
                codigo = "AVZ": idx = idxTipo
            ElseIf idx >= 0 Then
                codigo = CStr(fases(idx)(4))
            Else
                codigo = "REV"
            End If
            enc = Trim$(Txt(datos(i, C_ENCARGADO)))
            Select Case codigo
                Case "PROV"
                    destino = B_EN_PROCESO
                Case "PREG"
                    If EsFasePreguntaCPE(tarea) Or EsFasePreguntaRouterCP(tarea) Then
                        destino = B_ESPERA_CPE
                    Else
                        destino = B_EN_PROCESO
                    End If
                Case "AVZ", "NRP": destino = B_AVANZAR
                Case Else: destino = ""
            End Select
            If Len(destino) > 0 Then
                MoverProyecto i + 1, destino, "Reclasificado (la bandeja REVISAR ya no existe)"
                MigrarRevisar = MigrarRevisar + 1
            Else
                dQuitados(tarea) = dQuitados(tarea) + 1
                ws.Rows(i + 1).Delete
            End If
        End If
    Next
    Application.EnableEvents = ev
End Function

' Orden de las pestañas del libro.
Private Sub OrdenarHojas()
    Dim orden As Variant, i As Long, previa As Worksheet, ws As Worksheet, eraOculta As Boolean
    orden = Array(HOJA_INICIO, HOJA_ABIERTOS, HOJA_APROV, HOJA_AVANZAR, HOJA_RESUMEN, HOJA_CONCILIACION, _
                  HOJA_ACT_MAN, HOJA_BD, HOJA_CONFIG, HOJA_HIST, HOJA_HIST_MES)
    For i = 0 To UBound(orden)
        If ExisteHoja(CStr(orden(i))) Then
            Set ws = ThisWorkbook.Worksheets(CStr(orden(i)))
            eraOculta = (ws.Visible <> xlSheetVisible)
            If eraOculta Then ws.Visible = xlSheetVisible
            If previa Is Nothing Then
                ws.Move Before:=ThisWorkbook.Sheets(1)
            Else
                ws.Move After:=previa
            End If
            If eraOculta Then ws.Visible = xlSheetHidden
            Set previa = ws
        End If
    Next
End Sub

Private Sub MigrarNombres()
    Dim viejas As Variant, nuevas As Variant, bViejas As Variant, bNuevas As Variant, i As Long
    Dim ws As Worksheet, ultima As Long, col As Variant
    viejas = Array("Resueltos del día", "Auditados del día", "Espera CPE", "Histórico resueltos", "Bitácora", "Resumen", "No requiere provisión", "Resultados")
    nuevas = Array("Aprovisionados del día", "Auditados", "Requiere seg. CPE", HOJA_HISTORICO, HOJA_HIST, HOJA_RESUMEN, HOJA_AVANZAR, HOJA_CONCILIACION)
    For i = 0 To UBound(viejas)
        If ExisteHoja(CStr(viejas(i))) Then
            If ExisteHoja(CStr(nuevas(i))) Then
                Application.DisplayAlerts = False
                ThisWorkbook.Worksheets(CStr(viejas(i))).Delete
                Application.DisplayAlerts = True
            Else
                ThisWorkbook.Worksheets(CStr(viejas(i))).Name = CStr(nuevas(i))
            End If
        End If
    Next
    bViejas = Array("Casos resueltos del día", "Casos resueltos (auditados) del día", "Auditados", "Casos en espera por CPE", "NO REQUIERE PROVISIÓN", "Solo avanzar fase")
    bNuevas = Array(B_RESUELTOS, B_REVISADOS, B_REVISADOS, B_ESPERA_CPE, B_AVANZAR, B_AVANZAR)
    If ExisteHoja(HOJA_BD) Then
        Set ws = HojaBD
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        ultima = UltimaFila(ws, C_CLAVE)
        If ultima >= 2 Then
            For Each col In Array(C_BANDEJA, C_BANDEJA_PREV)
                For i = 0 To UBound(bViejas)
                    ws.Range(ws.Cells(2, col), ws.Cells(ultima, col)).Replace What:=bViejas(i), Replacement:=bNuevas(i), _
                        LookAt:=xlWhole, MatchCase:=False
                Next
            Next
            ' (Notas históricas eliminadas de BD_Proyectos; viven en Bitacora_Eventos)
        End If
    End If
    If ExisteHoja(HOJA_HIST) Then
        Set ws = Hoja(HOJA_HIST)
        ultima = UltimaFila(ws, 1)
        If ultima >= 2 Then
            For i = 0 To UBound(bViejas)
                ws.Range(ws.Cells(2, 5), ws.Cells(ultima, 6)).Replace What:=bViejas(i), Replacement:=bNuevas(i), _
                    LookAt:=xlWhole, MatchCase:=False
            Next
        End If
    End If
    If ExisteHoja(HOJA_CONFIG) Then
        Hoja(HOJA_CONFIG).Range("L2:L10").ClearContents
        Hoja(HOJA_CONFIG).Range("L2:L8").Value = Application.WorksheetFunction.Transpose(ListaNombresBandejas())
    End If
End Sub

' Ajustes a una hoja Config creada por una versión anterior.
Private Sub ActualizarConfig()
    Dim ws As Worksheet, r As Long, fasesCore As Variant, i As Long
    Set ws = Hoja(HOJA_CONFIG)
    ' Lista de categorías para la columna F (Categoría)
    ws.Range("N5").Value = "Categorías"
    ws.Range("N6:N8").Value = Application.WorksheetFunction.Transpose(Array("Provisión", "Pregunta Provisión", "Avanzar fase"))
    FormatoEncabezado ws.Range("N5")
    ws.Columns("N").ColumnWidth = 22
    On Error Resume Next
    ThisWorkbook.Names("ListaCategorias").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="ListaCategorias", RefersTo:="=Config!$N$6:$N$8"
    AplicarLista ws.Range("F2:F200"), "=ListaCategorias", True
    ' Lista oficial de Estatus_Tarea (A = Abierta, C = Cerrada, D = Detenida / En espera SIP+)
    ws.Range("P5").Value = "Estatus_Tarea"
    FormatoEncabezado ws.Range("P5")
    ws.Range("P6:P8").NumberFormat = "@"
    ws.Range("P6").Value = "A"
    ws.Range("P7").Value = "C"
    ws.Range("P8").Value = "D"
    On Error Resume Next
    ThisWorkbook.Names("ListaEstatusTarea").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="ListaEstatusTarea", RefersTo:="=Config!$P$6:$P$8"
    AsegurarListaMotivosEspera
    ws.Range("J3").Value = "Hábiles"
    If Len(Trim$(Txt(ws.Range("J4").Value))) = 0 Then
        ws.Range("I4").Value = "Página del proyecto (se agrega el número)"
        ws.Range("J4").Value = URL_PROYECTOS
    End If
    If Len(Trim$(Txt(ws.Range("I5").Value))) = 0 Then
        ws.Range("I5").Value = "Carpeta Sync Web (vacío = misma de este libro)"
    End If
    ' Tabla editable de Feriados Nacionales no laborables de Venezuela (LOTTT Art. 184, 2026-2027)
    ws.Range("I6:J6").Value = Array("Feriados Nacionales VE", "Descripción")
    FormatoEncabezado ws.Range("I6:J6")
    ws.Range("I7:I80").NumberFormat = "dd/mm/yyyy"
    If ws.Columns("J").ColumnWidth < 32 Then ws.Columns("J").ColumnWidth = 32
    CargarFeriadosVenezuela ws
    ' Listas oficiales para la hoja "Actividades Manuales" (fuera de TTM y gráficas)
    ws.Columns("T:V").Hidden = False
    ws.Range("T1:V20").Clear
    ws.Range("T1:V1").Value = Array("Tipo de cobro (Manual)", "¿Se carga proyecto?", "Estado (Manual)")
    ws.Range("T2:T3").Value = Application.WorksheetFunction.Transpose(Array( _
        "Cobro manual", "No cobrar en conciliación"))
    ws.Range("U2:U6").Value = Application.WorksheetFunction.Transpose(Array( _
        "No", "Sí – Proyecto de instalación", "Sí – Integración de servicios", _
        "Sí – Instalación de router", "Sí – Otro proyecto"))
    ws.Range("V2:V4").Value = Application.WorksheetFunction.Transpose(Array( _
        "En gestión", "Completada", "Descartada"))
    FormatoEncabezado ws.Range("T1:V1")
    ws.Columns("T").ColumnWidth = 26
    ws.Columns("U").ColumnWidth = 30
    ws.Columns("V").ColumnWidth = 16
    ' Pesos oficiales de actividades para Conciliación + SLA Target (d. háb.) por fase (V60: Config!X1:Z9)
    mTargetSlaLoaded = False
    ws.Range("X1:Z1").Value = Array("Fase Conciliación (Core / Manual)", "Ponderación", "Target (d. háb.)")
    FormatoEncabezado ws.Range("X1:Z1")
    fasesCore = Array(TAREA_ANALISIS_OFICIAL, TAREA_EJECUCION_OFICIAL, TAREA_CONFIG_CPE_OFICIAL, TAREA_CONFIG_ROUTER_OFICIAL, TAREA_DESINC_OFICIAL, TAREA_ACT_BDD_OFICIAL, "ATP", "Manual (otra tarea)")
    Dim pesosDef As Variant, todosPlanosV47 As Boolean, esMigV48Pesos As Boolean, dOldPeso As Object, rOldP As Long, kOldP As String
    Dim slaDefs As Variant, dOldSla As Object, sNumP As Long
    pesosDef = Array(1, 3, 3, 1, 1, 2, 0, 1)
    slaDefs = Array(2, 3, 3, 2, 2, 1)
    Set dOldPeso = NuevoDic()
    Set dOldSla = NuevoDic()
    For rOldP = 2 To 10
        kOldP = Esqueleto(Txt(ws.Cells(rOldP, 24).Value))
        If Len(kOldP) > 0 Then
            If IsNumeric(ws.Cells(rOldP, 25).Value) And Len(Trim$(Txt(ws.Cells(rOldP, 25).Value))) > 0 Then
                dOldPeso(kOldP) = Val(Replace(Trim$(Txt(ws.Cells(rOldP, 25).Value)), ",", "."))
            End If
            If IsNumeric(ws.Cells(rOldP, 26).Value) And Len(Trim$(Txt(ws.Cells(rOldP, 26).Value))) > 0 Then
                sNumP = CLng(Val(Replace(Trim$(Txt(ws.Cells(rOldP, 26).Value)), ",", ".")))
                If sNumP > 0 Then dOldSla(kOldP) = sNumP
            End If
        End If
    Next
    esMigV48Pesos = (UCase$(Trim$(Txt(ws.Cells(6, 24).Value))) <> "ATP" And Not dOldPeso.Exists("atp"))
    todosPlanosV47 = (Val(Replace(Trim$(Txt(ws.Cells(2, 25).Value)), ",", ".")) = 1 And _
                      Val(Replace(Trim$(Txt(ws.Cells(3, 25).Value)), ",", ".")) = 1 And _
                      Val(Replace(Trim$(Txt(ws.Cells(4, 25).Value)), ",", ".")) = 1 And _
                      Val(Replace(Trim$(Txt(ws.Cells(5, 25).Value)), ",", ".")) = 1)
    ws.Range("X2:Z10").ClearContents
    For i = 0 To UBound(fasesCore)
        ws.Cells(i + 2, 24).Value = fasesCore(i)
        kOldP = Esqueleto(CStr(fasesCore(i)))
        If kOldP = "atp" Then
            ' V61: ATP no suma actividades en Conciliación (solo monitoreo operativo)
            ws.Cells(i + 2, 25).Value = 0
        ElseIf esMigV48Pesos And todosPlanosV47 Then
            ws.Cells(i + 2, 25).Value = pesosDef(i)
        ElseIf dOldPeso.Exists(kOldP) Then
            ws.Cells(i + 2, 25).Value = CDbl(dOldPeso(kOldP))
        Else
            ws.Cells(i + 2, 25).Value = pesosDef(i)
        End If
        ws.Cells(i + 2, 25).NumberFormat = "0.##"
        If i <= 5 Then
            If dOldSla.Exists(kOldP) Then
                ws.Cells(i + 2, 26).Value = CLng(dOldSla(kOldP))
            Else
                ws.Cells(i + 2, 26).Value = CLng(slaDefs(i))
            End If
            ws.Cells(i + 2, 26).NumberFormat = "0"
        End If
    Next
    ws.Columns("X").ColumnWidth = 42
    ws.Columns("Y").ColumnWidth = 16
    ws.Columns("Z").ColumnWidth = 16
    ' URL de Nube Firebase para sincronización directa automática Excel <-> Dashboard GitHub Pages
    ws.Range("L10").Value = "Nube Web (Firebase Sync)"
    FormatoEncabezado ws.Range("L10")
    If Len(Trim$(Txt(ws.Range("L11").Value))) = 0 Then
        ws.Range("L11").Value = URL_FIREBASE_DEFAULT
    End If
    ' Fecha de corte editable para fases (FECHA_INICIO / FECHA_FIN >= esta fecha; FECHA_REGISTRO libre)
    ws.Range("L13").Value = "Fecha corte fases (>=)"
    FormatoEncabezado ws.Range("L13")
    ws.Range("L14").NumberFormat = "dd/mm/yyyy"
    If VarType(ws.Range("L14").Value) <> vbDate Then
        ws.Range("L14").Value = DateSerial(2026, 11, 1)
    End If
    Set mFeriados = Nothing
    ' Garantizar que todas las fases oficiales V47 existan y tengan categoría válida en Config
    Dim nAgr As Long, nRep As Long
    SincronizarFasesConfigNucleo ws, nAgr, nRep
End Sub

' Macro pública (Alt+F8 -> SincronizarFasesConfig): actualiza/repara el catálogo de fases V47 en Config al instante.
Public Sub SincronizarFasesConfig()
    Dim ws As Worksheet, ev As Boolean, nAgr As Long, nRep As Long
    IniciarEventos
    If Not ExisteHoja(HOJA_CONFIG) Then
        MsgBox "No se encontró la hoja Config.", vbExclamation, "Fases Config"
        Exit Sub
    End If
    Set ws = Hoja(HOJA_CONFIG)
    ev = EventosOff()
    AplicarLista ws.Range("F2:F200"), "=ListaCategorias", True
    SincronizarFasesConfigNucleo ws, nAgr, nRep
    Application.EnableEvents = ev
    MsgBox "Catálogo de fases V50 verificado en la hoja Config:" & vbCrLf & vbCrLf & _
           "• Fases nuevas agregadas: " & nAgr & vbCrLf & _
           "• Fases actualizadas a V50 (Core / Pregunta / Avanzar fase): " & nRep & vbCrLf & vbCrLf & _
           "• Provisión (5 Core): Analisis Provision Acceso, Ejecucion Provision, Configura CPE, Configurar Router CP, Desinscorporacion de los Recursos Anteriores" & vbCrLf & _
           "• Preguntas Core (4): Requiere Provision?, Requiere configurar CPE?, Requiere configurar router CP?, Requiere Desincorporacion de los Recursos Anteriores?" & vbCrLf & _
           "• Avanzar fase (resto de fases operativas SIP+, TX y BDU).", _
           vbInformation, "Fases Config V50"
End Sub

Private Sub SincronizarFasesConfigNucleo(ByVal ws As Worksheet, ByRef nAgregadas As Long, ByRef nReparadas As Long)
    Dim dExistF As Object, dOfic As Object, ofFases As Variant
    Dim r As Long, ultF As Long, idxOf As Long, esqRec As String, esqNom As String
    Dim recTxt As String, nomTxt As String, catTxt As String, accTxt As String
    Dim rowOf As Long, catOf As String

    Set dExistF = NuevoDic()
    Set dOfic = NuevoDic()
    ofFases = FasesOficialesConfig()

    For idxOf = 0 To UBound(ofFases)
        esqNom = Esqueleto(CStr(ofFases(idxOf)(1)))
        esqRec = Esqueleto(CStr(ofFases(idxOf)(2)))
        If Len(esqNom) > 0 Then dOfic(esqNom) = idxOf
        If Len(esqRec) > 0 Then
            If Not dOfic.Exists(esqRec) Then dOfic(esqRec) = idxOf
        End If
    Next

    ultF = UltimaFila(ws, 4)
    If ultF < 1 Then ultF = 1
    For r = 2 To ultF
        nomTxt = Trim$(Txt(ws.Cells(r, 4).Value))
        If Len(nomTxt) > 0 Then
            If Esqueleto(Txt(ws.Cells(r, 5).Value)) = Esqueleto("Migracion de Servicios Red") Then
                ws.Cells(r, 5).Value = "Migracion de Servicios"
            End If
            recTxt = Trim$(Txt(ws.Cells(r, 5).Value))
            If Len(recTxt) = 0 Then recTxt = nomTxt
            catTxt = Trim$(Txt(ws.Cells(r, 6).Value))
            accTxt = Trim$(Txt(ws.Cells(r, 7).Value))

            rowOf = -1
            If dOfic.Exists(Esqueleto(nomTxt)) Then
                rowOf = CLng(dOfic(Esqueleto(nomTxt)))
            ElseIf dOfic.Exists(Esqueleto(recTxt)) Then
                rowOf = CLng(dOfic(Esqueleto(recTxt)))
            ElseIf EsFaseAnalisisAcceso(nomTxt) Then
                rowOf = 0
            ElseIf EsFaseEjecucionProvision(nomTxt) Then
                rowOf = 1
            ElseIf EsFaseConfiguraCPE(nomTxt) Then
                rowOf = 2
            ElseIf EsFaseConfigurarRouterCP(nomTxt) Then
                rowOf = 3
            ElseIf EsFasePreguntaProvision(nomTxt) Then
                rowOf = 4
            ElseIf EsFasePreguntaCPE(nomTxt) Then
                rowOf = 5
            ElseIf EsFasePreguntaRouterCP(nomTxt) Then
                rowOf = 6
            ElseIf EsFaseDesincRecursos(nomTxt) Then
                rowOf = 30
            ElseIf EsFasePreguntaDesinc(nomTxt) Then
                rowOf = 29
            ElseIf EsFaseActualizarBDD(nomTxt) Then
                rowOf = 14
            ElseIf InStr(Esqueleto(nomTxt), Esqueleto("herramientas de Monitoreo")) > 0 Then
                rowOf = 21
            ElseIf InStr(Esqueleto(nomTxt), Esqueleto("Provision en Paralelo")) > 0 Then
                rowOf = 28
            ElseIf (InStr(Esqueleto(nomTxt), Esqueleto("Desincorporacion de los Recursos")) > 0 Or _
                   InStr(Esqueleto(nomTxt), Esqueleto("Desinscorporacion de los Recursos")) > 0) And _
                   InStr(1, SinAcentos(LCase$(nomTxt)), "tx", vbBinaryCompare) = 0 Then
                If InStr(1, SinAcentos(LCase$(nomTxt)), "requiere", vbBinaryCompare) > 0 Then rowOf = 29 Else rowOf = 30
            End If

            If EsFaseMonitoreo(nomTxt) Or EsFaseMonitoreo(recTxt) Then
                If CodigoCategoria(catTxt) <> "AVZ" Or SinAcentos(LCase$(catTxt)) <> "avanzar fase" Or _
                   InStr(1, accTxt, "si Estatus A", vbTextCompare) = 0 Then
                    ws.Cells(r, 6).Value = "Avanzar fase"
                    ws.Cells(r, 7).Value = "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase."
                    ws.Range(ws.Cells(r, 3), ws.Cells(r, 7)).Interior.Pattern = xlNone
                    catTxt = "Avanzar fase"
                    accTxt = "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase."
                    nReparadas = nReparadas + 1
                End If
            End If

            If rowOf >= 0 Then
                catOf = CStr(ofFases(rowOf)(3))
                If Len(catTxt) = 0 Or LCase$(accTxt) = "(escriba la acción)" Or _
                   CodigoCategoria(catTxt) <> CodigoCategoria(catOf) Or _
                   InStr(1, SinAcentos(LCase$(catTxt)), "no requiere", vbBinaryCompare) > 0 Or _
                   Esqueleto(recTxt) <> Esqueleto(CStr(ofFases(rowOf)(2))) Then
                    ws.Cells(r, 4).Value = ofFases(rowOf)(1)
                    ws.Cells(r, 5).Value = ofFases(rowOf)(2)
                    ws.Cells(r, 6).Value = catOf
                    ws.Cells(r, 7).Value = ofFases(rowOf)(4)
                    ws.Range(ws.Cells(r, 3), ws.Cells(r, 7)).Interior.Pattern = xlNone
                    nReparadas = nReparadas + 1
                    nomTxt = CStr(ofFases(rowOf)(1))
                    recTxt = CStr(ofFases(rowOf)(2))
                End If
                dExistF(Esqueleto(CStr(ofFases(rowOf)(1)))) = True
                dExistF(Esqueleto(CStr(ofFases(rowOf)(2)))) = True
            ElseIf InStr(1, SinAcentos(LCase$(catTxt)), "no requiere", vbBinaryCompare) > 0 Then
                ws.Cells(r, 6).Value = "Avanzar fase"
                If InStr(1, SinAcentos(LCase$(accTxt)), "no requiere", vbBinaryCompare) > 0 Or Len(accTxt) = 0 Then
                    ws.Cells(r, 7).Value = "Avanzar fase (fuera de Provisión Core y Conciliación)."
                End If
                ws.Range(ws.Cells(r, 3), ws.Cells(r, 7)).Interior.Pattern = xlNone
                nReparadas = nReparadas + 1
            End If

            dExistF(Esqueleto(recTxt)) = True
            dExistF(Esqueleto(nomTxt)) = True
        End If
    Next

    r = ultF + 1
    If r < 2 Then r = 2
    For idxOf = 0 To UBound(ofFases)
        esqNom = Esqueleto(CStr(ofFases(idxOf)(1)))
        esqRec = Esqueleto(CStr(ofFases(idxOf)(2)))
        If Not dExistF.Exists(esqNom) Then
            ws.Cells(r, 3).Resize(1, 5).Value = ofFases(idxOf)
            ws.Range(ws.Cells(r, 3), ws.Cells(r, 7)).Interior.Pattern = xlNone
            dExistF(esqRec) = True
            dExistF(esqNom) = True
            nAgregadas = nAgregadas + 1
            r = r + 1
        End If
    Next
End Sub

Private Function FasesOficialesConfig() As Variant
    Dim res(0 To 32) As Variant
    ' 4 Fases Core de Provisión (cuentan en TTM 15d, Dashboard y Conciliación)
    res(0) = Array("a", "Analisis Provision Acceso", "Analisis Provision Acceso", "Provisión", "Fase Core: análisis e inicio de provisión (cuenta en Conciliación).")
    res(1) = Array("b", "Ejecucion Provision", "Ejecucion Provision", "Provisión", "Fase Core: ejecución de aprovisionamiento (cuenta en Conciliación).")
    res(2) = Array("c", "Configura CPE", "Configura CPE", "Provisión", "Fase Core: configuración de CPE cotizado (cuenta en Conciliación).")
    res(3) = Array("d", "Configurar Router CP", "Configurar Router CP", "Provisión", "Fase Core: configuración de Router CP cotizado (cuenta en Conciliación).")
    ' 1 Fase Pregunta de monitoreo CPE (abierta en Requiere seg. CPE? para validar; las demás preguntas avanzan fase)
    res(4) = Array("e", "Requiere Provision?", "Requiere Provision", "Pregunta Provisión", "Si Estatus A -> Casos Abiertos (asignar o revisar/avanzar en cian si LDI/Migración/Tipo); si Estatus C -> Avanzar fase.")
    res(5) = Array("f", "Requiere configurar CPE?", "Requiere configurar CPE", "Pregunta Provisión", "Monitoreo CPE (validar): si CPE cotizado = Sí avanza a Configura CPE; si No, avanza fase.")
    res(6) = Array("g", "Requiere configurar router CP?", "Requiere configurar router CP", "Avanzar fase", "Avanzar fase (solo entra a Provisión si pasa a Configurar Router CP).")
    ' Resto de fases operativas SIP+ -> Avanzar fase (sin TTM, sin Conciliación)
    res(7) = Array("h", "Requiere Actividad Planificada con Provision?", "Requiere Actividad Planificada con Provision", "Avanzar fase", "Avanzar fase (solo seguimiento operativo / fuera de Conciliación).")
    res(8) = Array("i", "Actividad Coordinada con Campo", "Actividad Coordinada con Campo", "Avanzar fase", "Avanzar fase (fuera de Provisión Core y Conciliación).")
    res(9) = Array("j", "Actividad Replanificada Corte Programado", "Actividad Replanificada Corte Programado", "Avanzar fase", "Avanzar fase (fuera de Provisión Core y Conciliación).")
    res(10) = Array("k", "Planificacion Provision Corte Programado", "Planificacion Provision Corte Programado", "Avanzar fase", "Avanzar fase (fuera de Provisión Core y Conciliación).")
    res(11) = Array("l", "Actualiza BDD Corte programado", "Actualiza BDD Corte programado", "Avanzar fase", "Avanzar fase (fuera de Provisión Core y Conciliación).")
    res(12) = Array("m", "Requiere Corte programado", "Requiere Corte programado", "Avanzar fase", "Avanzar fase (fuera de Provisión Core y Conciliación).")
    res(13) = Array("n", "Actualizacion de Base de Datos", "Actualizacion de Base de Datos", "Avanzar fase", "Avanzar fase (fuera de Provisión Core y Conciliación).")
    res(14) = Array("o", "Actualizar BDD, Plantilla Flotante y Diagrama del Servicio", "Actualizar BDD, Plantilla Flotante y Diagrama del Servicio", "Provisión", "Ejecución Core (Casos Abiertos / Conciliación: Target 1 d.h., Peso 2).")
    res(15) = Array("p", "Actualizar BDD, Plantilla Flotante y Diagrama", "Actualizar BDD, Plantilla Flotante y Diagrama", "Provisión", "Ejecución Core (Casos Abiertos / Conciliación: Target 1 d.h., Peso 2).")
    res(16) = Array("q", "Los Datos estan Completos?", "Los Datos estan Completos", "Avanzar fase", "Avanzar fase y llenar el checklist.")
    res(17) = Array("r", "Requiere Monitoreo?", "Requiere Monitoreo", "Avanzar fase", "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase.")
    res(18) = Array("s", "Provision Monitoreo", "Provision Monitoreo", "Avanzar fase", "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase.")
    res(19) = Array("t", "Servicio Monitoreado por Telefonica?", "Monitoreado por Telefonica", "Avanzar fase", "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase.")
    res(20) = Array("u", "El Servicio esta Configurado Correctamente para su Monitoreo?", "Configurado Correctamente para su Monitoreo", "Avanzar fase", "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase.")
    res(21) = Array("v", "Desincorporacion de en las herramientas de Monitoreo Router (AAA), HPOV, Desca,", "herramientas de Monitoreo", "Avanzar fase", "Monitoreo: si Estatus A -> Casos Abiertos/Dashboard (SLA); si Estatus C -> Avanzar fase.")
    res(22) = Array("w", "Desincorporacion cliente en BDU", "Desincorporacion cliente en BDU", "Avanzar fase", "Avanzar fase (BDU - fuera de Conciliación).")
    res(23) = Array("x", "Desincorporar datos en BDU (nodo y ruta)", "Desincorporar datos en BDU", "Avanzar fase", "Avanzar fase (BDU - fuera de Conciliación).")
    res(24) = Array("y", "Desincorporar ruta logica", "Desincorporar ruta logica", "Avanzar fase", "Avanzar fase (BDU - fuera de Conciliación).")
    res(25) = Array("z", "Desincorporacion ruta, dipositivos, enrutamiento y liberacion numeracion", "Desincorporacion ruta", "Avanzar fase", "Avanzar fase (BDU - fuera de Conciliación).")
    res(26) = Array("aa", "Migracion de Servicios Red", "Migracion de Servicios", "Avanzar fase", "Avanzar fase (fuera de Conciliación).")
    res(27) = Array("ab", "Resultado Satisfactorio Provision?", "Resultado Satisfactorio Provision", "Avanzar fase", "Avanzar fase (fuera de Conciliación).")
    res(28) = Array("ac", "Se Puede Realizar Provision en Paralelo?", "Provision en Paralelo", "Avanzar fase", "Avanzar fase (fuera de Conciliación).")
    res(29) = Array("ad", TAREA_PREG_DESINC_OFICIAL, "Requiere Desincorporacion de los Recursos Anteriores", "Avanzar fase", "Pregunta Reingeniería: si requiere desincorporación avanza a Desinscorporacion de los Recursos Anteriores.")
    res(30) = Array("ae", TAREA_DESINC_OFICIAL, "Desinscorporacion de los Recursos Anteriores", "Provisión", "Fase Core (Reingeniería): desincorporación de recursos anteriores ejecutada (ponderación 1 en Conciliación).")
    res(31) = Array("af", "Levantamiento check list", "Levantamiento check list", "Avanzar fase", "Avanzar fase (fuera de Conciliación).")
    res(32) = Array("ag", "Desincorporacion de Recursos de Red", "Desincorporacion de Recursos de Red", "Avanzar fase", "Avanzar fase (BDU - fuera de Conciliación).")
    FasesOficialesConfig = res
End Function


' Inserta (sin duplicar ni borrar feriados personalizados) los días feriados nacionales
' no laborables de Venezuela 2026-2027 (LOTTT Art. 184) y los ordena cronológicamente.
Private Sub CargarFeriadosVenezuela(ByVal ws As Worksheet)
    Dim dExist As Object, r As Long, i As Long, j As Long, v As Variant, fConv As Variant
    Dim claves() As Long, descs() As String, n As Long, tmpL As Long, tmpS As String
    Set dExist = NuevoDic()

    ' Leer fechas ya presentes en I7:J80 (para conservar cualquier feriado extra agregado a mano)
    For r = 7 To 80
        v = ws.Cells(r, 9).Value
        If VarType(v) = vbDate Then
            dExist(CStr(CLng(Int(v)))) = Trim$(Txt(ws.Cells(r, 10).Value))
        ElseIf Len(Trim$(Txt(v))) > 0 Then
            fConv = ConvertirFecha(Trim$(Txt(v)))
            If VarType(fConv) = vbDate Then dExist(CStr(CLng(Int(fConv)))) = Trim$(Txt(ws.Cells(r, 10).Value))
        End If
    Next

    ' Feriados nacionales no laborables de Venezuela 2026 y 2027 (sin continuaciones de línea)
    AgregarFeriadoDic dExist, DateSerial(2026, 1, 1), "Año Nuevo"
    AgregarFeriadoDic dExist, DateSerial(2026, 2, 16), "Lunes de Carnaval"
    AgregarFeriadoDic dExist, DateSerial(2026, 2, 17), "Martes de Carnaval"
    AgregarFeriadoDic dExist, DateSerial(2026, 4, 2), "Jueves Santo"
    AgregarFeriadoDic dExist, DateSerial(2026, 4, 3), "Viernes Santo"
    AgregarFeriadoDic dExist, DateSerial(2026, 4, 19), "Declaración de la Independencia"
    AgregarFeriadoDic dExist, DateSerial(2026, 5, 1), "Día del Trabajador"
    AgregarFeriadoDic dExist, DateSerial(2026, 6, 24), "Batalla de Carabobo"
    AgregarFeriadoDic dExist, DateSerial(2026, 7, 5), "Día de la Independencia"
    AgregarFeriadoDic dExist, DateSerial(2026, 7, 24), "Natalicio de Simón Bolívar"
    AgregarFeriadoDic dExist, DateSerial(2026, 10, 12), "Día de la Resistencia Indígena"
    AgregarFeriadoDic dExist, DateSerial(2026, 12, 24), "Víspera de Navidad"
    AgregarFeriadoDic dExist, DateSerial(2026, 12, 25), "Navidad"
    AgregarFeriadoDic dExist, DateSerial(2026, 12, 31), "Fin de Año"
    AgregarFeriadoDic dExist, DateSerial(2027, 1, 1), "Año Nuevo"
    AgregarFeriadoDic dExist, DateSerial(2027, 2, 8), "Lunes de Carnaval"
    AgregarFeriadoDic dExist, DateSerial(2027, 2, 9), "Martes de Carnaval"
    AgregarFeriadoDic dExist, DateSerial(2027, 3, 25), "Jueves Santo"
    AgregarFeriadoDic dExist, DateSerial(2027, 3, 26), "Viernes Santo"
    AgregarFeriadoDic dExist, DateSerial(2027, 4, 19), "Declaración de la Independencia"
    AgregarFeriadoDic dExist, DateSerial(2027, 5, 1), "Día del Trabajador"
    AgregarFeriadoDic dExist, DateSerial(2027, 6, 24), "Batalla de Carabobo"
    AgregarFeriadoDic dExist, DateSerial(2027, 7, 5), "Día de la Independencia"
    AgregarFeriadoDic dExist, DateSerial(2027, 7, 24), "Natalicio de Simón Bolívar"
    AgregarFeriadoDic dExist, DateSerial(2027, 10, 12), "Día de la Resistencia Indígena"
    AgregarFeriadoDic dExist, DateSerial(2027, 12, 24), "Víspera de Navidad"
    AgregarFeriadoDic dExist, DateSerial(2027, 12, 25), "Navidad"
    AgregarFeriadoDic dExist, DateSerial(2027, 12, 31), "Fin de Año"

    n = dExist.Count
    If n = 0 Then Exit Sub
    ReDim claves(1 To n): ReDim descs(1 To n)
    i = 0
    For Each v In dExist.Keys
        i = i + 1
        claves(i) = CLng(v)
        descs(i) = CStr(dExist(v))
    Next
    For i = 1 To n - 1
        For j = i + 1 To n
            If claves(j) < claves(i) Then
                tmpL = claves(i): claves(i) = claves(j): claves(j) = tmpL
                tmpS = descs(i): descs(i) = descs(j): descs(j) = tmpS
            End If
        Next
    Next

    ws.Range("I7:J80").ClearContents
    For i = 1 To n
        ws.Cells(6 + i, 9).Value = CDate(claves(i))
        ws.Cells(6 + i, 9).NumberFormat = "dd/mm/yyyy"
        ws.Cells(6 + i, 10).Value = descs(i)
    Next
End Sub

' Prepara la hoja oculta "Bitacora_Eventos" (registro cronológico inmutable para trazabilidad y Dashboard Web).
Private Sub AgregarFeriadoDic(ByVal dExist As Object, ByVal fecha As Date, ByVal desc As String)
    Dim dKey As String
    dKey = CStr(CLng(Int(fecha)))
    If Not dExist.Exists(dKey) Then
        dExist(dKey) = desc
    ElseIf Len(CStr(dExist(dKey))) = 0 Then
        dExist(dKey) = desc
    End If
End Sub

Private Sub PrepararBitacora(ByVal ws As Worksheet)
    Dim anchos As Variant, j As Long, datos As Variant, n As Long, i As Long, f As Long, vDt As Variant
    ws.Visible = xlSheetVisible
    ws.Range("A1:H1").Value = Array("Fecha_Hora", "Proyecto", "Tarea", "Acción", "Bandeja_Anterior", "Bandeja_Nueva", "Encargado", "Detalle")
    FormatoEncabezado ws.Range("A1:H1")
    anchos = Array(18, 20, 30, 18, 22, 22, 20, 42)
    For j = 0 To 7
        ws.Columns(j + 1).ColumnWidth = anchos(j)
    Next
    ws.Columns(1).NumberFormat = "dd/mm/yyyy hh:mm"

    ' Si la bitácora está vacía y ya hay datos en BD_Proyectos, siembra los hitos iniciales existentes
    If UltimaFila(ws, 1) < 2 And ExisteHoja(HOJA_BD) Then
        datos = LeerBD(n)
        f = 2
        For i = 1 To n
            If Len(Txt(datos(i, C_CLAVE))) > 0 Then
                vDt = datos(i, C_CARGA)
                If VarType(vDt) <> vbDate Then vDt = datos(i, C_INGRESO)
                If VarType(vDt) <> vbDate Then vDt = Now
                ws.Cells(f, 1).Resize(1, 8).Value = Array(vDt, Txt(datos(i, C_PROYECTO)), Txt(datos(i, C_TAREA)), _
                    "Carga inicial", "", Txt(datos(i, C_BANDEJA)), Txt(datos(i, C_ENCARGADO)), "")
                f = f + 1
                vDt = FechaCierreEfectiva(datos, i)
                If EsProvisionada(datos, i) And VarType(vDt) = vbDate Then
                    ws.Cells(f, 1).Resize(1, 8).Value = Array(vDt, Txt(datos(i, C_PROYECTO)), Txt(datos(i, C_TAREA)), _
                        "Aprovisionamiento", B_EN_PROCESO, B_RESUELTOS, Txt(datos(i, C_ENCARGADO)), "Cierre de actividad")
                    f = f + 1
                End If
                If Txt(datos(i, C_BANDEJA)) = B_REVISADOS And VarType(datos(i, C_REVISION)) = vbDate Then
                    ws.Cells(f, 1).Resize(1, 8).Value = Array(datos(i, C_REVISION), Txt(datos(i, C_PROYECTO)), Txt(datos(i, C_TAREA)), _
                        "Revisión", B_RESUELTOS, B_REVISADOS, Txt(datos(i, C_ENCARGADO)), "Revisado")
                    f = f + 1
                End If
            End If
        Next
    End If
    ws.Visible = xlSheetHidden
End Sub

Private Function EncabezadosBD() As Variant
    ' 41 columnas V61: Col 1 oculta (Clave) | Cols 2..28 visibles (27 cols) | Cols 29..41 bloque técnico oculto (13 cols)
    EncabezadosBD = Array("Clave", "ID", "Proyecto", "Tarea", "Estatus_Tarea", "Servicio", "Cliente", "Tipo", "Región", _
        "Encargado", "Inicio proyecto", "Fin proyecto", "Inicio fase", "Fin fase", "Bandeja", "Tipo cierre", _
        "TTM 15d", "Target", "dias_en_espera", "Días atención", "Días pausados", "Próximo seguimiento", "Comentarios", _
        "CPE cotizado", "Certificado", "Revisado", "ATP", "Motivo espera", _
        "Observaciones", "Control bandeja", "Ingreso a bandeja", "Último seguimiento", _
        "Fecha de carga", "Última actualización", "Planificada certificación", "Seg. CPE configurada", "Fecha revisión", _
        "Fecha act. espera", "Status proyecto", "Fecha cierre ing", "Mes cierre ing")
End Function

Private Sub PrepararBD(ByVal ws As Worksheet)
    Dim anchos As Variant, j As Long
    ws.Columns.Hidden = False
    For j = 1 To N_COLS_BD
        If Not EsColFecha(j) Then ws.Columns(j).NumberFormat = "@"
    Next
    ws.Columns(C_INI_PROY).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_FIN_PROY).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_INICIO).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_RESOLUCION).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(C_DIAS_ESPERA).NumberFormat = "0"
    ws.Columns(C_DIAS_ATENC).NumberFormat = "0"
    ws.Columns(C_DIAS_PAUSA).NumberFormat = "0"
    ws.Columns(C_PROX_SEG).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_INGRESO).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_ULT_SEG).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_CARGA).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(C_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(C_CERT).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_SEGCPE).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(C_REVISION).NumberFormat = "dd/mm/yyyy hh:mm"
    ws.Columns(C_FECHA_ESPERA_ACT).NumberFormat = "dd/mm/yyyy"
    ws.Columns(C_FECHA_CIERRE_ING).NumberFormat = "dd/mm/yyyy"

    ws.Range("A1").Resize(1, N_COLS_BD).NumberFormat = "General"
    ws.Range("A1").Resize(1, N_COLS_BD).Value = EncabezadosBD()
    FormatoEncabezado ws.Range("A1").Resize(1, N_COLS_BD)
    ws.Rows(1).RowHeight = 28
    ws.Range("A1").Resize(1, N_COLS_BD).Font.Name = "Segoe UI"
    ws.Range("A1").Resize(1, N_COLS_BD).Font.Size = 9.5

    anchos = Array(4, 11, 20, 28, 13, 19, 28, 18, 16, _
                   19, 15, 15, 13, 15, 23, 18, _
                   23, 23, 14, 13, 13, 16, 36, _
                   12, 12, 11, 10, 14, _
                   45, 22, 13, 13, _
                   17, 17, 15, 17, 17, 15, 12, 15, 12)
    For j = 0 To N_COLS_BD - 1
        ws.Columns(j + 1).ColumnWidth = anchos(j)
    Next

    For j = 2 To FIRST_HIDDEN_BD - 1
        If j <> C_ID_SIP And j <> C_TAREA Then
            ws.Cells(1, j).Interior.Color = RGB(46, 107, 62)
        End If
    Next

    ' Oculta Col 1 (Clave) y bloque técnico AD..AM (Observaciones, fechas de control)
    ws.Columns(C_CLAVE).Hidden = True
    ws.Range(ws.Cells(1, FIRST_HIDDEN_BD), ws.Cells(1, N_COLS_BD)).EntireColumn.Hidden = True

    On Error Resume Next
    ws.Cells.Validation.Delete
    On Error GoTo 0
    AjustarFormatosBD ws
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").Resize(1, N_COLS_BD).AutoFilter
    Inmovilizar ws, 1, 2
End Sub

' Mantiene formatos y validaciones de BD_Proyectos limitados a (última fila + 50) para reducir el peso del archivo.
Private Sub AjustarFormatosBD(ByVal ws As Worksheet)
    Dim ult As Long, limite As Long, ultUsada As Long
    ult = UltimaFila(ws, C_CLAVE)
    limite = Application.Max(ult + 50, 150)
    ultUsada = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ultUsada > limite Then
        ws.Rows((limite + 1) & ":" & ultUsada).Delete
    End If
    With ws.Range(ws.Cells(2, C_PROYECTO), ws.Cells(limite, C_PROYECTO)).Font
        .Color = RGB(5, 99, 193)
        .Underline = xlUnderlineStyleSingle
    End With
    AsegurarListaEstatusTarea
    AsegurarListaMotivosEspera
    AplicarLista ws.Range(ws.Cells(2, C_ESTATUS_TAREA), ws.Cells(limite, C_ESTATUS_TAREA)), "=ListaEstatusTarea", True
    AplicarLista ws.Range(ws.Cells(2, C_BANDEJA), ws.Cells(limite, C_BANDEJA)), "=ListaBandejas", True
    AplicarLista ws.Range(ws.Cells(2, C_ENCARGADO), ws.Cells(limite, C_ENCARGADO)), "=ListaRecursos", False
    AplicarLista ws.Range(ws.Cells(2, C_CPE), ws.Cells(limite, C_CPE)), "=ListaSiNo", True
    AplicarLista ws.Range(ws.Cells(2, C_CERT_OK), ws.Cells(limite, C_CERT_OK)), "=ListaSiNo", True
    AplicarLista ws.Range(ws.Cells(2, C_REVISADO_SN), ws.Cells(limite, C_REVISADO_SN)), "=ListaSiNo", True
    AplicarLista ws.Range(ws.Cells(2, C_ATP), ws.Cells(limite, C_ATP)), "=ListaSiNo", True
    AplicarLista ws.Range(ws.Cells(2, C_MOTIVO_ESPERA), ws.Cells(limite, C_MOTIVO_ESPERA)), "=ListaMotivosEspera", False
End Sub

Private Sub PrepararVista(ByVal ws As Worksheet, ByVal def As Variant)
    Dim cols As Variant, enc As Variant, j As Long, x As Double, y As Double, flags As String, hdrTxt As String
    flags = CStr(def(4))
    BorrarBotones ws
    ws.Cells.Clear
    ws.Columns.Hidden = False
    ws.Range("B1").Value = def(3)
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Size = 14
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 28

    cols = ColumnasVista(flags)
    enc = EncabezadosBD()
    For j = 0 To UBound(cols)
        hdrTxt = CStr(enc(CLng(cols(j)) - 1))
        If Tiene(flags, "AVZ") Then
            If CLng(cols(j)) = C_INI_PROY Then hdrTxt = "FECHA_INICIO"
            If CLng(cols(j)) = C_FIN_PROY Then hdrTxt = "FECHA_FIN"
        End If
        ws.Cells(3, j + 1).Value = hdrTxt
        ws.Columns(j + 1).ColumnWidth = AnchoVista(CLng(cols(j)))
    Next
    FormatoEncabezado ws.Range(ws.Cells(3, 1), ws.Cells(3, UBound(cols) + 1))
    For j = 1 To UBound(cols)
        If CLng(cols(j)) <> C_ID_SIP And CLng(cols(j)) <> C_TAREA Then
            ws.Cells(3, j + 1).Interior.Color = RGB(84, 130, 53)
        End If
    Next
    ws.Columns(1).Hidden = True
    ' Oculta columnas auxiliares de estado (Z:AA) para que no se vean valores internos
    ws.Range(ws.Cells(1, COL_ESTADO_1), ws.Cells(1, COL_ESTADO_2)).EntireColumn.Hidden = True

    If Tiene(flags, "ABIERTOS") Then
        ' Barra ordenada en 2 franjas dentro de fila 2 (encabezados quedan en fila 3, datos en fila 4)
        ws.Rows(2).RowHeight = 58
        x = ws.Range("B2").Left + 2
        y = ws.Range("B2").Top + 3
        ' Franja 1: Subvistas (5) + Período (4)
        x = AgregarBoton(ws, x, y, 60, "Todos", "BotonAbiertosTodos", 24, "PRIMARY", "btn_ab_todos")
        x = AgregarBoton(ws, x, y, 82, "En proceso", "BotonAbiertosProc", 24, "NEUTRAL", "btn_ab_proc")
        x = AgregarBoton(ws, x, y, 116, "Monitoreo / Revisar", "BotonAbiertosMon", 24, "NEUTRAL", "btn_ab_mon")
        x = AgregarBoton(ws, x, y, 104, "Req. seg. CPE?", "BotonAbiertosCPE", 24, "NEUTRAL", "btn_ab_cpe")
        x = AgregarBoton(ws, x, y, 86, "En espera", "BotonAbiertosCli", 24, "NEUTRAL", "btn_ab_cli")
        x = x + 10
        x = AgregarBoton(ws, x, y, 82, Format$(Date, "dd/mm/yyyy"), "BotonPeriodoDia", 24, "NEUTRAL", "btn_per_dia")
        x = AgregarBoton(ws, x, y, 64, "Mensual", "BotonPeriodoMes", 24, "NEUTRAL", "btn_per_mes")
        x = AgregarBoton(ws, x, y, 54, "Anual", "BotonPeriodoAnio", 24, "NEUTRAL", "btn_per_anio")
        x = AgregarBoton(ws, x, y, 68, "Ver todo", "BotonPeriodoTodo", 24, "ACCENT", "btn_per_todo")

        ' Franja 2: Acciones operativas (incluye Aplica Seg. CPE y Comentarios)
        x = ws.Range("B2").Left + 2
        y = ws.Range("B2").Top + 31
        x = AgregarBoton(ws, x, y, 122, "Provisionado", "BotonProvisionado", 24, "SUCCESS", "btn_v_prov")
        x = AgregarBoton(ws, x, y, 116, "Avanzar fase", "BotonEnviarAAvanzarFase", 24, "NEUTRAL", "btn_ab_nrp")
        x = AgregarBoton(ws, x, y, 134, "Seguimiento hecho", "BotonSeguimiento", 24, "ACCENT", "btn_ab_seg")
        x = AgregarBoton(ws, x, y, 110, "Aplica Seg. CPE", "BotonAplicaSegCPE", 24, "PRIMARY", "btn_ab_segcpe")
        x = AgregarBoton(ws, x, y, 98, "Comentarios", "BotonComentarios", 24, "ACCENT", "btn_ab_com")
        x = x + 10
        x = AgregarBoton(ws, x, y, 80, "Eliminar", "BotonEliminar", 24, "DANGER", "btn_v_del")
    ElseIf Tiene(flags, "AVZ") Then
        ws.Rows(2).RowHeight = 32
        x = ws.Range("B2").Left + 2
        y = ws.Range("B2").Top + 4
        x = AgregarBoton(ws, x, y, 66, "Ver todo", "BotonAvanzarTodos", 24, "PRIMARY", "btn_avz_todos")
        x = AgregarBoton(ws, x, y, 100, "Pendientes (A)", "BotonAvanzarA", 24, "NEUTRAL", "btn_avz_a")
        x = AgregarBoton(ws, x, y, 92, "Cerradas (C)", "BotonAvanzarC", 24, "NEUTRAL", "btn_avz_c")
        x = x + 10
        x = AgregarBoton(ws, x, y, 86, Format$(Date, "dd/mm/yyyy"), "BotonPeriodoDia", 24, "NEUTRAL", "btn_per_dia")
        x = AgregarBoton(ws, x, y, 66, "Mensual", "BotonPeriodoMes", 24, "NEUTRAL", "btn_per_mes")
        x = AgregarBoton(ws, x, y, 56, "Anual", "BotonPeriodoAnio", 24, "NEUTRAL", "btn_per_anio")
        x = AgregarBoton(ws, x, y, 70, "Todo per.", "BotonPeriodoTodo", 24, "ACCENT", "btn_per_todo")
        x = x + 10
        x = AgregarBoton(ws, x, y, 134, "Devolver a Abiertos", "BotonDevolverDeAvanzar", 24, "ACCENT", "btn_nrp_devolver")
        x = x + 8
        x = AgregarBoton(ws, x, y, 76, "Eliminar", "BotonEliminar", 24, "DANGER", "btn_v_del")
    Else
        ws.Rows(2).RowHeight = 32
        x = ws.Range("B2").Left + 2
        y = ws.Range("B2").Top + 4
        x = AgregarBoton(ws, x, y, 90, Format$(Date, "dd/mm/yyyy"), "BotonPeriodoDia", 24, "NEUTRAL", "btn_per_dia")
        x = AgregarBoton(ws, x, y, 70, "Mensual", "BotonPeriodoMes", 24, "NEUTRAL", "btn_per_mes")
        x = AgregarBoton(ws, x, y, 60, "Anual", "BotonPeriodoAnio", 24, "NEUTRAL", "btn_per_anio")
        x = AgregarBoton(ws, x, y, 74, "Ver todo", "BotonPeriodoTodo", 24, "PRIMARY", "btn_per_todo")
        x = x + 12
        If Tiene(flags, "APROV") Then
            x = AgregarBoton(ws, x, y, 108, "Revisado", "BotonRevisado", 24, "SUCCESS", "btn_aprov_rev")
            x = AgregarBoton(ws, x, y, 114, "Copiar resumen", "BotonCopiarResumen", 24, "ACCENT", "btn_aprov_copiar")
        End If
        x = x + 10
        x = AgregarBoton(ws, x, y, 76, "Eliminar", "BotonEliminar", 24, "DANGER", "btn_v_del")
    End If
    Inmovilizar ws, 3
End Sub

' Actualiza el texto de fecha actual y el estado visual (activo/inactivo) de los botones de período y subvista.
Private Sub ActualizarBotonesVista(ByVal ws As Worksheet, ByVal flags As String)
    Dim m As String, subV As String, estActivo As String
    On Error Resume Next
    m = ModoPeriodoHoja(ws.Name)
    If Tiene(flags, "ABIERTOS") Then
        subV = SubVistaAbiertos()
        ActualizarBoton ws, "btn_ab_todos", IIf(subV = "TODOS", "PRIMARY", "NEUTRAL")
        ActualizarBoton ws, "btn_ab_proc", IIf(subV = "PROC", "PRIMARY", "NEUTRAL")
        ActualizarBoton ws, "btn_ab_mon", IIf(subV = "MON", "PRIMARY", "NEUTRAL")
        ActualizarBoton ws, "btn_ab_cpe", IIf(subV = "CPE", "PRIMARY", "NEUTRAL")
        ActualizarBoton ws, "btn_ab_cli", IIf(subV = "CLI", "PRIMARY", "NEUTRAL")
        estActivo = "ACCENT"
    ElseIf Tiene(flags, "AVZ") Then
        subV = SubVistaAvanzar()
        ActualizarBoton ws, "btn_avz_todos", IIf(subV = "TODOS", "PRIMARY", "NEUTRAL")
        ActualizarBoton ws, "btn_avz_a", IIf(subV = "A", "PRIMARY", "NEUTRAL")
        ActualizarBoton ws, "btn_avz_c", IIf(subV = "C", "PRIMARY", "NEUTRAL")
        estActivo = "ACCENT"
    Else
        estActivo = "PRIMARY"
    End If
    ActualizarBoton ws, "btn_per_dia", IIf(m = "DIA", estActivo, "NEUTRAL"), Format$(Date, "dd/mm/yyyy")
    ActualizarBoton ws, "btn_per_mes", IIf(m = "MES", estActivo, "NEUTRAL")
    ActualizarBoton ws, "btn_per_anio", IIf(m = "ANIO", estActivo, "NEUTRAL")
    ActualizarBoton ws, "btn_per_todo", IIf(m = "TODO", estActivo, "NEUTRAL")
    On Error GoTo 0
End Sub

Private Sub ActualizarBoton(ByVal ws As Worksheet, ByVal nombre As String, ByVal estilo As String, Optional ByVal textoNuevo As String = "")
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(nombre)
    On Error GoTo 0
    If shp Is Nothing Then Exit Sub
    If Len(textoNuevo) > 0 Then shp.TextFrame2.TextRange.Text = textoNuevo
    AplicarEstiloBoton shp, estilo
End Sub

' (Las antiguas hojas "Carga manual" y "Carga certificación" fueron reemplazadas en V44
'  por los tableros emergentes frmCargaManual y frmCargaCert desde los botones de Inicio.)

'==============================================================================
'  HOJA "ACTIVIDADES MANUALES" (COBRO MANUAL / NO CONCILIACIÓN / FACTIBILIDADES)
'  Independiente de BD_Proyectos: sin Inicio proyecto, sin TTM, sin Progreso.
'  Cols 1..6 idénticas a "Carga manual" (1 Proyecto .. 6 Región).
'  No suma en ninguna gráfica ni KPI de Resumen. Se sincroniza con Vista Coordinador Web.
'==============================================================================
Private Function EncabezadosActManuales() As Variant
    EncabezadosActManuales = Array( _
        "1 Proyecto", "2 Tarea", "3 Servicio", "4 Cliente", "5 Tipo", "6 Región", _
        "7 Asignado", "8 Fecha de registro", "9 Tipo de cobro", "10 Estado", _
        "11 ¿Factibilidad?", "12 ¿Se carga proyecto?", "13 Proyecto asociado", "14 Comentarios", _
        "ID_Manual", "Ultima_Actualizacion")
End Function

' Normaliza encabezados de Actividades Manuales ignorando acentos, signos ¿? y numeración inicial ("7 Asignado" -> "asignado").
Private Function NormalizarHdrActManual(ByVal s As String) As String
    Dim t As String, i As Long
    t = SinAcentos(LCase$(Trim$(s)))
    t = Replace(t, "¿", "")
    t = Replace(t, "?", "")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    t = Trim$(t)
    ' Quitar prefijo numérico inicial ("1 proyecto", "8 fecha de registro", "11. factibilidad", etc.)
    i = 1
    Do While i <= Len(t) And Mid$(t, i, 1) Like "#"
        i = i + 1
    Loop
    If i > 1 Then
        If i <= Len(t) And (Mid$(t, i, 1) = "." Or Mid$(t, i, 1) = "-" Or Mid$(t, i, 1) = ")") Then i = i + 1
        If i <= Len(t) And Mid$(t, i, 1) = " " Then
            t = Trim$(Mid$(t, i + 1))
        End If
    End If
    NormalizarHdrActManual = t
End Function

Private Sub AplicarCampoTextoWebMulti(ByVal wsDst As Worksheet, ByVal f As Long, ByVal colDst As Long, _
                                      ByRef webVals As Variant, ByVal r As Long, ByVal dCol As Object, ByVal claves As Variant)
    Dim k As Variant
    For Each k In claves
        If dCol.Exists(CStr(k)) Then
            wsDst.Cells(f, colDst).Value = Trim$(Txt(webVals(r, CLng(dCol(CStr(k))))))
            Exit Sub
        End If
    Next
End Sub

Private Function UltimaFilaActManual(ByVal ws As Worksheet) As Long
    Dim r As Long, c As Long, maxR As Long
    maxR = FILA_ACT_MAN - 1
    For c = CM_PROY To CM_ID
        r = UltimaFila(ws, c)
        If r > maxR Then maxR = r
    Next
    UltimaFilaActManual = maxR
End Function

' Verifica si la fila tiene datos REALES ingresados por el usuario.
' Excluye Fecha (8), Tipo de cobro (9), Estado (10), Factibilidad (11) y Se carga proyecto (12)
' para que dropdowns o valores automáticos jamás creen ni resuciten filas fantasma.
Private Function FilaActManualConDatos(ByVal ws As Worksheet, ByVal f As Long) As Boolean
    Dim c As Long
    For c = CM_PROY To CM_COMENT
        Select Case c
            Case CM_FECHA, CM_COBRO, CM_ESTADO, CM_FACTIB, CM_CARGA_PROY
                ' Columnas de fecha/dropdown no cuentan por sí solas como un registro completo
            Case Else
                If Len(Trim$(Txt(ws.Cells(f, c).Value))) > 0 Then
                    FilaActManualConDatos = True
                    Exit Function
                End If
        End Select
    Next
End Function

' Verifica si una fila tiene CUALQUIER celda escrita (incluso filas residuales con solo Fecha/Estado/Dropdown)
' para permitir seleccionarla y borrarla siempre con el botón "Eliminar (selección)".
Private Function FilaActManualConCualquierValor(ByVal ws As Worksheet, ByVal f As Long) As Boolean
    Dim c As Long
    For c = CM_PROY To CM_ID
        If Len(Trim$(Txt(ws.Cells(f, c).Value))) > 0 Then
            FilaActManualConCualquierValor = True
            Exit Function
        End If
    Next
End Function

Private Function GenerarIdActManual(ByVal f As Long) As String
    GenerarIdActManual = "MAN-" & Format$(Now, "yyyymmdd-hhnnss") & "-" & Format$(CLng((Timer - Int(Timer)) * 1000), "000") & "-" & Format$(f, "000")
End Function

Private Sub AsegurarDicManuales()
    If mActManPrevIds Is Nothing Then Set mActManPrevIds = NuevoDic()
    If mDeletedManualIds Is Nothing Then Set mDeletedManualIds = NuevoDic()
End Sub

Private Sub ActualizarSnapshotActManual()
    Dim ws As Worksheet, ult As Long, r As Long, idM As String
    AsegurarDicManuales
    mActManPrevIds.RemoveAll
    If Not ExisteHoja(HOJA_ACT_MAN) Then Exit Sub
    Set ws = Hoja(HOJA_ACT_MAN)
    ult = UltimaFilaActManual(ws)
    For r = FILA_ACT_MAN To ult
        idM = UCase$(Trim$(Txt(ws.Cells(r, CM_ID).Value)))
        If Len(idM) > 0 And FilaActManualConDatos(ws, r) Then
            mActManPrevIds(idM) = True
        End If
    Next
End Sub

Private Sub DetectarEliminacionesActManual()
    Dim ws As Worksheet, ult As Long, r As Long, idM As String, dAct As Object, k As Variant
    AsegurarDicManuales
    If mActManPrevIds.Count = 0 Or Not ExisteHoja(HOJA_ACT_MAN) Then Exit Sub
    Set ws = Hoja(HOJA_ACT_MAN)
    Set dAct = NuevoDic()
    ult = UltimaFilaActManual(ws)
    For r = FILA_ACT_MAN To ult
        idM = UCase$(Trim$(Txt(ws.Cells(r, CM_ID).Value)))
        If Len(idM) > 0 And FilaActManualConDatos(ws, r) Then dAct(idM) = True
    Next
    For Each k In mActManPrevIds.Keys
        If Not dAct.Exists(CStr(k)) Then mDeletedManualIds(CStr(k)) = True
    Next
End Sub

Private Sub AsegurarMetadatosFilaActManual(ByVal ws As Worksheet, ByVal f As Long)
    Dim ev As Boolean, vF As Variant
    ev = EventosOff()
    On Error Resume Next
    If Len(Trim$(Txt(ws.Cells(f, CM_ID).Value))) = 0 Then
        ws.Cells(f, CM_ID).Value = GenerarIdActManual(f)
    End If
    If VarType(ws.Cells(f, CM_FECHA).Value) <> vbDate Then
        If Len(Trim$(Txt(ws.Cells(f, CM_FECHA).Value))) = 0 Then
            ws.Cells(f, CM_FECHA).Value = Date
        Else
            vF = ConvertirFecha(Trim$(Txt(ws.Cells(f, CM_FECHA).Value)))
            If VarType(vF) = vbDate Then
                ws.Cells(f, CM_FECHA).Value = Int(vF)
            Else
                ws.Cells(f, CM_FECHA).Value = Date
            End If
        End If
        ws.Cells(f, CM_FECHA).NumberFormat = "dd/mm/yyyy"
    End If
    If Len(Trim$(Txt(ws.Cells(f, CM_ESTADO).Value))) = 0 Then
        ws.Cells(f, CM_ESTADO).Value = "En gestión"
    End If
    If VarType(ws.Cells(f, CM_ACTUALIZ).Value) <> vbDate Then
        ws.Cells(f, CM_ACTUALIZ).Value = Now
        ws.Cells(f, CM_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
    End If
    On Error GoTo 0
    Application.EnableEvents = ev
End Sub

' Elimina automáticamente filas fantasma (sin Proyecto/Tarea/Servicio/Cliente/Tipo/Región/Asignado/Proy.Asoc./Comentarios)
' y corrige valores desplazados (como "En gestión" en Tipo de cobro o texto no fecha en Fecha de registro).
Private Sub LimpiarFilasFantasmaActManual(ByVal ws As Worksheet)
    Dim ult As Long, r As Long, idM As String, cobroVal As String, vF As Variant, ev As Boolean
    AsegurarDicManuales
    ev = EventosOff()
    On Error Resume Next
    ult = UltimaFilaActManual(ws)
    For r = ult To FILA_ACT_MAN Step -1
        If FilaActManualConCualquierValor(ws, r) Then
            If Not FilaActManualConDatos(ws, r) Then
                idM = UCase$(Trim$(Txt(ws.Cells(r, CM_ID).Value)))
                If Len(idM) > 0 Then mDeletedManualIds(idM) = True
                ws.Rows(r).Delete
            Else
                ' Sanear Tipo de cobro si traía un estado desplazado de una versión previa
                cobroVal = SinAcentos(Trim$(Txt(ws.Cells(r, CM_COBRO).Value)))
                If cobroVal = "en gestion" Or cobroVal = "completada" Or cobroVal = "descartada" Then
                    ws.Cells(r, CM_COBRO).ClearContents
                End If
                ' Sanear Fecha de registro si traía texto inválido (ej. "Cobro manual" por validación vieja)
                If VarType(ws.Cells(r, CM_FECHA).Value) <> vbDate And Len(Trim$(Txt(ws.Cells(r, CM_FECHA).Value))) > 0 Then
                    vF = ConvertirFecha(Trim$(Txt(ws.Cells(r, CM_FECHA).Value)))
                    If VarType(vF) = vbDate Then
                        ws.Cells(r, CM_FECHA).Value = Int(vF)
                    Else
                        ws.Cells(r, CM_FECHA).Value = Date
                    End If
                End If
            End If
        End If
    Next
    On Error GoTo 0
    Application.EnableEvents = ev
End Sub

' Botón "Eliminar (selección)" exclusivo de la hoja "Actividades Manuales".
' Permite eliminar filas completas (incluidas filas residuales), registra la baja en mDeletedManualIds
' y sincroniza automáticamente con el Dashboard Web / GitHub Pages.
Public Sub BotonEliminarActManual()
    Dim ws As Worksheet, ar As Range, kSel As Variant, r As Long, ult As Long, dSel As Object
    Dim filas() As Long, n As Long, i As Long, j As Long, tmp As Long
    Dim lista As String, desc As String, ev As Boolean, flt As Variant, idM As String

    IniciarEventos
    If Not ExisteHoja(HOJA_ACT_MAN) Then Exit Sub
    Set ws = Hoja(HOJA_ACT_MAN)
    If Not ActiveSheet Is ws Then ws.Activate
    If TypeName(Selection) <> "Range" Then Exit Sub

    ult = UltimaFilaActManual(ws)
    Set dSel = NuevoDic()
    For Each ar In Selection.Areas
        For r = Application.Max(ar.Row, FILA_ACT_MAN) To Application.Min(ar.Row + ar.Rows.Count - 1, ult)
            If Not ws.Rows(r).Hidden Then
                If FilaActManualConCualquierValor(ws, r) And Not dSel.Exists(CStr(r)) Then
                    dSel(CStr(r)) = r
                End If
            End If
        Next
    Next

    n = dSel.Count
    If n = 0 Then
        MsgBox "Seleccione una o más filas con datos (a partir de la fila " & FILA_ACT_MAN & ") para eliminar.", _
               vbExclamation, "Eliminar actividad manual"
        Exit Sub
    End If

    ReDim filas(1 To n)
    i = 0
    For Each kSel In dSel.Keys
        i = i + 1
        filas(i) = CLng(dSel(kSel))
    Next
    ' Ordenar de abajo hacia arriba para borrar sin desplazar índices
    For i = 1 To n - 1
        For j = i + 1 To n
            If filas(j) > filas(i) Then
                tmp = filas(i): filas(i) = filas(j): filas(j) = tmp
            End If
        Next
    Next

    For i = n To 1 Step -1
        If (n - i + 1) <= 10 Then
            desc = Trim$(Txt(ws.Cells(filas(i), CM_PROY).Value))
            If Len(Trim$(Txt(ws.Cells(filas(i), CM_CLIENTE).Value))) > 0 Then
                If Len(desc) > 0 Then desc = desc & " – " & Trim$(Txt(ws.Cells(filas(i), CM_CLIENTE).Value)) Else desc = Trim$(Txt(ws.Cells(filas(i), CM_CLIENTE).Value))
            End If
            If Len(Trim$(Txt(ws.Cells(filas(i), CM_TAREA).Value))) > 0 Then
                If Len(desc) > 0 Then desc = desc & " (" & Left$(Trim$(Txt(ws.Cells(filas(i), CM_TAREA).Value)), 35) & ")" Else desc = Left$(Trim$(Txt(ws.Cells(filas(i), CM_TAREA).Value)), 40)
            End If
            If Len(desc) = 0 Then desc = "Fila " & filas(i) & " (registro incompleto)"
            lista = lista & "• " & desc & vbCrLf
        End If
    Next
    If n > 10 Then lista = lista & "… y " & (n - 10) & " fila(s) más" & vbCrLf

    If MsgBox("¿Eliminar definitivamente " & n & " actividad(es) manual(es)?" & vbCrLf & vbCrLf & lista & vbCrLf & _
              "Se quitarán también del Dashboard Web al sincronizar.", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Eliminar actividad manual") = vbNo Then Exit Sub

    AsegurarDicManuales
    ev = EventosOff()
    On Error GoTo FinDel
    flt = GuardarYQuitarFiltros(ws)
    For i = 1 To n
        idM = UCase$(Trim$(Txt(ws.Cells(filas(i), CM_ID).Value)))
        If Len(idM) > 0 Then mDeletedManualIds(idM) = True
        ws.Rows(filas(i)).Delete
    Next
    AplicarFormatosYListasActManual ws
    RestaurarFiltros ws, ws.Range("A3:N3"), flt
FinDel:
    Application.EnableEvents = ev
    mCambiosNube = True
    mDashboardSucio = True
    ActualizarSnapshotActManual
    SyncWebSilencioso True
    MsgBox n & " actividad(es) manual(es) eliminada(s).", vbInformation, "Actividades Manuales"
End Sub

' Limpia TODAS las validaciones previas (evita desplegables corridos de versiones anteriores)
' y aplica formatos exactos + listas desplegables únicamente a sus columnas V38 correspondientes.
Private Sub AplicarFormatosYListasActManual(ByVal ws As Worksheet)
    Dim ult As Long
    ult = UltimaFilaActManual(ws)
    If ult < 500 Then ult = 500

    ' 1) Borrar CUALQUIER validación heredada de versiones anteriores en todas las columnas A..R
    On Error Resume Next
    ws.Range(ws.Cells(FILA_ACT_MAN, 1), ws.Cells(ult, N_COLS_ACT_MAN + 2)).Validation.Delete
    On Error GoTo 0

    ' 2) Restablecer formato base limpio en A..N
    With ws.Range(ws.Cells(FILA_ACT_MAN, CM_PROY), ws.Cells(ult, CM_COMENT))
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .WrapText = False
    End With

    ' 3) Formatos exactos por columna V38
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_PROY), ws.Cells(ult, CM_ASIG)).NumberFormat = "@"
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_FECHA), ws.Cells(ult, CM_FECHA)).NumberFormat = "dd/mm/yyyy"
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_COBRO), ws.Cells(ult, CM_COMENT)).NumberFormat = "@"
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_ID), ws.Cells(ult, CM_ID)).NumberFormat = "@"
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_ACTUALIZ), ws.Cells(ult, CM_ACTUALIZ)).NumberFormat = "dd/mm/yyyy hh:mm"

    ws.Range(ws.Cells(FILA_ACT_MAN, CM_PROY_ASOC), ws.Cells(ult, CM_COMENT)).WrapText = True
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_FECHA), ws.Cells(ult, CM_FECHA)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(FILA_ACT_MAN, CM_ESTADO), ws.Cells(ult, CM_FACTIB)).HorizontalAlignment = xlCenter

    ' 4) Listas desplegables ÚNICAMENTE en G (7 Asignado), I (9 Cobro), J (10 Estado), K (11 Factibilidad) y L (12 Carga proy.)
    '    Col H (8 Fecha de registro) queda SIN lista desplegable.
    AplicarLista ws.Range(ws.Cells(FILA_ACT_MAN, CM_ASIG), ws.Cells(ult, CM_ASIG)), "=ListaRecursos", False
    AplicarLista ws.Range(ws.Cells(FILA_ACT_MAN, CM_COBRO), ws.Cells(ult, CM_COBRO)), "=ListaCobroManual", True
    AplicarLista ws.Range(ws.Cells(FILA_ACT_MAN, CM_ESTADO), ws.Cells(ult, CM_ESTADO)), "=ListaEstadoManual", True
    AplicarLista ws.Range(ws.Cells(FILA_ACT_MAN, CM_FACTIB), ws.Cells(ult, CM_FACTIB)), "=ListaSiNo", True
    AplicarLista ws.Range(ws.Cells(FILA_ACT_MAN, CM_CARGA_PROY), ws.Cells(ult, CM_CARGA_PROY)), "=ListaCargaProyManual", False
End Sub

' Si la hoja Actividades Manuales tiene un esquema anterior (V34/V35/V36),
' migra los registros reales al esquema V37/V38 (1 Proyecto .. 7 Asignado .. 14 Comentarios)
' y descarta filas fantasma sin contenido real.
Private Sub MigrarEstructuraActManuales(ByVal ws As Worksheet)
    Dim ultCol As Long, ultFila As Long, c As Long, r As Long, nFilas As Long, nOut As Long
    Dim dOld As Object, hdr As String, viejo As Variant, nuevo() As Variant
    Dim vFec As Variant, vAct As Variant, tieneContenido As Boolean, cobroTmp As String

    ' Si ya tiene los encabezados exactos (1 Proyecto .. 7 Asignado .. 14 Comentarios), no remapea
    If Txt(ws.Cells(3, CM_PROY).Value) = "1 Proyecto" And _
       Txt(ws.Cells(3, CM_ASIG).Value) = "7 Asignado" And _
       Txt(ws.Cells(3, CM_COMENT).Value) = "14 Comentarios" And _
       Txt(ws.Cells(3, CM_ID).Value) = "ID_Manual" Then Exit Sub

    ultCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column
    If ultCol < 2 Then Exit Sub

    Set dOld = NuevoDic()
    For c = 1 To ultCol
        hdr = NormalizarHdrActManual(Txt(ws.Cells(3, c).Value))
        If Len(hdr) > 0 Then dOld(hdr) = c
    Next
    If Not (dOld.Exists("cliente") Or dOld.Exists("proyecto") Or dOld.Exists("tipo de cobro")) Then Exit Sub

    ultFila = FILA_ACT_MAN - 1
    For c = 1 To ultCol
        r = UltimaFila(ws, c)
        If r > ultFila Then ultFila = r
    Next
    nFilas = ultFila - FILA_ACT_MAN + 1
    If nFilas < 1 Then Exit Sub

    viejo = ws.Range(ws.Cells(FILA_ACT_MAN, 1), ws.Cells(ultFila, ultCol)).Value
    ReDim nuevo(1 To nFilas, 1 To N_COLS_ACT_MAN)
    nOut = 0
    For r = 1 To nFilas
        nOut = nOut + 1
        If dOld.Exists("proyecto") Then
            nuevo(nOut, CM_PROY) = Trim$(Txt(viejo(r, CLng(dOld("proyecto")))))
        ElseIf dOld.Exists("referencia / codigo") Then
            nuevo(nOut, CM_PROY) = Trim$(Txt(viejo(r, CLng(dOld("referencia / codigo")))))
        End If

        If dOld.Exists("tarea") Then
            nuevo(nOut, CM_TAREA) = Trim$(Txt(viejo(r, CLng(dOld("tarea")))))
        ElseIf dOld.Exists("actividad / descripcion") Then
            nuevo(nOut, CM_TAREA) = Trim$(Txt(viejo(r, CLng(dOld("actividad / descripcion")))))
        End If

        If dOld.Exists("servicio") Then nuevo(nOut, CM_SERVICIO) = Trim$(Txt(viejo(r, CLng(dOld("servicio")))))
        If dOld.Exists("cliente") Then nuevo(nOut, CM_CLIENTE) = Trim$(Txt(viejo(r, CLng(dOld("cliente")))))
        If dOld.Exists("tipo") Then nuevo(nOut, CM_TIPO) = Trim$(Txt(viejo(r, CLng(dOld("tipo")))))
        If dOld.Exists("region") Then nuevo(nOut, CM_REGION) = Trim$(Txt(viejo(r, CLng(dOld("region")))))

        If dOld.Exists("asignado") Then
            nuevo(nOut, CM_ASIG) = Trim$(Txt(viejo(r, CLng(dOld("asignado")))))
        ElseIf dOld.Exists("especialista") Then
            nuevo(nOut, CM_ASIG) = Trim$(Txt(viejo(r, CLng(dOld("especialista")))))
        ElseIf dOld.Exists("encargado") Then
            nuevo(nOut, CM_ASIG) = Trim$(Txt(viejo(r, CLng(dOld("encargado")))))
        End If

        vFec = Empty
        If dOld.Exists("fecha de registro") Then
            vFec = LeerFechaHoraCelda(viejo(r, CLng(dOld("fecha de registro"))))
        ElseIf dOld.Exists("fecha registro") Then
            vFec = LeerFechaHoraCelda(viejo(r, CLng(dOld("fecha registro"))))
        End If
        If VarType(vFec) = vbDate Then nuevo(nOut, CM_FECHA) = Int(vFec)

        If dOld.Exists("tipo de cobro") Then
            cobroTmp = Trim$(Txt(viejo(r, CLng(dOld("tipo de cobro")))))
            If SinAcentos(cobroTmp) <> "en gestion" And SinAcentos(cobroTmp) <> "completada" And SinAcentos(cobroTmp) <> "descartada" Then
                nuevo(nOut, CM_COBRO) = cobroTmp
            End If
        End If
        If dOld.Exists("estado") Then nuevo(nOut, CM_ESTADO) = Trim$(Txt(viejo(r, CLng(dOld("estado")))))
        If dOld.Exists("factibilidad") Then nuevo(nOut, CM_FACTIB) = Trim$(Txt(viejo(r, CLng(dOld("factibilidad")))))
        If dOld.Exists("se carga proyecto") Then nuevo(nOut, CM_CARGA_PROY) = Trim$(Txt(viejo(r, CLng(dOld("se carga proyecto")))))

        If dOld.Exists("proyecto asociado") Then
            nuevo(nOut, CM_PROY_ASOC) = Trim$(Txt(viejo(r, CLng(dOld("proyecto asociado")))))
        ElseIf dOld.Exists("justificacion / proyecto asociado") Then
            nuevo(nOut, CM_PROY_ASOC) = Trim$(Txt(viejo(r, CLng(dOld("justificacion / proyecto asociado")))))
        End If

        If dOld.Exists("comentarios") Then nuevo(nOut, CM_COMENT) = Trim$(Txt(viejo(r, CLng(dOld("comentarios")))))
        If dOld.Exists("id_manual") Then nuevo(nOut, CM_ID) = Trim$(Txt(viejo(r, CLng(dOld("id_manual")))))
        vAct = Empty
        If dOld.Exists("ultima_actualizacion") Then
            vAct = LeerFechaHoraCelda(viejo(r, CLng(dOld("ultima_actualizacion"))))
        ElseIf dOld.Exists("ultima actualizacion") Then
            vAct = LeerFechaHoraCelda(viejo(r, CLng(dOld("ultima actualizacion"))))
        End If
        If VarType(vAct) = vbDate Then nuevo(nOut, CM_ACTUALIZ) = vAct

        ' Solo conservar filas que tengan datos reales (no solo fecha/dropdowns vacíos)
        tieneContenido = False
        For c = CM_PROY To CM_COMENT
            Select Case c
                Case CM_FECHA, CM_COBRO, CM_ESTADO, CM_FACTIB, CM_CARGA_PROY
                Case Else
                    If Len(Trim$(Txt(nuevo(nOut, c)))) > 0 Then
                        tieneContenido = True
                        Exit For
                    End If
            End Select
        Next
        If Not tieneContenido Then
            If Len(Trim$(Txt(nuevo(nOut, CM_ID)))) > 0 Then
                AsegurarDicManuales
                mDeletedManualIds(UCase$(Trim$(Txt(nuevo(nOut, CM_ID))))) = True
            End If
            For c = 1 To N_COLS_ACT_MAN
                nuevo(nOut, c) = Empty
            Next
            nOut = nOut - 1
        End If
    Next

    ws.Range(ws.Cells(FILA_ACT_MAN, 1), ws.Cells(ultFila, Application.Max(ultCol, N_COLS_ACT_MAN))).ClearContents
    If nOut > 0 Then
        ws.Cells(FILA_ACT_MAN, 1).Resize(nOut, N_COLS_ACT_MAN).Value = nuevo
    End If
End Sub

Private Sub ProcesarCambioActManual(ByVal ws As Worksheet, ByVal Target As Range)
    Dim rng As Range, cel As Range, f As Long, dFilas As Object, k As Variant, ev As Boolean, ultUso As Long
    Dim oldId As String, vF As Variant, tocoContenido As Boolean
    ultUso = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ultUso < FILA_ACT_MAN Then ultUso = FILA_ACT_MAN
    Set rng = Intersect(Target, ws.Range(ws.Cells(FILA_ACT_MAN, CM_PROY), ws.Cells(ultUso + 50, CM_COMENT)))
    If rng Is Nothing Then Exit Sub
    If rng.Cells.CountLarge > 3000 Then Exit Sub

    AsegurarDicManuales
    Set dFilas = NuevoDic()
    For Each cel In rng.Cells
        dFilas(CStr(cel.Row)) = cel.Row
    Next
    ev = EventosOff()
    On Error Resume Next
    For Each k In dFilas.Keys
        f = CLng(dFilas(k))
        If FilaActManualConDatos(ws, f) Then
            oldId = UCase$(Trim$(Txt(ws.Cells(f, CM_ID).Value)))
            If Len(oldId) = 0 Then
                oldId = GenerarIdActManual(f)
                ws.Cells(f, CM_ID).Value = oldId
            End If
            If mDeletedManualIds.Exists(oldId) Then mDeletedManualIds.Remove oldId
            mActManPrevIds(oldId) = True
            If VarType(ws.Cells(f, CM_FECHA).Value) <> vbDate Then
                If Len(Trim$(Txt(ws.Cells(f, CM_FECHA).Value))) = 0 Then
                    ws.Cells(f, CM_FECHA).Value = Date
                Else
                    vF = ConvertirFecha(Trim$(Txt(ws.Cells(f, CM_FECHA).Value)))
                    If VarType(vF) = vbDate Then ws.Cells(f, CM_FECHA).Value = Int(vF)
                End If
            End If
            ws.Cells(f, CM_FECHA).NumberFormat = "dd/mm/yyyy"
            If Len(Trim$(Txt(ws.Cells(f, CM_ESTADO).Value))) = 0 Then
                ws.Cells(f, CM_ESTADO).Value = "En gestión"
            End If
            ws.Cells(f, CM_ACTUALIZ).Value = Now
            ws.Cells(f, CM_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
        Else
            ' Si ya no quedan datos reales en la fila, limpiar siempre Fecha, Estado, ID y sello (sin regenerarlos nunca)
            oldId = UCase$(Trim$(Txt(ws.Cells(f, CM_ID).Value)))
            If Len(oldId) > 0 Then mDeletedManualIds(oldId) = True
            tocoContenido = Not Intersect(Target, Union(ws.Range(ws.Cells(f, CM_PROY), ws.Cells(f, CM_ASIG)), _
                                                        ws.Range(ws.Cells(f, CM_PROY_ASOC), ws.Cells(f, CM_COMENT)), _
                                                        ws.Cells(f, CM_FECHA), ws.Cells(f, CM_ESTADO))) Is Nothing
            If tocoContenido Or Len(oldId) > 0 Then
                ws.Cells(f, CM_FECHA).ClearContents
                ws.Cells(f, CM_ESTADO).ClearContents
                ws.Cells(f, CM_ID).ClearContents
                ws.Cells(f, CM_ACTUALIZ).ClearContents
            End If
        End If
    Next
    On Error GoTo 0
    Application.EnableEvents = ev
    DetectarEliminacionesActManual
    mDashboardSucio = True
    ProgramarSyncWebAuto
End Sub

' Prepara la hoja "Actividades Manuales" conservando y migrando cualquier registro real,
' limpiando validaciones corridas y filas fantasma de versiones previas.
Private Sub PrepararActManuales(ByVal ws As Worksheet)
    Dim hdrs As Variant, anchos As Variant, j As Long, x As Double, y As Double
    BorrarBotones ws
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Columns.Hidden = False

    ' 1) Migrar registros existentes de versiones anteriores antes de reescribir encabezados
    MigrarEstructuraActManuales ws

    ' 2) Encabezado superior sin solapamientos (botón en A2, subtítulo a partir de C2)
    ws.Range("A1:P3").Clear
    ws.Range("A1").Value = "Actividades Manuales, Factibilidades y Conciliación (Fuera de TTM)"
    ws.Range("A1").Font.Name = "Segoe UI"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Color = RGB(27, 54, 93)
    ws.Range("C2").Value = "Cols 1–6 igual a SIP+ / Carga manual · 7 Asignado a 14 Comentarios · Sincronización automática con Dashboard Web / GitHub · NO suma en gráficas."
    ws.Range("C2").Font.Name = "Segoe UI"
    ws.Range("C2").Font.Italic = True
    ws.Range("C2").Font.Size = 9
    ws.Range("C2").Font.Color = RGB(89, 89, 89)
    ws.Range("C2").VerticalAlignment = xlCenter
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 32
    ws.Rows(3).RowHeight = 28

    hdrs = EncabezadosActManuales()
    anchos = Array(20, 30, 20, 30, 26, 16, 20, 16, 25, 14, 15, 28, 30, 42, 18, 18)
    For j = 0 To N_COLS_ACT_MAN - 1
        ws.Cells(3, j + 1).Value = hdrs(j)
        ws.Columns(j + 1).ColumnWidth = anchos(j)
    Next

    FormatoEncabezado ws.Range("A3:P3")
    ' Cols 1-6 (A:F) azul marino estándar (igual a Carga manual) · Cols 7-14 (G:N) verde petróleo editable
    ws.Range("A3:F3").Interior.Color = RGB(27, 54, 93)
    ws.Range("G3:N3").Interior.Color = RGB(31, 97, 87)

    ' 3) Eliminar cualquier fila fantasma residual (ej. solo Fecha/Cobro/Estado sin datos reales)
    LimpiarFilasFantasmaActManual ws

    ' 4) Limpiar validaciones heredadas y aplicar formatos + listas desplegables exactas de V38
    AplicarFormatosYListasActManual ws

    ' 5) Ocultar columnas técnicas O (ID_Manual) y P (Ultima_Actualizacion)
    ws.Columns(CM_ID).Hidden = True
    ws.Columns(CM_ACTUALIZ).Hidden = True

    ' 6) Botón operativo Eliminar (selección) en A2 (sin tapar texto)
    x = ws.Range("A2").Left + 2
    y = ws.Range("A2").Top + 4
    AgregarBoton ws, x, y, 128, "Eliminar (selección)", "BotonEliminarActManual", 24, "DANGER", "btn_am_del"

    ws.Range("A3:N3").AutoFilter
    Inmovilizar ws, 3
    ActualizarSnapshotActManual
End Sub

'==============================================================================
'  SINCRONIZACIÓN DIRECTA AUTOMÁTICA CON FIREBASE (EXCEL <-> DASHBOARD GITHUB)
'  Permite que Excel publique y reciba cambios directo de la nube sin depender
'  de tener el navegador abierto en la PC ni de presionar botones manuales.
'==============================================================================

Private Function UrlFirebaseSync() As String
    Dim u As String
    u = URL_FIREBASE_DEFAULT
    If ExisteHoja(HOJA_CONFIG) Then
        Dim cfgU As String
        cfgU = Trim$(Txt(Hoja(HOJA_CONFIG).Range("L11").Value))
        If Len(cfgU) > 0 Then u = cfgU
    End If
    If LCase$(Left$(u, 4)) <> "http" Then Exit Function
    Do While Right$(u, 1) = "/"
        u = Left$(u, Len(u) - 1)
    Loop
    If LCase$(Right$(u, 5)) <> ".json" Then u = u & ".json"
    UrlFirebaseSync = u
End Function

Private Function UrlStampFirebase(ByVal fullUrl As String) As String
    If LCase$(Right$(fullUrl, 5)) = ".json" Then
        UrlStampFirebase = Left$(fullUrl, Len(fullUrl) - 5) & "/publishedAt.json"
    End If
End Function

Private Function HttpFirebaseRequest(ByVal metodo As String, ByVal url As String, ByVal cuerpo As String, _
                                     ByRef respuesta As String, ByRef errMsg As String) As Boolean
    Dim xhr As Object, sep As String, fullU As String, usaServer As Boolean, t0 As Double
    On Error GoTo Fallo
    On Error Resume Next
    Set xhr = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If Not xhr Is Nothing Then
        usaServer = True
    Else
        Set xhr = CreateObject("MSXML2.XMLHTTP.6.0")
        If xhr Is Nothing Then Set xhr = CreateObject("MSXML2.XMLHTTP")
    End If
    On Error GoTo Fallo
    If xhr Is Nothing Then
        errMsg = "No se pudo inicializar cliente HTTP de Windows."
        Exit Function
    End If
    sep = IIf(InStr(url, "?") > 0, "&", "?")
    fullU = url & sep & "t=" & Format$(Now, "yyyymmddhhnnss") & CLng((Timer - Int(Timer)) * 1000)
    If usaServer Then
        On Error Resume Next
        xhr.setTimeouts 2000, 2000, 3500, 5000
        On Error GoTo Fallo
        xhr.Open metodo, fullU, True
        xhr.setRequestHeader "Cache-Control", "no-cache"
        If metodo = "PUT" Or metodo = "PATCH" Or metodo = "POST" Then
            xhr.setRequestHeader "Content-Type", "application/json; charset=utf-8"
            xhr.send cuerpo
        Else
            xhr.send
        End If
        t0 = Timer
        Do While xhr.readyState <> 4
            xhr.waitForResponse 0.05
            DoEvents
            If Abs(Timer - t0) > 6# Then
                On Error Resume Next
                xhr.abort
                On Error GoTo Fallo
                errMsg = "Tiempo de espera agotado (6 s)"
                Exit Function
            End If
        Loop
    Else
        xhr.Open metodo, fullU, False
        xhr.setRequestHeader "Cache-Control", "no-cache"
        If metodo = "PUT" Or metodo = "PATCH" Or metodo = "POST" Then
            xhr.setRequestHeader "Content-Type", "application/json; charset=utf-8"
            xhr.send cuerpo
        Else
            xhr.send
        End If
    End If
    If xhr.Status >= 200 And xhr.Status < 300 Then
        respuesta = CStr(xhr.responseText)
        HttpFirebaseRequest = True
    Else
        errMsg = "HTTP " & xhr.Status & " " & Left$(CStr(xhr.statusText), 80)
    End If
    Exit Function
Fallo:
    errMsg = Err.Description
End Function

Private Function ObtenerStampFirebase(ByVal urlCloud As String) As String
    Dim uStamp As String, resp As String, errMsg As String, s As String
    uStamp = UrlStampFirebase(urlCloud)
    If Len(uStamp) = 0 Then Exit Function
    If HttpFirebaseRequest("GET", uStamp, "", resp, errMsg) Then
        s = Trim$(resp)
        If Left$(s, 1) = """" And Right$(s, 1) = """" And Len(s) >= 2 Then
            s = Mid$(s, 2, Len(s) - 2)
        End If
        If LCase$(s) <> "null" Then ObtenerStampFirebase = s
    End If
End Function

' Escapa cualquier texto a JSON 100% ASCII seguro (caracteres acentuados como \uXXXX -> cero problemas UTF-8).
Private Function JsonEsc(ByVal s As String) As String
    Dim i As Long, ch As String, code As Long, out As String, h As String, limpio As Boolean
    If Len(s) = 0 Then
        JsonEsc = """"""
        Exit Function
    End If
    limpio = True
    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1))
        If code < 32 Or code > 126 Or code = 34 Or code = 92 Then
            limpio = False
            Exit For
        End If
    Next
    If limpio Then
        JsonEsc = """" & s & """"
        Exit Function
    End If
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case code
            Case 34: out = out & "\"""
            Case 92: out = out & "\\"
            Case 8: out = out & "\b"
            Case 9: out = out & "\t"
            Case 10: out = out & "\n"
            Case 12: out = out & "\f"
            Case 13: out = out & "\r"
            Case Is < 32
                h = Hex$(code)
                out = out & "\u" & String$(4 - Len(h), "0") & h
            Case Is > 126
                h = Hex$(code)
                out = out & "\u" & String$(4 - Len(h), "0") & h
            Case Else
                out = out & ch
        End Select
    Next
    JsonEsc = """" & out & """"
End Function

Private Function FechaISOJson(ByVal v As Variant, ByVal conHora As Boolean) As String
    Dim dt As Variant
    dt = LeerFechaHoraCelda(v)
    If VarType(dt) <> vbDate Then Exit Function
    If conHora Then
        If dt - Int(dt) > (1# / 86400#) Then
            FechaISOJson = Format$(dt, "yyyy-mm-dd hh:nn:ss")
        Else
            FechaISOJson = Format$(dt, "yyyy-mm-dd")
        End If
    Else
        FechaISOJson = Format$(Int(dt), "yyyy-mm-dd")
    End If
End Function

Private Function PublicarEnFirebase(ByVal urlCloud As String, ByRef datos As Variant, ByVal n As Long, _
                                    ByRef errMsg As String) As Boolean
    Dim stamp As String, jsonTxt As String, resp As String
    stamp = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    jsonTxt = ConstruirJsonNube(datos, n, stamp)
    If HttpFirebaseRequest("PUT", urlCloud, jsonTxt, resp, errMsg) Then
        mUltStampNube = stamp
        mUltCheckNube = Now
        PublicarEnFirebase = True
    End If
End Function

Private Function ConstruirJsonNube(ByRef datos As Variant, ByVal n As Long, ByVal stamp As String) As String
    Dim partes As Collection, item As String, i As Long, r As Long, firstItem As Boolean
    Dim wsH As Worksheet, ultH As Long, inicioH As Long, wsM As Worksheet, ultM As Long
    Dim rec As Variant, wsCfg As Worksheet, diasEspVal As String, revVal As String, atpVal As String, k As Variant
    Dim vDEJson As Variant, diasSegN As Long, urlBaseS As String
    Dim dLiveJson As Object, clvLiveJ As String, idLiveJ As String, altLiveJ As String
    Dim aPurgeK() As String, nPurgeK As Long, idxP As Long
    Set partes = New Collection
    Set dLiveJson = NuevoDic()

    partes.Add "{""records"":["
    firstItem = True
    For i = 1 To n
        If Len(Trim$(Txt(datos(i, C_CLAVE)))) > 0 Or Len(Trim$(Txt(datos(i, C_PROYECTO)))) > 0 Then
            clvLiveJ = UCase$(Trim$(Txt(datos(i, C_CLAVE))))
            If Len(clvLiveJ) > 0 Then dLiveJson(clvLiveJ) = True
            idLiveJ = ExtraerIdSip(Txt(datos(i, C_ID_SIP)))
            If Len(idLiveJ) = 0 Then idLiveJ = ExtraerIdSip(Txt(datos(i, C_PROYECTO)))
            If Len(idLiveJ) > 0 Then
                altLiveJ = UCase$(idLiveJ & "|" & Esqueleto(NormalizarTareaOficial(Txt(datos(i, C_TAREA)))))
                If Len(altLiveJ) > 0 Then dLiveJson(altLiveJ) = True
            End If
            vDEJson = ParseDiasEspera(Txt(datos(i, C_DIAS_ESPERA)))
            If Not IsEmpty(vDEJson) Then
                diasEspVal = Trim$(CStr(CLng(vDEJson)))
            Else
                diasEspVal = "null"
            End If
            revVal = IIf(Txt(datos(i, C_BANDEJA)) = B_REVISADOS Or Txt(datos(i, C_REVISADO_SN)) = "Sí", "Sí", "No")
            atpVal = IIf(FilaTieneATPEfectivo(datos, i), "Sí", "No")
            item = IIf(firstItem, "", ",") & "{" & _
                """rowIdx"":" & (i + 1) & "," & _
                """clave"":" & JsonEsc(Trim$(Txt(datos(i, C_CLAVE)))) & "," & _
                """idSip"":" & JsonEsc(Trim$(Txt(datos(i, C_ID_SIP)))) & "," & _
                """proyecto"":" & JsonEsc(Trim$(Txt(datos(i, C_PROYECTO)))) & "," & _
                """tarea"":" & JsonEsc(Trim$(Txt(datos(i, C_TAREA)))) & "," & _
                """estatusTarea"":" & JsonEsc(Trim$(Txt(datos(i, C_ESTATUS_TAREA)))) & "," & _
                """servicio"":" & JsonEsc(Trim$(Txt(datos(i, C_SERVICIO)))) & "," & _
                """cliente"":" & JsonEsc(Trim$(Txt(datos(i, C_CLIENTE)))) & "," & _
                """tipo"":" & JsonEsc(Trim$(Txt(datos(i, C_TIPO)))) & ","
            item = item & _
                """region"":" & JsonEsc(Trim$(Txt(datos(i, C_REGION)))) & "," & _
                """encargado"":" & JsonEsc(Trim$(Txt(datos(i, C_ENCARGADO)))) & "," & _
                """bandeja"":" & JsonEsc(Trim$(Txt(datos(i, C_BANDEJA)))) & "," & _
                """tipoCierre"":" & JsonEsc(Trim$(Txt(datos(i, C_TIPO_CIERRE)))) & "," & _
                """cpe"":" & JsonEsc(Trim$(Txt(datos(i, C_CPE)))) & "," & _
                """certOk"":" & JsonEsc(Trim$(Txt(datos(i, C_CERT_OK)))) & "," & _
                """revisado"":" & JsonEsc(revVal) & "," & _
                """atp"":" & JsonEsc(atpVal) & "," & _
                """motivoEspera"":" & JsonEsc(NormalizarMotivoEspera(datos(i, C_MOTIVO_ESPERA))) & "," & _
                """inicioProy"":" & JsonEsc(FechaISOJson(datos(i, C_INI_PROY), False)) & "," & _
                """finProy"":" & JsonEsc(FechaISOJson(datos(i, C_FIN_PROY), False)) & ","
            item = item & _
                """inicioFase"":" & JsonEsc(FechaISOJson(datos(i, C_INICIO), False)) & "," & _
                """finFase"":" & JsonEsc(FechaISOJson(datos(i, C_RESOLUCION), True)) & "," & _
                """fechaCierre"":" & JsonEsc(FechaISOJson(FechaCierreEfectiva(datos, i), True)) & "," & _
                """diasEnEspera"":" & diasEspVal & "," & _
                """fechaEsperaAct"":" & JsonEsc(FechaISOJson(datos(i, C_FECHA_ESPERA_ACT), False)) & "," & _
                """diasPausa"":" & CLng(Val(Txt(datos(i, C_DIAS_PAUSA)))) & "," & _
                """proxSeg"":" & JsonEsc(FechaISOJson(datos(i, C_PROX_SEG), False)) & "," & _
                """ultSeg"":" & JsonEsc(FechaISOJson(datos(i, C_ULT_SEG), False)) & "," & _
                """comentarios"":" & JsonEsc(Trim$(Txt(datos(i, C_COMENT)))) & ","
            item = item & _
                """observaciones"":" & JsonEsc(Trim$(Txt(datos(i, C_OBS)))) & "," & _
                """ingreso"":" & JsonEsc(FechaISOJson(datos(i, C_INGRESO), False)) & "," & _
                """carga"":" & JsonEsc(FechaISOJson(datos(i, C_CARGA), True)) & "," & _
                """actualiz"":" & JsonEsc(FechaISOJson(datos(i, C_ACTUALIZ), True)) & "," & _
                """planCert"":" & JsonEsc(FechaISOJson(datos(i, C_CERT), False)) & "," & _
                """segCpe"":" & JsonEsc(FechaISOJson(datos(i, C_SEGCPE), True)) & "," & _
                """fechaRev"":" & JsonEsc(FechaISOJson(datos(i, C_REVISION), True)) & "," & _
                """statusProy"":" & JsonEsc(UCase$(Trim$(Txt(datos(i, C_STATUS_PROY))))) & "," & _
                """fechaCierreIng"":" & JsonEsc(FechaISOJson(datos(i, C_FECHA_CIERRE_ING), False)) & "," & _
                """mesCierreIng"":" & JsonEsc(Trim$(Txt(datos(i, C_MES_CIERRE_ING)))) & "}"
            partes.Add item
            firstItem = False
        End If
    Next
    partes.Add "],""events"":["

    ' Últimos 600 eventos de Bitacora_Eventos (más recientes primero, como espera el Dashboard Web)
    firstItem = True
    If ExisteHoja(HOJA_HIST) Then
        Set wsH = Hoja(HOJA_HIST)
        ultH = UltimaFila(wsH, 1)
        If ultH >= 2 Then
            inicioH = ultH - 599
            If inicioH < 2 Then inicioH = 2
            For r = ultH To inicioH Step -1
                If Len(Trim$(Txt(wsH.Cells(r, 2).Value))) > 0 Then
                    item = IIf(firstItem, "", ",") & "{" & _
                        """fecha"":" & JsonEsc(FechaISOJson(wsH.Cells(r, 1).Value, True)) & "," & _
                        """proyecto"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 2).Value))) & "," & _
                        """tarea"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 3).Value))) & "," & _
                        """accion"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 4).Value))) & "," & _
                        """ant"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 5).Value))) & "," & _
                        """nueva"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 6).Value))) & "," & _
                        """encargado"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 7).Value))) & "," & _
                        """detalle"":" & JsonEsc(Trim$(Txt(wsH.Cells(r, 8).Value))) & "}"
                    partes.Add item
                    firstItem = False
                End If
            Next
        End If
    End If
    partes.Add "],""manualActivities"":["

    ' Actividades Manuales (independientes de BD_Proyectos, TTM y gráficas)
    firstItem = True
    If ExisteHoja(HOJA_ACT_MAN) Then
        Set wsM = Hoja(HOJA_ACT_MAN)
        ultM = UltimaFilaActManual(wsM)
        For r = FILA_ACT_MAN To ultM
            If FilaActManualConDatos(wsM, r) Then
                AsegurarMetadatosFilaActManual wsM, r
                item = IIf(firstItem, "", ",") & "{" & _
                    """id"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_ID).Value))) & "," & _
                    """proyecto"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_PROY).Value))) & "," & _
                    """tarea"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_TAREA).Value))) & "," & _
                    """servicio"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_SERVICIO).Value))) & "," & _
                    """cliente"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_CLIENTE).Value))) & "," & _
                    """tipo"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_TIPO).Value))) & "," & _
                    """region"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_REGION).Value))) & "," & _
                    """asignado"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_ASIG).Value))) & ","
                item = item & _
                    """fecha"":" & JsonEsc(FechaISOJson(wsM.Cells(r, CM_FECHA).Value, False)) & "," & _
                    """cobro"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_COBRO).Value))) & "," & _
                    """estado"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_ESTADO).Value))) & "," & _
                    """factibilidad"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_FACTIB).Value))) & "," & _
                    """cargaProyecto"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_CARGA_PROY).Value))) & "," & _
                    """proyectoAsociado"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_PROY_ASOC).Value))) & "," & _
                    """comentarios"":" & JsonEsc(Trim$(Txt(wsM.Cells(r, CM_COMENT).Value))) & "," & _
                    """actualiz"":" & JsonEsc(FechaISOJson(wsM.Cells(r, CM_ACTUALIZ).Value, True)) & "}"
                partes.Add item
                firstItem = False
            End If
        Next
    End If
    partes.Add "],""deletedManualIds"":["

    AsegurarDicManuales
    firstItem = True
    For Each k In mDeletedManualIds.Keys
        partes.Add IIf(firstItem, "", ",") & JsonEsc(CStr(k))
        firstItem = False
    Next
    partes.Add "],""deletedRecordKeys"":["

    AsegurarDicEliminadosBD
    If mDeletedRecordKeys.Count > 0 And dLiveJson.Count > 0 Then
        ReDim aPurgeK(1 To mDeletedRecordKeys.Count)
        For Each k In mDeletedRecordKeys.Keys
            If dLiveJson.Exists(UCase$(Trim$(CStr(k)))) Then
                nPurgeK = nPurgeK + 1
                aPurgeK(nPurgeK) = CStr(k)
            End If
        Next
        For idxP = 1 To nPurgeK
            If mDeletedRecordKeys.Exists(aPurgeK(idxP)) Then mDeletedRecordKeys.Remove aPurgeK(idxP)
        Next
    End If
    firstItem = True
    For Each k In mDeletedRecordKeys.Keys
        If Not dLiveJson.Exists(UCase$(Trim$(CStr(k)))) Then
            partes.Add IIf(firstItem, "", ",") & JsonEsc(CStr(k))
            firstItem = False
        End If
    Next
    partes.Add "],""monthlyHistory"":["

    ' Historial mensual de Resultados (Producción + TTM 15d)
    firstItem = True
    If ExisteHoja(HOJA_HIST_MES) Then
        Dim wsHmJ As Worksheet, ultHmJ As Long
        Set wsHmJ = Hoja(HOJA_HIST_MES)
        ultHmJ = UltimaFila(wsHmJ, 1)
        For r = 2 To ultHmJ
            If Len(Trim$(Txt(wsHmJ.Cells(r, 1).Value))) = 7 Then
                item = IIf(firstItem, "", ",") & "{" & _
                    """ym"":" & JsonEsc(Trim$(Txt(wsHmJ.Cells(r, 1).Value))) & "," & _
                    """aprovNorm"":" & CLng(Val(Txt(wsHmJ.Cells(r, 2).Value))) & "," & _
                    """segCpe"":" & CLng(Val(Txt(wsHmJ.Cells(r, 3).Value))) & "," & _
                    """totalProd"":" & CLng(Val(Txt(wsHmJ.Cells(r, 4).Value))) & "," & _
                    """diasHab"":" & CLng(Val(Txt(wsHmJ.Cells(r, 5).Value))) & "," & _
                    """enProc"":" & CLng(Val(Txt(wsHmJ.Cells(r, 6).Value))) & "," & _
                    """reqCpe"":" & CLng(Val(Txt(wsHmJ.Cells(r, 7).Value))) & "," & _
                    """pausadosCli"":" & CLng(Val(Txt(wsHmJ.Cells(r, 8).Value))) & ","
                item = item & _
                    """soloAvz"":" & CLng(Val(Txt(wsHmJ.Cells(r, 9).Value))) & "," & _
                    """carteraActiva"":" & CLng(Val(Txt(wsHmJ.Cells(r, 10).Value))) & "," & _
                    """ttmEn"":" & CLng(Val(Txt(wsHmJ.Cells(r, 11).Value))) & "," & _
                    """ttmRiesgo"":" & CLng(Val(Txt(wsHmJ.Cells(r, 12).Value))) & "," & _
                    """ttmQuem"":" & CLng(Val(Txt(wsHmJ.Cells(r, 13).Value))) & "," & _
                    """ttmPausa"":" & CLng(Val(Txt(wsHmJ.Cells(r, 14).Value))) & "," & _
                    """atProvSum"":" & CLng(Val(Txt(wsHmJ.Cells(r, 15).Value))) & "," & _
                    """atProvCnt"":" & CLng(Val(Txt(wsHmJ.Cells(r, 16).Value))) & "," & _
                    """e2eSum"":" & CLng(Val(Txt(wsHmJ.Cells(r, 17).Value))) & "," & _
                    """e2eCnt"":" & CLng(Val(Txt(wsHmJ.Cells(r, 18).Value))) & "," & _
                    """actualiz"":" & JsonEsc(FechaISOJson(wsHmJ.Cells(r, 19).Value, True)) & "}"
                partes.Add item
                firstItem = False
            End If
        Next
    End If
    partes.Add "],""meta"":{""especialistas"":["

    rec = LeerRecursos()
    firstItem = True
    If IsArray(rec) Then
        For i = LBound(rec) To UBound(rec)
            partes.Add IIf(firstItem, "", ",") & JsonEsc(CStr(rec(i)))
            firstItem = False
        Next
    End If
    diasSegN = 2
    urlBaseS = URL_PROYECTOS
    If ExisteHoja(HOJA_CONFIG) Then
        Set wsCfg = Hoja(HOJA_CONFIG)
        diasSegN = Application.Max(1, CLng(Val(Txt(wsCfg.Range("J2").Value))))
        If Len(Trim$(Txt(wsCfg.Range("J4").Value))) > 0 Then urlBaseS = Trim$(Txt(wsCfg.Range("J4").Value))
    End If
    partes.Add "],""ttmDias"":" & TTM_DIAS_HABILES & ",""slaDias"":" & TTM_DIAS_HABILES & ",""mesInicioTtm"":" & JsonEsc(MES_INICIO_TTM) & "," & _
               """diasSeg"":" & diasSegN & "," & _
               """urlBase"":" & JsonEsc(urlBaseS) & "," & _
               """feriados"":["

    firstItem = True
    If ExisteHoja(HOJA_CONFIG) Then
        Set wsCfg = Hoja(HOJA_CONFIG)
        For r = 7 To 100
            If VarType(wsCfg.Cells(r, 9).Value) = vbDate Then
                partes.Add IIf(firstItem, "", ",") & "[" & JsonEsc(Format$(Int(wsCfg.Cells(r, 9).Value), "yyyy-mm-dd")) & "," & JsonEsc(Trim$(Txt(wsCfg.Cells(r, 10).Value))) & "]"
                firstItem = False
            End If
        Next
    End If
    partes.Add "],""concWeights"":{""analisis"":" & Replace(CStr(ValorActividadConciliacion(TAREA_ANALISIS_OFICIAL)), ",", ".") & _
               ",""ejecucion"":" & Replace(CStr(ValorActividadConciliacion(TAREA_EJECUCION_OFICIAL)), ",", ".") & _
               ",""configCpe"":" & Replace(CStr(ValorActividadConciliacion(TAREA_CONFIG_CPE_OFICIAL)), ",", ".") & _
               ",""routerCp"":" & Replace(CStr(ValorActividadConciliacion(TAREA_CONFIG_ROUTER_OFICIAL)), ",", ".") & _
               ",""desinc"":" & Replace(CStr(ValorActividadConciliacion(TAREA_DESINC_OFICIAL)), ",", ".") & _
               ",""actBdd"":" & Replace(CStr(ValorActividadConciliacion(TAREA_ACT_BDD_OFICIAL)), ",", ".") & _
               ",""atp"":" & Replace(CStr(ValorATPConciliacion()), ",", ".") & _
               ",""manualOtra"":" & Replace(CStr(ValorManualOtraConciliacion()), ",", ".") & "}," & _
               """phaseTargets"":{""analisis"":" & TargetDiasFase(TAREA_ANALISIS_OFICIAL) & _
               ",""ejecucion"":" & TargetDiasFase(TAREA_EJECUCION_OFICIAL) & _
               ",""configCpe"":" & TargetDiasFase(TAREA_CONFIG_CPE_OFICIAL) & _
               ",""routerCp"":" & TargetDiasFase(TAREA_CONFIG_ROUTER_OFICIAL) & _
               ",""desinc"":" & TargetDiasFase(TAREA_DESINC_OFICIAL) & _
               ",""actBdd"":" & TargetDiasFase(TAREA_ACT_BDD_OFICIAL) & "}," & _
               """versionExcel"":" & JsonEsc(VERSION_LIBRO) & "," & _
               """fechaCorte"":" & JsonEsc(stamp) & "," & _
               """sourceName"":" & JsonEsc("En vivo · Excel + Nube") & "}," & _
               """publishedAt"":" & JsonEsc(stamp) & ",""version"":" & JsonEsc(VERSION_LIBRO & "-Live") & "}"

    ' Concatenación lineal rápida con Join
    Dim arr() As String
    ReDim arr(1 To partes.Count)
    For i = 1 To partes.Count
        arr(i) = partes(i)
    Next
    ConstruirJsonNube = Join(arr, "")
End Function

' Descarga cambios más recientes hechos desde GitHub Pages / celular en Firebase y los fusiona en Excel.
Private Function ImportarDesdeFirebase(ByVal urlCloud As String, ByRef nImport As Long, _
                                       ByRef nEvImport As Long, ByRef errMsg As String) As Boolean
    Dim remStamp As String, resp As String, root As Object, ev As Boolean, su As Boolean
    Dim wsBD As Worksheet, ultBD As Long, dLocal As Object, bdVals As Variant, r As Long, f As Long
    Dim recs As Collection, obj As Object, clave As String, tsWeb As Variant, tsLoc As Variant, esReciente As Boolean
    Dim vIniW As Variant, vIniL As Variant, vSegW As Variant, vSegL As Variant
    Dim dRemLive As Object, objL As Object, clvL As String, idL As String, tL As String, altL As String, delRkU As String

    On Error GoTo Fallo
    remStamp = ObtenerStampFirebase(urlCloud)
    If Len(remStamp) = 0 Then
        ImportarDesdeFirebase = True
        Exit Function
    End If
    If remStamp = mUltStampNube Then
        ImportarDesdeFirebase = True
        Exit Function
    End If
    If Not HttpFirebaseRequest("GET", urlCloud, "", resp, errMsg) Then Exit Function
    If Len(Trim$(resp)) < 5 Or LCase$(Trim$(resp)) = "null" Then
        ImportarDesdeFirebase = True
        Exit Function
    End If

    Set root = JsonParse(resp)
    If root Is Nothing Then
        errMsg = "Respuesta JSON de Firebase no válida."
        Exit Function
    End If

    su = Application.ScreenUpdating
    ev = EventosOff()
    Application.ScreenUpdating = False

    ' 1) Fusionar registros actualizados de BD_Proyectos (respetando bajas eliminadas, pero sin borrar registros vivos en la nube)
    AsegurarDicEliminadosBD
    Set dRemLive = NuevoDic()
    If root.Exists("records") Then
        If TypeName(root("records")) = "Collection" Then
            For Each objL In root("records")
                If TypeName(objL) = "Dictionary" Then
                    clvL = UCase$(Trim$(JsonStr(objL, "clave")))
                    If Len(clvL) > 0 Then dRemLive(clvL) = True
                    idL = ExtraerIdSip(JsonStr(objL, "idSip"))
                    If Len(idL) = 0 Then idL = ExtraerIdSip(JsonStr(objL, "proyecto"))
                    tL = NormalizarTareaOficial(JsonStr(objL, "tarea"))
                    If Len(idL) > 0 And Len(tL) > 0 Then
                        altL = UCase$(idL & "|" & Esqueleto(tL))
                        dRemLive(altL) = True
                    End If
                End If
            Next
        End If
    End If
    If root.Exists("deletedRecordKeys") Then
        If TypeName(root("deletedRecordKeys")) = "Collection" Then
            Dim delRk As Variant
            For Each delRk In root("deletedRecordKeys")
                delRkU = UCase$(Trim$(Txt(delRk)))
                If Len(delRkU) > 0 Then
                    If Not dRemLive.Exists(delRkU) Then
                        mDeletedRecordKeys(delRkU) = True
                    ElseIf mDeletedRecordKeys.Exists(delRkU) Then
                        mDeletedRecordKeys.Remove delRkU
                    End If
                End If
            Next
        End If
    End If

    If root.Exists("records") Then
        If TypeName(root("records")) = "Collection" Then
            Set recs = root("records")
            Set wsBD = HojaBD
            ultBD = UltimaFila(wsBD, C_CLAVE)
            Dim idLoc As String, idWeb As String, clvAlt As String
            Dim dProyLoc As Object, pKeyLoc As String, pKeyWeb As String, proyWeb As String, esNuevoF As Boolean
            Dim aDelWeb() As Long, nDelWeb As Long
            If ultBD >= 2 And mDeletedRecordKeys.Count > 0 Then
                bdVals = wsBD.Range(wsBD.Cells(2, 1), wsBD.Cells(ultBD, N_COLS_BD)).Value
                ReDim aDelWeb(1 To UBound(bdVals, 1))
                For r = 1 To UBound(bdVals, 1)
                    clave = UCase$(Trim$(Txt(bdVals(r, C_CLAVE))))
                    idLoc = ExtraerIdSip(Txt(bdVals(r, C_ID_SIP)))
                    If Len(idLoc) = 0 Then idLoc = ExtraerIdSip(Txt(bdVals(r, C_PROYECTO)))
                    clvAlt = IIf(Len(idLoc) > 0, UCase$(idLoc & "|" & Esqueleto(NormalizarTareaOficial(Txt(bdVals(r, C_TAREA))))), "")
                    If ((Len(clave) > 0 And mDeletedRecordKeys.Exists(clave) And Not dRemLive.Exists(clave)) Or _
                        (Len(clvAlt) > 0 And mDeletedRecordKeys.Exists(clvAlt) And Not dRemLive.Exists(clvAlt) And (Len(clave) = 0 Or Not dRemLive.Exists(clave)))) Then
                        nDelWeb = nDelWeb + 1
                        aDelWeb(nDelWeb) = r + 1
                    End If
                Next
                If nDelWeb > 0 Then
                    EliminarFilasEnLote wsBD, aDelWeb, nDelWeb
                    ultBD = UltimaFila(wsBD, C_CLAVE)
                    nImport = nImport + nDelWeb
                End If
            End If
            Set dLocal = NuevoDic()
            Set dProyLoc = NuevoDic()
            If ultBD >= 2 Then
                bdVals = wsBD.Range(wsBD.Cells(2, 1), wsBD.Cells(ultBD, N_COLS_BD)).Value
                For r = 1 To UBound(bdVals, 1)
                    clave = UCase$(Trim$(Txt(bdVals(r, C_CLAVE))))
                    If Len(clave) > 0 Then
                        dLocal(clave) = r + 1
                        idLoc = ExtraerIdSip(Txt(bdVals(r, C_ID_SIP)))
                        If Len(idLoc) = 0 Then idLoc = ExtraerIdSip(Txt(bdVals(r, C_PROYECTO)))
                        pKeyLoc = ClaveProyecto(idLoc, bdVals(r, C_PROYECTO))
                        If Len(pKeyLoc) > 0 Then dProyLoc(pKeyLoc) = True
                        If Len(idLoc) > 0 Then
                            clvAlt = UCase$(idLoc & "|" & Esqueleto(NormalizarTareaOficial(Txt(bdVals(r, C_TAREA)))))
                            If Not dLocal.Exists(clvAlt) Then dLocal(clvAlt) = r + 1
                        End If
                    End If
                Next
            End If
            Dim tareaWeb As String, bandWeb As String, vDEJson As Variant, actSegF As Boolean
            For Each obj In recs
                If TypeName(obj) = "Dictionary" Then
                    clave = UCase$(Trim$(JsonStr(obj, "clave")))
                    tareaWeb = NormalizarTareaOficial(JsonStr(obj, "tarea"))
                    bandWeb = Trim$(JsonStr(obj, "bandeja"))
                    idWeb = ExtraerIdSip(JsonStr(obj, "idSip"))
                    proyWeb = Trim$(JsonStr(obj, "proyecto"))
                    If Len(idWeb) = 0 Then idWeb = ExtraerIdSip(proyWeb)
                    pKeyWeb = ClaveProyecto(idWeb, proyWeb)
                    clvAlt = IIf(Len(idWeb) > 0 And Len(tareaWeb) > 0, UCase$(idWeb & "|" & Esqueleto(tareaWeb)), "")
                    f = 0
                    If Len(clave) > 0 And dLocal.Exists(clave) Then
                        f = CLng(dLocal(clave))
                    ElseIf Len(clvAlt) > 0 And dLocal.Exists(clvAlt) Then
                        f = CLng(dLocal(clvAlt))
                    End If
                    esNuevoF = False
                    If f = 0 And Len(clave) > 0 And Len(tareaWeb) > 0 And Not mDeletedRecordKeys.Exists(clave) And _
                       (Len(clvAlt) = 0 Or Not mDeletedRecordKeys.Exists(clvAlt)) Then
                        If Len(pKeyWeb) > 0 Or EsFaseCoreProvision(tareaWeb) Or EsFasePreguntaCore(tareaWeb) Then
                            f = UltimaFila(wsBD, C_CLAVE) + 1
                            If f < 2 Then f = 2
                            wsBD.Cells(f, C_CLAVE).Value = clave
                            If Len(idWeb) > 0 Then wsBD.Cells(f, C_ID_SIP).Value = idWeb
                            wsBD.Cells(f, C_CARGA).Value = Now
                            wsBD.Cells(f, C_CARGA).NumberFormat = "dd/mm/yyyy hh:mm"
                            dLocal(clave) = f
                            If Len(clvAlt) > 0 Then dLocal(clvAlt) = f
                            esNuevoF = True
                        End If
                    End If
                    If f > 0 And Not mDeletedRecordKeys.Exists(clave) And (Len(clvAlt) = 0 Or Not mDeletedRecordKeys.Exists(clvAlt)) Then
                        tsWeb = LeerFechaHoraCelda(JsonStr(obj, "actualiz"))
                        If esNuevoF And VarType(tsWeb) <> vbDate Then tsWeb = Now
                        tsLoc = LeerFechaHoraCelda(wsBD.Cells(f, C_ACTUALIZ).Value)
                        esReciente = esNuevoF
                        If Not esReciente And VarType(tsWeb) = vbDate Then
                            If VarType(tsLoc) <> vbDate Then
                                esReciente = True
                            ElseIf CDbl(tsWeb) > CDbl(tsLoc) + (1# / 86400#) Then
                                esReciente = True
                            End If
                        End If
                        If esReciente Then
                            If Len(idWeb) > 0 And Len(Trim$(Txt(wsBD.Cells(f, C_ID_SIP).Value))) = 0 Then
                                wsBD.Cells(f, C_ID_SIP).Value = idWeb
                            End If
                            If obj.Exists("proyecto") Then wsBD.Cells(f, C_PROYECTO).Value = JsonStr(obj, "proyecto")
                            If obj.Exists("estatusTarea") Then wsBD.Cells(f, C_ESTATUS_TAREA).Value = UCase$(JsonStr(obj, "estatusTarea"))
                            If obj.Exists("servicio") Then wsBD.Cells(f, C_SERVICIO).Value = JsonStr(obj, "servicio")
                            If obj.Exists("cliente") Then wsBD.Cells(f, C_CLIENTE).Value = JsonStr(obj, "cliente")
                            If obj.Exists("tipo") Then wsBD.Cells(f, C_TIPO).Value = JsonStr(obj, "tipo")
                            If obj.Exists("region") Then wsBD.Cells(f, C_REGION).Value = NormalizarRegion(JsonStr(obj, "region"))
                            If obj.Exists("observaciones") Then wsBD.Cells(f, C_OBS).Value = JsonStr(obj, "observaciones")
                            If obj.Exists("planCert") Then EscribirFechaJsonCelda wsBD.Cells(f, C_CERT), JsonStr(obj, "planCert"), True
                            If obj.Exists("inicioFase") Then EscribirFechaJsonCelda wsBD.Cells(f, C_INICIO), JsonStr(obj, "inicioFase"), True
                            If Len(tareaWeb) > 0 Then wsBD.Cells(f, C_TAREA).Value = tareaWeb
                            If obj.Exists("encargado") Then wsBD.Cells(f, C_ENCARGADO).Value = JsonStr(obj, "encargado")
                            If Len(bandWeb) > 0 Then
                                If bandWeb = "NO REQUIERE PROVISIÓN" Or bandWeb = "Solo avanzar fase" Then bandWeb = B_AVANZAR
                                wsBD.Cells(f, C_BANDEJA).Value = bandWeb
                                wsBD.Cells(f, C_BANDEJA_PREV).Value = bandWeb
                            End If
                            If obj.Exists("tipoCierre") And Len(JsonStr(obj, "tipoCierre")) > 0 Then
                                wsBD.Cells(f, C_TIPO_CIERRE).Value = JsonStr(obj, "tipoCierre")
                            End If
                            If obj.Exists("cpe") Then wsBD.Cells(f, C_CPE).Value = JsonStr(obj, "cpe")
                            If obj.Exists("certOk") Then wsBD.Cells(f, C_CERT_OK).Value = JsonStr(obj, "certOk")
                            If obj.Exists("revisado") Then wsBD.Cells(f, C_REVISADO_SN).Value = JsonStr(obj, "revisado")
                            If obj.Exists("atp") Then
                                wsBD.Cells(f, C_ATP).Value = IIf(EsATPSi(JsonStr(obj, "atp")), "Sí", "No")
                            End If
                            If Txt(wsBD.Cells(f, C_BANDEJA).Value) = B_REVISADOS Or _
                               SinAcentos(LCase$(Trim$(Txt(wsBD.Cells(f, C_REVISADO_SN).Value)))) = "si" Then
                                wsBD.Cells(f, C_ATP).Value = "Sí"
                            ElseIf Len(Trim$(Txt(wsBD.Cells(f, C_ATP).Value))) = 0 Then
                                wsBD.Cells(f, C_ATP).Value = "No"
                            End If
                            If obj.Exists("motivoEspera") Then wsBD.Cells(f, C_MOTIVO_ESPERA).Value = NormalizarMotivoEspera(JsonStr(obj, "motivoEspera"))
                            If obj.Exists("inicioProy") Then EscribirFechaJsonCelda wsBD.Cells(f, C_INI_PROY), JsonStr(obj, "inicioProy"), True
                            If obj.Exists("statusProy") Then wsBD.Cells(f, C_STATUS_PROY).Value = UCase$(Trim$(JsonStr(obj, "statusProy")))
                            If obj.Exists("fechaCierreIng") Then EscribirFechaJsonCelda wsBD.Cells(f, C_FECHA_CIERRE_ING), JsonStr(obj, "fechaCierreIng"), True
                            If obj.Exists("mesCierreIng") Then wsBD.Cells(f, C_MES_CIERRE_ING).Value = Trim$(JsonStr(obj, "mesCierreIng"))
                            If obj.Exists("finProy") Then
                                If UCase$(Trim$(Txt(wsBD.Cells(f, C_ESTATUS_TAREA).Value))) = "A" Or _
                                   UCase$(Trim$(Txt(wsBD.Cells(f, C_ESTATUS_TAREA).Value))) = "D" Then
                                    wsBD.Cells(f, C_FIN_PROY).ClearContents
                                Else
                                    EscribirFechaJsonCelda wsBD.Cells(f, C_FIN_PROY), JsonStr(obj, "finProy"), True
                                End If
                            End If
                            If obj.Exists("finFase") Then
                                EscribirFechaJsonCelda wsBD.Cells(f, C_RESOLUCION), JsonStr(obj, "finFase"), False
                            ElseIf obj.Exists("fechaCierre") Then
                                EscribirFechaJsonCelda wsBD.Cells(f, C_RESOLUCION), JsonStr(obj, "fechaCierre"), False
                            End If
                            If Not FilaAplicaATPBD(wsBD, f) Then wsBD.Cells(f, C_ATP).Value = "No"
                            If obj.Exists("diasEnEspera") Then
                                vDEJson = ParseDiasEspera(JsonStr(obj, "diasEnEspera"))
                                If IsEmpty(vDEJson) Then wsBD.Cells(f, C_DIAS_ESPERA).ClearContents Else wsBD.Cells(f, C_DIAS_ESPERA).Value = CLng(vDEJson)
                            End If
                            If obj.Exists("fechaEsperaAct") Then EscribirFechaJsonCelda wsBD.Cells(f, C_FECHA_ESPERA_ACT), JsonStr(obj, "fechaEsperaAct"), True
                            If obj.Exists("diasPausa") Then wsBD.Cells(f, C_DIAS_PAUSA).Value = CLng(Val(JsonStr(obj, "diasPausa")))
                            If obj.Exists("proxSeg") Then EscribirFechaJsonCelda wsBD.Cells(f, C_PROX_SEG), JsonStr(obj, "proxSeg"), True
                            If obj.Exists("ultSeg") Then EscribirFechaJsonCelda wsBD.Cells(f, C_ULT_SEG), JsonStr(obj, "ultSeg"), True
                            If obj.Exists("comentarios") Then wsBD.Cells(f, C_COMENT).Value = JsonStr(obj, "comentarios")
                            If obj.Exists("ingreso") Then EscribirFechaJsonCelda wsBD.Cells(f, C_INGRESO), JsonStr(obj, "ingreso"), True
                            wsBD.Cells(f, C_ACTUALIZ).Value = tsWeb
                            If obj.Exists("segCpe") Then EscribirFechaJsonCelda wsBD.Cells(f, C_SEGCPE), JsonStr(obj, "segCpe"), False
                            If obj.Exists("fechaRev") Then EscribirFechaJsonCelda wsBD.Cells(f, C_REVISION), JsonStr(obj, "fechaRev"), False
                            nImport = nImport + 1
                        Else
                            vIniW = LeerFechaHoraCelda(JsonStr(obj, "inicioProy"))
                            vIniL = LeerFechaHoraCelda(wsBD.Cells(f, C_INI_PROY).Value)
                            If VarType(vIniW) = vbDate And VarType(vIniL) <> vbDate Then
                                wsBD.Cells(f, C_INI_PROY).Value = Int(vIniW)
                                nImport = nImport + 1
                            End If
                            vSegW = LeerFechaHoraCelda(JsonStr(obj, "ultSeg"))
                            vSegL = LeerFechaHoraCelda(wsBD.Cells(f, C_ULT_SEG).Value)
                            If VarType(vSegW) = vbDate Then
                                If VarType(vSegL) <> vbDate Then
                                    actSegF = True
                                Else
                                    actSegF = (Int(vSegW) > Int(vSegL))
                                End If
                                If actSegF Then
                                    wsBD.Cells(f, C_ULT_SEG).Value = Int(vSegW)
                                    EscribirFechaJsonCelda wsBD.Cells(f, C_PROX_SEG), JsonStr(obj, "proxSeg"), True
                                    nImport = nImport + 1
                                End If
                            End If
                        End If
                    End If
                End If
            Next
        End If
    End If

    ' 2) Fusionar eventos nuevos de Bitacora_Eventos (sin duplicados)
    If root.Exists("events") And ExisteHoja(HOJA_HIST) Then
        If TypeName(root("events")) = "Collection" Then
            Dim wsH As Worksheet, ultH As Long, dEv As Object, evVals As Variant, dtEv As Variant, fp As String, fOut As Long
            Dim evCol As Collection, idxE As Long
            Set wsH = Hoja(HOJA_HIST)
            ultH = UltimaFila(wsH, 1)
            Set dEv = NuevoDic()
            If ultH >= 2 Then
                evVals = wsH.Range(wsH.Cells(2, 1), wsH.Cells(ultH, 8)).Value
                For r = 1 To UBound(evVals, 1)
                    dtEv = LeerFechaHoraCelda(evVals(r, 1))
                    fp = IIf(VarType(dtEv) = vbDate, Format$(dtEv, "yyyy-mm-dd hh:nn"), Txt(evVals(r, 1))) & "|" & _
                         UCase$(Trim$(Txt(evVals(r, 2)))) & "|" & LCase$(Trim$(Txt(evVals(r, 3)))) & "|" & _
                         LCase$(Trim$(Txt(evVals(r, 4)))) & "|" & LCase$(Trim$(Txt(evVals(r, 6))))
                    dEv(fp) = True
                Next
            End If
            Set evCol = root("events")
            fOut = ultH + 1
            For idxE = evCol.Count To 1 Step -1
                Set obj = evCol(idxE)
                If TypeName(obj) = "Dictionary" Then
                    If Len(JsonStr(obj, "proyecto")) > 0 Then
                        dtEv = LeerFechaHoraCelda(JsonStr(obj, "fecha"))
                        fp = IIf(VarType(dtEv) = vbDate, Format$(dtEv, "yyyy-mm-dd hh:nn"), JsonStr(obj, "fecha")) & "|" & _
                             UCase$(JsonStr(obj, "proyecto")) & "|" & LCase$(JsonStr(obj, "tarea")) & "|" & _
                             LCase$(JsonStr(obj, "accion")) & "|" & LCase$(JsonStr(obj, "nueva"))
                        If Not dEv.Exists(fp) Then
                            wsH.Cells(fOut, 1).Value = IIf(VarType(dtEv) = vbDate, dtEv, JsonStr(obj, "fecha"))
                            wsH.Cells(fOut, 1).NumberFormat = "dd/mm/yyyy hh:mm"
                            wsH.Cells(fOut, 2).Value = JsonStr(obj, "proyecto")
                            wsH.Cells(fOut, 3).Value = JsonStr(obj, "tarea")
                            wsH.Cells(fOut, 4).Value = JsonStr(obj, "accion")
                            wsH.Cells(fOut, 5).Value = JsonStr(obj, "ant")
                            wsH.Cells(fOut, 6).Value = JsonStr(obj, "nueva")
                            wsH.Cells(fOut, 7).Value = JsonStr(obj, "encargado")
                            wsH.Cells(fOut, 8).Value = JsonStr(obj, "detalle")
                            dEv(fp) = True
                            fOut = fOut + 1
                            nEvImport = nEvImport + 1
                        End If
                    End If
                End If
            Next
        End If
    End If

    ' 3) Sincronizar Actividades Manuales + tombstones de eliminaciones desde la Web
    AsegurarDicManuales
    If root.Exists("deletedManualIds") Then
        If TypeName(root("deletedManualIds")) = "Collection" Then
            Dim delIt As Variant
            For Each delIt In root("deletedManualIds")
                If Len(Trim$(Txt(delIt))) > 0 Then mDeletedManualIds(UCase$(Trim$(Txt(delIt)))) = True
            Next
        End If
    End If

    If ExisteHoja(HOJA_ACT_MAN) Then
        Dim wsLocM As Worksheet, fltM As Variant, ultLM As Long, dLocM As Object, idM As String, fM As Long
        Dim manCol As Collection, esNuevoM As Boolean, actM As Boolean, tsWM As Variant, tsLM As Variant
        Dim borroMan As Boolean, hayContenidoW As Boolean
        Set wsLocM = Hoja(HOJA_ACT_MAN)
        If Txt(wsLocM.Cells(3, CM_ASIG).Value) = "7 Asignado" Then
        fltM = GuardarYQuitarFiltros(wsLocM)

        ' Eliminar en Excel las filas borradas desde la Web (de abajo hacia arriba)
        ultLM = UltimaFilaActManual(wsLocM)
        For r = ultLM To FILA_ACT_MAN Step -1
            idM = UCase$(Trim$(Txt(wsLocM.Cells(r, CM_ID).Value)))
            If Len(idM) > 0 And mDeletedManualIds.Exists(idM) Then
                wsLocM.Rows(r).Delete
                borroMan = True
                nImport = nImport + 1
            End If
        Next

        ' Reindexar filas locales existentes
        ultLM = UltimaFilaActManual(wsLocM)
        Set dLocM = NuevoDic()
        For r = FILA_ACT_MAN To ultLM
            idM = UCase$(Trim$(Txt(wsLocM.Cells(r, CM_ID).Value)))
            If Len(idM) > 0 Then dLocM(idM) = r
        Next

        If root.Exists("manualActivities") Then
            If TypeName(root("manualActivities")) = "Collection" Then
                Set manCol = root("manualActivities")
                For Each obj In manCol
                    If TypeName(obj) = "Dictionary" Then
                        idM = Trim$(JsonStr(obj, "id"))
                        If Len(idM) > 0 And Not mDeletedManualIds.Exists(UCase$(idM)) Then
                            tsWM = LeerFechaHoraCelda(JsonStr(obj, "actualiz"))
                            esNuevoM = Not dLocM.Exists(UCase$(idM))
                            actM = esNuevoM
                            If Not esNuevoM Then
                                fM = CLng(dLocM(UCase$(idM)))
                                tsLM = LeerFechaHoraCelda(wsLocM.Cells(fM, CM_ACTUALIZ).Value)
                                If VarType(tsWM) = vbDate Then
                                    If VarType(tsLM) <> vbDate Then
                                        actM = True
                                    ElseIf CDbl(tsWM) > CDbl(tsLM) + (1# / 86400#) Then
                                        actM = True
                                    End If
                                End If
                            End If
                            hayContenidoW = (Len(JsonStr(obj, "proyecto")) > 0 Or Len(JsonStr(obj, "referencia")) > 0 Or _
                                             Len(JsonStr(obj, "tarea")) > 0 Or Len(JsonStr(obj, "descripcion")) > 0 Or _
                                             Len(JsonStr(obj, "servicio")) > 0 Or Len(JsonStr(obj, "cliente")) > 0 Or _
                                             Len(JsonStr(obj, "tipo")) > 0 Or Len(JsonStr(obj, "region")) > 0 Or _
                                             Len(JsonStr(obj, "asignado")) > 0 Or Len(JsonStr(obj, "especialista")) > 0 Or _
                                             Len(JsonStr(obj, "proyectoAsociado")) > 0 Or Len(JsonStr(obj, "justificacion")) > 0 Or _
                                             Len(JsonStr(obj, "comentarios")) > 0)
                            If actM And hayContenidoW Then
                                If esNuevoM Then
                                    ultLM = UltimaFilaActManual(wsLocM) + 1
                                    If ultLM < FILA_ACT_MAN Then ultLM = FILA_ACT_MAN
                                    fM = ultLM
                                    dLocM(UCase$(idM)) = fM
                                End If
                                wsLocM.Cells(fM, CM_ID).Value = idM
                                wsLocM.Cells(fM, CM_PROY).Value = IIf(Len(JsonStr(obj, "proyecto")) > 0, JsonStr(obj, "proyecto"), JsonStr(obj, "referencia"))
                                wsLocM.Cells(fM, CM_TAREA).Value = IIf(Len(JsonStr(obj, "tarea")) > 0, JsonStr(obj, "tarea"), JsonStr(obj, "descripcion"))
                                wsLocM.Cells(fM, CM_SERVICIO).Value = JsonStr(obj, "servicio")
                                wsLocM.Cells(fM, CM_CLIENTE).Value = JsonStr(obj, "cliente")
                                wsLocM.Cells(fM, CM_TIPO).Value = JsonStr(obj, "tipo")
                                wsLocM.Cells(fM, CM_REGION).Value = JsonStr(obj, "region")
                                wsLocM.Cells(fM, CM_ASIG).Value = IIf(Len(JsonStr(obj, "asignado")) > 0, JsonStr(obj, "asignado"), JsonStr(obj, "especialista"))
                                EscribirFechaJsonCelda wsLocM.Cells(fM, CM_FECHA), JsonStr(obj, "fecha"), True
                                wsLocM.Cells(fM, CM_COBRO).Value = JsonStr(obj, "cobro")
                                wsLocM.Cells(fM, CM_ESTADO).Value = JsonStr(obj, "estado")
                                wsLocM.Cells(fM, CM_FACTIB).Value = JsonStr(obj, "factibilidad")
                                wsLocM.Cells(fM, CM_CARGA_PROY).Value = JsonStr(obj, "cargaProyecto")
                                wsLocM.Cells(fM, CM_PROY_ASOC).Value = IIf(Len(JsonStr(obj, "proyectoAsociado")) > 0, JsonStr(obj, "proyectoAsociado"), JsonStr(obj, "justificacion"))
                                wsLocM.Cells(fM, CM_COMENT).Value = JsonStr(obj, "comentarios")
                                If VarType(tsWM) = vbDate Then wsLocM.Cells(fM, CM_ACTUALIZ).Value = tsWM Else wsLocM.Cells(fM, CM_ACTUALIZ).Value = Now
                                wsLocM.Cells(fM, CM_FECHA).NumberFormat = "dd/mm/yyyy"
                                wsLocM.Cells(fM, CM_ACTUALIZ).NumberFormat = "dd/mm/yyyy hh:mm"
                                nImport = nImport + 1
                            End If
                        End If
                    End If
                Next
            End If
        End If
        If borroMan Then AplicarFormatosYListasActManual wsLocM
        If DepurarDuplicadosActManual() > 0 Then AplicarFormatosYListasActManual wsLocM
        RestaurarFiltros wsLocM, wsLocM.Range("A3:N3"), fltM
        End If
    End If

    ' 4) Fusionar snapshots históricos de monthlyHistory (solo meses pasados faltantes)
    If root.Exists("monthlyHistory") And ExisteHoja(HOJA_HIST_MES) Then
        If TypeName(root("monthlyHistory")) = "Collection" Then
            Dim wsHmF As Worksheet, ultHmF As Long, dHmF As Object, ymF As String, fHmF As Long, hmCol As Collection
            Set wsHmF = Hoja(HOJA_HIST_MES)
            ultHmF = UltimaFila(wsHmF, 1)
            Set dHmF = NuevoDic()
            For r = 2 To ultHmF
                ymF = Trim$(Txt(wsHmF.Cells(r, 1).Value))
                If Len(ymF) = 7 Then dHmF(ymF) = r
            Next
            Set hmCol = root("monthlyHistory")
            For Each obj In hmCol
                If TypeName(obj) = "Dictionary" Then
                    ymF = JsonStr(obj, "ym")
                    If Len(ymF) = 7 And ymF < Format$(Date, "yyyy-mm") And Not dHmF.Exists(ymF) Then
                        fHmF = UltimaFila(wsHmF, 1) + 1
                        wsHmF.Cells(fHmF, 1).NumberFormat = "@"
                        wsHmF.Cells(fHmF, 1).Resize(1, N_COLS_HM).Value = Array( _
                            ymF, CLng(Val(JsonStr(obj, "aprovNorm"))), CLng(Val(JsonStr(obj, "segCpe"))), _
                            CLng(Val(JsonStr(obj, "totalProd"))), CLng(Val(JsonStr(obj, "diasHab"))), _
                            CLng(Val(JsonStr(obj, "enProc"))), CLng(Val(JsonStr(obj, "reqCpe"))), _
                            CLng(Val(JsonStr(obj, "pausadosCli"))), CLng(Val(JsonStr(obj, "soloAvz"))), _
                            CLng(Val(JsonStr(obj, "carteraActiva"))), CLng(Val(JsonStr(obj, "ttmEn"))), _
                            CLng(Val(JsonStr(obj, "ttmRiesgo"))), CLng(Val(JsonStr(obj, "ttmQuem"))), _
                            CLng(Val(JsonStr(obj, "ttmPausa"))), CLng(Val(JsonStr(obj, "atProvSum"))), _
                            CLng(Val(JsonStr(obj, "atProvCnt"))), CLng(Val(JsonStr(obj, "e2eSum"))), _
                            CLng(Val(JsonStr(obj, "e2eCnt"))), Now)
                        dHmF(ymF) = fHmF
                    End If
                End If
            Next
        End If
    End If

    mUltStampNube = remStamp
    mUltCheckNube = Now
    ImportarDesdeFirebase = True
Salir:
    Application.ScreenUpdating = su
    Application.EnableEvents = ev
    Exit Function
Fallo:
    errMsg = Err.Description
    Resume Salir
End Function

Private Function JsonStr(ByVal d As Object, ByVal key As String) As String
    If d Is Nothing Then Exit Function
    If d.Exists(key) Then
        If Not IsObject(d(key)) Then JsonStr = Trim$(Txt(d(key)))
    End If
End Function

Private Sub EscribirFechaJsonCelda(ByVal cel As Range, ByVal s As String, ByVal soloFecha As Boolean)
    Dim dt As Variant
    dt = LeerFechaHoraCelda(s)
    If VarType(dt) = vbDate Then
        If soloFecha Then cel.Value = Int(dt) Else cel.Value = dt
    Else
        cel.ClearContents
    End If
End Sub

' ---- Parser JSON ligero en VBA puro (sin dependencias externas) ----
Private Function JsonParse(ByVal texto As String) As Object
    Dim pos As Long
    pos = 1
    JsonSkipWS texto, pos
    If pos > Len(texto) Or Mid$(texto, pos, 1) <> "{" Then Exit Function
    Set JsonParse = JsonParseObject(texto, pos)
End Function

Private Sub JsonSkipWS(ByRef s As String, ByRef pos As Long)
    Dim ch As String, n As Long
    n = Len(s)
    Do While pos <= n
        ch = Mid$(s, pos, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            pos = pos + 1
        Else
            Exit Do
        End If
    Loop
End Sub

Private Function JsonParseValue(ByRef s As String, ByRef pos As Long) As Variant
    Dim ch As String
    JsonSkipWS s, pos
    If pos > Len(s) Then Exit Function
    ch = Mid$(s, pos, 1)
    Select Case ch
        Case "{": Set JsonParseValue = JsonParseObject(s, pos)
        Case "[": Set JsonParseValue = JsonParseArray(s, pos)
        Case """": JsonParseValue = JsonParseString(s, pos)
        Case "t": pos = pos + 4: JsonParseValue = True
        Case "f": pos = pos + 5: JsonParseValue = False
        Case "n": pos = pos + 4: JsonParseValue = Empty
        Case Else: JsonParseValue = JsonParseNumber(s, pos)
    End Select
End Function

Private Function JsonParseObject(ByRef s As String, ByRef pos As Long) As Object
    Dim d As Object, key As String, ch As String, v As Variant
    Set d = CreateObject("Scripting.Dictionary")
    pos = pos + 1   ' salta "{"
    JsonSkipWS s, pos
    If pos <= Len(s) And Mid$(s, pos, 1) = "}" Then
        pos = pos + 1
        Set JsonParseObject = d
        Exit Function
    End If
    Do While pos <= Len(s)
        JsonSkipWS s, pos
        key = JsonParseString(s, pos)
        JsonSkipWS s, pos
        If Mid$(s, pos, 1) = ":" Then pos = pos + 1
        JsonSkipWS s, pos
        ch = Mid$(s, pos, 1)
        If ch = "{" Or ch = "[" Then
            Set v = JsonParseValue(s, pos)
            Set d(key) = v
        Else
            v = JsonParseValue(s, pos)
            d(key) = v
        End If
        JsonSkipWS s, pos
        ch = Mid$(s, pos, 1)
        If ch = "," Then
            pos = pos + 1
        ElseIf ch = "}" Then
            pos = pos + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop
    Set JsonParseObject = d
End Function

Private Function JsonParseArray(ByRef s As String, ByRef pos As Long) As Collection
    Dim col As New Collection, ch As String, v As Variant
    pos = pos + 1   ' salta "["
    JsonSkipWS s, pos
    If pos <= Len(s) And Mid$(s, pos, 1) = "]" Then
        pos = pos + 1
        Set JsonParseArray = col
        Exit Function
    End If
    Do While pos <= Len(s)
        JsonSkipWS s, pos
        ch = Mid$(s, pos, 1)
        If ch = "{" Or ch = "[" Then
            Set v = JsonParseValue(s, pos)
            col.Add v
        Else
            v = JsonParseValue(s, pos)
            col.Add v
        End If
        JsonSkipWS s, pos
        ch = Mid$(s, pos, 1)
        If ch = "," Then
            pos = pos + 1
        ElseIf ch = "]" Then
            pos = pos + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop
    Set JsonParseArray = col
End Function

Private Function JsonParseString(ByRef s As String, ByRef pos As Long) As String
    Dim ch As String, esc As String, out As String, n As Long, hex4 As String
    n = Len(s)
    If pos <= n And Mid$(s, pos, 1) = """" Then pos = pos + 1
    Do While pos <= n
        ch = Mid$(s, pos, 1)
        pos = pos + 1
        If ch = """" Then
            Exit Do
        ElseIf ch = "\" And pos <= n Then
            esc = Mid$(s, pos, 1)
            pos = pos + 1
            Select Case esc
                Case """", "\", "/": out = out & esc
                Case "b": out = out & Chr$(8)
                Case "f": out = out & Chr$(12)
                Case "n": out = out & vbLf
                Case "r": out = out & vbCr
                Case "t": out = out & vbTab
                Case "u"
                    If pos + 3 <= n Then
                        hex4 = Mid$(s, pos, 4)
                        pos = pos + 4
                        On Error Resume Next
                        out = out & ChrW$(CLng("&H" & hex4))
                        On Error GoTo 0
                    End If
                Case Else: out = out & esc
            End Select
        Else
            out = out & ch
        End If
    Loop
    JsonParseString = out
End Function

Private Function JsonParseNumber(ByRef s As String, ByRef pos As Long) As Variant
    Dim inicio As Long, ch As String, numStr As String, n As Long
    inicio = pos
    n = Len(s)
    Do While pos <= n
        ch = Mid$(s, pos, 1)
        If InStr(1, "0123456789+-eE.", ch, vbBinaryCompare) > 0 Then
            pos = pos + 1
        Else
            Exit Do
        End If
    Loop
    numStr = Mid$(s, inicio, pos - inicio)
    If Len(numStr) > 0 Then JsonParseNumber = Val(numStr) Else JsonParseNumber = 0
End Function

Private Sub PrepararInicio(ByVal ws As Worksheet)
    Dim y As Double, x1 As Double, x2 As Double, x3 As Double, lineas As Variant, i As Long
    BorrarBotones ws
    ws.Cells.Clear
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 140
    ws.Range("B1").Value = "Gestión de proyectos – Provisión"
    ws.Range("B1").Font.Name = "Segoe UI"
    ws.Range("B1").Font.Size = 18
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Color = RGB(31, 78, 121)
    ws.Rows(1).RowHeight = 32
    ws.Range("B2").Value = "Carga, clasificación, control de TTM – Time to Market (días hábiles) y seguimiento de proyectos.   ·   Atajo global: Ctrl + B busca en todas las hojas."
    ws.Range("B2").Font.Color = RGB(89, 89, 89)
    ws.Range("B3").Font.Italic = True
    ws.Range("B3").Font.Color = RGB(31, 78, 121)

    ' 3 bloques claros (7 botones): Carga | Operación y Datos | Resultados
    x1 = ws.Range("B5").Left + 4
    x2 = x1 + 236
    x3 = x2 + 236
    y = ws.Range("B5").Top

    ' Fila 1
    AgregarBoton ws, x1, y, 224, "1. Cargar proyectos (pegar)", "AbrirCargar", 32, "PRIMARY", "btn_ini_cargar"
    AgregarBoton ws, x2, y, 224, "Tablero operativo", "AbrirTablero", 32, "PRIMARY", "btn_ini_tablero"
    AgregarBoton ws, x3, y, 224, "Ver Dashboard (gráficos)", "IrADashboard", 32, "ACCENT", "btn_ini_resumen"
    y = y + 40
    ' Fila 2
    AgregarBoton ws, x1, y, 224, "1b. Carga manual (tablero)", "AbrirCargaManual", 32, "PRIMARY", "btn_ini_manual"
    AgregarBoton ws, x2, y, 224, "Ver base de datos (BD)", "IrABD", 32, "NEUTRAL", "btn_ini_bd"
    AgregarBoton ws, x3, y, 224, "Ver Conciliación", "IrAConciliacion", 32, "PRIMARY", "btn_ini_resultados"
    y = y + 40
    ' Fila 3
    AgregarBoton ws, x1, y, 224, "1c. Cargar certificación", "AbrirCargaCertificacion", 32, "PRIMARY", "btn_ini_cert"
    AgregarBoton ws, x2, y, 224, "Sincronizar con Web", "BotonSincronizarWeb", 32, "ACCENT", "btn_ini_syncweb"
    AgregarBoton ws, x3, y, 224, "Copiar resumen del día", "BotonCopiarResumen", 32, "SUCCESS", "btn_ini_copiar"

    lineas = Array( _
        "Guía rápida de uso (V59 · Filtro Depto 1140, Sin duplicados Avanzar fase, Filtro Recursos Provisión, Descuentos No cobrar, Enriquecimiento CSV)", _
        "1. CARGA: Pegue (1) tabla web SIP+, (2) tabla BANDEJA PROVISION (DEPARTAMENTO_ID = 1140), (3) fases_sip (DEPARTAMENTO_ID = 1140) o (4) lista ID + Tarea. Con '1b. Carga manual' los proyectos quedan como Estatus_Tarea = C protegidos.", _
        "2. TARGET POR FASE VS TTM 15d: El Target (Config!Z2:Z6: Ejecucion=3d, Config CPE=3d, Analisis=2d, Router CP=2d, Desinc=2d) aplica ÚNICAMENTE a fases de ejecución (las preguntas NO afectan el Target). El TTM 15d conserva la estructura global de 15 días hábiles desde Inicio proyecto hasta Fin.", _
        "3. CONCILIACIÓN Y MANUALES: Filtre por Hoy (Día), Mes actual, Mes anterior, Año actual o Todo. Incluye 'Global por Mes' primero, ponderación Core + ATP (x2) + Manuales cobrables completadas ('Actividades Manuales') y separación de Abiertos (A).", _
        "4. AVANZAR FASE: Consolida todas las fases operativas no Core y preguntas cerradas (A arriba, C abajo; excluidas de Target, TTM 15d y Conciliación).", _
        "5. DASHBOARD EJECUTIVO: Proyectos Cerrados unificados (Aprovisionados + Revisados + Cerrado en SIP+), Actividades, Promedio Diario Hábil, % Cumplimiento, Días en Provisión, Finalizados (Activ. Com.) vs Proy. Abierto y Cartera Abierta viva por Fase/Servicio/Motivo Espera (incl. STATUS E).", _
        "6. SINCRONIZACIÓN EXCEL <-> DASHBOARD WEB: Excel sincroniza con Firebase 90 s tras el último cambio o al guardar (Ctrl+G) si hubo ediciones. Use 'Sincronizar con Web' para forzar sincronización inmediata.", _
        "Importante: Únicamente 'ID' y 'Tarea' (azul marino) son no editables; todas las columnas con encabezado verde son editables y se guardan en BD_Proyectos.")
    For i = 0 To UBound(lineas)
        ws.Cells(16 + i, 2).Value = lineas(i)
        ws.Cells(16 + i, 2).Font.Name = "Segoe UI"
        ws.Cells(16 + i, 2).Font.Size = 9.5
    Next
    ws.Range("B16").Font.Bold = True
    ws.Range("B16").Font.Size = 12
    ws.Range("B16").Font.Color = RGB(31, 78, 121)
    ws.Cells(16 + UBound(lineas), 2).Font.Italic = True
    ws.Cells(16 + UBound(lineas), 2).Font.Color = RGB(118, 118, 118)
End Sub

Private Sub BorrarBotones(ByVal ws As Worksheet)
    Dim i As Long, act As String
    On Error Resume Next
    ws.Buttons.Delete
    For i = ws.Shapes.Count To 1 Step -1
        act = LCase$(Txt(ws.Shapes(i).OnAction))
        If Left$(ws.Shapes(i).Name, 4) = "btn_" Or _
           InStr(1, act, "abrircargar", vbBinaryCompare) > 0 Or _
           InStr(1, act, "abrirtablero", vbBinaryCompare) > 0 Then
            ws.Shapes(i).Delete
        End If
    Next
    On Error GoTo 0
End Sub

Private Function AgregarBoton(ByVal ws As Worksheet, ByVal x As Double, ByVal y As Double, ByVal ancho As Double, _
                              ByVal texto As String, ByVal macro As String, Optional ByVal alto As Double = 24, _
                              Optional ByVal estilo As String = "NEUTRAL", Optional ByVal nombre As String = "") As Double
    Const SHAPE_ROUND_RECT As Long = 5
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(SHAPE_ROUND_RECT, x, y, ancho, alto)
    If Len(nombre) > 0 Then
        shp.Name = nombre
    Else
        shp.Name = "btn_" & macro & "_" & CLng(x)
    End If
    On Error Resume Next
    shp.Adjustments(1) = 0.2
    shp.Shadow.Visible = 0
    With shp.TextFrame2
        .WordWrap = 0
        .VerticalAnchor = 3
        .MarginLeft = 4: .MarginRight = 4: .MarginTop = 1: .MarginBottom = 1
        .TextRange.Text = texto
        .TextRange.ParagraphFormat.Alignment = 2
        .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Size = IIf(alto >= 30, 9.5, 8.5)
        .TextRange.Font.Bold = -1
    End With
    AplicarEstiloBoton shp, estilo
    shp.OnAction = macro
    shp.Placement = xlFreeFloating
    On Error GoTo 0
    AgregarBoton = x + ancho + 6
End Function

Private Sub AplicarEstiloBoton(ByVal shp As Shape, ByVal estilo As String)
    Dim bg As Long, fg As Long, bd As Long, tieneBorde As Boolean
    Select Case UCase$(estilo)
        Case "PRIMARY"
            bg = RGB(31, 78, 121): fg = vbWhite: tieneBorde = False
        Case "SUCCESS"
            bg = RGB(56, 118, 29): fg = vbWhite: tieneBorde = False
        Case "ACCENT"
            bg = RGB(46, 117, 182): fg = vbWhite: tieneBorde = False
        Case "DANGER"
            bg = RGB(253, 236, 238): fg = RGB(192, 0, 0): bd = RGB(230, 170, 176): tieneBorde = True
        Case Else
            bg = RGB(242, 245, 249): fg = RGB(38, 38, 38): bd = RGB(196, 206, 220): tieneBorde = True
    End Select
    shp.Fill.Visible = -1
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = bg
    If tieneBorde Then
        shp.Line.Visible = -1
        shp.Line.ForeColor.RGB = bd
        shp.Line.Weight = 0.75
    Else
        shp.Line.Visible = 0
    End If
    shp.TextFrame2.TextRange.Font.Fill.Visible = -1
    shp.TextFrame2.TextRange.Font.Fill.Solid
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = fg
End Sub

Private Sub Inmovilizar(ByVal ws As Worksheet, ByVal filas As Long, Optional ByVal cols As Long = 0)
    ws.Activate
    ws.ScrollArea = ""
    With ActiveWindow
        .FreezePanes = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .SplitColumn = cols
        .SplitRow = filas
        .FreezePanes = True
    End With
End Sub


'==============================================================================
'  CREACIÓN AUTOMÁTICA DE LOS FORMULARIOS (opcional)
'  Requiere activar: Archivo > Opciones > Centro de confianza > Configuración del
'  Centro de confianza > Configuración de macros > "Confiar en el acceso al modelo
'  de objetos de proyectos de VBA". Si no se puede, cree los formularios a mano.
'==============================================================================

Public Sub CrearFormularios()
    Dim proy As Object, comp As Object, carpeta As String, ruta As String, nombres As Variant
    Dim i As Long, prueba As Long

    On Error GoTo SinAcceso
    Set proy = ThisWorkbook.VBProject
    prueba = proy.VBComponents.Count
    On Error GoTo 0

    carpeta = BuscarCarpetaCodigoVBA()
    If Len(carpeta) = 0 Then
        With Application.FileDialog(4)   ' Selector de carpeta
            .Title = "Seleccione la carpeta donde descomprimió los archivos"
            If .Show <> -1 Then Exit Sub
            carpeta = Trim$(CStr(.SelectedItems(1)))
        End With
        Do While Len(carpeta) > 3 And Right$(carpeta, 1) = "\"
            carpeta = Left$(carpeta, Len(carpeta) - 1)
        Loop
        If Not ArchivoExiste(carpeta & "\frmCargar.txt") Then
            Dim posP As Long, padreP As String
            posP = InStrRev(carpeta, "\")
            If posP > 2 Then
                padreP = Left$(carpeta, posP - 1)
                If ArchivoExiste(padreP & "\frmCargar.txt") Then carpeta = padreP
            End If
        End If
    End If

    ' Referencia a Microsoft Forms 2.0 (necesaria para los formularios)
    On Error Resume Next
    proy.References.AddFromGuid "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", 2, 0
    On Error GoTo 0

    nombres = Array("frmCargar", "frmAsignar", "frmTablero", "frmCargaManual", "frmCargaCert")
    For i = 0 To UBound(nombres)
        ruta = carpeta & "\" & nombres(i) & ".txt"
        If Not ArchivoExiste(ruta) Then
            MsgBox "No se encontró el archivo " & ruta, vbExclamation
            Exit Sub
        End If
        Set comp = Nothing
        On Error Resume Next
        Set comp = proy.VBComponents(nombres(i))
        On Error GoTo 0
        If comp Is Nothing Then
            Set comp = proy.VBComponents.Add(3)   ' 3 = UserForm
            comp.Name = nombres(i)
        End If
        With comp.CodeModule
            If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
            .AddFromFile ruta
        End With
    Next

    ' Clase del tablero (arrastrar y soltar)
    Set comp = Nothing
    On Error Resume Next
    Set comp = proy.VBComponents("clsListaTablero")
    On Error GoTo 0
    If comp Is Nothing Then
        ruta = carpeta & "\clsListaTablero.cls"
        If ArchivoExiste(ruta) Then proy.VBComponents.Import ruta
    End If

    ' Clase de eventos globales
    Set comp = Nothing
    On Error Resume Next
    Set comp = proy.VBComponents("clsEventos")
    On Error GoTo 0
    If comp Is Nothing Then
        ruta = carpeta & "\clsEventos.cls"
        If ArchivoExiste(ruta) Then proy.VBComponents.Import ruta
    End If

    MsgBox "Formularios y clases creados/actualizados: frmCargar, frmAsignar, frmTablero, frmCargaManual, frmCargaCert, clsListaTablero y clsEventos." & vbCrLf & _
           "Ahora ejecute la macro InstalarLibro.", vbInformation
    Exit Sub

SinAcceso:
    MsgBox "Excel no permite crear los formularios automáticamente." & vbCrLf & vbCrLf & _
           "Opción 1: active 'Confiar en el acceso al modelo de objetos de proyectos de VBA' en" & vbCrLf & _
           "Archivo > Opciones > Centro de confianza > Configuración del Centro de confianza > Configuración de macros," & vbCrLf & _
           "y vuelva a ejecutar esta macro." & vbCrLf & vbCrLf & _
           "Opción 2: cree los formularios a mano (LEEME.txt, paso 3).", vbExclamation
End Sub
