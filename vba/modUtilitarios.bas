Attribute VB_Name = "modUtilitarios"
Option Explicit

Public Const APP_NAME As String = "Sistema Escolar e Financeiro"

Public Const SH_MENU As String = "00_Menu"
Public Const SH_PARAMETROS As String = "01_Parametros"
Public Const SH_ALUNOS As String = "02_Alunos"
Public Const SH_RESPONSAVEIS As String = "03_Responsaveis"
Public Const SH_VINCULOS As String = "04_AlunoResponsavel"
Public Const SH_TURMAS As String = "05_Turmas"
Public Const SH_SERVICOS As String = "06_Servicos"
Public Const SH_MATRICULAS As String = "07_Matriculas"
Public Const SH_CONTRATOS As String = "08_Contratos"
Public Const SH_CONTRATO_ITENS As String = "09_ContratoItens"
Public Const SH_RECEBER As String = "10_ContasReceber"
Public Const SH_PAGAR As String = "11_ContasPagar"
Public Const SH_COMUNICACAO As String = "12_ComunicacaoPais"
Public Const SH_CATEGORIAS As String = "13_CategoriasFinanceiras"
Public Const SH_DASHBOARD As String = "14_Dashboard"
Public Const SH_GERACAO As String = "15_GeracaoParcelas"
Public Const SH_RELATORIOS As String = "16_Relatorios_Base"
Public Const SH_LOG As String = "99_LogSistema"

Public Const TB_ALUNOS As String = "tbAlunos"
Public Const TB_RESPONSAVEIS As String = "tbResponsaveis"
Public Const TB_VINCULOS As String = "tbAlunoResponsavel"
Public Const TB_TURMAS As String = "tbTurmas"
Public Const TB_SERVICOS As String = "tbServicos"
Public Const TB_MATRICULAS As String = "tbMatriculas"
Public Const TB_CONTRATOS As String = "tbContratos"
Public Const TB_CONTRATO_ITENS As String = "tbContratoItens"
Public Const TB_RECEBER As String = "tbContasReceber"
Public Const TB_PAGAR As String = "tbContasPagar"
Public Const TB_COMUNICACAO As String = "tbComunicacaoPais"
Public Const TB_CATEGORIAS As String = "tbCategoriasFinanceiras"
Public Const TB_KPI As String = "tbDashboardKPIs"
Public Const TB_GERACAO As String = "tbGeracaoParcelas"
Public Const TB_RELATORIOS As String = "tbRelatoriosBase"
Public Const TB_LOG As String = "tbLogSistema"

Public Function GetWS(ByVal sheetName As String) As Worksheet
    On Error GoTo HandleError
    Set GetWS = ThisWorkbook.Worksheets(sheetName)
    Exit Function

HandleError:
    Err.Raise vbObjectError + 1001, "GetWS", "A aba '" & sheetName & "' nao foi encontrada."
End Function

Public Function GetTable(ByVal sheetName As String, ByVal tableName As String) As ListObject
    Dim ws As Worksheet

    On Error GoTo HandleError
    Set ws = GetWS(sheetName)
    Set GetTable = ws.ListObjects(tableName)
    Exit Function

HandleError:
    Err.Raise vbObjectError + 1002, "GetTable", "A tabela '" & tableName & "' nao foi encontrada na aba '" & sheetName & "'."
End Function

Public Function GetColIndex(ByVal lo As ListObject, ByVal headerName As String) As Long
    Dim lc As ListColumn

    For Each lc In lo.ListColumns
        If StrComp(Trim$(lc.Name), Trim$(headerName), vbTextCompare) = 0 Then
            GetColIndex = lc.Index
            Exit Function
        End If
    Next lc

    Err.Raise vbObjectError + 1003, "GetColIndex", "Coluna '" & headerName & "' nao encontrada na tabela '" & lo.Name & "'."
End Function

Public Sub SetField(ByVal lr As ListRow, ByVal lo As ListObject, ByVal headerName As String, ByVal fieldValue As Variant)
    lr.Range.Cells(1, GetColIndex(lo, headerName)).Value = fieldValue
End Sub

Public Function GetField(ByVal lr As ListRow, ByVal lo As ListObject, ByVal headerName As String, Optional ByVal defaultValue As Variant) As Variant
    Dim rawValue As Variant

    rawValue = lr.Range.Cells(1, GetColIndex(lo, headerName)).Value

    If IsError(rawValue) Then
        GetField = defaultValue
        Exit Function
    End If

    If IsEmpty(rawValue) Then
        GetField = defaultValue
        Exit Function
    End If

    If VarType(rawValue) = vbString Then
        If Len(Trim$(CStr(rawValue))) = 0 Then
            GetField = defaultValue
            Exit Function
        End If
    End If

    GetField = rawValue
End Function

Public Function ToNumber(ByVal valueIn As Variant, Optional ByVal defaultValue As Double = 0#) As Double
    On Error GoTo UseDefault

    If IsError(valueIn) Then GoTo UseDefault
    If IsEmpty(valueIn) Then GoTo UseDefault

    If VarType(valueIn) = vbString Then
        If Len(Trim$(CStr(valueIn))) = 0 Then GoTo UseDefault
    End If

    ToNumber = CDbl(valueIn)
    Exit Function

UseDefault:
    ToNumber = defaultValue
End Function

Public Function SafeText(ByVal valueIn As Variant, Optional ByVal defaultValue As String = "") As String
    If IsError(valueIn) Or IsEmpty(valueIn) Then
        SafeText = defaultValue
        Exit Function
    End If

    SafeText = Trim$(CStr(valueIn))
    If Len(SafeText) = 0 Then SafeText = defaultValue
End Function

Public Function BoolSim(ByVal valueIn As Variant) As Boolean
    BoolSim = (StrComp(SafeText(valueIn), "Sim", vbTextCompare) = 0)
End Function

Public Function FirstOfMonth(ByVal baseDate As Date) As Date
    FirstOfMonth = DateSerial(Year(baseDate), Month(baseDate), 1)
End Function

Public Function DateWithSafeDay(ByVal baseDate As Date, ByVal dayNumber As Long) As Date
    Dim lastDay As Long
    Dim safeDay As Long

    lastDay = Day(DateSerial(Year(baseDate), Month(baseDate) + 1, 0))
    safeDay = dayNumber
    If safeDay < 1 Then safeDay = 1
    If safeDay > lastDay Then safeDay = lastDay

    DateWithSafeDay = DateSerial(Year(baseDate), Month(baseDate), safeDay)
End Function

Public Function NextCompetencia(ByVal vigenciaInicio As Date, ByVal parcelaIndex As Long) As Date
    NextCompetencia = DateAdd("m", parcelaIndex - 1, FirstOfMonth(vigenciaInicio))
End Function

Public Function NormalizeYearMonth(ByVal valueIn As Variant) As String
    On Error GoTo ExitFunction

    If IsDate(valueIn) Then
        NormalizeYearMonth = Format$(CDate(valueIn), "yyyymm")
    Else
        NormalizeYearMonth = Replace$(SafeText(valueIn), "-", "")
    End If

ExitFunction:
End Function

Public Function FindRowByValue(ByVal lo As ListObject, ByVal headerName As String, ByVal targetValue As Variant) As ListRow
    Dim lr As ListRow
    Dim colIdx As Long

    colIdx = GetColIndex(lo, headerName)

    For Each lr In lo.ListRows
        If StrComp(SafeText(lr.Range.Cells(1, colIdx).Value), SafeText(targetValue), vbTextCompare) = 0 Then
            Set FindRowByValue = lr
            Exit Function
        End If
    Next lr
End Function

Public Function EnsureActiveTableRow(ByVal lo As ListObject) As ListRow
    Dim relativeRow As Long

    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    If Intersect(ActiveCell, lo.DataBodyRange) Is Nothing Then Exit Function

    relativeRow = ActiveCell.Row - lo.DataBodyRange.Row + 1
    If relativeRow < 1 Or relativeRow > lo.ListRows.Count Then Exit Function

    Set EnsureActiveTableRow = lo.ListRows(relativeRow)
End Function

Public Function GetNextId(ByVal lo As ListObject, ByVal idHeader As String, ByVal prefix As String, Optional ByVal digits As Long = 6) As String
    Dim lr As ListRow
    Dim colIdx As Long
    Dim currentId As String
    Dim suffix As String
    Dim currentNum As Long
    Dim maxNum As Long

    colIdx = GetColIndex(lo, idHeader)

    For Each lr In lo.ListRows
        currentId = SafeText(lr.Range.Cells(1, colIdx).Value)
        If Len(currentId) > Len(prefix) Then
            If StrComp(Left$(currentId, Len(prefix)), prefix, vbTextCompare) = 0 Then
                suffix = Mid$(currentId, Len(prefix) + 1)
                If IsNumeric(suffix) Then
                    currentNum = CLng(suffix)
                    If currentNum > maxNum Then maxNum = currentNum
                End If
            End If
        End If
    Next lr

    GetNextId = UCase$(prefix) & Format$(maxNum + 1, String$(digits, "0"))
End Function

Public Sub GoToRow(ByVal ws As Worksheet, ByVal lr As ListRow, ByVal lo As ListObject, ByVal headerName As String)
    ws.Activate
    lr.Range.Cells(1, GetColIndex(lo, headerName)).Select
End Sub

Public Function GetConfigValue(ByVal configKey As String, Optional ByVal defaultValue As String = "") As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowNum As Long

    Set ws = GetWS(SH_PARAMETROS)
    lastRow = ws.Cells(ws.Rows.Count, "Z").End(xlUp).Row

    For rowNum = 2 To lastRow
        If StrComp(SafeText(ws.Cells(rowNum, "Z").Value), configKey, vbTextCompare) = 0 Then
            GetConfigValue = SafeText(ws.Cells(rowNum, "AA").Value, defaultValue)
            Exit Function
        End If
    Next rowNum

    GetConfigValue = defaultValue
End Function

Public Function GetConfigNumber(ByVal configKey As String, Optional ByVal defaultValue As Double = 0#) As Double
    GetConfigNumber = ToNumber(GetConfigValue(configKey, CStr(defaultValue)), defaultValue)
End Function

Public Function ConfirmAction(ByVal messageText As String, Optional ByVal titleText As String = APP_NAME) As Boolean
    ConfirmAction = (MsgBox(messageText, vbQuestion + vbYesNo, titleText) = vbYes)
End Function

Public Sub RecalcularSistema(Optional ByVal fullRecalc As Boolean = False)
    If fullRecalc Then
        Application.CalculateFull
    Else
        Application.Calculate
    End If
End Sub

Public Sub LogSistema(ByVal modulo As String, ByVal evento As String, ByVal chaveRegistro As String, ByVal mensagem As String)
    On Error GoTo IgnoreError

    Dim lo As ListObject
    Dim lr As ListRow

    Set lo = GetTable(SH_LOG, TB_LOG)
    Set lr = lo.ListRows.Add

    SetField lr, lo, "Data_Hora", Now
    SetField lr, lo, "Modulo", modulo
    SetField lr, lo, "Evento", evento
    SetField lr, lo, "Chave_Registro", chaveRegistro
    SetField lr, lo, "Mensagem", mensagem
    SetField lr, lo, "Usuario", Environ$("USERNAME")
    Exit Sub

IgnoreError:
    ' Evita bloqueio do fluxo principal por falha de log.
End Sub

Public Sub HandleModuleError(ByVal procedureName As String, ByVal moduleName As String)
    Dim msg As String
    msg = "Erro em " & moduleName & "." & procedureName & ":" & vbCrLf & Err.Description
    MsgBox msg, vbExclamation, APP_NAME
    LogSistema moduleName, "Erro", procedureName, Err.Description
End Sub
