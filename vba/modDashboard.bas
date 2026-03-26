Attribute VB_Name = "modDashboard"
Option Explicit

Public Sub AtualizarDashboard()
    On Error GoTo HandleError
    AtualizarDashboardInterno True
    Exit Sub

HandleError:
    HandleModuleError "AtualizarDashboard", "modDashboard"
End Sub

Public Sub AtualizarDashboardSemMensagem()
    On Error GoTo HandleError
    AtualizarDashboardInterno False
    Exit Sub

HandleError:
    HandleModuleError "AtualizarDashboardSemMensagem", "modDashboard"
End Sub

Public Sub AtualizarPainelCompleto()
    On Error GoTo HandleError
    RecalcularSistema True
    AtualizarDashboardInterno True
    Exit Sub

HandleError:
    HandleModuleError "AtualizarPainelCompleto", "modDashboard"
End Sub

Private Sub AtualizarDashboardInterno(ByVal exibirMensagem As Boolean)
    Dim loRec As ListObject
    Dim loPag As ListObject
    Dim loAlu As ListObject
    Dim loMat As ListObject
    Dim loKpi As ListObject
    Dim wsDash As Worksheet

    Dim totalAReceber As Double
    Dim totalRecebido As Double
    Dim totalVencido As Double
    Dim totalAPagar As Double
    Dim totalPago As Double
    Dim alunosAtivos As Long
    Dim matriculasAtivas As Long
    Dim nowStamp As Date

    Set loRec = GetTable(SH_RECEBER, TB_RECEBER)
    Set loPag = GetTable(SH_PAGAR, TB_PAGAR)
    Set loAlu = GetTable(SH_ALUNOS, TB_ALUNOS)
    Set loMat = GetTable(SH_MATRICULAS, TB_MATRICULAS)
    Set loKpi = GetTable(SH_DASHBOARD, TB_KPI)
    Set wsDash = GetWS(SH_DASHBOARD)

    CalculateReceberMetrics loRec, totalAReceber, totalRecebido, totalVencido
    CalculatePagarMetrics loPag, totalAPagar, totalPago
    alunosAtivos = CountByStatus(loAlu, "Status_Aluno", "Ativo")
    matriculasAtivas = CountByStatus(loMat, "Status_Matricula", "Ativa")

    SetKpiValue loKpi, "Total a Receber", totalAReceber, "#,##0.00"
    SetKpiValue loKpi, "Total Recebido", totalRecebido, "#,##0.00"
    SetKpiValue loKpi, "Total Vencido", totalVencido, "#,##0.00"
    SetKpiValue loKpi, "Total a Pagar", totalAPagar, "#,##0.00"
    SetKpiValue loKpi, "Total Pago", totalPago, "#,##0.00"
    SetKpiValue loKpi, "Alunos Ativos", alunosAtivos, "0"
    SetKpiValue loKpi, "Matriculas Ativas", matriculasAtivas, "0"

    nowStamp = Now
    FillLastUpdateColumn wsDash, loKpi, nowStamp

    LogSistema "modDashboard", "AtualizarDashboard", "", "Dashboard atualizado."
    If exibirMensagem Then
        MsgBox "Dashboard atualizado com sucesso.", vbInformation, APP_NAME
    End If
End Sub

Private Sub CalculateReceberMetrics(ByVal lo As ListObject, ByRef totalAReceber As Double, ByRef totalRecebido As Double, ByRef totalVencido As Double)
    Dim lr As ListRow
    Dim valorFinal As Double
    Dim valorPago As Double
    Dim saldo As Double
    Dim statusTitulo As String

    For Each lr In lo.ListRows
        valorFinal = ToNumber(GetField(lr, lo, "Valor_Final", 0), 0)
        valorPago = ToNumber(GetField(lr, lo, "Valor_Pago", 0), 0)
        saldo = WorksheetFunction.Max(0, valorFinal - valorPago)
        statusTitulo = SafeText(GetField(lr, lo, "Status_Titulo", ""))

        totalRecebido = totalRecebido + valorPago

        If StrComp(statusTitulo, "Cancelado", vbTextCompare) <> 0 Then
            totalAReceber = totalAReceber + saldo
            If StrComp(statusTitulo, "Vencido", vbTextCompare) = 0 Then
                totalVencido = totalVencido + saldo
            End If
        End If
    Next lr
End Sub

Private Sub CalculatePagarMetrics(ByVal lo As ListObject, ByRef totalAPagar As Double, ByRef totalPago As Double)
    Dim lr As ListRow
    Dim valorFinal As Double
    Dim valorPago As Double
    Dim saldo As Double
    Dim statusTitulo As String

    For Each lr In lo.ListRows
        valorFinal = ToNumber(GetField(lr, lo, "Valor_Final", 0), 0)
        valorPago = ToNumber(GetField(lr, lo, "Valor_Pago", 0), 0)
        saldo = WorksheetFunction.Max(0, valorFinal - valorPago)
        statusTitulo = SafeText(GetField(lr, lo, "Status_Titulo", ""))

        totalPago = totalPago + valorPago
        If StrComp(statusTitulo, "Cancelado", vbTextCompare) <> 0 Then
            totalAPagar = totalAPagar + saldo
        End If
    Next lr
End Sub

Private Function CountByStatus(ByVal lo As ListObject, ByVal statusHeader As String, ByVal statusTarget As String) As Long
    Dim lr As ListRow
    For Each lr In lo.ListRows
        If StrComp(SafeText(GetField(lr, lo, statusHeader, "")), statusTarget, vbTextCompare) = 0 Then
            CountByStatus = CountByStatus + 1
        End If
    Next lr
End Function

Private Sub SetKpiValue(ByVal loKpi As ListObject, ByVal indicatorName As String, ByVal valueIn As Variant, ByVal numberFormat As String)
    Dim lr As ListRow
    Dim colIndicador As Long
    Dim colValor As Long

    colIndicador = GetColIndex(loKpi, "Indicador")
    colValor = GetColIndex(loKpi, "Valor")

    For Each lr In loKpi.ListRows
        If StrComp(SafeText(lr.Range.Cells(1, colIndicador).Value), indicatorName, vbTextCompare) = 0 Then
            lr.Range.Cells(1, colValor).Value = valueIn

            If numberFormat = "#,##0.00" Then
                lr.Range.Cells(1, colValor).NumberFormat = """R$"" #,##0.00"
            Else
                lr.Range.Cells(1, colValor).NumberFormat = numberFormat
            End If
            Exit Sub
        End If
    Next lr
End Sub

Private Sub FillLastUpdateColumn(ByVal wsDash As Worksheet, ByVal loKpi As ListObject, ByVal stamp As Date)
    Dim i As Long
    Dim baseRow As Long

    baseRow = loKpi.DataBodyRange.Row

    For i = 0 To loKpi.ListRows.Count - 1
        wsDash.Cells(baseRow + i, 4).Value = stamp
        wsDash.Cells(baseRow + i, 4).NumberFormat = "dd/mm/yyyy hh:mm"
    Next i
End Sub
