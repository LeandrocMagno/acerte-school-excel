Attribute VB_Name = "modNavegacao"
Option Explicit

Public Sub AbrirMenu()
    NavigateToSheet SH_MENU
End Sub

Public Sub IrParaParametros()
    NavigateToSheet SH_PARAMETROS
End Sub

Public Sub IrParaAlunos()
    NavigateToSheet SH_ALUNOS
End Sub

Public Sub IrParaResponsaveis()
    NavigateToSheet SH_RESPONSAVEIS
End Sub

Public Sub IrParaVinculos()
    NavigateToSheet SH_VINCULOS
End Sub

Public Sub IrParaTurmas()
    NavigateToSheet SH_TURMAS
End Sub

Public Sub IrParaServicos()
    NavigateToSheet SH_SERVICOS
End Sub

Public Sub IrParaMatriculas()
    NavigateToSheet SH_MATRICULAS
End Sub

Public Sub IrParaContratos()
    NavigateToSheet SH_CONTRATOS
End Sub

Public Sub IrParaContratoItens()
    NavigateToSheet SH_CONTRATO_ITENS
End Sub

Public Sub IrParaContasReceber()
    NavigateToSheet SH_RECEBER
End Sub

Public Sub IrParaContasPagar()
    NavigateToSheet SH_PAGAR
End Sub

Public Sub IrParaComunicacao()
    NavigateToSheet SH_COMUNICACAO
End Sub

Public Sub IrParaDashboard()
    NavigateToSheet SH_DASHBOARD
End Sub

Public Sub IrParaGeracaoParcelas()
    NavigateToSheet SH_GERACAO
End Sub

Public Sub IrParaRelatoriosBase()
    NavigateToSheet SH_RELATORIOS
End Sub

Public Sub IrParaLogSistema()
    NavigateToSheet SH_LOG
End Sub

Public Sub NavegacaoRapida()
    On Error GoTo HandleError

    Dim target As String
    target = InputBox( _
        "Informe o nome exato da aba para navegar." & vbCrLf & _
        "Exemplo: 10_ContasReceber", _
        APP_NAME, _
        SH_MENU _
    )

    If Len(Trim$(target)) = 0 Then Exit Sub
    NavigateToSheet Trim$(target)
    Exit Sub

HandleError:
    HandleModuleError "NavegacaoRapida", "modNavegacao"
End Sub

Private Sub NavigateToSheet(ByVal sheetName As String)
    On Error GoTo HandleError
    ThisWorkbook.Worksheets(sheetName).Activate
    LogSistema "modNavegacao", "Navegacao", sheetName, "Aba aberta."
    Exit Sub

HandleError:
    HandleModuleError "NavigateToSheet", "modNavegacao"
End Sub
