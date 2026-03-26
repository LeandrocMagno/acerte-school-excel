Attribute VB_Name = "modMatricula"
Option Explicit

Public Sub NovaMatricula()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idMatricula As String

    Set lo = GetTable(SH_MATRICULAS, TB_MATRICULAS)
    Set lr = lo.ListRows.Add

    idMatricula = GetNextId(lo, "ID_Matricula", "MAT")
    SetField lr, lo, "ID_Matricula", idMatricula
    SetField lr, lo, "Ano_Letivo", CLng(GetConfigNumber("Ano_Letivo_Padrao", Year(Date)))
    SetField lr, lo, "Data_Matricula", Date
    SetField lr, lo, "Data_Inicio_Aulas", Date
    SetField lr, lo, "Bolsa_Pct", 0
    SetField lr, lo, "Desconto_Fixo", 0
    SetField lr, lo, "Dia_Vencimento", CLng(GetConfigNumber("Dia_Vencimento_Padrao", 10))
    SetField lr, lo, "Forma_Pagto_Padrao", "PIX"
    SetField lr, lo, "Status_Matricula", "Pre-Matricula"

    GoToRow GetWS(SH_MATRICULAS), lr, lo, "ID_Aluno"
    LogSistema "modMatricula", "NovaMatricula", idMatricula, "Nova matricula criada."
    Exit Sub

HandleError:
    HandleModuleError "NovaMatricula", "modMatricula"
End Sub

Public Sub NovoContratoDaMatricula()
    On Error GoTo HandleError

    Dim idMatricula As String
    Dim loMat As ListObject
    Dim rowMat As ListRow
    Dim loCtr As ListObject
    Dim rowCtr As ListRow
    Dim idContrato As String
    Dim inicio As Date

    idMatricula = ResolveMatriculaIdFromContext(True)
    If Len(idMatricula) = 0 Then Exit Sub

    Set loMat = GetTable(SH_MATRICULAS, TB_MATRICULAS)
    Set rowMat = FindRowByValue(loMat, "ID_Matricula", idMatricula)
    If rowMat Is Nothing Then
        MsgBox "Matricula '" & idMatricula & "' nao encontrada.", vbExclamation, APP_NAME
        Exit Sub
    End If

    Set loCtr = GetTable(SH_CONTRATOS, TB_CONTRATOS)
    Set rowCtr = loCtr.ListRows.Add

    idContrato = GetNextId(loCtr, "ID_Contrato", "CTR")
    inicio = FirstOfMonth(Date)

    SetField rowCtr, loCtr, "ID_Contrato", idContrato
    SetField rowCtr, loCtr, "ID_Matricula", idMatricula
    SetField rowCtr, loCtr, "Data_Contrato", Date
    SetField rowCtr, loCtr, "Vigencia_Inicio", inicio
    SetField rowCtr, loCtr, "Vigencia_Fim", DateSerial(Year(inicio), Month(inicio) + 12, 0)
    SetField rowCtr, loCtr, "Qtd_Parcelas_Planejada", 12
    SetField rowCtr, loCtr, "Multa_Pct", 0.02
    SetField rowCtr, loCtr, "Juros_Pct_Mes", 0.01
    SetField rowCtr, loCtr, "Geracao_Automatica", "Sim"
    SetField rowCtr, loCtr, "Status_Contrato", "Ativo"

    SetField rowMat, loMat, "ID_Contrato_Ativo", idContrato

    GoToRow GetWS(SH_CONTRATOS), rowCtr, loCtr, "ID_Matricula"
    LogSistema "modMatricula", "NovoContrato", idContrato, "Contrato criado para matricula " & idMatricula & "."
    Exit Sub

HandleError:
    HandleModuleError "NovoContratoDaMatricula", "modMatricula"
End Sub

Public Sub NovoItemContrato()
    On Error GoTo HandleError

    Dim idContrato As String
    Dim loCtr As ListObject
    Dim rowCtr As ListRow
    Dim loItens As ListObject
    Dim rowItem As ListRow
    Dim idItem As String

    idContrato = ResolveContratoIdFromContext(True)
    If Len(idContrato) = 0 Then Exit Sub

    Set loCtr = GetTable(SH_CONTRATOS, TB_CONTRATOS)
    Set rowCtr = FindRowByValue(loCtr, "ID_Contrato", idContrato)
    If rowCtr Is Nothing Then
        MsgBox "Contrato '" & idContrato & "' nao encontrado.", vbExclamation, APP_NAME
        Exit Sub
    End If

    Set loItens = GetTable(SH_CONTRATO_ITENS, TB_CONTRATO_ITENS)
    Set rowItem = loItens.ListRows.Add

    idItem = GetNextId(loItens, "ID_ItemContrato", "ITM")
    SetField rowItem, loItens, "ID_ItemContrato", idItem
    SetField rowItem, loItens, "ID_Contrato", idContrato
    SetField rowItem, loItens, "Quantidade", 1
    SetField rowItem, loItens, "Valor_Unitario", 0
    SetField rowItem, loItens, "Desconto_Pct", 0
    SetField rowItem, loItens, "Desconto_Valor", 0
    SetField rowItem, loItens, "Periodicidade", "Mensal"
    SetField rowItem, loItens, "Ativo", "Sim"

    GoToRow GetWS(SH_CONTRATO_ITENS), rowItem, loItens, "ID_Servico"
    LogSistema "modMatricula", "NovoItemContrato", idItem, "Item criado para contrato " & idContrato & "."
    Exit Sub

HandleError:
    HandleModuleError "NovoItemContrato", "modMatricula"
End Sub

Public Sub PrepararGeracaoParcelas()
    On Error GoTo HandleError

    Dim loCtr As ListObject
    Dim loGer As ListObject
    Dim rowCtr As ListRow
    Dim rowGer As ListRow
    Dim idContrato As String
    Dim adicionados As Long

    Set loCtr = GetTable(SH_CONTRATOS, TB_CONTRATOS)
    Set loGer = GetTable(SH_GERACAO, TB_GERACAO)

    For Each rowCtr In loCtr.ListRows
        If StrComp(SafeText(GetField(rowCtr, loCtr, "Status_Contrato", "")), "Ativo", vbTextCompare) = 0 Then
            idContrato = SafeText(GetField(rowCtr, loCtr, "ID_Contrato", ""))
            If Len(idContrato) > 0 Then
                Set rowGer = FindRowByValue(loGer, "ID_Contrato", idContrato)
                If rowGer Is Nothing Then
                    Set rowGer = loGer.ListRows.Add
                    SetField rowGer, loGer, "ID_Contrato", idContrato
                    SetField rowGer, loGer, "Status_Geracao", "Pendente"
                    adicionados = adicionados + 1
                End If
            End If
        End If
    Next rowCtr

    LogSistema "modMatricula", "PrepararGeracaoParcelas", "", CStr(adicionados) & " contratos preparados."
    MsgBox CStr(adicionados) & " contrato(s) adicionado(s) na base de geracao.", vbInformation, APP_NAME
    Exit Sub

HandleError:
    HandleModuleError "PrepararGeracaoParcelas", "modMatricula"
End Sub

Public Sub ValidarMatriculasAtivas()
    On Error GoTo HandleError

    Dim loMat As ListObject
    Dim loAlu As ListObject
    Dim loTur As ListObject
    Dim loVin As ListObject
    Dim rowMat As ListRow
    Dim rowAlu As ListRow
    Dim rowTur As ListRow
    Dim rowVin As ListRow
    Dim idMat As String
    Dim idAluno As String
    Dim idTurma As String
    Dim issues As String
    Dim totalIssues As Long
    Dim hasRespFinanceiro As Boolean

    Set loMat = GetTable(SH_MATRICULAS, TB_MATRICULAS)
    Set loAlu = GetTable(SH_ALUNOS, TB_ALUNOS)
    Set loTur = GetTable(SH_TURMAS, TB_TURMAS)
    Set loVin = GetTable(SH_VINCULOS, TB_VINCULOS)

    For Each rowMat In loMat.ListRows
        If StrComp(SafeText(GetField(rowMat, loMat, "Status_Matricula", "")), "Ativa", vbTextCompare) = 0 Then
            idMat = SafeText(GetField(rowMat, loMat, "ID_Matricula", ""))
            idAluno = SafeText(GetField(rowMat, loMat, "ID_Aluno", ""))
            idTurma = SafeText(GetField(rowMat, loMat, "ID_Turma", ""))

            Set rowAlu = FindRowByValue(loAlu, "ID_Aluno", idAluno)
            If rowAlu Is Nothing Then
                AppendIssue issues, totalIssues, idMat, "Aluno nao encontrado."
            ElseIf StrComp(SafeText(GetField(rowAlu, loAlu, "Status_Aluno", "")), "Ativo", vbTextCompare) <> 0 Then
                AppendIssue issues, totalIssues, idMat, "Aluno sem status Ativo."
            End If

            Set rowTur = FindRowByValue(loTur, "ID_Turma", idTurma)
            If rowTur Is Nothing Then
                AppendIssue issues, totalIssues, idMat, "Turma nao encontrada."
            ElseIf StrComp(SafeText(GetField(rowTur, loTur, "Status_Turma", "")), "Ativa", vbTextCompare) <> 0 Then
                AppendIssue issues, totalIssues, idMat, "Turma sem status Ativa."
            End If

            hasRespFinanceiro = False
            For Each rowVin In loVin.ListRows
                If StrComp(SafeText(GetField(rowVin, loVin, "ID_Aluno", "")), idAluno, vbTextCompare) = 0 Then
                    If BoolSim(GetField(rowVin, loVin, "Resp_Financeiro", "Nao")) And BoolSim(GetField(rowVin, loVin, "Ativo", "Nao")) Then
                        hasRespFinanceiro = True
                        Exit For
                    End If
                End If
            Next rowVin

            If Not hasRespFinanceiro Then
                AppendIssue issues, totalIssues, idMat, "Sem responsavel financeiro ativo."
            End If
        End If
    Next rowMat

    If totalIssues = 0 Then
        MsgBox "Validacao concluida sem inconsistencias nas matriculas ativas.", vbInformation, APP_NAME
    Else
        MsgBox "Foram encontradas " & CStr(totalIssues) & " inconsistencias:" & vbCrLf & vbCrLf & issues, vbExclamation, APP_NAME
    End If

    LogSistema "modMatricula", "ValidarMatriculasAtivas", "", CStr(totalIssues) & " inconsistencias encontradas."
    Exit Sub

HandleError:
    HandleModuleError "ValidarMatriculasAtivas", "modMatricula"
End Sub

Private Sub AppendIssue(ByRef issues As String, ByRef totalIssues As Long, ByVal idMatricula As String, ByVal issueText As String)
    totalIssues = totalIssues + 1
    If totalIssues <= 25 Then
        issues = issues & " - " & idMatricula & ": " & issueText & vbCrLf
    End If
End Sub

Private Function ResolveMatriculaIdFromContext(Optional ByVal allowPrompt As Boolean = True) As String
    Dim lo As ListObject
    Dim lr As ListRow

    On Error GoTo ExitFunction

    Set lo = GetTable(SH_MATRICULAS, TB_MATRICULAS)
    Set lr = EnsureActiveTableRow(lo)
    If Not lr Is Nothing Then
        ResolveMatriculaIdFromContext = SafeText(GetField(lr, lo, "ID_Matricula", ""))
        Exit Function
    End If

    If allowPrompt Then
        ResolveMatriculaIdFromContext = Trim$(InputBox("Informe o ID_Matricula:", APP_NAME))
    End If

ExitFunction:
End Function

Private Function ResolveContratoIdFromContext(Optional ByVal allowPrompt As Boolean = True) As String
    Dim lo As ListObject
    Dim lr As ListRow

    On Error GoTo ExitFunction

    If ActiveSheet.Name = SH_CONTRATOS Then
        Set lo = GetTable(SH_CONTRATOS, TB_CONTRATOS)
        Set lr = EnsureActiveTableRow(lo)
        If Not lr Is Nothing Then
            ResolveContratoIdFromContext = SafeText(GetField(lr, lo, "ID_Contrato", ""))
            Exit Function
        End If
    End If

    If ActiveSheet.Name = SH_GERACAO Then
        Set lo = GetTable(SH_GERACAO, TB_GERACAO)
        Set lr = EnsureActiveTableRow(lo)
        If Not lr Is Nothing Then
            ResolveContratoIdFromContext = SafeText(GetField(lr, lo, "ID_Contrato", ""))
            Exit Function
        End If
    End If

    If allowPrompt Then
        ResolveContratoIdFromContext = Trim$(InputBox("Informe o ID_Contrato:", APP_NAME))
    End If

ExitFunction:
End Function
