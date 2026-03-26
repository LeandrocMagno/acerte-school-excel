Attribute VB_Name = "modFinanceiro"
Option Explicit

Public Sub GerarParcelasContratoSelecionado()
    On Error GoTo HandleError

    Dim idContrato As String
    idContrato = ResolveContratoIdFromContext(True)
    If Len(idContrato) = 0 Then Exit Sub

    GerarParcelasContrato idContrato, True
    Exit Sub

HandleError:
    HandleModuleError "GerarParcelasContratoSelecionado", "modFinanceiro"
End Sub

Public Sub GerarParcelasPendentes()
    On Error GoTo HandleError

    Dim loGer As ListObject
    Dim rowGer As ListRow
    Dim idContrato As String
    Dim statusGeracao As String
    Dim totalContratos As Long
    Dim totalParcelas As Long

    Set loGer = GetTable(SH_GERACAO, TB_GERACAO)

    For Each rowGer In loGer.ListRows
        statusGeracao = SafeText(GetField(rowGer, loGer, "Status_Geracao", ""))
        If StrComp(statusGeracao, "Pendente", vbTextCompare) = 0 Or StrComp(statusGeracao, "Revisar", vbTextCompare) = 0 Then
            idContrato = SafeText(GetField(rowGer, loGer, "ID_Contrato", ""))
            If Len(idContrato) > 0 Then
                totalParcelas = totalParcelas + GerarParcelasContrato(idContrato, False)
                totalContratos = totalContratos + 1
            End If
        End If
    Next rowGer

    AtualizarDashboardSemMensagem
    MsgBox "Processo concluido." & vbCrLf & _
           "Contratos processados: " & CStr(totalContratos) & vbCrLf & _
           "Parcelas geradas: " & CStr(totalParcelas), vbInformation, APP_NAME

    LogSistema "modFinanceiro", "GerarParcelasPendentes", "", CStr(totalParcelas) & " parcelas geradas em lote."
    Exit Sub

HandleError:
    HandleModuleError "GerarParcelasPendentes", "modFinanceiro"
End Sub

Public Sub RegistrarPagamentoReceber()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idTitulo As String
    Dim valorFinal As Double
    Dim valorPagoAtual As Double
    Dim valorEntrada As Double
    Dim novoPago As Double
    Dim saldoAtual As Double
    Dim entradaTexto As String

    Set lo = GetTable(SH_RECEBER, TB_RECEBER)
    Set lr = EnsureActiveTableRow(lo)

    If lr Is Nothing Then
        idTitulo = Trim$(InputBox("Informe o ID_Titulo_Rec:", APP_NAME))
        If Len(idTitulo) = 0 Then Exit Sub
        Set lr = FindRowByValue(lo, "ID_Titulo_Rec", idTitulo)
        If lr Is Nothing Then
            MsgBox "Titulo nao encontrado.", vbExclamation, APP_NAME
            Exit Sub
        End If
    End If

    valorFinal = ToNumber(GetField(lr, lo, "Valor_Final", 0))
    valorPagoAtual = ToNumber(GetField(lr, lo, "Valor_Pago", 0))
    saldoAtual = WorksheetFunction.Max(0, valorFinal - valorPagoAtual)

    entradaTexto = InputBox( _
        "Saldo atual: R$ " & Format$(saldoAtual, "#,##0.00") & vbCrLf & _
        "Informe o valor recebido agora:", _
        APP_NAME, _
        Format$(saldoAtual, "0.00") _
    )
    If Len(Trim$(entradaTexto)) = 0 Then Exit Sub

    valorEntrada = ToNumber(entradaTexto, -1)
    If valorEntrada < 0 Then
        MsgBox "Valor invalido.", vbExclamation, APP_NAME
        Exit Sub
    End If

    novoPago = valorPagoAtual + valorEntrada
    SetField lr, lo, "Valor_Pago", novoPago
    If novoPago > 0 Then SetField lr, lo, "Data_Pagamento", Date
    If Len(SafeText(GetField(lr, lo, "Meio_Pagamento", ""))) = 0 Then SetField lr, lo, "Meio_Pagamento", "PIX"

    RecalcularSistema False
    AtualizarDashboardSemMensagem

    MsgBox "Pagamento registrado com sucesso." & vbCrLf & _
           "Saldo restante: R$ " & Format$(WorksheetFunction.Max(0, valorFinal - novoPago), "#,##0.00"), vbInformation, APP_NAME

    LogSistema "modFinanceiro", "RegistrarPagamentoReceber", SafeText(GetField(lr, lo, "ID_Titulo_Rec", "")), "Pagamento registrado."
    Exit Sub

HandleError:
    HandleModuleError "RegistrarPagamentoReceber", "modFinanceiro"
End Sub

Public Sub RegistrarPagamentoPagar()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idTitulo As String
    Dim valorFinal As Double
    Dim valorPagoAtual As Double
    Dim valorEntrada As Double
    Dim novoPago As Double
    Dim saldoAtual As Double
    Dim entradaTexto As String

    Set lo = GetTable(SH_PAGAR, TB_PAGAR)
    Set lr = EnsureActiveTableRow(lo)

    If lr Is Nothing Then
        idTitulo = Trim$(InputBox("Informe o ID_Titulo_Pag:", APP_NAME))
        If Len(idTitulo) = 0 Then Exit Sub
        Set lr = FindRowByValue(lo, "ID_Titulo_Pag", idTitulo)
        If lr Is Nothing Then
            MsgBox "Titulo nao encontrado.", vbExclamation, APP_NAME
            Exit Sub
        End If
    End If

    valorFinal = ToNumber(GetField(lr, lo, "Valor_Final", 0))
    valorPagoAtual = ToNumber(GetField(lr, lo, "Valor_Pago", 0))
    saldoAtual = WorksheetFunction.Max(0, valorFinal - valorPagoAtual)

    entradaTexto = InputBox( _
        "Saldo atual: R$ " & Format$(saldoAtual, "#,##0.00") & vbCrLf & _
        "Informe o valor pago agora:", _
        APP_NAME, _
        Format$(saldoAtual, "0.00") _
    )
    If Len(Trim$(entradaTexto)) = 0 Then Exit Sub

    valorEntrada = ToNumber(entradaTexto, -1)
    If valorEntrada < 0 Then
        MsgBox "Valor invalido.", vbExclamation, APP_NAME
        Exit Sub
    End If

    novoPago = valorPagoAtual + valorEntrada
    SetField lr, lo, "Valor_Pago", novoPago
    If novoPago > 0 Then SetField lr, lo, "Data_Pagamento", Date
    If Len(SafeText(GetField(lr, lo, "Meio_Pagamento", ""))) = 0 Then SetField lr, lo, "Meio_Pagamento", "PIX"

    RecalcularSistema False
    AtualizarDashboardSemMensagem

    MsgBox "Pagamento registrado com sucesso." & vbCrLf & _
           "Saldo restante: R$ " & Format$(WorksheetFunction.Max(0, valorFinal - novoPago), "#,##0.00"), vbInformation, APP_NAME

    LogSistema "modFinanceiro", "RegistrarPagamentoPagar", SafeText(GetField(lr, lo, "ID_Titulo_Pag", "")), "Pagamento registrado."
    Exit Sub

HandleError:
    HandleModuleError "RegistrarPagamentoPagar", "modFinanceiro"
End Sub

Public Sub NovoLancamentoContaPagar()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idTitulo As String

    Set lo = GetTable(SH_PAGAR, TB_PAGAR)
    Set lr = lo.ListRows.Add

    idTitulo = GetNextId(lo, "ID_Titulo_Pag", "PAG")
    SetField lr, lo, "ID_Titulo_Pag", idTitulo
    SetField lr, lo, "Competencia", FirstOfMonth(Date)
    SetField lr, lo, "Data_Emissao", Date
    SetField lr, lo, "Data_Vencimento", Date + 7
    SetField lr, lo, "Valor_Original", 0
    SetField lr, lo, "Acrescimos", 0
    SetField lr, lo, "Descontos", 0
    SetField lr, lo, "Valor_Pago", 0
    SetField lr, lo, "Recorrente", "Nao"

    GoToRow GetWS(SH_PAGAR), lr, lo, "Fornecedor"
    LogSistema "modFinanceiro", "NovoLancamentoContaPagar", idTitulo, "Conta a pagar criada."
    Exit Sub

HandleError:
    HandleModuleError "NovoLancamentoContaPagar", "modFinanceiro"
End Sub

Public Sub RecalcularFinanceiro()
    On Error GoTo HandleError
    RecalcularSistema True
    AtualizarDashboardSemMensagem
    MsgBox "Calculos financeiros atualizados.", vbInformation, APP_NAME
    Exit Sub

HandleError:
    HandleModuleError "RecalcularFinanceiro", "modFinanceiro"
End Sub

Private Function GerarParcelasContrato(ByVal idContrato As String, ByVal exibirResumo As Boolean) As Long
    On Error GoTo HandleError

    Dim loCtr As ListObject
    Dim loMat As ListObject
    Dim loItens As ListObject
    Dim loSrv As ListObject
    Dim loRec As ListObject
    Dim loGer As ListObject

    Dim rowCtr As ListRow
    Dim rowMat As ListRow
    Dim rowGer As ListRow
    Dim rowRec As ListRow

    Dim statusContrato As String
    Dim idMatricula As String
    Dim idAluno As String
    Dim qtdParcelas As Long
    Dim i As Long
    Dim createdCount As Long
    Dim skippedCount As Long
    Dim baseValorParcela As Double
    Dim descontoPct As Double
    Dim descontoFixo As Double
    Dim descontoAplicado As Double
    Dim vigenciaInicio As Date
    Dim competencia As Date
    Dim dataVencimento As Date
    Dim diaVencimento As Long
    Dim categoriaId As String
    Dim formaPagamento As String
    Dim tituloId As String
    Dim resumo As String

    Set loCtr = GetTable(SH_CONTRATOS, TB_CONTRATOS)
    Set loMat = GetTable(SH_MATRICULAS, TB_MATRICULAS)
    Set loItens = GetTable(SH_CONTRATO_ITENS, TB_CONTRATO_ITENS)
    Set loSrv = GetTable(SH_SERVICOS, TB_SERVICOS)
    Set loRec = GetTable(SH_RECEBER, TB_RECEBER)
    Set loGer = GetTable(SH_GERACAO, TB_GERACAO)

    Set rowCtr = FindRowByValue(loCtr, "ID_Contrato", idContrato)
    If rowCtr Is Nothing Then
        MsgBox "Contrato '" & idContrato & "' nao encontrado.", vbExclamation, APP_NAME
        Exit Function
    End If

    statusContrato = SafeText(GetField(rowCtr, loCtr, "Status_Contrato", ""))
    If StrComp(statusContrato, "Ativo", vbTextCompare) <> 0 Then
        MsgBox "Contrato '" & idContrato & "' nao esta com status Ativo.", vbExclamation, APP_NAME
        Exit Function
    End If

    idMatricula = SafeText(GetField(rowCtr, loCtr, "ID_Matricula", ""))
    Set rowMat = FindRowByValue(loMat, "ID_Matricula", idMatricula)
    If rowMat Is Nothing Then
        MsgBox "Matricula vinculada ao contrato nao foi encontrada.", vbExclamation, APP_NAME
        Exit Function
    End If

    idAluno = SafeText(GetField(rowMat, loMat, "ID_Aluno", ""))
    qtdParcelas = CLng(ToNumber(GetField(rowCtr, loCtr, "Qtd_Parcelas_Planejada", 0), 0))
    If qtdParcelas <= 0 Then qtdParcelas = 1

    If IsDate(GetField(rowCtr, loCtr, "Vigencia_Inicio", Date)) Then
        vigenciaInicio = CDate(GetField(rowCtr, loCtr, "Vigencia_Inicio", Date))
    Else
        vigenciaInicio = FirstOfMonth(Date)
    End If

    diaVencimento = CLng(ToNumber(GetField(rowMat, loMat, "Dia_Vencimento", GetConfigNumber("Dia_Vencimento_Padrao", 10)), 10))
    descontoPct = ToNumber(GetField(rowMat, loMat, "Bolsa_Pct", 0), 0)
    descontoFixo = ToNumber(GetField(rowMat, loMat, "Desconto_Fixo", 0), 0)
    formaPagamento = SafeText(GetField(rowMat, loMat, "Forma_Pagto_Padrao", "PIX"), "PIX")

    baseValorParcela = SumValorParcelaContrato(idContrato, loItens)
    If baseValorParcela <= 0 Then
        MsgBox "Contrato sem valor base para geracao de parcelas." & vbCrLf & _
               "Revise os itens em '" & SH_CONTRATO_ITENS & "'.", vbExclamation, APP_NAME
        Exit Function
    End If

    categoriaId = GetCategoriaPrincipalContrato(idContrato, loItens, loSrv)
    If Len(categoriaId) = 0 Then categoriaId = "CAT_REC_MENSALIDADE"

    For i = 1 To qtdParcelas
        competencia = NextCompetencia(vigenciaInicio, i)

        If CompetenciaJaGerada(loRec, idContrato, competencia) Then
            skippedCount = skippedCount + 1
        Else
            Set rowRec = loRec.ListRows.Add
            tituloId = GetNextId(loRec, "ID_Titulo_Rec", "REC")

            dataVencimento = DateWithSafeDay(competencia, diaVencimento)
            descontoAplicado = WorksheetFunction.Max(0, (baseValorParcela * descontoPct) + descontoFixo)

            SetField rowRec, loRec, "ID_Titulo_Rec", tituloId
            SetField rowRec, loRec, "ID_Contrato", idContrato
            SetField rowRec, loRec, "ID_Matricula", idMatricula
            SetField rowRec, loRec, "ID_Aluno", idAluno
            SetField rowRec, loRec, "Competencia", competencia
            SetField rowRec, loRec, "Data_Emissao", Date
            SetField rowRec, loRec, "Data_Vencimento", dataVencimento
            SetField rowRec, loRec, "ID_Categoria", categoriaId
            SetField rowRec, loRec, "Descricao", "Parcela " & Format$(i, "00") & "/" & Format$(qtdParcelas, "00") & " - Contrato " & idContrato
            SetField rowRec, loRec, "Valor_Original", Round(baseValorParcela, 2)
            SetField rowRec, loRec, "Desconto_Aplicado", Round(descontoAplicado, 2)
            SetField rowRec, loRec, "Acrescimo_Multa", 0
            SetField rowRec, loRec, "Acrescimo_Juros", 0
            SetField rowRec, loRec, "Valor_Pago", 0
            SetField rowRec, loRec, "Meio_Pagamento", formaPagamento
            SetField rowRec, loRec, "Observacoes", "Gerado automaticamente em " & Format$(Now, "dd/mm/yyyy hh:nn")

            createdCount = createdCount + 1
        End If
    Next i

    Set rowGer = FindRowByValue(loGer, "ID_Contrato", idContrato)
    If Not rowGer Is Nothing Then
        SetField rowGer, loGer, "Data_Ultima_Geracao", Now
        If createdCount > 0 Then
            SetField rowGer, loGer, "Status_Geracao", "Gerado"
            SetField rowGer, loGer, "Observacoes", CStr(createdCount) & " parcela(s) gerada(s)."
        Else
            SetField rowGer, loGer, "Status_Geracao", "Revisar"
            SetField rowGer, loGer, "Observacoes", "Nenhuma parcela nova criada (competencias ja existentes)."
        End If
    End If

    RecalcularSistema False
    AtualizarDashboardSemMensagem

    resumo = "Contrato: " & idContrato & vbCrLf & _
             "Parcelas geradas: " & CStr(createdCount) & vbCrLf & _
             "Parcelas ignoradas (ja existentes): " & CStr(skippedCount)

    If exibirResumo Then MsgBox resumo, vbInformation, APP_NAME
    LogSistema "modFinanceiro", "GerarParcelasContrato", idContrato, resumo

    GerarParcelasContrato = createdCount
    Exit Function

HandleError:
    HandleModuleError "GerarParcelasContrato", "modFinanceiro"
End Function

Private Function SumValorParcelaContrato(ByVal idContrato As String, ByVal loItens As ListObject) As Double
    Dim lr As ListRow
    Dim ativo As String
    Dim valorBase As Double
    Dim valorLiquido As Double

    For Each lr In loItens.ListRows
        If StrComp(SafeText(GetField(lr, loItens, "ID_Contrato", "")), idContrato, vbTextCompare) = 0 Then
            ativo = SafeText(GetField(lr, loItens, "Ativo", "Sim"), "Sim")
            If StrComp(ativo, "Sim", vbTextCompare) = 0 Then
                valorBase = ToNumber(GetField(lr, loItens, "Valor_Parcela_Base", 0), 0)
                valorLiquido = ToNumber(GetField(lr, loItens, "Valor_Liquido_Item", 0), 0)
                If valorBase > 0 Then
                    SumValorParcelaContrato = SumValorParcelaContrato + valorBase
                Else
                    SumValorParcelaContrato = SumValorParcelaContrato + valorLiquido
                End If
            End If
        End If
    Next lr
End Function

Private Function GetCategoriaPrincipalContrato(ByVal idContrato As String, ByVal loItens As ListObject, ByVal loServicos As ListObject) As String
    Dim lrItem As ListRow
    Dim lrSrv As ListRow
    Dim idServico As String

    For Each lrItem In loItens.ListRows
        If StrComp(SafeText(GetField(lrItem, loItens, "ID_Contrato", "")), idContrato, vbTextCompare) = 0 Then
            If BoolSim(GetField(lrItem, loItens, "Ativo", "Sim")) Then
                idServico = SafeText(GetField(lrItem, loItens, "ID_Servico", ""))
                If Len(idServico) > 0 Then
                    Set lrSrv = FindRowByValue(loServicos, "ID_Servico", idServico)
                    If Not lrSrv Is Nothing Then
                        GetCategoriaPrincipalContrato = SafeText(GetField(lrSrv, loServicos, "ID_Categoria", ""))
                        If Len(GetCategoriaPrincipalContrato) > 0 Then Exit Function
                    End If
                End If
            End If
        End If
    Next lrItem
End Function

Private Function CompetenciaJaGerada(ByVal loRec As ListObject, ByVal idContrato As String, ByVal competencia As Date) As Boolean
    Dim lr As ListRow
    Dim ymTarget As String
    Dim ymCurrent As String

    ymTarget = Format$(competencia, "yyyymm")

    For Each lr In loRec.ListRows
        If StrComp(SafeText(GetField(lr, loRec, "ID_Contrato", "")), idContrato, vbTextCompare) = 0 Then
            ymCurrent = NormalizeYearMonth(GetField(lr, loRec, "Competencia", ""))
            If StrComp(ymCurrent, ymTarget, vbTextCompare) = 0 Then
                CompetenciaJaGerada = True
                Exit Function
            End If
        End If
    Next lr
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

    If ActiveSheet.Name = SH_RECEBER Then
        Set lo = GetTable(SH_RECEBER, TB_RECEBER)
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
