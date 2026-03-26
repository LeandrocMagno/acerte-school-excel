Attribute VB_Name = "modCadastros"
Option Explicit

Public Sub NovoAluno()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idAluno As String

    Set lo = GetTable(SH_ALUNOS, TB_ALUNOS)
    Set lr = lo.ListRows.Add

    idAluno = GetNextId(lo, "ID_Aluno", "ALU")
    SetField lr, lo, "ID_Aluno", idAluno
    SetField lr, lo, "Data_Ingresso", Date
    SetField lr, lo, "Status_Aluno", "Ativo"
    SetField lr, lo, "Dt_Cadastro", Date

    GoToRow GetWS(SH_ALUNOS), lr, lo, "Nome_Aluno"
    LogSistema "modCadastros", "NovoAluno", idAluno, "Novo cadastro de aluno criado."
    Exit Sub

HandleError:
    HandleModuleError "NovoAluno", "modCadastros"
End Sub

Public Sub NovoResponsavel()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idResponsavel As String

    Set lo = GetTable(SH_RESPONSAVEIS, TB_RESPONSAVEIS)
    Set lr = lo.ListRows.Add

    idResponsavel = GetNextId(lo, "ID_Responsavel", "RES")
    SetField lr, lo, "ID_Responsavel", idResponsavel
    SetField lr, lo, "Recebe_Cobranca", "Sim"
    SetField lr, lo, "Recebe_Comunicado", "Sim"
    SetField lr, lo, "Status_Responsavel", "Ativo"

    GoToRow GetWS(SH_RESPONSAVEIS), lr, lo, "Nome_Responsavel"
    LogSistema "modCadastros", "NovoResponsavel", idResponsavel, "Novo cadastro de responsavel criado."
    Exit Sub

HandleError:
    HandleModuleError "NovoResponsavel", "modCadastros"
End Sub

Public Sub NovoVinculoAlunoResponsavel()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idVinculo As String

    Set lo = GetTable(SH_VINCULOS, TB_VINCULOS)
    Set lr = lo.ListRows.Add

    idVinculo = GetNextId(lo, "ID_Vinculo", "VIN")
    SetField lr, lo, "ID_Vinculo", idVinculo
    SetField lr, lo, "Resp_Financeiro", "Sim"
    SetField lr, lo, "Resp_Pedagogico", "Sim"
    SetField lr, lo, "Contato_Principal", "Sim"
    SetField lr, lo, "Data_Inicio", Date
    SetField lr, lo, "Ativo", "Sim"

    GoToRow GetWS(SH_VINCULOS), lr, lo, "ID_Aluno"
    LogSistema "modCadastros", "NovoVinculo", idVinculo, "Novo vinculo aluno-responsavel criado."
    Exit Sub

HandleError:
    HandleModuleError "NovoVinculoAlunoResponsavel", "modCadastros"
End Sub

Public Sub NovaTurma()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idTurma As String

    Set lo = GetTable(SH_TURMAS, TB_TURMAS)
    Set lr = lo.ListRows.Add

    idTurma = GetNextId(lo, "ID_Turma", "TUR")
    SetField lr, lo, "ID_Turma", idTurma
    SetField lr, lo, "Ano_Letivo", CLng(GetConfigNumber("Ano_Letivo_Padrao", Year(Date)))
    SetField lr, lo, "Turno", "Manha"
    SetField lr, lo, "Status_Turma", "Planejada"
    SetField lr, lo, "Data_Inicio", Date

    GoToRow GetWS(SH_TURMAS), lr, lo, "Nome_Turma"
    LogSistema "modCadastros", "NovaTurma", idTurma, "Nova turma criada."
    Exit Sub

HandleError:
    HandleModuleError "NovaTurma", "modCadastros"
End Sub

Public Sub NovoServico()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idServico As String

    Set lo = GetTable(SH_SERVICOS, TB_SERVICOS)
    Set lr = lo.ListRows.Add

    idServico = GetNextId(lo, "ID_Servico", "SER")
    SetField lr, lo, "ID_Servico", idServico
    SetField lr, lo, "Tipo_Cobranca", "Mensal"
    SetField lr, lo, "Valor_Padrao", 0
    SetField lr, lo, "Dia_Venc_Padrao", CLng(GetConfigNumber("Dia_Vencimento_Padrao", 10))
    SetField lr, lo, "Permite_Desconto", "Sim"
    SetField lr, lo, "Ativo", "Sim"

    GoToRow GetWS(SH_SERVICOS), lr, lo, "Nome_Servico"
    LogSistema "modCadastros", "NovoServico", idServico, "Novo servico criado."
    Exit Sub

HandleError:
    HandleModuleError "NovoServico", "modCadastros"
End Sub

Public Sub NovaCategoriaFinanceira()
    On Error GoTo HandleError

    Dim lo As ListObject
    Dim lr As ListRow
    Dim idCategoria As String

    Set lo = GetTable(SH_CATEGORIAS, TB_CATEGORIAS)
    Set lr = lo.ListRows.Add

    idCategoria = GetNextId(lo, "ID_Categoria", "CAT")
    SetField lr, lo, "ID_Categoria", idCategoria
    SetField lr, lo, "Tipo", "Receita"
    SetField lr, lo, "Grupo", "Receitas Escolares"
    SetField lr, lo, "Ativo", "Sim"
    SetField lr, lo, "Ordem", CLng(lo.ListRows.Count)

    GoToRow GetWS(SH_CATEGORIAS), lr, lo, "Categoria"
    LogSistema "modCadastros", "NovaCategoriaFinanceira", idCategoria, "Nova categoria financeira criada."
    Exit Sub

HandleError:
    HandleModuleError "NovaCategoriaFinanceira", "modCadastros"
End Sub
