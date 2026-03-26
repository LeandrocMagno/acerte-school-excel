const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const OUTPUT_FILE = path.resolve(
  __dirname,
  '..',
  'Sistema_Gestao_Escolar_Financeira_Fase3.xlsm'
);

const DATA_END_ROW = 2000;

const COLORS = {
  headerBg: 'FF1F4E78',
  headerFg: 'FFFFFFFF',
  titleBg: 'FF16324F',
  titleFg: 'FFFFFFFF',
  sectionBg: 'FFE8EEF7',
  sectionFg: 'FF1F4E78',
  border: 'FFD0D7E2',
};

const listDefinitions = {
  lstStatusAluno: ['Ativo', 'Inativo', 'Transferido', 'Concluido'],
  lstStatusResponsavel: ['Ativo', 'Inativo'],
  lstParentesco: [
    'Mae',
    'Pai',
    'Avo',
    'Avo',
    'Tio',
    'Tia',
    'Irmao',
    'Responsavel Legal',
    'Outro',
  ],
  lstTurno: ['Manha', 'Tarde', 'Noite', 'Integral'],
  lstStatusTurma: ['Planejada', 'Ativa', 'Encerrada'],
  lstTipoCobranca: ['Mensal', 'Anual', 'Unica', 'Avulsa'],
  lstFormaPagamento: ['PIX', 'Boleto', 'Cartao', 'Dinheiro', 'Transferencia'],
  lstStatusMatricula: [
    'Pre-Matricula',
    'Ativa',
    'Trancada',
    'Cancelada',
    'Concluida',
  ],
  lstStatusContrato: ['Ativo', 'Suspenso', 'Encerrado'],
  lstStatusTitulo: ['Em Aberto', 'Parcial', 'Pago', 'Vencido', 'Cancelado'],
  lstCanalComunicacao: ['WhatsApp', 'E-mail', 'Telefone', 'Presencial', 'App'],
  lstTipoMensagem: ['Cobranca', 'Aviso', 'Pedagogico', 'Administrativo'],
  lstStatusComunicacao: ['Pendente', 'Enviado', 'Respondido', 'Concluido'],
  lstStatusGeracao: ['Pendente', 'Gerado', 'Revisar'],
  lstTipoCategoria: ['Receita', 'Despesa'],
  lstSimNao: ['Sim', 'Nao'],
  lstSexo: ['Feminino', 'Masculino', 'Outro'],
  lstPeriodicidade: ['Mensal', 'Bimestral', 'Trimestral', 'Semestral', 'Anual', 'Unica'],
};

const domainLabels = {
  lstStatusAluno: 'Status_Aluno',
  lstStatusResponsavel: 'Status_Responsavel',
  lstParentesco: 'Parentesco',
  lstTurno: 'Turno',
  lstStatusTurma: 'Status_Turma',
  lstTipoCobranca: 'Tipo_Cobranca',
  lstFormaPagamento: 'Forma_Pagamento',
  lstStatusMatricula: 'Status_Matricula',
  lstStatusContrato: 'Status_Contrato',
  lstStatusTitulo: 'Status_Titulo',
  lstCanalComunicacao: 'Canal_Comunicacao',
  lstTipoMensagem: 'Tipo_Mensagem',
  lstStatusComunicacao: 'Status_Comunicacao',
  lstStatusGeracao: 'Status_Geracao',
  lstTipoCategoria: 'Tipo_Categoria',
  lstSimNao: 'Booleano',
  lstSexo: 'Sexo',
  lstPeriodicidade: 'Periodicidade',
};

const sheetConfigs = [
  {
    name: '02_Alunos',
    tableName: 'tbAlunos',
    headers: [
      'ID_Aluno',
      'Nome_Aluno',
      'Data_Nascimento',
      'CPF',
      'Sexo',
      'Telefone',
      'Email',
      'Endereco',
      'Cidade',
      'UF',
      'CEP',
      'Data_Ingresso',
      'Status_Aluno',
      'Observacoes',
      'Dt_Cadastro',
    ],
    widths: [14, 32, 14, 16, 14, 16, 28, 32, 20, 8, 12, 14, 16, 36, 14],
    listValidations: {
      5: 'lstSexo',
      13: 'lstStatusAluno',
    },
    dateCols: [3, 12, 15],
  },
  {
    name: '03_Responsaveis',
    tableName: 'tbResponsaveis',
    headers: [
      'ID_Responsavel',
      'Nome_Responsavel',
      'CPF_CNPJ',
      'Parentesco_Padrao',
      'Telefone_1',
      'Telefone_2',
      'Email',
      'Endereco',
      'Cidade',
      'UF',
      'Recebe_Cobranca',
      'Recebe_Comunicado',
      'Status_Responsavel',
      'Observacoes',
    ],
    widths: [16, 32, 18, 18, 16, 16, 28, 30, 20, 8, 16, 18, 18, 36],
    listValidations: {
      4: 'lstParentesco',
      11: 'lstSimNao',
      12: 'lstSimNao',
      13: 'lstStatusResponsavel',
    },
  },
  {
    name: '04_AlunoResponsavel',
    tableName: 'tbAlunoResponsavel',
    headers: [
      'ID_Vinculo',
      'ID_Aluno',
      'ID_Responsavel',
      'Parentesco',
      'Resp_Financeiro',
      'Resp_Pedagogico',
      'Contato_Principal',
      'Data_Inicio',
      'Data_Fim',
      'Ativo',
    ],
    widths: [14, 14, 16, 16, 16, 16, 16, 14, 14, 10],
    listValidations: {
      2: 'lstAlunoID',
      3: 'lstResponsavelID',
      4: 'lstParentesco',
      5: 'lstSimNao',
      6: 'lstSimNao',
      7: 'lstSimNao',
      10: 'lstSimNao',
    },
    dateCols: [8, 9],
  },
  {
    name: '05_Turmas',
    tableName: 'tbTurmas',
    headers: [
      'ID_Turma',
      'Nome_Turma',
      'Ano_Letivo',
      'Curso_Serie',
      'Turno',
      'Capacidade',
      'Professor_Referencia',
      'Data_Inicio',
      'Data_Fim',
      'Status_Turma',
      'Observacoes',
    ],
    widths: [12, 28, 12, 18, 12, 12, 26, 14, 14, 14, 32],
    listValidations: {
      5: 'lstTurno',
      10: 'lstStatusTurma',
    },
    dateCols: [8, 9],
    intCols: [3, 6],
  },
  {
    name: '06_Servicos',
    tableName: 'tbServicos',
    headers: [
      'ID_Servico',
      'Nome_Servico',
      'Tipo_Cobranca',
      'ID_Categoria',
      'Valor_Padrao',
      'Dia_Venc_Padrao',
      'Permite_Desconto',
      'Ativo',
      'Observacoes',
    ],
    widths: [14, 30, 16, 16, 14, 14, 16, 10, 36],
    listValidations: {
      3: 'lstTipoCobranca',
      4: 'lstCategoriaID',
      7: 'lstSimNao',
      8: 'lstSimNao',
    },
    currencyCols: [5],
    intCols: [6],
  },
  {
    name: '07_Matriculas',
    tableName: 'tbMatriculas',
    headers: [
      'ID_Matricula',
      'ID_Aluno',
      'ID_Turma',
      'Ano_Letivo',
      'Data_Matricula',
      'Data_Inicio_Aulas',
      'Bolsa_Pct',
      'Desconto_Fixo',
      'Dia_Vencimento',
      'Forma_Pagto_Padrao',
      'Status_Matricula',
      'Motivo_Status',
      'ID_Contrato_Ativo',
      'Observacoes',
    ],
    widths: [14, 14, 12, 12, 14, 16, 12, 14, 14, 18, 18, 28, 18, 32],
    listValidations: {
      2: 'lstAlunoID',
      3: 'lstTurmaID',
      10: 'lstFormaPagamento',
      11: 'lstStatusMatricula',
      13: 'lstContratoID',
    },
    dateCols: [5, 6],
    percentCols: [7],
    currencyCols: [8],
    intCols: [4, 9],
  },
  {
    name: '08_Contratos',
    tableName: 'tbContratos',
    headers: [
      'ID_Contrato',
      'ID_Matricula',
      'Data_Contrato',
      'Vigencia_Inicio',
      'Vigencia_Fim',
      'Qtd_Parcelas_Planejada',
      'Multa_Pct',
      'Juros_Pct_Mes',
      'Geracao_Automatica',
      'Status_Contrato',
      'Observacoes',
    ],
    widths: [14, 14, 14, 14, 14, 20, 10, 12, 18, 16, 36],
    listValidations: {
      2: 'lstMatriculaID',
      9: 'lstSimNao',
      10: 'lstStatusContrato',
    },
    dateCols: [3, 4, 5],
    percentCols: [7, 8],
    intCols: [6],
  },
  {
    name: '09_ContratoItens',
    tableName: 'tbContratoItens',
    headers: [
      'ID_ItemContrato',
      'ID_Contrato',
      'ID_Servico',
      'Descricao_Item',
      'Quantidade',
      'Valor_Unitario',
      'Desconto_Pct',
      'Desconto_Valor',
      'Periodicidade',
      'Competencia_Inicio',
      'Competencia_Fim',
      'Ativo',
    ],
    widths: [16, 14, 14, 30, 12, 14, 12, 14, 14, 14, 14, 10],
    listValidations: {
      2: 'lstContratoID',
      3: 'lstServicoID',
      9: 'lstPeriodicidade',
      12: 'lstSimNao',
    },
    dateCols: [10, 11],
    intCols: [5],
    currencyCols: [6, 8],
    percentCols: [7],
  },
  {
    name: '10_ContasReceber',
    tableName: 'tbContasReceber',
    headers: [
      'ID_Titulo_Rec',
      'ID_Contrato',
      'ID_Matricula',
      'ID_Aluno',
      'Competencia',
      'Data_Emissao',
      'Data_Vencimento',
      'ID_Categoria',
      'Descricao',
      'Valor_Original',
      'Desconto_Aplicado',
      'Acrescimo_Multa',
      'Acrescimo_Juros',
      'Valor_Final',
      'Valor_Pago',
      'Data_Pagamento',
      'Meio_Pagamento',
      'Status_Titulo',
      'Dias_Atraso',
      'Observacoes',
    ],
    widths: [14, 14, 14, 12, 12, 14, 14, 16, 30, 14, 14, 14, 14, 14, 14, 14, 16, 14, 12, 36],
    listValidations: {
      2: 'lstContratoID',
      3: 'lstMatriculaID',
      4: 'lstAlunoID',
      8: 'lstCategoriaID',
      17: 'lstFormaPagamento',
      18: 'lstStatusTitulo',
    },
    dateCols: [5, 6, 7, 16],
    currencyCols: [10, 11, 12, 13, 14, 15],
    intCols: [19],
  },
  {
    name: '11_ContasPagar',
    tableName: 'tbContasPagar',
    headers: [
      'ID_Titulo_Pag',
      'Fornecedor',
      'Documento',
      'ID_Categoria',
      'Competencia',
      'Data_Emissao',
      'Data_Vencimento',
      'Valor_Original',
      'Acrescimos',
      'Descontos',
      'Valor_Final',
      'Valor_Pago',
      'Data_Pagamento',
      'Meio_Pagamento',
      'Status_Titulo',
      'Recorrente',
      'Observacoes',
    ],
    widths: [14, 28, 18, 16, 12, 14, 14, 14, 14, 14, 14, 14, 14, 16, 14, 12, 36],
    listValidations: {
      4: 'lstCategoriaID',
      14: 'lstFormaPagamento',
      15: 'lstStatusTitulo',
      16: 'lstSimNao',
    },
    dateCols: [5, 6, 7, 13],
    currencyCols: [8, 9, 10, 11, 12],
  },
  {
    name: '12_ComunicacaoPais',
    tableName: 'tbComunicacaoPais',
    headers: [
      'ID_Comunicacao',
      'Data_Hora',
      'ID_Aluno',
      'ID_Responsavel',
      'Canal',
      'Tipo_Mensagem',
      'Assunto',
      'Mensagem_Resumo',
      'Usuario_Responsavel',
      'Exige_Retorno',
      'Data_Limite_Retorno',
      'Status_Comunicacao',
      'Proxima_Acao',
      'Observacoes',
    ],
    widths: [16, 18, 14, 16, 16, 18, 24, 40, 24, 14, 18, 20, 24, 36],
    listValidations: {
      3: 'lstAlunoID',
      4: 'lstResponsavelID',
      5: 'lstCanalComunicacao',
      6: 'lstTipoMensagem',
      10: 'lstSimNao',
      12: 'lstStatusComunicacao',
    },
    dateCols: [2, 11],
  },
  {
    name: '13_CategoriasFinanceiras',
    tableName: 'tbCategoriasFinanceiras',
    headers: ['ID_Categoria', 'Tipo', 'Grupo', 'Categoria', 'Subcategoria', 'Ativo', 'Ordem'],
    widths: [16, 12, 20, 24, 24, 10, 10],
    listValidations: {
      2: 'lstTipoCategoria',
      6: 'lstSimNao',
    },
    intCols: [7],
  },
  {
    name: '99_LogSistema',
    tableName: 'tbLogSistema',
    headers: ['Data_Hora', 'Modulo', 'Evento', 'Chave_Registro', 'Mensagem', 'Usuario'],
    widths: [18, 18, 22, 20, 48, 18],
    dateCols: [1],
  },
];

function styleHeaderRow(ws, headerCount) {
  for (let col = 1; col <= headerCount; col += 1) {
    const cell = ws.getCell(1, col);
    cell.font = { bold: true, color: { argb: COLORS.headerFg }, name: 'Calibri', size: 11 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: COLORS.border } },
      left: { style: 'thin', color: { argb: COLORS.border } },
      bottom: { style: 'thin', color: { argb: COLORS.border } },
      right: { style: 'thin', color: { argb: COLORS.border } },
    };
  }
  ws.getRow(1).height = 24;
}

function applyListValidation(ws, colIndex, listName, startRow = 2, endRow = DATA_END_ROW) {
  for (let row = startRow; row <= endRow; row += 1) {
    ws.getCell(row, colIndex).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: [`=${listName}`],
      showErrorMessage: true,
      errorStyle: 'error',
      errorTitle: 'Valor invalido',
      error: 'Selecione um valor da lista.',
    };
  }
}

function applyNumberFormatting(ws, cols = [], numFmt) {
  cols.forEach((colIndex) => {
    for (let row = 2; row <= DATA_END_ROW; row += 1) {
      ws.getCell(row, colIndex).numFmt = numFmt;
    }
  });
}

function buildDataSheet(workbook, config) {
  const ws = workbook.addWorksheet(config.name, { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.properties.defaultRowHeight = 20;
  ws.columns = config.headers.map((header, idx) => ({
    header,
    key: `c${idx + 1}`,
    width: config.widths[idx] || 16,
  }));

  ws.addTable({
    name: config.tableName,
    ref: 'A1',
    headerRow: true,
    totalsRow: false,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: config.headers.map((header) => ({ name: header })),
    rows: [new Array(config.headers.length).fill('')],
  });

  styleHeaderRow(ws, config.headers.length);
  ws.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: config.headers.length },
  };

  const tableDataRows = 300;
  for (let row = 2; row <= tableDataRows; row += 1) {
    for (let col = 1; col <= config.headers.length; col += 1) {
      ws.getCell(row, col).border = {
        top: { style: 'thin', color: { argb: 'FFE6EAF0' } },
        left: { style: 'thin', color: { argb: 'FFE6EAF0' } },
        bottom: { style: 'thin', color: { argb: 'FFE6EAF0' } },
        right: { style: 'thin', color: { argb: 'FFE6EAF0' } },
      };
      ws.getCell(row, col).alignment = { vertical: 'middle' };
    }
  }

  Object.entries(config.listValidations || {}).forEach(([colIndex, listName]) => {
    applyListValidation(ws, Number(colIndex), listName);
  });

  applyNumberFormatting(ws, config.dateCols, 'dd/mm/yyyy');
  applyNumberFormatting(ws, config.currencyCols, '"R$" #,##0.00');
  applyNumberFormatting(ws, config.percentCols, '0.00%');
  applyNumberFormatting(ws, config.intCols, '0');
}

function buildMenuSheet(workbook) {
  const ws = workbook.addWorksheet('00_Menu');
  ws.properties.defaultRowHeight = 22;
  ws.columns = [
    { width: 5 },
    { width: 38 },
    { width: 30 },
    { width: 5 },
    { width: 38 },
    { width: 30 },
  ];

  ws.mergeCells('B2:F2');
  ws.getCell('B2').value = 'Sistema de Gestao Escolar e Financeira';
  ws.getCell('B2').font = { bold: true, size: 16, color: { argb: COLORS.titleFg }, name: 'Calibri' };
  ws.getCell('B2').alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getCell('B2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
  ws.getRow(2).height = 32;

  ws.mergeCells('B3:F3');
  ws.getCell('B3').value = 'Fase 3 - Formulas, logicas e relacionamentos';
  ws.getCell('B3').font = { italic: true, color: { argb: 'FF3F4A5A' }, size: 11 };
  ws.getCell('B3').alignment = { horizontal: 'center' };

  ws.getCell('B5').value = 'Cadastros e Parametros';
  ws.getCell('E5').value = 'Operacao e Controle';
  ['B5', 'E5'].forEach((addr) => {
    const cell = ws.getCell(addr);
    cell.font = { bold: true, color: { argb: COLORS.sectionFg } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.sectionBg } };
    cell.alignment = { horizontal: 'center' };
  });

  ws.mergeCells('B5:C5');
  ws.mergeCells('E5:F5');

  const linksLeft = [
    ['01_Parametros', 'Parametros'],
    ['02_Alunos', 'Cadastro de Alunos'],
    ['03_Responsaveis', 'Cadastro de Responsaveis'],
    ['04_AlunoResponsavel', 'Vinculos Aluno x Responsavel'],
    ['05_Turmas', 'Cadastro de Turmas'],
    ['06_Servicos', 'Cadastro de Servicos'],
    ['13_CategoriasFinanceiras', 'Categorias Financeiras'],
  ];

  const linksRight = [
    ['07_Matriculas', 'Matriculas'],
    ['08_Contratos', 'Contratos'],
    ['09_ContratoItens', 'Itens de Contrato'],
    ['10_ContasReceber', 'Contas a Receber'],
    ['11_ContasPagar', 'Contas a Pagar'],
    ['12_ComunicacaoPais', 'Comunicacao com Pais'],
    ['14_Dashboard', 'Dashboard'],
    ['15_GeracaoParcelas', 'Base Geracao Parcelas'],
    ['16_Relatorios_Base', 'Base Relatorios'],
    ['99_LogSistema', 'Log do Sistema'],
  ];

  linksLeft.forEach(([sheet, label], idx) => {
    const row = 7 + idx;
    const cell = ws.getCell(`B${row}`);
    cell.value = { text: label, hyperlink: `#'${sheet}'!A1` };
    cell.font = { color: { argb: 'FF1155CC' }, underline: true };
    ws.mergeCells(`B${row}:C${row}`);
  });

  linksRight.forEach(([sheet, label], idx) => {
    const row = 7 + idx;
    const cell = ws.getCell(`E${row}`);
    cell.value = { text: label, hyperlink: `#'${sheet}'!A1` };
    cell.font = { color: { argb: 'FF1155CC' }, underline: true };
    ws.mergeCells(`E${row}:F${row}`);
  });

  ws.getCell('B18').value = 'Observacao: Fase 3 finalizada sem VBA. Automacoes VBA serao implementadas na Fase 4.';
  ws.mergeCells('B18:F18');
  ws.getCell('B18').font = { color: { argb: 'FF5B6678' }, italic: true };
}

function buildParametrosSheet(workbook) {
  const ws = workbook.addWorksheet('01_Parametros', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.properties.defaultRowHeight = 20;
  ws.columns = [
    { width: 24 },
    { width: 22 },
    { width: 24 },
    { width: 10 },
    { width: 10 },
    { width: 2 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
    { width: 18 },
  ];

  const domainRows = [];
  Object.entries(listDefinitions).forEach(([listName, values]) => {
    const domainName = domainLabels[listName] || listName;
    values.forEach((value, idx) => {
      domainRows.push([domainName, value, value, idx + 1, 'Sim']);
    });
  });

  ws.addTable({
    name: 'tbParametrosDominios',
    ref: 'A1',
    headerRow: true,
    totalsRow: false,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: [
      { name: 'Dominio' },
      { name: 'Codigo' },
      { name: 'Descricao' },
      { name: 'Ordem' },
      { name: 'Ativo' },
    ],
    rows: domainRows,
  });
  styleHeaderRow(ws, 5);

  let helperColumnIndex = 7;
  Object.entries(listDefinitions).forEach(([listName, values]) => {
    ws.getCell(1, helperColumnIndex).value = listName;
    ws.getCell(1, helperColumnIndex).font = { bold: true, color: { argb: COLORS.headerFg } };
    ws.getCell(1, helperColumnIndex).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: COLORS.headerBg },
    };
    values.forEach((value, idx) => {
      ws.getCell(2 + idx, helperColumnIndex).value = value;
    });

    const colLetter = ws.getColumn(helperColumnIndex).letter;
    workbook.definedNames.add(
      `'01_Parametros'!$${colLetter}$2:$${colLetter}$${values.length + 1}`,
      listName
    );
    ws.getColumn(helperColumnIndex).hidden = true;
    helperColumnIndex += 1;
  });

  const configStartCol = helperColumnIndex + 1;
  ws.getCell(1, configStartCol).value = 'Chave';
  ws.getCell(1, configStartCol + 1).value = 'Valor';
  ws.getCell(1, configStartCol + 2).value = 'Descricao_Chave';

  const configRows = [
    ['Moeda_Padrao', 'BRL', 'Moeda utilizada no sistema'],
    ['Ano_Letivo_Padrao', '2026', 'Ano letivo inicial para novos cadastros'],
    ['Dia_Vencimento_Padrao', '10', 'Dia de vencimento padrao de mensalidades'],
    ['Pais_Padrao', 'Brasil', 'Localizacao principal da instituicao'],
  ];

  configRows.forEach((rowData, idx) => {
    const row = 2 + idx;
    ws.getCell(row, configStartCol).value = rowData[0];
    ws.getCell(row, configStartCol + 1).value = rowData[1];
    ws.getCell(row, configStartCol + 2).value = rowData[2];
  });

  for (let col = configStartCol; col <= configStartCol + 2; col += 1) {
    const cell = ws.getCell(1, col);
    cell.font = { bold: true, color: { argb: COLORS.headerFg } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    ws.getColumn(col).width = col === configStartCol + 2 ? 36 : 24;
  }

  applyListValidation(ws, 5, 'lstSimNao', 2, Math.max(2, domainRows.length + 1));
}

function buildDashboardSheet(workbook) {
  const ws = workbook.addWorksheet('14_Dashboard');
  ws.properties.defaultRowHeight = 20;
  ws.columns = [
    { width: 4 },
    { width: 30 },
    { width: 18 },
    { width: 24 },
    { width: 24 },
    { width: 24 },
    { width: 24 },
    { width: 4 },
  ];

  ws.mergeCells('B2:G2');
  ws.getCell('B2').value = 'Dashboard Financeiro e Escolar';
  ws.getCell('B2').font = { bold: true, color: { argb: COLORS.titleFg }, size: 16 };
  ws.getCell('B2').alignment = { horizontal: 'center' };
  ws.getCell('B2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
  ws.getRow(2).height = 30;

  ws.mergeCells('B3:G3');
  ws.getCell('B3').value = 'Estrutura inicial pronta para indicadores e graficos (Fase 5)';
  ws.getCell('B3').font = { italic: true, color: { argb: 'FF4E596A' } };
  ws.getCell('B3').alignment = { horizontal: 'center' };

  const kpiRows = [
    ['Total a Receber', ''],
    ['Total Recebido', ''],
    ['Total Vencido', ''],
    ['Total a Pagar', ''],
    ['Total Pago', ''],
    ['Alunos Ativos', ''],
    ['Matriculas Ativas', ''],
  ];

  ws.addTable({
    name: 'tbDashboardKPIs',
    ref: 'B5',
    headerRow: true,
    totalsRow: false,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: [{ name: 'Indicador' }, { name: 'Valor' }],
    rows: kpiRows,
  });
  ['B5', 'C5', 'D5'].forEach((addr) => {
    ws.getCell(addr).font = { bold: true, color: { argb: COLORS.headerFg } };
    ws.getCell(addr).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } };
    ws.getCell(addr).alignment = { horizontal: 'center', vertical: 'middle' };
  });
  ws.getCell('D5').value = 'Atualizacao';

  for (let i = 0; i < kpiRows.length; i += 1) {
    ws.getCell(6 + i, 4).value = '';
  }

  const placeholders = [
    ['B14:D19', 'Grafico Receitas x Despesas'],
    ['E14:G19', 'Grafico Inadimplencia'],
    ['B21:G26', 'Grafico Categorias Financeiras'],
  ];

  placeholders.forEach(([range, label]) => {
    ws.mergeCells(range);
    const topLeft = range.split(':')[0];
    const cell = ws.getCell(topLeft);
    cell.value = `${label} (Fase 5)`;
    cell.font = { bold: true, color: { argb: COLORS.sectionFg } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F7FD' } };

    const [start, end] = range.split(':');
    const startRow = Number(start.match(/\d+/)[0]);
    const endRow = Number(end.match(/\d+/)[0]);
    const startCol = ws.getColumn(start.match(/[A-Z]+/)[0]).number;
    const endCol = ws.getColumn(end.match(/[A-Z]+/)[0]).number;
    for (let row = startRow; row <= endRow; row += 1) {
      for (let col = startCol; col <= endCol; col += 1) {
        ws.getCell(row, col).border = {
          top: { style: 'thin', color: { argb: COLORS.border } },
          left: { style: 'thin', color: { argb: COLORS.border } },
          bottom: { style: 'thin', color: { argb: COLORS.border } },
          right: { style: 'thin', color: { argb: COLORS.border } },
        };
      }
    }
  });
}

function seedCategorias(sheet) {
  const seed = [
    ['CAT_REC_MENSALIDADE', 'Receita', 'Receitas Escolares', 'Mensalidades', 'Mensalidade Regular', 'Sim', 1],
    ['CAT_REC_MATERIAL', 'Receita', 'Receitas Escolares', 'Material', 'Material Didatico', 'Sim', 2],
    ['CAT_REC_ATIVIDADE', 'Receita', 'Receitas Escolares', 'Atividades', 'Atividades Extras', 'Sim', 3],
    ['CAT_DESP_SALARIOS', 'Despesa', 'Despesas Operacionais', 'Pessoal', 'Salarios e Encargos', 'Sim', 1],
    ['CAT_DESP_ALUGUEL', 'Despesa', 'Despesas Operacionais', 'Infraestrutura', 'Aluguel', 'Sim', 2],
    ['CAT_DESP_SERVICOS', 'Despesa', 'Despesas Operacionais', 'Servicos', 'Servicos Terceirizados', 'Sim', 3],
    ['CAT_DESP_MATERIAIS', 'Despesa', 'Despesas Operacionais', 'Materiais', 'Materiais Administrativos', 'Sim', 4],
  ];
  seed.forEach((row, idx) => {
    row.forEach((value, colIdx) => {
      sheet.getCell(2 + idx, 1 + colIdx).value = value;
    });
  });
}

function addReferenceNames(workbook) {
  workbook.definedNames.add("'02_Alunos'!$A$2:$A$2000", 'lstAlunoID');
  workbook.definedNames.add("'03_Responsaveis'!$A$2:$A$2000", 'lstResponsavelID');
  workbook.definedNames.add("'05_Turmas'!$A$2:$A$2000", 'lstTurmaID');
  workbook.definedNames.add("'06_Servicos'!$A$2:$A$2000", 'lstServicoID');
  workbook.definedNames.add("'07_Matriculas'!$A$2:$A$2000", 'lstMatriculaID');
  workbook.definedNames.add("'08_Contratos'!$A$2:$A$2000", 'lstContratoID');
  workbook.definedNames.add("'13_CategoriasFinanceiras'!$A$2:$A$2000", 'lstCategoriaID');
}

function styleExtraHeader(ws, colIndex, title, width = 18) {
  const cell = ws.getCell(1, colIndex);
  cell.value = title;
  cell.font = { bold: true, color: { argb: COLORS.headerFg }, name: 'Calibri', size: 11 };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } };
  cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  cell.border = {
    top: { style: 'thin', color: { argb: COLORS.border } },
    left: { style: 'thin', color: { argb: COLORS.border } },
    bottom: { style: 'thin', color: { argb: COLORS.border } },
    right: { style: 'thin', color: { argb: COLORS.border } },
  };
  ws.getColumn(colIndex).width = width;
}

function fillFormulaColumn(ws, colIndex, formulaBuilder, numFmt = null) {
  for (let row = 2; row <= DATA_END_ROW; row += 1) {
    const cell = ws.getCell(row, colIndex);
    cell.value = { formula: formulaBuilder(row) };
    cell.alignment = { vertical: 'middle' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFE6EAF0' } },
      left: { style: 'thin', color: { argb: 'FFE6EAF0' } },
      bottom: { style: 'thin', color: { argb: 'FFE6EAF0' } },
      right: { style: 'thin', color: { argb: 'FFE6EAF0' } },
    };
    if (numFmt) {
      cell.numFmt = numFmt;
    }
  }
}

function buildGeracaoParcelasSheet(workbook) {
  const ws = workbook.addWorksheet('15_GeracaoParcelas', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const headers = [
    'ID_Contrato',
    'ID_Matricula',
    'ID_Aluno',
    'Nome_Aluno',
    'Competencia_Inicial',
    'Qtd_Parcelas',
    'Dia_Vencimento',
    'Valor_Parcela_Base',
    'Desconto_Pct',
    'Multa_Pct',
    'Juros_Pct_Mes',
    'ID_Categoria',
    'Status_Geracao',
    'Data_Ultima_Geracao',
    'Observacoes',
  ];

  const widths = [14, 14, 12, 28, 16, 14, 14, 16, 12, 10, 12, 16, 16, 18, 34];
  ws.columns = headers.map((header, idx) => ({ header, width: widths[idx] }));
  ws.properties.defaultRowHeight = 20;

  ws.addTable({
    name: 'tbGeracaoParcelas',
    ref: 'A1',
    headerRow: true,
    totalsRow: false,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: headers.map((name) => ({ name })),
    rows: [new Array(headers.length).fill('')],
  });

  styleHeaderRow(ws, headers.length);
  applyListValidation(ws, 1, 'lstContratoID');
  applyListValidation(ws, 12, 'lstCategoriaID');
  applyListValidation(ws, 13, 'lstStatusGeracao');

  applyNumberFormatting(ws, [5, 14], 'dd/mm/yyyy');
  applyNumberFormatting(ws, [8], '"R$" #,##0.00');
  applyNumberFormatting(ws, [9, 10, 11], '0.00%');
  applyNumberFormatting(ws, [6, 7], '0');

  fillFormulaColumn(
    ws,
    2,
    (row) => `IFERROR(XLOOKUP(A${row},'08_Contratos'!$A$2:$A$2000,'08_Contratos'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    ws,
    3,
    (row) => `IFERROR(XLOOKUP(B${row},'07_Matriculas'!$A$2:$A$2000,'07_Matriculas'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    ws,
    4,
    (row) => `IFERROR(XLOOKUP(C${row},'02_Alunos'!$A$2:$A$2000,'02_Alunos'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    ws,
    5,
    (row) => `IFERROR(XLOOKUP(A${row},'08_Contratos'!$A$2:$A$2000,'08_Contratos'!$D$2:$D$2000,""),"")`,
    'dd/mm/yyyy'
  );
  fillFormulaColumn(
    ws,
    6,
    (row) => `IFERROR(XLOOKUP(A${row},'08_Contratos'!$A$2:$A$2000,'08_Contratos'!$F$2:$F$2000,0),0)`,
    '0'
  );
  fillFormulaColumn(
    ws,
    7,
    (row) => `IFERROR(XLOOKUP(B${row},'07_Matriculas'!$A$2:$A$2000,'07_Matriculas'!$I$2:$I$2000,0),0)`,
    '0'
  );
  fillFormulaColumn(
    ws,
    8,
    (row) =>
      `IF(F${row}=0,"",IFERROR(XLOOKUP(A${row},'08_Contratos'!$A$2:$A$2000,'08_Contratos'!$M$2:$M$2000,0)/F${row},0))`,
    '"R$" #,##0.00'
  );
  fillFormulaColumn(
    ws,
    9,
    (row) => `IFERROR(XLOOKUP(B${row},'07_Matriculas'!$A$2:$A$2000,'07_Matriculas'!$G$2:$G$2000,0),0)`,
    '0.00%'
  );
  fillFormulaColumn(
    ws,
    10,
    (row) => `IFERROR(XLOOKUP(A${row},'08_Contratos'!$A$2:$A$2000,'08_Contratos'!$G$2:$G$2000,0),0)`,
    '0.00%'
  );
  fillFormulaColumn(
    ws,
    11,
    (row) => `IFERROR(XLOOKUP(A${row},'08_Contratos'!$A$2:$A$2000,'08_Contratos'!$H$2:$H$2000,0),0)`,
    '0.00%'
  );
}

function buildRelatoriosBaseSheet(workbook) {
  const ws = workbook.addWorksheet('16_Relatorios_Base', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const headers = [
    'Tipo',
    'ID_Titulo',
    'Data_Vencimento',
    'Data_Pagamento',
    'ID_Categoria',
    'Valor_Final',
    'Valor_Pago',
    'Saldo',
    'Status',
    'ID_Aluno',
    'Nome_Aluno',
    'AnoMes',
    'Referencia_Origem',
  ];
  const widths = [12, 16, 14, 14, 16, 14, 14, 14, 14, 12, 28, 12, 18];

  ws.columns = headers.map((header, idx) => ({ header, width: widths[idx] }));
  ws.properties.defaultRowHeight = 20;

  ws.addTable({
    name: 'tbRelatoriosBase',
    ref: 'A1',
    headerRow: true,
    totalsRow: false,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: headers.map((name) => ({ name })),
    rows: [new Array(headers.length).fill('')],
  });

  styleHeaderRow(ws, headers.length);

  for (let row = 2; row <= DATA_END_ROW; row += 1) {
    const isReceita = row <= 1001;
    const sourceRow = isReceita ? row : row - 1000;
    const origem = isReceita ? '10_ContasReceber' : '11_ContasPagar';

    ws.getCell(row, 1).value = isReceita ? 'Receita' : 'Despesa';
    ws.getCell(row, 2).value = {
      formula: `IF('${origem}'!A${sourceRow}="","",'${origem}'!A${sourceRow})`,
    };
    ws.getCell(row, 3).value = {
      formula: isReceita
        ? `IF('${origem}'!G${sourceRow}="","",'${origem}'!G${sourceRow})`
        : `IF('${origem}'!G${sourceRow}="","",'${origem}'!G${sourceRow})`,
    };
    ws.getCell(row, 4).value = {
      formula: isReceita
        ? `IF('${origem}'!P${sourceRow}="","",'${origem}'!P${sourceRow})`
        : `IF('${origem}'!M${sourceRow}="","",'${origem}'!M${sourceRow})`,
    };
    ws.getCell(row, 5).value = {
      formula: isReceita
        ? `IF('${origem}'!H${sourceRow}="","",'${origem}'!H${sourceRow})`
        : `IF('${origem}'!D${sourceRow}="","",'${origem}'!D${sourceRow})`,
    };
    ws.getCell(row, 6).value = {
      formula: isReceita
        ? `IF('${origem}'!N${sourceRow}="","",'${origem}'!N${sourceRow})`
        : `IF('${origem}'!K${sourceRow}="","",'${origem}'!K${sourceRow})`,
    };
    ws.getCell(row, 7).value = {
      formula: isReceita
        ? `IF('${origem}'!O${sourceRow}="","",'${origem}'!O${sourceRow})`
        : `IF('${origem}'!L${sourceRow}="","",'${origem}'!L${sourceRow})`,
    };
    ws.getCell(row, 8).value = { formula: `IF(F${row}="","",MAX(0,F${row}-G${row}))` };
    ws.getCell(row, 9).value = {
      formula: isReceita
        ? `IF('${origem}'!R${sourceRow}="","",'${origem}'!R${sourceRow})`
        : `IF('${origem}'!O${sourceRow}="","",'${origem}'!O${sourceRow})`,
    };
    ws.getCell(row, 10).value = {
      formula: isReceita ? `IF('${origem}'!D${sourceRow}="","",'${origem}'!D${sourceRow})` : '""',
    };
    ws.getCell(row, 11).value = {
      formula: isReceita ? `IF('${origem}'!U${sourceRow}="","",'${origem}'!U${sourceRow})` : '""',
    };
    ws.getCell(row, 12).value = {
      formula: isReceita
        ? `IF('${origem}'!X${sourceRow}="","",'${origem}'!X${sourceRow})`
        : `IF('${origem}'!R${sourceRow}="","",'${origem}'!R${sourceRow})`,
    };
    ws.getCell(row, 13).value = isReceita ? '10_ContasReceber' : '11_ContasPagar';

    for (let col = 1; col <= headers.length; col += 1) {
      ws.getCell(row, col).alignment = { vertical: 'middle' };
      ws.getCell(row, col).border = {
        top: { style: 'thin', color: { argb: 'FFE6EAF0' } },
        left: { style: 'thin', color: { argb: 'FFE6EAF0' } },
        bottom: { style: 'thin', color: { argb: 'FFE6EAF0' } },
        right: { style: 'thin', color: { argb: 'FFE6EAF0' } },
      };
    }
  }

  applyNumberFormatting(ws, [3, 4], 'dd/mm/yyyy');
  applyNumberFormatting(ws, [6, 7, 8], '"R$" #,##0.00');
}

function applyPhase3Logic(workbook) {
  const wsVinculo = workbook.getWorksheet('04_AlunoResponsavel');
  styleExtraHeader(wsVinculo, 11, 'Nome_Aluno', 28);
  styleExtraHeader(wsVinculo, 12, 'Nome_Responsavel', 28);
  styleExtraHeader(wsVinculo, 13, 'Chave_Vinculo', 24);
  fillFormulaColumn(
    wsVinculo,
    11,
    (row) => `IFERROR(XLOOKUP(B${row},'02_Alunos'!$A$2:$A$2000,'02_Alunos'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsVinculo,
    12,
    (row) =>
      `IFERROR(XLOOKUP(C${row},'03_Responsaveis'!$A$2:$A$2000,'03_Responsaveis'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsVinculo,
    13,
    (row) => `IF(OR(B${row}="",C${row}=""),"",B${row}&"|"&E${row}&"|"&J${row})`
  );

  const wsMatriculas = workbook.getWorksheet('07_Matriculas');
  styleExtraHeader(wsMatriculas, 15, 'Nome_Aluno', 28);
  styleExtraHeader(wsMatriculas, 16, 'Nome_Turma', 24);
  styleExtraHeader(wsMatriculas, 17, 'ID_Resp_Financeiro', 18);
  styleExtraHeader(wsMatriculas, 18, 'Nome_Resp_Financeiro', 28);
  fillFormulaColumn(
    wsMatriculas,
    15,
    (row) => `IFERROR(XLOOKUP(B${row},'02_Alunos'!$A$2:$A$2000,'02_Alunos'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsMatriculas,
    16,
    (row) => `IFERROR(XLOOKUP(C${row},'05_Turmas'!$A$2:$A$2000,'05_Turmas'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsMatriculas,
    17,
    (row) =>
      `IFERROR(XLOOKUP(1,('04_AlunoResponsavel'!$B$2:$B$2000=B${row})*('04_AlunoResponsavel'!$E$2:$E$2000="Sim")*('04_AlunoResponsavel'!$J$2:$J$2000="Sim"),'04_AlunoResponsavel'!$C$2:$C$2000,""),"")`
  );
  fillFormulaColumn(
    wsMatriculas,
    18,
    (row) =>
      `IFERROR(XLOOKUP(Q${row},'03_Responsaveis'!$A$2:$A$2000,'03_Responsaveis'!$B$2:$B$2000,""),"")`
  );

  const wsContratos = workbook.getWorksheet('08_Contratos');
  styleExtraHeader(wsContratos, 12, 'Parcelas_Geradas', 16);
  styleExtraHeader(wsContratos, 13, 'Valor_Previsto_Contrato', 20);
  styleExtraHeader(wsContratos, 14, 'Ultima_Competencia_Gerada', 22);
  fillFormulaColumn(
    wsContratos,
    12,
    (row) => `IF(A${row}="","",COUNTIFS('10_ContasReceber'!$B$2:$B$2000,A${row}))`,
    '0'
  );
  fillFormulaColumn(
    wsContratos,
    13,
    (row) => `IF(A${row}="","",SUMIFS('09_ContratoItens'!$N$2:$N$2000,'09_ContratoItens'!$B$2:$B$2000,A${row}))`,
    '"R$" #,##0.00'
  );
  fillFormulaColumn(
    wsContratos,
    14,
    (row) =>
      `IF(A${row}="","",IFERROR(MAXIFS('10_ContasReceber'!$E$2:$E$2000,'10_ContasReceber'!$B$2:$B$2000,A${row}),""))`,
    'dd/mm/yyyy'
  );

  const wsContratoItens = workbook.getWorksheet('09_ContratoItens');
  styleExtraHeader(wsContratoItens, 13, 'Valor_Liquido_Item', 16);
  styleExtraHeader(wsContratoItens, 14, 'Valor_Parcela_Base', 16);
  fillFormulaColumn(
    wsContratoItens,
    13,
    (row) => `IF(F${row}="","",MAX(0,(E${row}*F${row})-H${row}-(E${row}*F${row}*G${row})))`,
    '"R$" #,##0.00'
  );
  fillFormulaColumn(
    wsContratoItens,
    14,
    (row) =>
      `IF(M${row}="","",IF(I${row}="Mensal",M${row},IF(I${row}="Bimestral",M${row}/2,IF(I${row}="Trimestral",M${row}/3,IF(I${row}="Semestral",M${row}/6,IF(I${row}="Anual",M${row}/12,M${row}))))))`,
    '"R$" #,##0.00'
  );

  const wsReceber = workbook.getWorksheet('10_ContasReceber');
  fillFormulaColumn(
    wsReceber,
    14,
    (row) => `IF(J${row}="","",MAX(0,J${row}-K${row}+L${row}+M${row}))`,
    '"R$" #,##0.00'
  );
  fillFormulaColumn(
    wsReceber,
    18,
    (row) =>
      `IF(N${row}="","",IF(O${row}>=N${row},"Pago",IF(O${row}>0,"Parcial",IF(G${row}<TODAY(),"Vencido","Em Aberto"))))`
  );
  fillFormulaColumn(
    wsReceber,
    19,
    (row) => `IF(N${row}="","",IF(AND(O${row}<N${row},G${row}<TODAY()),TODAY()-G${row},0))`,
    '0'
  );
  styleExtraHeader(wsReceber, 21, 'Nome_Aluno', 28);
  styleExtraHeader(wsReceber, 22, 'ID_Resp_Financeiro', 18);
  styleExtraHeader(wsReceber, 23, 'Nome_Resp_Financeiro', 28);
  styleExtraHeader(wsReceber, 24, 'AnoMes', 12);
  fillFormulaColumn(
    wsReceber,
    21,
    (row) => `IFERROR(XLOOKUP(D${row},'02_Alunos'!$A$2:$A$2000,'02_Alunos'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsReceber,
    22,
    (row) =>
      `IFERROR(XLOOKUP(1,('04_AlunoResponsavel'!$B$2:$B$2000=D${row})*('04_AlunoResponsavel'!$E$2:$E$2000="Sim")*('04_AlunoResponsavel'!$J$2:$J$2000="Sim"),'04_AlunoResponsavel'!$C$2:$C$2000,""),"")`
  );
  fillFormulaColumn(
    wsReceber,
    23,
    (row) =>
      `IFERROR(XLOOKUP(V${row},'03_Responsaveis'!$A$2:$A$2000,'03_Responsaveis'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsReceber,
    24,
    (row) => `IF(G${row}="","",TEXT(G${row},"yyyy-mm"))`
  );

  const wsPagar = workbook.getWorksheet('11_ContasPagar');
  fillFormulaColumn(
    wsPagar,
    11,
    (row) => `IF(H${row}="","",MAX(0,H${row}+I${row}-J${row}))`,
    '"R$" #,##0.00'
  );
  fillFormulaColumn(
    wsPagar,
    15,
    (row) =>
      `IF(K${row}="","",IF(L${row}>=K${row},"Pago",IF(L${row}>0,"Parcial",IF(G${row}<TODAY(),"Vencido","Em Aberto"))))`
  );
  styleExtraHeader(wsPagar, 18, 'AnoMes', 12);
  fillFormulaColumn(
    wsPagar,
    18,
    (row) => `IF(G${row}="","",TEXT(G${row},"yyyy-mm"))`
  );

  const wsComunicacao = workbook.getWorksheet('12_ComunicacaoPais');
  styleExtraHeader(wsComunicacao, 15, 'Nome_Aluno', 28);
  styleExtraHeader(wsComunicacao, 16, 'Nome_Responsavel', 28);
  fillFormulaColumn(
    wsComunicacao,
    15,
    (row) => `IFERROR(XLOOKUP(C${row},'02_Alunos'!$A$2:$A$2000,'02_Alunos'!$B$2:$B$2000,""),"")`
  );
  fillFormulaColumn(
    wsComunicacao,
    16,
    (row) =>
      `IFERROR(XLOOKUP(D${row},'03_Responsaveis'!$A$2:$A$2000,'03_Responsaveis'!$B$2:$B$2000,""),"")`
  );
}

async function saveAsXlsm(workbook, outputFile) {
  const xlsxBuffer = await workbook.xlsx.writeBuffer();
  const zip = await JSZip.loadAsync(xlsxBuffer);
  const contentTypes = await zip.file('[Content_Types].xml').async('string');
  const macroEnabledContentTypes = contentTypes.replace(
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
  );
  zip.file('[Content_Types].xml', macroEnabledContentTypes);
  const xlsmBuffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.writeFileSync(outputFile, xlsmBuffer);
}

async function buildWorkbook() {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Codex';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.lastPrinted = new Date();

  buildMenuSheet(workbook);
  buildParametrosSheet(workbook);
  sheetConfigs
    .filter((config) => config.name !== '99_LogSistema')
    .forEach((config) => buildDataSheet(workbook, config));
  buildDashboardSheet(workbook);
  buildGeracaoParcelasSheet(workbook);
  buildRelatoriosBaseSheet(workbook);
  const logConfig = sheetConfigs.find((config) => config.name === '99_LogSistema');
  if (logConfig) {
    buildDataSheet(workbook, logConfig);
  }

  const categoriasSheet = workbook.getWorksheet('13_CategoriasFinanceiras');
  seedCategorias(categoriasSheet);
  addReferenceNames(workbook);
  applyPhase3Logic(workbook);

  const wsNames = workbook.worksheets.map((ws) => ws.name);
  const expectedOrder = [
    '00_Menu',
    '01_Parametros',
    '02_Alunos',
    '03_Responsaveis',
    '04_AlunoResponsavel',
    '05_Turmas',
    '06_Servicos',
    '07_Matriculas',
    '08_Contratos',
    '09_ContratoItens',
    '10_ContasReceber',
    '11_ContasPagar',
    '12_ComunicacaoPais',
    '13_CategoriasFinanceiras',
    '14_Dashboard',
    '15_GeracaoParcelas',
    '16_Relatorios_Base',
    '99_LogSistema',
  ];

  if (JSON.stringify(wsNames) !== JSON.stringify(expectedOrder)) {
    throw new Error('Ordem de abas inesperada durante geracao do workbook.');
  }

  await saveAsXlsm(workbook, OUTPUT_FILE);
  return OUTPUT_FILE;
}

buildWorkbook()
  .then((filePath) => {
    console.log(`Arquivo gerado com sucesso: ${filePath}`);
  })
  .catch((error) => {
    console.error('Falha na geracao do workbook:', error);
    process.exit(1);
  });
