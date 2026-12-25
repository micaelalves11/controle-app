/**
 * Web App - Controle Financeiro Pessoal
 * Cole este arquivo no mesmo projeto do Apps Script da planilha (como "Web.gs").
 * Não define onEdit nem sobrescreve suas funções existentes.
 */

// Deixe vazio se o script foi criado dentro da planilha (Extensões > Apps Script).
// Se for um projeto separado, cole aqui o ID da planilha (o trecho entre /d/ e /edit na URL).
const SPREADSHEET_ID = '';

const PESSOAS = ['Micael', 'Gilson', 'Nícolas', 'Karla'];
const MESES = ['janeiro', 'fevereiro', 'marco', 'abril', 'maio', 'junho',
               'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
const SUBCABECALHOS = ['contas parceladas', 'contas recorrentes', 'contas variaveis'];
const ROTULOS = ['Total Variável', 'Total Parcelado', 'Total Recorrente', 'Mensal Livre',
                 'Total Gilson', 'Total Nícolas', 'Total Karla', 'Total Família',
                 'Salário Bruto', 'Salário Líquido', 'Custo Mensal', 'Saldo'];

// Colunas da área de lançamentos: B (nome) até H (tipo)
const COL_INI = 2;
const NUM_COLS = 7;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Controle Financeiro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ===================== API chamada pela página ===================== */

// sel opcional: { ano, mes } para ver um mês anterior (somente leitura). Sem sel, carrega o mês atual.
function appLoad(sel) {
  if (sel && sel.ano !== undefined && sel.mes !== undefined) {
    const sh = abaDoMes_(Number(sel.ano), Number(sel.mes));
    if (!sh) throw new Error('Não existe aba para esse mês.');
    return estado_(sh);
  }
  try { aplicarAgendadas(); } catch (e) { /* não impede o carregamento */ }
  return estado_();
}

function estado_(shEscolhida) {
  const atual = abaAtual_();
  const sh = shEscolhida || atual;
  const somenteLeitura = sh.getSheetId() !== atual.getSheetId();
  const m = mapa_(sh);
  const p = parseAba_(sh.getName());
  const pa = parseAba_(atual.getName());
  return {
    aba: sh.getName(),
    abaAno: p.ano,
    abaMes: p.mes,
    atualNome: atual.getName(),
    atualAno: pa.ano,
    atualMes: pa.mes,
    somenteLeitura: somenteLeitura,
    meses: listarMeses_(),
    pessoas: PESSOAS,
    secoes: m.blocos.map(function (b) {
      return {
        key: b.key,
        label: b.principal + ' › ' + b.sub,
        permiteParcelas: norm_(b.sub).indexOf('parcelad') >= 0,
        recorrente: norm_(b.sub).indexOf('recorrent') >= 0,
        entradas: lerEntradas_(sh, b)
      };
    }),
    dashboard: lerDashboard_(sh, m.totalRow),
    agendadas: somenteLeitura ? [] : listarAgendadas_(m),
    pix: lerPix_(sh, m.totalRow)
  };
}

// Meses que têm aba na planilha (só os registrados)
function listarMeses_() {
  const vistos = {};
  const out = [];
  ss_().getSheets().forEach(function (sh) {
    const p = parseAba_(sh.getName());
    if (p && !vistos[p.score]) {
      vistos[p.score] = true;
      out.push({ ano: p.ano, mes: p.mes });
    }
  });
  out.sort(function (a, b) { return (b.ano * 12 + b.mes) - (a.ano * 12 + a.mes); });
  return out;
}

function appAdicionar(d) {
  return comLock_(function () {
    const sh = abaAtual_();
    const m = mapa_(sh);
    const b = m.blocos.filter(function (x) { return x.key === d.secao; })[0];
    if (!b) throw new Error('Seção não encontrada na aba atual.');

    const lanc = montarLancamento_(b, d); // valida tudo

    if (d.inicio) {
      // Agendada: "AAAA-M" (mês de 0 a 11)
      const partes = String(d.inicio).split('-');
      const ano = parseInt(partes[0], 10);
      const mes = parseInt(partes[1], 10);
      if (!isFinite(ano) || !isFinite(mes) || mes < 0 || mes > 11) throw new Error('Mês de início inválido.');
      const atual = parseAba_(sh.getName());
      if (ano * 12 + mes <= atual.score) {
        throw new Error('O mês de início precisa ser posterior a ' + sh.getName() + '.');
      }
      const id = Utilities.getUuid();
      PropertiesService.getScriptProperties().setProperty('ag:' + id, JSON.stringify({
        id: id, secao: d.secao, nome: lanc.nome, total: Number(d.total),
        responsaveis: lanc.resp, parcelas: d.parcelas === null || d.parcelas === undefined ? '' : String(d.parcelas),
        ano: ano, mes: mes
      }));
      return estado_();
    }

    gravarLancamento_(sh, m, b, lanc);
    SpreadsheetApp.flush();
    return estado_();
  });
}

// Valida os dados e calcula o que vai para a linha (nome, responsáveis, valores por pessoa, tipo)
function montarLancamento_(b, d) {
  const nome = String(d.nome || '').trim();
  if (!nome) throw new Error('Informe o nome da conta.');

  const total = Number(d.total);
  if (!isFinite(total) || total <= 0) throw new Error('Informe um valor total válido.');

  const resp = PESSOAS.filter(function (p) { return (d.responsaveis || []).indexOf(p) >= 0; });
  if (resp.length === 0) throw new Error('Escolha ao menos um responsável.');

  const permiteParcelas = norm_(b.sub).indexOf('parcelad') >= 0;
  const recorrente = norm_(b.sub).indexOf('recorrent') >= 0;

  let parcelas = 1;
  let tipo = recorrente ? 'Recorrente' : '';
  if (d.parcelas !== '' && d.parcelas !== null && d.parcelas !== undefined) {
    if (!permiteParcelas) throw new Error('Parcelas só podem ser usadas em seções "Contas Parceladas".');
    parcelas = parseInt(d.parcelas, 10);
    if (!isFinite(parcelas) || parcelas < 2 || parcelas > 120) {
      throw new Error('Parcelas deve ser um número inteiro entre 2 e 120.');
    }
    tipo = 'Parcela 1/' + parcelas;
  }

  const partes = dividir_(total / parcelas, resp.length);
  const vals = PESSOAS.map(function (p) {
    const i = resp.indexOf(p);
    return i >= 0 ? partes[i] : '';
  });
  return { nome: nome, resp: resp, vals: vals, tipo: tipo };
}

function gravarLancamento_(sh, m, b, l) {
  const linha = prepararLinha_(sh, b, m);
  sh.getRange(linha, COL_INI, 1, NUM_COLS)
    .setValues([[l.nome, textoResp_(l.resp)].concat(l.vals).concat([l.tipo])]);
}

/* ===================== Lançamentos agendados ===================== */

/**
 * Grava nas abas já criadas os lançamentos agendados para o mês delas.
 * É chamada automaticamente ao abrir a página. Para gravar já na virada do mês,
 * adicione a linha  aplicarAgendadas();  no FINAL da sua função criarProximoMes()
 * (depois que a nova aba já foi criada e renomeada).
 */
function aplicarAgendadas() {
  return comLock_(function () {
    const props = PropertiesService.getScriptProperties();
    const todas = props.getProperties();
    Object.keys(todas).forEach(function (k) {
      if (k.indexOf('ag:') !== 0) return;
      let a;
      try { a = JSON.parse(todas[k]); } catch (e) { return; }
      const sh = abaDoMes_(a.ano, a.mes);
      if (!sh) return; // a aba desse mês ainda não existe
      try {
        const m = mapa_(sh);
        const b = m.blocos.filter(function (x) { return x.key === a.secao; })[0];
        if (!b) throw new Error('A seção não existe na aba ' + sh.getName() + '.');
        gravarLancamento_(sh, m, b, montarLancamento_(b, a));
        props.deleteProperty(k);
      } catch (e) {
        a.erro = e.message;
        props.setProperty(k, JSON.stringify(a));
      }
    });
    SpreadsheetApp.flush();
  });
}

function appCancelarAgendada(d) {
  return comLock_(function () {
    PropertiesService.getScriptProperties().deleteProperty('ag:' + String(d.id));
    return estado_();
  });
}

function listarAgendadas_(m) {
  const todas = PropertiesService.getScriptProperties().getProperties();
  const out = [];
  Object.keys(todas).forEach(function (k) {
    if (k.indexOf('ag:') !== 0) return;
    let a;
    try { a = JSON.parse(todas[k]); } catch (e) { return; }
    const b = m.blocos.filter(function (x) { return x.key === a.secao; })[0];
    out.push({
      id: a.id,
      nome: a.nome,
      secao: b ? b.principal + ' › ' + b.sub : a.secao,
      total: a.total,
      parcelas: a.parcelas || '',
      responsaveis: a.responsaveis || [],
      ano: a.ano,
      mes: a.mes,
      mesLabel: NOMES_MES[a.mes] + ' de ' + a.ano,
      erro: a.erro || ''
    });
  });
  out.sort(function (x, y) { return (x.ano * 12 + x.mes) - (y.ano * 12 + y.mes); });
  return out;
}

function appEditar(d) {
  return comLock_(function () {
    const sh = abaAtual_();
    const m = mapa_(sh);
    const row = Number(d.row);
    const b = blocoDaLinha_(m, row);
    if (!b) throw new Error('Linha não encontrada. Recarregue a página.');
    confere_(sh, row, d.nomeAntigo);

    const nome = String(d.nome || '').trim();
    if (!nome) throw new Error('Informe o nome da conta.');

    const valores = PESSOAS.map(function (p) {
      const v = d.valores && d.valores[p];
      const n = (v === '' || v === null || v === undefined) ? 0 : Number(v);
      if (!isFinite(n) || n < 0) throw new Error('Valor inválido para ' + p + '.');
      return n;
    });
    const resp = PESSOAS.filter(function (p, i) { return valores[i] > 0; });
    if (resp.length === 0) throw new Error('Informe o valor de ao menos uma pessoa.');

    const saida = valores.map(function (v) { return v > 0 ? v : ''; });
    sh.getRange(row, COL_INI, 1, NUM_COLS)
      .setValues([[nome, textoResp_(resp)].concat(saida).concat([String(d.tipo || '').trim()])]);
    SpreadsheetApp.flush();
    return estado_();
  });
}

function appExcluir(d) {
  return comLock_(function () {
    const sh = abaAtual_();
    const m = mapa_(sh);
    const row = Number(d.row);
    const b = blocoDaLinha_(m, row);
    if (!b) throw new Error('Linha não encontrada. Recarregue a página.');
    confere_(sh, row, d.nomeAntigo);

    const n = b.fim - b.ini + 1;
    if (n <= 1) {
      // Último item do bloco: limpa e mantém uma linha em branco formatada
      sh.getRange(row, COL_INI, 1, NUM_COLS).clearContent();
    } else {
      if (row === b.fim) {
        // Mantém a borda inferior do bloco na linha que passa a ser a última
        sh.getRange(row, COL_INI, 1, NUM_COLS).copyTo(
          sh.getRange(row - 1, COL_INI, 1, NUM_COLS),
          SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      }
      sh.deleteRow(row);
    }
    SpreadsheetApp.flush();
    return estado_();
  });
}

/* ===================== Localização dinâmica ===================== */

function ss_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

const NOMES_MES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
                   'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];

// "Março - 2027" -> { mes: 2, ano: 2027, score }   (null se não seguir o padrão)
function parseAba_(nome) {
  const m = String(nome).match(/^\s*(.+?)\s*-\s*(\d{4})\s*$/);
  if (!m) return null;
  const mes = MESES.indexOf(norm_(m[1]));
  if (mes < 0) return null;
  const ano = parseInt(m[2], 10);
  return { mes: mes, ano: ano, score: ano * 12 + mes };
}

// Aba mais recente no padrão "[Mês] - [Ano]"
function abaAtual_() {
  let melhor = null;
  let score = -1;
  ss_().getSheets().forEach(function (sh) {
    const p = parseAba_(sh.getName());
    if (p && p.score > score) { score = p.score; melhor = sh; }
  });
  if (!melhor) throw new Error('Nenhuma aba no padrão "Mês - Ano" foi encontrada.');
  return melhor;
}

// Aba de um mês específico (mes 0-11), ou null se ainda não existe
function abaDoMes_(ano, mes) {
  const alvo = ano * 12 + mes;
  const achadas = ss_().getSheets().filter(function (sh) {
    const p = parseAba_(sh.getName());
    return p && p.score === alvo;
  });
  return achadas.length ? achadas[0] : null;
}

// Encontra os blocos (subcabeçalho + linhas de dados) lendo as células mescladas da coluna B
function mapa_(sh) {
  const ultima = sh.getLastRow();
  const colB = sh.getRange(1, COL_INI, ultima, 1).getDisplayValues();

  let totalRow = -1;
  for (let i = 0; i < colB.length; i++) {
    if (norm_(colB[i][0]) === 'total geral') { totalRow = i + 1; break; }
  }
  if (totalRow < 0) throw new Error('Não encontrei o título "Total Geral" na coluna B.');

  const headers = {};
  sh.getRange(1, COL_INI, ultima, NUM_COLS).getMergedRanges().forEach(function (r) {
    if (r.getNumRows() === 1 && r.getColumn() === COL_INI && r.getNumColumns() >= 5 && r.getRow() < totalRow) {
      headers[r.getRow()] = String(colB[r.getRow() - 1][0]).trim();
    }
  });

  return { blocos: montarBlocos_(headers, totalRow), totalRow: totalRow };
}

function montarBlocos_(headers, totalRow) {
  const linhas = Object.keys(headers).map(Number).sort(function (a, b) { return a - b; });
  const blocos = [];
  let principal = '';
  linhas.forEach(function (r, i) {
    const t = headers[r];
    if (SUBCABECALHOS.indexOf(norm_(t)) >= 0) {
      const prox = linhas[i + 1];
      blocos.push({
        key: norm_(principal) + '|' + norm_(t),
        principal: principal,
        sub: t,
        header: r,
        ini: r + 1,
        fim: prox ? prox - 1 : totalRow - 2
      });
    } else {
      principal = t;
    }
  });
  return blocos;
}

function blocoDaLinha_(m, row) {
  return m.blocos.filter(function (b) { return row >= b.ini && row <= b.fim; })[0];
}

function confere_(sh, row, nomeAntigo) {
  const atual = String(sh.getRange(row, COL_INI).getValue()).trim();
  if (atual !== String(nomeAntigo || '').trim()) {
    throw new Error('A planilha mudou desde o último carregamento. Atualize a página e tente de novo.');
  }
}

// Devolve a linha onde gravar: reaproveita linha em branco do bloco ou insere uma no fim
function prepararLinha_(sh, b, m) {
  const n = b.fim - b.ini + 1;
  if (n > 0) {
    const vals = sh.getRange(b.ini, COL_INI, n, NUM_COLS).getValues();
    for (let i = 0; i < n; i++) {
      if (linhaVazia_(vals[i])) return b.ini + i;
    }
    const ultima = b.fim;
    sh.insertRowAfter(ultima);
    const novo = ultima + 1;
    sh.getRange(ultima, COL_INI, 1, NUM_COLS).copyTo(
      sh.getRange(novo, COL_INI, 1, NUM_COLS), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    if (n >= 2) {
      // a antiga última linha volta ao formato de linha "do meio"
      sh.getRange(ultima - 1, COL_INI, 1, NUM_COLS).copyTo(
        sh.getRange(ultima, COL_INI, 1, NUM_COLS), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }
    return novo;
  }

  // Bloco sem nenhuma linha de dados: insere logo abaixo do subcabeçalho
  let modelo = -1;
  m.blocos.forEach(function (x) {
    if (modelo < 0 && x.fim >= x.ini) modelo = x.ini;
  });
  sh.insertRowAfter(b.header);
  const novo = b.header + 1;
  if (modelo > 0) {
    if (modelo > b.header) modelo += 1;
    sh.getRange(modelo, COL_INI, 1, NUM_COLS).copyTo(
      sh.getRange(novo, COL_INI, 1, NUM_COLS), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  }
  return novo;
}

function linhaVazia_(r) {
  // r = [B, C, D, E, F, G, H]
  return String(r[0]).trim() === '' && r[2] === '' && r[3] === '' && r[4] === '' && r[5] === '';
}

/* ===================== Empréstimos PIX ===================== */

// Acha as linhas de dados da tabela "Empréstimos PIX" (entre o título e a linha "Total")
function mapaPix_(sh, totalGeralRow) {
  const ult = sh.getLastRow();
  const colB = sh.getRange(totalGeralRow, COL_INI, ult - totalGeralRow + 1, 1).getDisplayValues();
  let titulo = -1;
  let fimTotal = -1;
  for (let i = 0; i < colB.length; i++) {
    const t = norm_(colB[i][0]);
    if (titulo < 0) {
      if (t === 'emprestimos pix') titulo = totalGeralRow + i;
    } else if (t === 'total') {
      fimTotal = totalGeralRow + i;
      break;
    }
  }
  if (titulo < 0 || fimTotal < 0) return null;
  // título, cabeçalho (Situação | Nome | Data | Valor), dados..., "Total"
  return { ini: titulo + 2, fim: fimTotal - 1 };
}

function lerPix_(sh, totalGeralRow) {
  const p = mapaPix_(sh, totalGeralRow);
  if (!p || p.fim < p.ini) return { itens: [], totalAberto: 0, qtdAberto: 0, ok: false };
  const n = p.fim - p.ini + 1;
  const rng = sh.getRange(p.ini, COL_INI, n, 4); // B: situação, C: nome, D: data, E: valor
  const vals = rng.getValues();
  const disp = rng.getDisplayValues();
  const tz = ss_().getSpreadsheetTimeZone();
  const itens = [];
  let total = 0;
  let qtd = 0;
  vals.forEach(function (r, i) {
    const nome = String(r[1]).trim();
    const valor = typeof r[3] === 'number' ? r[3] : null;
    if (nome === '' && valor === null) return;
    const pago = r[0] === true;
    const data = (r[2] instanceof Date) ? Utilities.formatDate(r[2], tz, 'dd/MM/yyyy') : String(disp[i][2]);
    if (!pago && valor !== null) { total += valor; qtd++; }
    itens.push({ row: p.ini + i, pago: pago, nome: nome, data: data, valor: valor });
  });
  return { itens: itens, totalAberto: Math.round(total * 100) / 100, qtdAberto: qtd, ok: true };
}

function appLancarPix(d) {
  return comLock_(function () {
    const sh = abaAtual_();
    const m = mapa_(sh);

    const nome = String(d.nome || '').trim();
    if (!nome) throw new Error('Informe o nome do beneficiado.');
    const valor = Number(d.valor);
    if (!isFinite(valor) || valor <= 0) throw new Error('Informe um valor válido.');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(d.data))) throw new Error('Informe a data.');
    const data = Utilities.parseDate(String(d.data), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');

    const p = mapaPix_(sh, m.totalRow);
    if (!p || p.fim < p.ini) throw new Error('Não encontrei a tabela "Empréstimos PIX" na aba atual.');

    const n = p.fim - p.ini + 1;
    const vals = sh.getRange(p.ini, COL_INI, n, 4).getValues();
    let linha = -1;
    for (let i = 0; i < n; i++) {
      if (String(vals[i][1]).trim() === '' && vals[i][3] === '') { linha = p.ini + i; break; }
    }

    if (linha < 0) {
      // Tabela cheia: insere uma linha DENTRO do intervalo (para as somas se ajustarem),
      // passa o conteúdo da última para a linha nova e grava o empréstimo na última.
      const ultima = p.fim;
      sh.insertRowBefore(ultima);
      sh.getRange(ultima + 1, COL_INI, 1, 4).copyTo(sh.getRange(ultima, COL_INI, 1, 4));
      linha = ultima + 1;
    }

    const fmtData = sh.getRange(p.ini, 4).getNumberFormat() || 'd/M';
    const fmtValor = sh.getRange(p.ini, 5).getNumberFormat();
    sh.getRange(linha, COL_INI, 1, 4).setValues([[false, nome, data, valor]]);
    sh.getRange(linha, 4).setNumberFormat(fmtData);
    if (fmtValor) sh.getRange(linha, 5).setNumberFormat(fmtValor);
    SpreadsheetApp.flush();
    return estado_();
  });
}

function appExcluirPix(d) {
  return comLock_(function () {
    const sh = abaAtual_();
    const m = mapa_(sh);
    const p = mapaPix_(sh, m.totalRow);
    if (!p) throw new Error('Não encontrei a tabela "Empréstimos PIX" na aba atual.');
    const row = Number(d.row);
    if (!(row >= p.ini && row <= p.fim)) throw new Error('Linha não encontrada. Atualize a página.');
    const nome = String(sh.getRange(row, 3).getValue()).trim();
    if (nome !== String(d.nomeAntigo || '').trim()) {
      throw new Error('A planilha mudou desde o último carregamento. Atualize a página e tente de novo.');
    }
    // Limpa só nome, data e valor; a caixa de seleção continua lá (desmarcada)
    sh.getRange(row, 3, 1, 3).clearContent();
    sh.getRange(row, COL_INI).setValue(false);
    SpreadsheetApp.flush();
    return estado_();
  });
}

function appMarcarPix(d) {
  return comLock_(function () {
    const sh = abaAtual_();
    const m = mapa_(sh);
    const p = mapaPix_(sh, m.totalRow);
    if (!p) throw new Error('Não encontrei a tabela "Empréstimos PIX" na aba atual.');
    const row = Number(d.row);
    if (!(row >= p.ini && row <= p.fim)) throw new Error('Linha não encontrada. Atualize a página.');
    const nome = String(sh.getRange(row, 3).getValue()).trim();
    if (nome !== String(d.nomeAntigo || '').trim()) {
      throw new Error('A planilha mudou desde o último carregamento. Atualize a página e tente de novo.');
    }
    sh.getRange(row, COL_INI).setValue(d.pago === true);
    SpreadsheetApp.flush();
    return estado_();
  });
}

/* ===================== Editar dados (salários) ===================== */

function celulaAbaixoDoRotulo_(sh, totalRow, rotulo) {
  const ultLin = sh.getLastRow();
  const ultCol = sh.getLastColumn();
  const vals = sh.getRange(totalRow, 1, ultLin - totalRow + 1, ultCol).getValues();
  const alvo = norm_(rotulo);
  for (let r = 0; r < vals.length; r++) {
    for (let c = 0; c < ultCol; c++) {
      if (norm_(vals[r][c]) === alvo) return sh.getRange(totalRow + r + 1, c + 1);
    }
  }
  return null;
}

// d: { ano, mes, bruto, liquido }  (null = não alterar). Vale para o mês atual e para meses anteriores.
function appEditarSalarios(d) {
  return comLock_(function () {
    const sh = abaDoMes_(Number(d.ano), Number(d.mes));
    if (!sh) throw new Error('Não existe aba para esse mês.');
    const m = mapa_(sh);
    const alvos = [['Salário Bruto', d.bruto], ['Salário Líquido', d.liquido]];
    const gravar = [];
    alvos.forEach(function (a) {
      if (a[1] === null || a[1] === undefined) return;
      const v = Number(a[1]);
      if (!isFinite(v) || v < 0) throw new Error('Valor inválido para ' + a[0] + '.');
      const cel = celulaAbaixoDoRotulo_(sh, m.totalRow, a[0]);
      if (!cel) throw new Error('Não encontrei o rótulo "' + a[0] + '" nessa aba.');
      gravar.push([cel, v]);
    });
    if (!gravar.length) throw new Error('Nenhuma alteração para salvar.');
    gravar.forEach(function (g) { g[0].setValue(g[1]); });
    SpreadsheetApp.flush();
    return estado_(sh);
  });
}

/* ===================== Período (de um mês até outro) ===================== */

// sel: { anoDe, mesDe, anoAte, mesAte }  (mês de 0 a 11). Só leitura.
function appPeriodo(sel) {
  const ini = Number(sel.anoDe) * 12 + Number(sel.mesDe);
  const fim = Number(sel.anoAte) * 12 + Number(sel.mesAte);
  if (!isFinite(ini) || !isFinite(fim)) throw new Error('Período inválido.');
  if (ini > fim) throw new Error('O mês inicial precisa ser anterior ou igual ao final.');

  const abas = ss_().getSheets()
    .map(function (sh) { return { sh: sh, p: parseAba_(sh.getName()) }; })
    .filter(function (x) { return x.p && x.p.score >= ini && x.p.score <= fim; })
    .sort(function (a, b) { return a.p.score - b.p.score; });
  if (!abas.length) throw new Error('Não há abas nesse período.');
  if (abas.length > 36) throw new Error('Escolha no máximo 36 meses por vez.');

  const detalhe = [];
  const ignorados = [];
  const soma = {};
  ROTULOS.forEach(function (r) { soma[r] = null; });
  let receber = [];
  const pixMap = {};
  const pixOrdem = [];

  abas.forEach(function (x) {
    const label = NOMES_MES[x.p.mes] + ' de ' + x.p.ano;
    try {
      const m = mapa_(x.sh);
      const dash = lerDashboard_(x.sh, m.totalRow);
      const secoes = m.blocos.map(function (b) {
        return { label: b.principal + ' › ' + b.sub, entradas: lerEntradas_(x.sh, b) };
      });
      const pix = lerPix_(x.sh, m.totalRow);

      detalhe.push({ ano: x.p.ano, mes: x.p.mes, label: label, valores: dash.valores, secoes: secoes });
      ROTULOS.forEach(function (r) {
        const v = dash.valores[r];
        if (typeof v === 'number') soma[r] = (soma[r] || 0) + v;
      });
      receber = dash.receber;

      // Empréstimos repetidos entre meses (os não pagos são levados adiante) contam uma vez,
      // com a situação da última aba do período em que aparecem.
      pix.itens.forEach(function (it) {
        if (it.valor === null) return;
        const k = norm_(it.nome) + '|' + it.data + '|' + it.valor;
        if (!pixMap[k]) pixOrdem.push(k);
        pixMap[k] = { nome: it.nome, data: it.data, valor: it.valor, pago: it.pago };
      });
    } catch (e) {
      ignorados.push({ label: label, erro: e.message });
    }
  });

  if (!detalhe.length) throw new Error('Não consegui ler nenhuma aba do período (' + ignorados[0].erro + ').');

  ROTULOS.forEach(function (r) { if (soma[r] !== null) soma[r] = Math.round(soma[r] * 100) / 100; });

  let totalEmprestado = 0;
  let totalAberto = 0;
  let qtdAberto = 0;
  const itens = pixOrdem.map(function (k) {
    const it = pixMap[k];
    totalEmprestado += it.valor;
    if (!it.pago) { totalAberto += it.valor; qtdAberto++; }
    return it;
  });
  const r2 = function (n) { return Math.round(n * 100) / 100; };

  return {
    periodo: true,
    de: { ano: Number(sel.anoDe), mes: Number(sel.mesDe) },
    ate: { ano: Number(sel.anoAte), mes: Number(sel.mesAte) },
    detalhe: detalhe,
    ignorados: ignorados,
    soma: soma,
    receber: receber,
    pix: {
      itens: itens,
      totalEmprestado: r2(totalEmprestado),
      totalAberto: r2(totalAberto),
      totalPago: r2(totalEmprestado - totalAberto),
      qtdAberto: qtdAberto
    }
  };
}

/* ===================== Leitura ===================== */

function lerEntradas_(sh, b) {
  const n = b.fim - b.ini + 1;
  if (n <= 0) return [];
  const vals = sh.getRange(b.ini, COL_INI, n, NUM_COLS).getValues();
  const out = [];
  vals.forEach(function (r, i) {
    if (linhaVazia_(r)) return;
    out.push({
      row: b.ini + i,
      nome: String(r[0]),
      resp: String(r[1]),
      valores: [r[2], r[3], r[4], r[5]].map(function (v) { return typeof v === 'number' ? v : null; }),
      tipo: String(r[6])
    });
  });
  return out;
}

function lerDashboard_(sh, totalRow) {
  const ultLin = sh.getLastRow();
  const ultCol = sh.getLastColumn();
  const area = sh.getRange(totalRow, 1, ultLin - totalRow + 1, ultCol);
  return parseDashboard_(area.getValues(), area.getDisplayValues(), area.getFormulas(), ultCol);
}

function parseDashboard_(vals, disp, forms, ultCol) {

  function achar(rotulo) {
    const alvo = norm_(rotulo);
    for (let r = 0; r < vals.length; r++) {
      for (let c = 0; c < ultCol; c++) {
        if (norm_(vals[r][c]) === alvo) return { r: r, c: c };
      }
    }
    return null;
  }
  // Número se der; senão o texto exibido (inclui códigos de erro como #REF!)
  function limpo(r, c) {
    const v = vals[r][c];
    if (typeof v === 'number') return v;
    const t = String(disp[r][c]).trim();
    if (t === '') return null;
    if (t.charAt(0) === '#') return t;
    const n = parseBR_(t);
    return isNaN(n) ? t : n;
  }

  const dash = {};
  ROTULOS.forEach(function (rot) {
    const p = achar(rot);
    dash[rot] = (p && vals[p.r + 1]) ? limpo(p.r + 1, p.c) : null;
  });

  const formulas = {};
  ['Salário Bruto', 'Salário Líquido'].forEach(function (rot) {
    const p = achar(rot);
    const f = (p && forms[p.r + 1]) ? String(forms[p.r + 1][p.c]) : '';
    formulas[rot] = f.charAt(0) === '=' ? f : '';
  });

  const receber = [];
  const t = achar('A Receber - Total Individual');
  if (t && vals[t.r + 1]) {
    let colTotal = -1;
    for (let c = 0; c < ultCol; c++) {
      if (norm_(vals[t.r + 1][c]) === 'total') { colTotal = c; break; }
    }
    if (colTotal >= 0) {
      for (let r = t.r + 2; r < vals.length; r++) {
        const nome = String(disp[r][t.c]).trim();
        if (nome === '' || nome.charAt(0) === '#') break;
        receber.push({ nome: nome, total: limpo(r, colTotal) });
      }
    }
  }
  return { valores: dash, receber: receber, formulas: formulas };
}

/* ===================== Utilidades ===================== */

function norm_(s) {
  return String(s === null || s === undefined ? '' : s).trim().toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

// Divide em centavos; os centavos que sobram vão para as primeiras pessoas
function dividir_(valor, n) {
  const c = Math.round(valor * 100);
  const base = Math.floor(c / n);
  const resto = c - base * n;
  const out = [];
  for (let i = 0; i < n; i++) out.push((base + (i < resto ? 1 : 0)) / 100);
  return out;
}

// Converte "R$ 1.963,57" ou "-R$ 10,00" em número
function parseBR_(s) {
  let t = String(s).replace(/[R$\s\u00a0]/g, '');
  if (t === '') return NaN;
  if (t.indexOf(',') >= 0) t = t.replace(/\./g, '').replace(',', '.');
  return Number(t);
}

function textoResp_(lista) {
  if (lista.length <= 1) return lista.join('');
  return lista.slice(0, -1).join(', ') + ' e ' + lista[lista.length - 1];
}

function comLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
