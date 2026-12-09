/**
 * Controle Financeiro: sincronização com o Santander via Open Finance (MeuPluggy),
 * categorização automática e alertas por e-mail.
 *
 * Instalação: na planilha, Extensões > Apps Script, apague o conteúdo do arquivo
 * Código.gs, cole este arquivo inteiro e salve. Depois recarregue a planilha e use
 * o menu "Controle Financeiro".
 *
 * As credenciais do Pluggy ficam nas propriedades do usuário (PropertiesService),
 * nunca na planilha.
 */

const TZ = 'America/Sao_Paulo';
const API = 'https://api.pluggy.ai';
const ABA = {
  LANC: 'Lançamentos',
  CAT: 'Categorias',
  REG: 'Regras',
  PARC: 'Parcelas',
  CFG: 'Config',
};
// Posições das células da aba Config (coluna B).
const CFG = {
  SALARIO: 'B3',
  EMAIL: 'B5',
  AVISO1: 'B6',
  AVISO2: 'B7',
  DIAS_HIST: 'B8',
  INVERTER_CARTAO: 'B9',
  RESUMO_SEMANAL: 'B13',
  FECHAMENTO_MENSAL: 'B14',
  ULTIMA_SINC: 'B16',
  RESULTADO_SINC: 'B17',
};
// Colunas A:I da aba Lançamentos escritas pelo script. J:M são fórmulas.
const COLS_ESCRITAS = 9;
const DIAS_SOBREPOSICAO = 10; // busca de novo os últimos dias para pegar lançamentos tardios

// ---------------------------------------------------------------- Menu

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Controle Financeiro')
    .addItem('Sincronizar agora', 'sincronizar')
    .addItem('Recategorizar "Sem categoria"', 'recategorizar')
    .addItem('Buscar lançamentos parecidos', 'buscarParecidos')
    .addItem('Aplicar sugestões marcadas', 'aplicarSugestoes')
    .addItem('Enviar resumo do mês agora', 'enviarResumoAgora')
    .addSeparator()
    .addItem('Configurar acesso ao Pluggy', 'configurarAcesso')
    .addItem('Testar conexão', 'testarConexao')
    .addItem('Instalar automações', 'instalarAutomacoes')
    .addItem('Remover automações', 'removerAutomacoes')
    .addToUi();
}

// ---------------------------------------------------------------- Credenciais

function configurarAcesso() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const campos = [
    ['PLUGGY_CLIENT_ID', 'Client ID do Pluggy'],
    ['PLUGGY_CLIENT_SECRET', 'Client Secret do Pluggy'],
    ['PLUGGY_ITEM_IDS', 'Item ID da conexão do Santander no MeuPluggy (se houver mais de um, separe por vírgula)'],
  ];
  for (const [chave, rotulo] of campos) {
    const atual = props.getProperty(chave) ? ' (já configurado; deixe vazio para manter)' : '';
    const r = ui.prompt('Configurar acesso ao Pluggy', rotulo + atual, ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    const valor = r.getResponseText().trim();
    if (valor) props.setProperty(chave, valor);
  }
  CacheService.getUserCache().remove('PLUGGY_API_KEY');
  ui.alert('Acesso salvo. Use "Testar conexão" para conferir.');
}

function credenciais_() {
  const p = PropertiesService.getUserProperties();
  const c = {
    clientId: p.getProperty('PLUGGY_CLIENT_ID'),
    clientSecret: p.getProperty('PLUGGY_CLIENT_SECRET'),
    itemIds: (p.getProperty('PLUGGY_ITEM_IDS') || '').split(',').map(s => s.trim()).filter(String),
  };
  if (!c.clientId || !c.clientSecret || !c.itemIds.length) {
    throw new Error('Acesso ao Pluggy não configurado. Use o menu Controle Financeiro > Configurar acesso ao Pluggy.');
  }
  return c;
}

// ---------------------------------------------------------------- API Pluggy

function pluggyApiKey_() {
  const cache = CacheService.getUserCache();
  const emCache = cache.get('PLUGGY_API_KEY');
  if (emCache) return emCache;
  const c = credenciais_();
  const resp = UrlFetchApp.fetch(API + '/auth', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ clientId: c.clientId, clientSecret: c.clientSecret }),
    muteHttpExceptions: true,
  });
  if (resp.getResponseCode() >= 300) {
    throw new Error('Falha na autenticação do Pluggy (' + resp.getResponseCode() + '). Confira o Client ID e o Client Secret.');
  }
  const apiKey = JSON.parse(resp.getContentText()).apiKey;
  cache.put('PLUGGY_API_KEY', apiKey, 90 * 60); // a chave vale 2 horas
  return apiKey;
}

function pluggyGet_(caminho, params) {
  const qs = Object.keys(params || {})
    .map(k => encodeURIComponent(k) + '=' + encodeURIComponent(params[k]))
    .join('&');
  const url = API + caminho + (qs ? '?' + qs : '');
  const resp = UrlFetchApp.fetch(url, {
    headers: { 'X-API-KEY': pluggyApiKey_() },
    muteHttpExceptions: true,
  });
  const codigo = resp.getResponseCode();
  if (codigo >= 300) {
    throw new Error('Erro do Pluggy em ' + caminho + ' (' + codigo + '): ' + resp.getContentText().slice(0, 300));
  }
  return JSON.parse(resp.getContentText());
}

function contas_(itemId) {
  return pluggyGet_('/accounts', { itemId: itemId }).results || [];
}

/** GET /v2/transactions com paginação por cursor: "next" já vem como query string pronta. */
function transacoes_(accountId, de, ate) {
  const todas = [];
  let r = pluggyGet_('/v2/transactions', { accountId: accountId, dateFrom: de, dateTo: ate });
  todas.push.apply(todas, r.results || []);
  while (r.next) {
    r = pluggyGet_('/v2/transactions' + r.next, {});
    todas.push.apply(todas, r.results || []);
  }
  return todas;
}

// ---------------------------------------------------------------- Sincronização

function sincronizar() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  const ss = SpreadsheetApp.getActive();
  const cfgSh = ss.getSheetByName(ABA.CFG);
  try {
    const cfg = lerConfig_();
    const c = credenciais_();
    const lanc = ss.getSheetByName(ABA.LANC);
    const regras = lerRegras_();

    const ultimaLinha = ultimaLinhaComDados_(lanc);
    const idsExistentes = new Set();
    if (ultimaLinha >= 2) {
      lanc.getRange(2, 8, ultimaLinha - 1, 1).getValues().forEach(r => r[0] && idsExistentes.add(String(r[0])));
    }

    const props = PropertiesService.getUserProperties();
    const ultimaSinc = props.getProperty('ULTIMA_SINC');
    const inicio = new Date();
    if (ultimaSinc) {
      inicio.setTime(Number(ultimaSinc) - DIAS_SOBREPOSICAO * 86400000);
    } else {
      inicio.setDate(inicio.getDate() - (Number(cfg.diasHistorico) || 180));
    }
    const de = Utilities.formatDate(inicio, TZ, 'yyyy-MM-dd');
    const ate = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');

    const novas = [];
    for (const itemId of c.itemIds) {
      for (const conta of contas_(itemId)) {
        const ehCartao = conta.type === 'CREDIT';
        const nomeConta = ehCartao ? 'Cartão de crédito' : 'Conta corrente';
        for (const tx of transacoes_(conta.id, de, ate)) {
          if (idsExistentes.has(String(tx.id))) continue;
          idsExistentes.add(String(tx.id));
          novas.push(linhaDeTransacao_(tx, ehCartao, nomeConta, cfg, regras));
        }
      }
    }

    if (novas.length) {
      const faltam = ultimaLinha + novas.length - lanc.getMaxRows();
      if (faltam > 0) lanc.insertRowsAfter(lanc.getMaxRows(), faltam + 500);
      lanc.getRange(ultimaLinha + 1, 1, novas.length, COLS_ESCRITAS).setValues(novas);
      const fim = ultimaLinha + novas.length;
      lanc.getRange(2, 1, fim - 1, COLS_ESCRITAS).sort({ column: 1, ascending: false });
    }
    SpreadsheetApp.flush();
    atualizarParcelas_();

    props.setProperty('ULTIMA_SINC', String(Date.now()));
    cfgSh.getRange(CFG.ULTIMA_SINC).setValue(new Date());
    cfgSh.getRange(CFG.RESULTADO_SINC).setValue('OK: ' + novas.length + ' lançamento(s) novo(s), período ' + de + ' a ' + ate);

    SpreadsheetApp.flush();
    verificarAlertas_();
  } catch (e) {
    cfgSh.getRange(CFG.ULTIMA_SINC).setValue(new Date());
    cfgSh.getRange(CFG.RESULTADO_SINC).setValue('Erro: ' + e.message);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function linhaDeTransacao_(tx, ehCartao, nomeConta, cfg, regras) {
  // Convenção do Pluggy: na conta, valor negativo = saída. No cartão, valor positivo = compra
  // (aumenta a fatura) e negativo = pagamento/estorno. Na planilha, saída é sempre negativa.
  let valor = Number(tx.amount) || 0;
  if (ehCartao) valor = -valor;
  if (ehCartao && cfg.inverterCartao) valor = -valor;

  const descricao = String(tx.description || tx.descriptionRaw || '').trim();
  const catBanco = tx.category || '';
  const meta = tx.creditCardMetadata || {};
  const parcela = meta.totalInstallments > 1 ? "'" + meta.installmentNumber + '/' + meta.totalInstallments : '';

  return [
    dataLocal_(tx.date),
    descricao,
    valor,
    categorizar_(descricao, catBanco, regras),
    nomeConta,
    parcela,
    'Automático',
    String(tx.id),
    catBanco,
  ];
}

function dataLocal_(iso) {
  const [a, m, d] = Utilities.formatDate(new Date(iso), TZ, 'yyyy-MM-dd').split('-').map(Number);
  return new Date(a, m - 1, d, 12); // meio-dia evita troca de dia por fuso
}

function ultimaLinhaComDados_(sh) {
  const valores = sh.getRange('A1:A' + sh.getMaxRows()).getValues();
  for (let i = valores.length - 1; i >= 0; i--) {
    if (valores[i][0] !== '' && valores[i][0] !== null) return i + 1;
  }
  return 1;
}

// ---------------------------------------------------------------- Categorização

function normalizar_(s) {
  return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();
}

function lerRegras_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.REG);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 3).getValues()
    .filter(r => r[0] && r[1])
    .map(r => ({ chave: normalizar_(r[0]), categoria: r[1], noBanco: r[2] === 'Categoria do banco' }));
}

function categorizar_(descricao, catBanco, regras) {
  const d = normalizar_(descricao);
  const b = normalizar_(catBanco);
  for (const r of regras) {
    if (r.noBanco ? b.includes(r.chave) : d.includes(r.chave)) return r.categoria;
  }
  return 'Sem categoria';
}

function recategorizar() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.LANC);
  const n = ultimaLinhaComDados_(sh);
  if (n < 2) return;
  const regras = lerRegras_();
  const dados = sh.getRange(2, 1, n - 1, COLS_ESCRITAS).getValues();
  let alteradas = 0;
  const cats = dados.map(r => {
    if (r[3] === '' || r[3] === 'Sem categoria') {
      const nova = categorizar_(r[1], r[8], regras);
      if (nova !== 'Sem categoria') alteradas++;
      return [nova];
    }
    return [r[3]];
  });
  sh.getRange(2, 4, cats.length, 1).setValues(cats);
  SpreadsheetApp.getActive().toast(alteradas + ' lançamento(s) recategorizado(s).', 'Controle Financeiro');
}

// ---------------------------------------------------------------- Sugestões a partir das suas correções

const ABA_SUGESTOES = 'Sugestões';

/** Identifica o estabelecimento ou a pessoa: tira data, meio de pagamento e espaços repetidos. */
function chaveLancamento_(descricao, valor) {
  const nome = normalizar_(descricao)
    .replace(/\b\d{1,2}\/\d{1,2}(\/\d{2,4})?\b/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^(DEBITO VISA ELECTRON BRASIL|PIX ENVIADO OPEN FINANCE|PIX ENVIADO|PIX RECEBIDO) /, '');
  // Entrada e saída da mesma pessoa são coisas diferentes.
  return (Number(valor) < 0 ? 'SAIDA|' : 'ENTRADA|') + nome;
}

/** Agrupa os pendentes que têm o mesmo nome de um lançamento já categorizado. */
function calcularSugestoes_(linhas) {
  const grupos = {};
  linhas.forEach(r => {
    if (!String(r[1]).trim()) return;
    const k = chaveLancamento_(r[1], r[2]);
    const g = grupos[k] || (grupos[k] = { chave: k, exemplo: r[1], cats: {}, qtd: 0, total: 0 });
    if (r[3] === '' || r[3] === 'Sem categoria') {
      g.qtd++;
      g.total += Number(r[2]) || 0;
    } else {
      g.cats[r[3]] = (g.cats[r[3]] || 0) + 1;
    }
  });
  return Object.values(grupos)
    .filter(g => g.qtd && Object.keys(g.cats).length)
    .sort((a, b) => b.qtd - a.qtd);
}

function buscarParecidos() {
  const ss = SpreadsheetApp.getActive();
  const lanc = ss.getSheetByName(ABA.LANC);
  const n = ultimaLinhaComDados_(lanc);
  const sugestoes = n < 2 ? [] : calcularSugestoes_(lanc.getRange(2, 1, n - 1, 4).getValues());

  const sh = ss.getSheetByName(ABA_SUGESTOES) || ss.insertSheet(ABA_SUGESTOES);
  sh.clear();
  sh.getRange('A:F').clearDataValidations();
  sh.getRange(1, 1, 1, 6).setValues([['Aplicar', 'Lançamento', 'Categoria sugerida', 'Quantos', 'Total (R$)', 'Você já usou']])
    .setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  if (sugestoes.length) {
    const linhas = sugestoes.map(g => {
      const cats = Object.keys(g.cats).sort((a, b) => g.cats[b] - g.cats[a]);
      const semDuvida = cats.length === 1;
      return [semDuvida, g.chave, semDuvida ? cats[0] : '', g.qtd, g.total,
        cats.map(c => c + ' (' + g.cats[c] + ')').join(', ')];
    });
    sh.getRange(2, 1, linhas.length, 6).setValues(linhas);
    sh.getRange(2, 1, linhas.length, 1).insertCheckboxes();
    sh.getRange(2, 3, linhas.length, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(ss.getSheetByName(ABA.CAT).getRange('A2:A'), true).build());
    sh.getRange(2, 5, linhas.length, 1).setNumberFormat('"R$ "#,##0.00;-"R$ "#,##0.00');
  }
  [70, 340, 190, 80, 120, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  ss.setActiveSheet(sh);
  const total = sugestoes.reduce((t, g) => t + g.qtd, 0);
  ss.toast(total + ' lançamento(s) parecidos. Revise e use "Aplicar sugestões marcadas".', 'Controle Financeiro', 10);
}

function aplicarSugestoes() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(ABA_SUGESTOES);
  if (!sh || sh.getLastRow() < 2) {
    ss.toast('Use antes "Buscar lançamentos parecidos".', 'Controle Financeiro');
    return;
  }
  const escolhas = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
    if (r[0] === true && r[2]) escolhas[r[1]] = r[2];
  });
  const lock = LockService.getScriptLock(); // a sincronização reordena as linhas
  if (!lock.tryLock(30000)) return;
  let alterados = 0;
  try {
    const lanc = ss.getSheetByName(ABA.LANC);
    const n = ultimaLinhaComDados_(lanc);
    if (n < 2) return;
    const cats = lanc.getRange(2, 1, n - 1, 4).getValues().map(r => {
      const nova = escolhas[chaveLancamento_(r[1], r[2])];
      if (nova && (r[3] === '' || r[3] === 'Sem categoria')) {
        alterados++;
        return [nova];
      }
      return [r[3]];
    });
    lanc.getRange(2, 4, cats.length, 1).setValues(cats);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  buscarParecidos();
  ss.toast(alterados + ' lançamento(s) atualizados.', 'Controle Financeiro', 10);
}

// ---------------------------------------------------------------- Parcelas futuras

function atualizarParcelas_() {
  const ss = SpreadsheetApp.getActive();
  const lanc = ss.getSheetByName(ABA.LANC);
  const parc = ss.getSheetByName(ABA.PARC);
  const n = ultimaLinhaComDados_(lanc);
  const porCompra = {};
  if (n >= 2) {
    lanc.getRange(2, 1, n - 1, 6).getValues().forEach(r => {
      const [data, desc, valor, , conta, parcela] = r;
      const m = String(parcela).match(/^(\d+)\/(\d+)$/);
      if (!m || !(data instanceof Date) || Number(valor) >= 0) return;
      const atual = Number(m[1]);
      const total = Number(m[2]);
      // Mesma compra aparece uma vez por mês; agrupa por descrição, total de parcelas e valor.
      const base = normalizar_(desc).replace(/\s*\d+\s*\/\s*\d+\s*$/, '').trim();
      const chave = [base, total, Math.abs(valor).toFixed(2)].join('|');
      if (!porCompra[chave] || porCompra[chave].atual < atual) {
        porCompra[chave] = { desc: desc, atual: atual, total: total, valor: Math.abs(valor), data: data, conta: conta };
      }
    });
  }
  const linhas = [];
  Object.values(porCompra).forEach(p => {
    for (let k = p.atual + 1; k <= p.total; k++) {
      const mes = new Date(p.data.getFullYear(), p.data.getMonth() + (k - p.atual), 1, 12);
      linhas.push([p.desc, "'" + k + '/' + p.total, p.valor, mes, p.conta]);
    }
  });
  linhas.sort((a, b) => a[3] - b[3]);
  const ultima = parc.getMaxRows();
  if (ultima > 1) parc.getRange(2, 1, ultima - 1, 5).clearContent();
  if (linhas.length) parc.getRange(2, 1, linhas.length, 5).setValues(linhas);
}

// ---------------------------------------------------------------- Configurações e cálculos

function lerConfig_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.CFG);
  const v = a1 => sh.getRange(a1).getValue();
  return {
    salario: Number(v(CFG.SALARIO)) || 0,
    email: String(v(CFG.EMAIL) || '').trim() || Session.getEffectiveUser().getEmail(),
    aviso1: Number(v(CFG.AVISO1)) || 0.8,
    aviso2: Number(v(CFG.AVISO2)) || 1,
    diasHistorico: Number(v(CFG.DIAS_HIST)) || 180,
    inverterCartao: v(CFG.INVERTER_CARTAO) === 'Sim',
    resumoSemanal: v(CFG.RESUMO_SEMANAL) !== 'Não',
    fechamentoMensal: v(CFG.FECHAMENTO_MENSAL) !== 'Não',
  };
}

function inicioDoMes_(d) {
  return new Date(d.getFullYear(), d.getMonth(), 1);
}

/** Soma por categoria e por grupo de um mês, a partir das colunas calculadas da aba Lançamentos. */
function resumoDoMes_(mes) {
  const ss = SpreadsheetApp.getActive();
  const lanc = ss.getSheetByName(ABA.LANC);
  const n = ultimaLinhaComDados_(lanc);
  const alvo = inicioDoMes_(mes).getTime();
  const porCategoria = {};
  const porGrupo = { Receita: 0, Extraordinaria: 0, Essencial: 0, 'Ajustável': 0, 'Poupança': 0, Revisar: 0 };
  let semCategoria = 0;
  if (n >= 2) {
    lanc.getRange(2, 1, n - 1, 13).getValues().forEach(r => {
      const cat = r[3];
      const grupo = r[9];
      const mesLinha = r[10];
      const valorAnalise = Number(r[11]) || 0;
      if (!(mesLinha instanceof Date) || inicioDoMes_(mesLinha).getTime() !== alvo) return;
      if (grupo === 'Ignorar') return;
      if (cat === 'Receita extraordinária') porGrupo.Extraordinaria += valorAnalise;
      else if (grupo in porGrupo) porGrupo[grupo] += valorAnalise;
      if (grupo !== 'Receita') porCategoria[cat] = (porCategoria[cat] || 0) + valorAnalise;
      if (cat === 'Sem categoria') semCategoria++;
    });
  }
  const orcamento = {};
  const cat = ss.getSheetByName(ABA.CAT);
  cat.getRange(2, 1, cat.getLastRow() - 1, 3).getValues().forEach(r => {
    if (r[0] && Number(r[2]) > 0) orcamento[r[0]] = Number(r[2]);
  });
  return { mes: inicioDoMes_(mes), porCategoria, porGrupo, orcamento, semCategoria };
}

// ---------------------------------------------------------------- Alertas e resumos por e-mail

function verificarAlertas_() {
  const cfg = lerConfig_();
  const r = resumoDoMes_(new Date());
  const props = PropertiesService.getUserProperties();
  const chaveMes = Utilities.formatDate(r.mes, TZ, 'yyyy-MM');
  const alertas = [];
  Object.keys(r.orcamento).forEach(cat => {
    const gasto = r.porCategoria[cat] || 0;
    const pct = gasto / r.orcamento[cat];
    const niveis = [[cfg.aviso2, 'estourou o orçamento'], [cfg.aviso1, 'chegou perto do limite']];
    for (const [nivel, texto] of niveis) {
      if (pct < nivel) continue;
      const chave = 'ALERTA_' + chaveMes + '_' + cat + '_' + nivel;
      if (!props.getProperty(chave)) {
        props.setProperty(chave, '1');
        alertas.push({ cat, gasto, orcado: r.orcamento[cat], pct, texto });
      }
      break; // só o nível mais alto atingido
    }
  });
  if (!alertas.length) return;
  const linhas = alertas.map(a =>
    '<tr><td>' + a.cat + '</td><td>' + a.texto + '</td><td align="right">' + brl_(a.gasto) +
    '</td><td align="right">' + brl_(a.orcado) + '</td><td align="right">' + Math.round(a.pct * 100) + '%</td></tr>'
  ).join('');
  MailApp.sendEmail({
    to: cfg.email,
    subject: 'Controle Financeiro: alerta de orçamento (' + alertas.map(a => a.cat).join(', ') + ')',
    htmlBody: '<p>Categorias que passaram do limite de aviso em ' + nomeMes_(r.mes) + ':</p>' +
      tabela_(['Categoria', 'Situação', 'Gasto', 'Orçado', '% usado'], linhas) + rodape_(),
  });
}

function resumoSemanal() {
  if (!lerConfig_().resumoSemanal) return;
  enviarResumo_(new Date(), 'Resumo da semana: ' + nomeMes_(new Date()) + ' até agora');
}

function fechamentoMensal() {
  if (!lerConfig_().fechamentoMensal) return;
  const hoje = new Date();
  const mesAnterior = new Date(hoje.getFullYear(), hoje.getMonth() - 1, 1);
  enviarResumo_(mesAnterior, 'Fechamento de ' + nomeMes_(mesAnterior));
}

function enviarResumoAgora() {
  enviarResumo_(new Date(), 'Resumo de ' + nomeMes_(new Date()) + ' até agora');
  SpreadsheetApp.getActive().toast('Resumo enviado para ' + lerConfig_().email, 'Controle Financeiro');
}

function enviarResumo_(mes, titulo) {
  const cfg = lerConfig_();
  const r = resumoDoMes_(mes);
  const g = r.porGrupo;
  const renda = g.Receita; // a receita extraordinária já fica separada em g.Extraordinaria
  const sobra = g.Receita + g.Extraordinaria - g.Essencial - g['Ajustável'] - g['Poupança'] - g.Revisar;
  const pct = v => (renda > 0 ? Math.round((v / renda) * 100) + '%' : '-');

  const resumo = [
    ['Renda do mês (sem extraordinárias)', brl_(renda), ''],
    ['Receitas extraordinárias', brl_(g.Extraordinaria), ''],
    ['Gastos essenciais', brl_(g.Essencial), pct(g.Essencial) + ' da renda'],
    ['Gastos ajustáveis', brl_(g['Ajustável']), pct(g['Ajustável']) + ' da renda'],
    ['Investimentos', brl_(g['Poupança']), pct(g['Poupança']) + ' da renda'],
    ['Sem categoria', brl_(g.Revisar), r.semCategoria + ' lançamento(s) para revisar'],
    ['Sobra', brl_(sobra), ''],
  ].map(l => '<tr><td>' + l[0] + '</td><td align="right">' + l[1] + '</td><td>' + l[2] + '</td></tr>').join('');

  const cats = Object.keys(r.porCategoria)
    .filter(c => r.porCategoria[c] > 0)
    .sort((a, b) => r.porCategoria[b] - r.porCategoria[a]);
  const linhasCat = cats.map(c => {
    const orc = r.orcamento[c];
    const uso = orc ? Math.round((r.porCategoria[c] / orc) * 100) + '%' : 'sem orçamento';
    return '<tr><td>' + c + '</td><td align="right">' + brl_(r.porCategoria[c]) + '</td><td align="right">' +
      (orc ? brl_(orc) : '-') + '</td><td align="right">' + uso + '</td></tr>';
  }).join('');

  MailApp.sendEmail({
    to: cfg.email,
    subject: 'Controle Financeiro: ' + titulo,
    htmlBody: '<h3>' + titulo + '</h3>' + tabela_(['Resumo', 'Valor', ''], resumo) +
      '<h4>Gastos por categoria</h4>' + tabela_(['Categoria', 'Gasto', 'Orçado', '% usado'], linhasCat) + rodape_(),
  });
}

function tabela_(cabecalho, linhasHtml) {
  return '<table cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:13px" border="1">' +
    '<tr style="background:#1F3864;color:#fff">' + cabecalho.map(c => '<th>' + c + '</th>').join('') + '</tr>' +
    linhasHtml + '</table>';
}

function rodape_() {
  return '<p style="color:#777;font-size:12px">Planilha: ' + SpreadsheetApp.getActive().getUrl() + '</p>';
}

function brl_(v) {
  const s = Math.abs(v).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (v < 0 ? '-R$ ' : 'R$ ') + s;
}

function nomeMes_(d) {
  const meses = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto',
    'setembro', 'outubro', 'novembro', 'dezembro'];
  return meses[d.getMonth()] + '/' + d.getFullYear();
}

// ---------------------------------------------------------------- Automações e teste

function instalarAutomacoes() {
  removerAutomacoes_(true);
  ScriptApp.newTrigger('sincronizar').timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  ScriptApp.newTrigger('resumoSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).inTimezone(TZ).create();
  ScriptApp.newTrigger('fechamentoMensal').timeBased().onMonthDay(1).atHour(9).inTimezone(TZ).create();
  SpreadsheetApp.getUi().alert(
    'Automações instaladas:\n' +
    '- Sincronização todo dia por volta das 7h\n' +
    '- Resumo semanal toda segunda por volta das 8h\n' +
    '- Fechamento mensal no dia 1 por volta das 9h'
  );
}

function removerAutomacoes() {
  removerAutomacoes_(false);
}

function removerAutomacoes_(silencioso) {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  if (!silencioso) SpreadsheetApp.getUi().alert('Automações removidas.');
}

/** Mostra as contas encontradas e alguns exemplos de transação, para conferir os sinais. */
function testarConexao() {
  const c = credenciais_();
  const de = Utilities.formatDate(new Date(Date.now() - 30 * 86400000), TZ, 'yyyy-MM-dd');
  const ate = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const linhas = [];
  for (const itemId of c.itemIds) {
    const item = pluggyGet_('/items/' + itemId, {});
    linhas.push('Conexão: ' + ((item.connector && item.connector.name) || itemId) + ' | status: ' + item.status +
      ' | atualizada em: ' + (item.lastUpdatedAt || '-'));
    for (const conta of contas_(itemId)) {
      const txs = transacoes_(conta.id, de, ate);
      linhas.push('\nConta: ' + conta.name + ' (' + conta.type + '/' + conta.subtype + '), ' + txs.length + ' transações em 30 dias');
      txs.slice(0, 3).forEach(t => linhas.push('  ' + String(t.date).slice(0, 10) + '  ' + t.type + '  ' + t.amount +
        '  ' + t.status + '  ' + t.description));
    }
  }
  SpreadsheetApp.getUi().alert('Teste de conexão', linhas.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}
