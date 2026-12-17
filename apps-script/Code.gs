/***************************************************************
 *  CONTROLE FINANCEIRO — Lucas Reis
 *  Planilha + App web (Apps Script). Tudo o que entra pelo app
 *  vai direto para a aba "Lançamentos", e o que for editado na
 *  planilha aparece no app (ele relê a planilha a cada 30 s).
 ***************************************************************/

var ABA_LANC = 'Lançamentos';
var ABA_CAT = 'Categorias';
var ABA_RES = 'Resumo';
var ABA_METAS = 'Metas';
var ABA_APORTES = 'Aportes';
var CAB_METAS = ['ID', 'Meta', 'Ícone', 'Cor', 'Valor alvo', 'Prazo', 'Aporte mensal', 'Início dos aportes', 'Rendimento ao mês (%)', 'Observação', 'Ativa'];
var CAB_APORTES = ['ID', 'Data', 'Meta ID', 'Meta', 'Tipo', 'Valor', 'Observação', 'Lançamento ID'];
var CAT_APORTE = 'Caixinha Nubank'; // categoria de saída usada quando o aporte também vai para o extrato
var CABECALHO = ['ID', 'Data', 'Tipo', 'Categoria', 'Subcategoria', 'Descrição', 'Valor', 'Status', 'Forma de pagamento', 'Observação'];
var FORMAS = ['Pix', 'Débito', 'Crédito', 'Dinheiro', 'Boleto', 'Transferência', 'Débito automático'];

var CATEGORIAS_PADRAO = [
  ['Entrada', 'Salário', 'Salário mensal, Adiantamento, 13º, Férias, Bônus'],
  ['Entrada', 'Freelancer', 'Purple Parfum, GOOD Crédito, Outros jobs'],
  ['Entrada', 'Mounjaro', 'Venda, Comissão'],
  ['Entrada', 'Outras entradas', 'Reembolso, Presente, Rendimento, Outros'],
  ['Saída', 'Moto', 'Gasolina, Seguro, Manutenção, IPVA / Licenciamento, Estacionamento'],
  ['Saída', 'Cartão de crédito', 'Fatura'],
  ['Saída', 'Empréstimo', 'Parcela'],
  ['Saída', 'Ferramentas', 'Assinaturas / Software, Equipamentos, Cursos'],
  ['Saída', 'Mounjaro', 'Compra de estoque, Frete'],
  ['Saída', 'Gastos pessoais', 'Alimentação, Mercado, Lazer, Saúde, Roupas, Cuidados pessoais'],
  ['Saída', 'Casa e contas', 'Aluguel, Luz, Água, Internet, Celular'],
  ['Saída', 'Gastos gerais', 'Outros']
];

/* ---------------- Menu e app web ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 Finanças')
    .addItem('Configurar / reparar planilha', 'setup')
    .addItem('Criar abas de metas', 'criarAbasMetas')
    .addItem('Mostrar link do app', 'mostrarLink')
    .addToUi();
}

function doGet() {
  return json_({ ok: true, app: 'Minhas Finanças API', info: 'Abra o app em https://luscxs.github.io/minhas-financas/' });
}

/* API usada pelo app no GitHub Pages. Toda chamada precisa da chave. */
function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var chave = PropertiesService.getScriptProperties().getProperty('API_KEY');
    var norm = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };
    if (!chave || norm(req.key) !== norm(chave)) return json_({ ok: false, erro: 'chave' });
    var x = req.args || [], r;
    switch (req.action) {
      case 'getDados': r = getDados_(); break;
      case 'salvarLancamento': r = salvarLancamento_(x[0]); break;
      case 'excluirLancamento': r = excluirLancamento_(x[0]); break;
      case 'alternarStatus': r = alternarStatus_(x[0]); break;
      case 'salvarCategoria': r = salvarCategoria_(x[0], x[1], x[2]); break;
      case 'salvarMeta': r = salvarMeta_(x[0]); break;
      case 'excluirMeta': r = excluirMeta_(x[0]); break;
      case 'salvarAporte': r = salvarAporte_(x[0]); break;
      case 'excluirAporte': r = excluirAporte_(x[0]); break;
      default: return json_({ ok: false, erro: 'acao' });
    }
    return json_({ ok: true, data: r });
  } catch (err) {
    return json_({ ok: false, erro: String(err && err.message || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* Rode uma vez no editor: cria (ou mostra) a chave de acesso no registro de execução. */
function gerarChave() {
  var p = PropertiesService.getScriptProperties();
  var k = p.getProperty('API_KEY');
  if (!k) {
    var s = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 24);
    k = s.match(/.{4}/g).join('-');
    p.setProperty('API_KEY', k);
  }
  Logger.log('CHAVE: ' + k);
  return k;
}

function mostrarLink() {
  var url = ScriptApp.getService().getUrl();
  var msg = url ? url : 'O app ainda não foi publicado. No editor do Apps Script: Implantar > Nova implantação > App da Web.';
  SpreadsheetApp.getUi().alert('Link do app', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

var PLANILHA_ID = '1orT3HjcxpDQFlKcDJHPGPGWoB1sIhN2Y4rkBbwgJ-2Y';
function ss_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(PLANILHA_ID); }

/* ---------------- Configuração da planilha ---------------- */

function setup() {
  var ss = ss_();
  ss.setSpreadsheetTimeZone('America/Sao_Paulo');
  ss.setSpreadsheetLocale('pt_BR');

  // Aba Categorias
  var cat = ss.getSheetByName(ABA_CAT) || ss.insertSheet(ABA_CAT);
  if (cat.getLastRow() < 2) {
    cat.clear();
    cat.getRange(1, 1, 1, 3).setValues([['Tipo', 'Categoria', 'Subcategorias (separe por vírgula)']]);
    cat.getRange(2, 1, CATEGORIAS_PADRAO.length, 3).setValues(CATEGORIAS_PADRAO);
  }
  cat.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#111827').setFontColor('#ffffff');
  cat.setFrozenRows(1);
  cat.setColumnWidth(1, 90); cat.setColumnWidth(2, 190); cat.setColumnWidth(3, 480);
  cat.getRange('A2:A').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Entrada', 'Saída'], true).build());

  // Aba Lançamentos
  var sh = ss.getSheetByName(ABA_LANC);
  if (!sh) {
    var primeira = ss.getSheets()[0];
    if (primeira.getLastRow() === 0 && primeira.getName() !== ABA_CAT) { sh = primeira; sh.setName(ABA_LANC); }
    else sh = ss.insertSheet(ABA_LANC);
  }
  ss.setActiveSheet(sh); ss.moveActiveSheet(1);
  sh.getRange(1, 1, 1, CABECALHO.length).setValues([CABECALHO])
    .setFontWeight('bold').setBackground('#111827').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  sh.getRange('G2:G').setNumberFormat('"R$" #,##0.00');
  var larguras = [80, 95, 80, 160, 160, 260, 110, 90, 140, 200];
  for (var i = 0; i < larguras.length; i++) sh.setColumnWidth(i + 1, larguras[i]);
  sh.hideColumns(1); // coluna de ID (usada pelo app)

  var dv = SpreadsheetApp.newDataValidation;
  sh.getRange('C2:C').setDataValidation(dv().requireValueInList(['Entrada', 'Saída'], true).build());
  sh.getRange('D2:D').setDataValidation(dv().requireValueInRange(cat.getRange('B2:B'), true).setAllowInvalid(true).build());
  sh.getRange('H2:H').setDataValidation(dv().requireValueInList(['Pago', 'Recebido', 'Pendente'], true).build());
  sh.getRange('I2:I').setDataValidation(dv().requireValueInList(FORMAS, true).setAllowInvalid(true).build());

  var regras = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$C2="Entrada"').setFontColor('#15803d')
      .setRanges([sh.getRange('G2:G')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$C2="Saída"').setFontColor('#b91c1c')
      .setRanges([sh.getRange('G2:G')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Pendente').setBackground('#fef3c7')
      .setRanges([sh.getRange('H2:H')]).build()
  ];
  sh.setConditionalFormatRules(regras);

  criarResumo_(ss);
  setupMetas_();
  ss.setActiveSheet(sh);
  return 'ok';
}

function criarAbasMetas() { return setupMetas_(); }

/* Cria (ou repara) as abas Metas e Aportes. Não apaga nada que já esteja nelas. */
function setupMetas_() {
  var ss = ss_();
  var m = ss.getSheetByName(ABA_METAS) || ss.insertSheet(ABA_METAS);
  m.getRange(1, 1, 1, CAB_METAS.length).setValues([CAB_METAS]);
  m.getRange(1, 12, 1, 3).setValues([['Guardado', '% da meta', 'Falta']]);
  m.getRange(1, 1, 1, 14).setFontWeight('bold').setBackground('#111827').setFontColor('#ffffff');
  m.setFrozenRows(1);
  m.getRange('E2:E').setNumberFormat('"R$" #,##0.00');
  m.getRange('F2:F').setNumberFormat('mm/yyyy');
  m.getRange('G2:G').setNumberFormat('"R$" #,##0.00');
  m.getRange('H2:H').setNumberFormat('mm/yyyy');
  m.getRange('L2:L').setNumberFormat('"R$" #,##0.00');
  m.getRange('M2:M').setNumberFormat('0%');
  m.getRange('N2:N').setNumberFormat('"R$" #,##0.00');
  m.getRange('K2:K').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Sim', 'Não'], true).build());
  var lm = [80, 180, 60, 80, 120, 90, 120, 120, 110, 220, 70, 120, 90, 120];
  for (var i = 0; i < lm.length; i++) m.setColumnWidth(i + 1, lm[i]);
  m.hideColumns(1);

  var a = ss.getSheetByName(ABA_APORTES) || ss.insertSheet(ABA_APORTES);
  a.getRange(1, 1, 1, CAB_APORTES.length).setValues([CAB_APORTES])
    .setFontWeight('bold').setBackground('#111827').setFontColor('#ffffff');
  a.setFrozenRows(1);
  a.getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  a.getRange('F2:F').setNumberFormat('"R$" #,##0.00');
  a.getRange('E2:E').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Aporte', 'Retirada', 'Rendimento'], true).build());
  var la = [80, 95, 80, 180, 100, 110, 240, 100];
  for (var j = 0; j < la.length; j++) a.setColumnWidth(j + 1, la[j]);
  a.hideColumns(1); a.hideColumns(3); a.hideColumns(8);
  if (m.getLastRow() >= 2) formulasMetas_(m, 2, m.getLastRow() - 1);
  return 'ok';
}

/* Colunas de conferência na aba Metas (Guardado, % da meta, Falta), calculadas pela aba Aportes. */
function formulasMetas_(m, linha, n) {
  var f = [];
  for (var k = 0; k < n; k++) {
    var r = linha + k;
    var g = "SUMIFS(Aportes!$F:$F,Aportes!$C:$C,$A" + r + ",Aportes!$E:$E,\"<>Retirada\")-SUMIFS(Aportes!$F:$F,Aportes!$C:$C,$A" + r + ",Aportes!$E:$E,\"Retirada\")";
    f.push(['=IF($A' + r + '="","",' + g + ')', '=IF(OR($A' + r + '="",$E' + r + '=0),"",L' + r + '/$E' + r + ')', '=IF($A' + r + '="","",MAX(0,$E' + r + '-L' + r + '))']);
  }
  m.getRange(linha, 12, n, 3).setFormulas(f);
}

function criarResumo_(ss) {
  var r = ss.getSheetByName(ABA_RES) || ss.insertSheet(ABA_RES);
  r.clear();
  r.getCharts().forEach(function (c) { r.removeChart(c); });
  var L = "'" + ABA_LANC + "'!";

  r.getRange('A1').setValue('Ano:').setFontWeight('bold');
  r.getRange('B1').setFormula('=YEAR(TODAY())').setBackground('#fef9c3');
  r.getRange('H1').setValue('Mês (1-12):').setFontWeight('bold');
  r.getRange('I1').setFormula('=MONTH(TODAY())').setBackground('#fef9c3');

  var head = ['Mês', 'Ganhos', 'Gastos', 'Saldo (Ganhos − Gastos)', 'A receber (pendente)', 'A pagar (pendente)'];
  r.getRange(3, 1, 1, 6).setValues([head]).setFontWeight('bold').setBackground('#111827').setFontColor('#ffffff');
  var meses = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
  var linhas = [];
  for (var m = 0; m < 12; m++) {
    var row = m + 4;
    var per = L + '$B:$B,">="&DATE($B$1,' + (m + 1) + ',1),' + L + '$B:$B,"<"&DATE($B$1,' + (m + 2) + ',1)';
    linhas.push([
      meses[m],
      '=SUMIFS(' + L + '$G:$G,' + L + '$C:$C,"Entrada",' + per + ')',
      '=SUMIFS(' + L + '$G:$G,' + L + '$C:$C,"Saída",' + per + ')',
      '=B' + row + '-C' + row,
      '=SUMIFS(' + L + '$G:$G,' + L + '$C:$C,"Entrada",' + L + '$H:$H,"Pendente",' + per + ')',
      '=SUMIFS(' + L + '$G:$G,' + L + '$C:$C,"Saída",' + L + '$H:$H,"Pendente",' + per + ')'
    ]);
  }
  r.getRange(4, 1, 12, 6).setValues(linhas);
  r.getRange(16, 1, 1, 6).setValues([['Total do ano', '=SUM(B4:B15)', '=SUM(C4:C15)', '=B16-C16', '=SUM(E4:E15)', '=SUM(F4:F15)']])
    .setFontWeight('bold').setBackground('#e5e7eb');
  r.getRange('B4:F16').setNumberFormat('"R$" #,##0.00;[Red]-"R$" #,##0.00');
  r.setColumnWidth(1, 120);
  for (var c = 2; c <= 6; c++) r.setColumnWidth(c, 150);

  r.getRange('H3').setValue('Por categoria (mês escolhido em I1)').setFontWeight('bold');
  r.getRange('H4').setFormula(
    '=IFERROR(QUERY(' + L + 'A2:J,"select C, D, sum(G) where B is not null and year(B) = "&$B$1&" and month(B) = "&($I$1-1)&" group by C, D order by C, sum(G) desc label C \'Tipo\', D \'Categoria\', sum(G) \'Total\'",0),"Sem lançamentos neste mês")');
  r.getRange('J4:J60').setNumberFormat('"R$" #,##0.00');
  r.setColumnWidth(8, 90); r.setColumnWidth(9, 180); r.setColumnWidth(10, 130);

  var chart = r.newChart().asColumnChart()
    .addRange(r.getRange('A3:C15'))
    .setNumHeaders(1)
    .setOption('title', 'Ganhos x Gastos por mês')
    .setOption('colors', ['#16a34a', '#dc2626'])
    .setPosition(19, 1, 0, 0)
    .setOption('width', 760).setOption('height', 320)
    .build();
  r.insertChart(chart);
}

/* ---------------- Utilidades ---------------- */

function p2_(n) { n = Number(n); return (n < 10 ? '0' : '') + n; }

function fmtData_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  if (typeof v === 'string' && v) {
    var m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) return m[3] + '-' + p2_(m[2]) + '-' + p2_(m[1]);
    var m2 = v.match(/^\d{4}-\d{2}-\d{2}/);
    if (m2) return m2[0];
  }
  return '';
}

function paraData_(iso) {
  var p = String(iso).split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0);
}

function somaMeses_(iso, k) {
  var p = String(iso).split('-');
  var a = Number(p[0]), m = Number(p[1]) - 1 + k, d = Number(p[2]);
  var alvo = new Date(a, m, 1);
  var ultimo = new Date(alvo.getFullYear(), alvo.getMonth() + 1, 0).getDate();
  return alvo.getFullYear() + '-' + p2_(alvo.getMonth() + 1) + '-' + p2_(Math.min(d, ultimo));
}

function num_(v) {
  if (typeof v === 'number') return v;
  if (!v) return 0;
  var s = String(v).replace(/[R$\s]/g, '');
  if (s.indexOf(',') > -1) s = s.replace(/\./g, '').replace(',', '.');
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function tipo_(v) { return String(v || '').toLowerCase().indexOf('entr') === 0 ? 'Entrada' : 'Saída'; }

function abaLanc_() {
  var sh = ss_().getSheetByName(ABA_LANC);
  if (!sh) { setup(); sh = ss_().getSheetByName(ABA_LANC); }
  return sh;
}

function acharLinha_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

/* ---------------- Funções chamadas pelo app ---------------- */

function getCategorias_() {
  var cat = ss_().getSheetByName(ABA_CAT);
  if (!cat || cat.getLastRow() < 2) return [];
  return cat.getRange(2, 1, cat.getLastRow() - 1, 3).getValues()
    .filter(function (r) { return r[1]; })
    .map(function (r) {
      return {
        tipo: tipo_(r[0]), categoria: String(r[1]).trim(),
        subs: String(r[2] || '').split(',').map(function (s) { return s.trim(); }).filter(String)
      };
    });
}

function getDados_() {
  var sh = abaLanc_();
  var last = sh.getLastRow();
  var itens = [];
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, CABECALHO.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var r = vals[i];
      if (!r[1] && !r[5] && !r[6]) continue; // linha vazia
      if (!r[0]) { r[0] = Utilities.getUuid().slice(0, 8); sh.getRange(i + 2, 1).setValue(r[0]); }
      var t = tipo_(r[2]);
      itens.push({
        id: String(r[0]), data: fmtData_(r[1]), tipo: t,
        categoria: String(r[3] || 'Sem categoria'), sub: String(r[4] || ''), desc: String(r[5] || ''),
        valor: Math.abs(num_(r[6])), status: String(r[7] || (t === 'Entrada' ? 'Recebido' : 'Pago')),
        forma: String(r[8] || ''), obs: String(r[9] || '')
      });
    }
  }
  return JSON.stringify({ itens: itens, categorias: getCategorias_(), metas: getMetas_(), aportes: getAportes_(), planilha: ss_().getUrl() });
}

/* ---------------- Metas e aportes ---------------- */

function mesIso_(v) { var d = fmtData_(v); return d ? d.slice(0, 7) : ''; }

function getMetas_() {
  var m = ss_().getSheetByName(ABA_METAS);
  if (!m || m.getLastRow() < 2) return [];
  var vals = m.getRange(2, 1, m.getLastRow() - 1, CAB_METAS.length).getValues();
  for (var i = 0; i < vals.length; i++) {
    // meta digitada direto na planilha ganha um ID e as colunas de conferência
    if (!vals[i][0] && vals[i][1]) { vals[i][0] = Utilities.getUuid().slice(0, 8); m.getRange(i + 2, 1).setValue(vals[i][0]); formulasMetas_(m, i + 2, 1); }
  }
  return vals
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      return {
        id: String(r[0]), nome: String(r[1]), icone: String(r[2] || ''), cor: String(r[3] || ''),
        alvo: Math.abs(num_(r[4])), prazo: mesIso_(r[5]), mensal: Math.abs(num_(r[6])), inicio: mesIso_(r[7]),
        taxa: num_(r[8]), obs: String(r[9] || ''), ativa: String(r[10] || 'Sim') !== 'Não'
      };
    });
}

function getAportes_() {
  var a = ss_().getSheetByName(ABA_APORTES);
  if (!a || a.getLastRow() < 2) return [];
  return a.getRange(2, 1, a.getLastRow() - 1, CAB_APORTES.length).getValues()
    .filter(function (r) { return r[0] && r[2]; })
    .map(function (r) {
      var t = String(r[4] || 'Aporte');
      return {
        id: String(r[0]), data: fmtData_(r[1]), meta: String(r[2]), metaNome: String(r[3] || ''),
        tipo: t === 'Retirada' || t === 'Rendimento' ? t : 'Aporte', valor: Math.abs(num_(r[5])),
        obs: String(r[6] || ''), lanc: String(r[7] || '')
      };
    });
}

function abaMetas_() { var s = ss_().getSheetByName(ABA_METAS); if (!s) { setupMetas_(); s = ss_().getSheetByName(ABA_METAS); } return s; }
function abaAportes_() { var s = ss_().getSheetByName(ABA_APORTES); if (!s) { setupMetas_(); s = ss_().getSheetByName(ABA_APORTES); } return s; }
function mesData_(mes) { return mes ? paraData_(String(mes).slice(0, 7) + '-01') : ''; }

function salvarMeta_(json) {
  var o = JSON.parse(json);
  if (!String(o.nome || '').trim()) throw new Error('Dê um nome para a meta');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var m = abaMetas_();
    var id = o.id || Utilities.getUuid().slice(0, 8);
    var linha = [id, String(o.nome).trim(), o.icone || '', o.cor || '', Number(o.alvo) || 0, mesData_(o.prazo),
      Number(o.mensal) || 0, mesData_(o.inicio), Number(o.taxa) || 0, o.obs || '', o.ativa === false ? 'Não' : 'Sim'];
    var row = o.id ? acharLinha_(m, o.id) : 0;
    if (!row) row = m.getLastRow() + 1;
    m.getRange(row, 1, 1, CAB_METAS.length).setValues([linha]);
    formulasMetas_(m, row, 1);
    // mantém o nome da meta igual na aba Aportes
    var a = abaAportes_(); var last = a.getLastRow();
    if (o.id && last >= 2) {
      var v = a.getRange(2, 3, last - 1, 2).getValues(); var mud = false;
      for (var i = 0; i < v.length; i++) if (String(v[i][0]) === String(id) && v[i][1] !== linha[1]) { v[i][1] = linha[1]; mud = true; }
      if (mud) a.getRange(2, 3, last - 1, 2).setValues(v);
    }
  } finally { lock.releaseLock(); }
  return getDados_();
}

/* Exclui a meta e os aportes dela. Lançamentos que já foram para o extrato ficam lá. */
function excluirMeta_(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var m = abaMetas_(); var row = acharLinha_(m, id);
    if (row) m.deleteRow(row);
    var a = abaAportes_(); var last = a.getLastRow();
    if (last >= 2) {
      var v = a.getRange(2, 3, last - 1, 1).getValues();
      for (var i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === String(id)) a.deleteRow(i + 2);
    }
  } finally { lock.releaseLock(); }
  return getDados_();
}

function salvarAporte_(json) {
  var o = JSON.parse(json);
  var valor = Math.abs(Number(o.valor) || 0);
  if (!valor) throw new Error('Informe um valor');
  var tipo = o.tipo === 'Retirada' || o.tipo === 'Rendimento' ? o.tipo : 'Aporte';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var metas = getMetas_().filter(function (x) { return x.id === String(o.meta); });
    if (!metas.length) throw new Error('Meta não encontrada');
    var meta = metas[0];
    var a = abaAportes_();
    var row = o.id ? acharLinha_(a, o.id) : 0;
    var lancId = row ? String(a.getRange(row, 8).getValue() || '') : '';
    var sh = abaLanc_();
    // aporte que também vai para o extrato, como saída
    if (tipo === 'Aporte' && o.lancar) {
      var l = [lancId || Utilities.getUuid().slice(0, 8), paraData_(o.data), 'Saída', CAT_APORTE, meta.nome,
        'Aporte: ' + meta.nome, valor, 'Pago', o.forma || '', 'Meta'];
      var lr = lancId ? acharLinha_(sh, lancId) : 0;
      if (lr) sh.getRange(lr, 1, 1, CABECALHO.length).setValues([l]);
      else { sh.getRange(sh.getLastRow() + 1, 1, 1, CABECALHO.length).setValues([l]); adicionarCategoria_('Saída', CAT_APORTE, meta.nome); }
      lancId = l[0];
    } else if (lancId) {
      var lx = acharLinha_(sh, lancId); if (lx) sh.deleteRow(lx);
      lancId = '';
    }
    var linha = [o.id || Utilities.getUuid().slice(0, 8), paraData_(o.data), meta.id, meta.nome, tipo, valor, o.obs || '', lancId];
    if (!row) row = a.getLastRow() + 1;
    a.getRange(row, 1, 1, CAB_APORTES.length).setValues([linha]);
  } finally { lock.releaseLock(); }
  return getDados_();
}

/* Exclui o aporte e, se ele foi para o extrato, o lançamento ligado a ele. */
function excluirAporte_(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var a = abaAportes_(); var row = acharLinha_(a, id);
    if (row) {
      var lancId = String(a.getRange(row, 8).getValue() || '');
      a.deleteRow(row);
      if (lancId) { var sh = abaLanc_(); var lr = acharLinha_(sh, lancId); if (lr) sh.deleteRow(lr); }
    }
  } finally { lock.releaseLock(); }
  return getDados_();
}

function salvarLancamento_(json) {
  var o = JSON.parse(json);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = abaLanc_();
    var linha = function (x, data) {
      return [x.id, paraData_(data), tipo_(x.tipo), x.categoria, x.sub || '', x.desc || '',
        Number(x.valor) || 0, x.status, x.forma || '', x.obs || ''];
    };
    adicionarCategoria_(o.tipo, o.categoria, o.sub);
    if (o.id) {
      var row = acharLinha_(sh, o.id);
      if (row) {
        sh.getRange(row, 1, 1, CABECALHO.length).setValues([linha(o, o.data)]);
        return getDados_();
      }
    }
    var n = Math.max(1, Math.min(60, parseInt(o.repetir, 10) || 1));
    var rows = [];
    for (var k = 0; k < n; k++) {
      var x = Object.assign({}, o);
      x.id = Utilities.getUuid().slice(0, 8);
      if (n > 1) {
        x.desc = (o.desc || o.sub || o.categoria) + ' (' + (k + 1) + '/' + n + ')';
        if (k > 0) x.status = 'Pendente';
      }
      rows.push(linha(x, somaMeses_(o.data, k)));
    }
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, CABECALHO.length).setValues(rows);
  } finally {
    lock.releaseLock();
  }
  return getDados_();
}

function excluirLancamento_(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = abaLanc_();
    var row = acharLinha_(sh, id);
    if (row) sh.deleteRow(row);
  } finally { lock.releaseLock(); }
  return getDados_();
}

function alternarStatus_(id) {
  var sh = abaLanc_();
  var row = acharLinha_(sh, id);
  if (row) {
    var v = sh.getRange(row, 3, 1, 6).getValues()[0]; // C..H
    var t = tipo_(v[0]);
    var novo = v[5] === 'Pendente' ? (t === 'Entrada' ? 'Recebido' : 'Pago') : 'Pendente';
    sh.getRange(row, 8).setValue(novo);
  }
  return getDados_();
}

function salvarCategoria_(tipo, categoria, sub) {
  adicionarCategoria_(tipo, categoria, sub);
  return getDados_();
}

function adicionarCategoria_(tipo, categoria, sub) {
  categoria = String(categoria || '').trim();
  sub = String(sub || '').trim();
  if (!categoria) return;
  var cat = ss_().getSheetByName(ABA_CAT);
  var t = tipo_(tipo);
  var last = cat.getLastRow();
  var vals = last >= 2 ? cat.getRange(2, 1, last - 1, 3).getValues() : [];
  for (var i = 0; i < vals.length; i++) {
    if (tipo_(vals[i][0]) === t && String(vals[i][1]).trim().toLowerCase() === categoria.toLowerCase()) {
      if (sub) {
        var subs = String(vals[i][2] || '').split(',').map(function (s) { return s.trim(); }).filter(String);
        var existe = subs.some(function (s) { return s.toLowerCase() === sub.toLowerCase(); });
        if (!existe) { subs.push(sub); cat.getRange(i + 2, 3).setValue(subs.join(', ')); }
      }
      return;
    }
  }
  cat.appendRow([t, categoria, sub]);
}
