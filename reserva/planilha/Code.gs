/**
 * 3S Moments – Reserva de datas
 * Cole este código em: Planilha → Extensões → Apps Script.
 * 1) Rode a função "configurarPlanilha" uma vez (cria as abas).
 * 2) Implantar → Nova implantação → App da Web → Executar como: Eu → Quem pode acessar: Qualquer pessoa.
 * Os dados dos clientes ficam SÓ nesta planilha (privada, na sua conta Google).
 */

const ABA_PEDIDOS = 'Solicitações';
const ABA_SERVICOS = 'Serviços';
const ABA_PACOTES = 'Pacotes';
const ABA_CONFIG = 'Configurações';

const COLUNAS = [
  ['recebido', 'Recebido em'], ['id', 'Protocolo'], ['status', 'Status'],
  ['servico', 'Serviço'], ['pacote', 'Pacote'], ['valor', 'Valor'], ['pagamento', 'Forma de pagamento'],
  ['nome', 'Nome'], ['doc', 'CPF/CNPJ'], ['nascimento', 'Nascimento'], ['whatsapp', 'WhatsApp'],
  ['email', 'E-mail'], ['instagram', 'Instagram'], ['cep', 'CEP'], ['endereco', 'Endereço'], ['numero', 'Número'],
  ['complemento', 'Complemento'], ['bairro', 'Bairro'], ['cidade', 'Cidade'], ['uf', 'UF'],
  ['data', 'Data do evento'], ['inicio', 'Início'], ['termino', 'Término'], ['tipo', 'Tipo de evento'],
  ['nomeEvento', 'Nome do evento / aniversariante'], ['local', 'Local'], ['enderecoEvento', 'Endereço do evento'],
  ['convidados', 'Convidados'], ['especiais', 'Momentos especiais'], ['obs', 'Observações'], ['aceite', 'Aceite LGPD'],
  ['anotacoes', 'Anotações internas']
];
const STATUS = ['Nova solicitação', 'Aguardando contato', 'Aguardando pagamento', 'Pagamento confirmado',
  'Reserva confirmada', 'Contrato enviado', 'Evento realizado', 'Cancelado'];
const SERVICOS = ['Casamentos', 'Casamento no cartório', 'Aniversários e festas', 'Ensaios fotográficos',
  'Ensaios de casal', 'Ensaios femininos', 'Ensaios de família', 'Fotografia corporativa',
  'Eventos empresariais', 'Outros eventos'];
const PACOTE_COLS = ['Serviço', 'Nome do pacote', 'Tempo de cobertura', 'Fotógrafos', 'Entrega das fotos',
  'Vídeo', 'Valor (R$)', 'Condições de pagamento', 'Ativo (SIM/NÃO)'];
const CONFIG = [
  ['WhatsApp da empresa (só números, com 55)', '5567991792818'],
  ['E-mail para avisos de nova solicitação', 'sfotoseventos@gmail.com'],
  ['Formas de pagamento (separadas por ;)', 'PIX;Cartão de crédito;Cartão de débito;Transferência bancária'],
  ['Texto exibido para PIX', ''],
  ['Texto exibido para Cartão de crédito', ''],
  ['Texto exibido para Cartão de débito', ''],
  ['Texto exibido para Transferência bancária', '']
];

/** Rode uma vez. Pode rodar de novo: não apaga nada que já exista. */
function configurarPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let p = ss.getSheetByName(ABA_PEDIDOS) || ss.insertSheet(ABA_PEDIDOS, 0);
  if (p.getLastRow() === 0) {
    p.appendRow(COLUNAS.map(c => c[1]));
    p.setFrozenRows(1);
    p.getRange(1, 1, 1, COLUNAS.length).setFontWeight('bold').setBackground('#1c1c1c').setFontColor('#ffffff');
    const regra = SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).build();
    p.getRange(2, 3, 2000, 1).setDataValidation(regra);
    p.getRange(1, 1, 2001, COLUNAS.length).createFilter();
    p.setColumnWidth(8, 200);
  }

  let s = ss.getSheetByName(ABA_SERVICOS) || ss.insertSheet(ABA_SERVICOS);
  if (s.getLastRow() === 0) {
    s.appendRow(['Serviço', 'Ativo (SIM/NÃO)']);
    SERVICOS.forEach(x => s.appendRow([x, 'SIM']));
    s.setFrozenRows(1); s.getRange(1, 1, 1, 2).setFontWeight('bold');
  }

  let k = ss.getSheetByName(ABA_PACOTES) || ss.insertSheet(ABA_PACOTES);
  if (k.getLastRow() === 0) {
    k.appendRow(PACOTE_COLS);
    k.setFrozenRows(1); k.getRange(1, 1, 1, PACOTE_COLS.length).setFontWeight('bold');
    k.getRange(2, 1, 500, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInRange(s.getRange('A2:A200'), true).build());
    k.getRange(2, 9, 500, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['SIM', 'NÃO'], true).build());
  }

  let c = ss.getSheetByName(ABA_CONFIG) || ss.insertSheet(ABA_CONFIG);
  if (c.getLastRow() === 0) {
    c.appendRow(['Configuração', 'Valor']);
    CONFIG.forEach(r => c.appendRow(r));
    c.setFrozenRows(1); c.getRange(1, 1, 1, 2).setFontWeight('bold'); c.setColumnWidth(1, 330); c.setColumnWidth(2, 420);
  }
  SpreadsheetApp.getUi && SpreadsheetApp.flush();
}

function lerConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const conf = {};
  ss.getSheetByName(ABA_CONFIG).getDataRange().getValues().slice(1).forEach(r => conf[r[0]] = String(r[1] || '').trim());
  const formas = (conf['Formas de pagamento (separadas por ;)'] || '').split(';').map(x => x.trim()).filter(String);
  const dadosPagamento = {};
  formas.forEach(f => { const t = conf['Texto exibido para ' + f]; if (t) dadosPagamento[f] = t; });
  const servicos = ss.getSheetByName(ABA_SERVICOS).getDataRange().getValues().slice(1)
    .filter(r => r[0] && String(r[1]).toUpperCase() !== 'NÃO').map(r => String(r[0]).trim());
  const pacotes = ss.getSheetByName(ABA_PACOTES).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1] && String(r[8]).toUpperCase() !== 'NÃO')
    .map(r => ({ servico: String(r[0]), nome: String(r[1]), cobertura: String(r[2] || ''), fotografos: String(r[3] || ''),
                 entrega: String(r[4] || ''), videos: String(r[5] || ''), valor: r[6] === '' ? '' : String(r[6]),
                 condicoes: String(r[7] || '') }));
  return { whatsapp: conf['WhatsApp da empresa (só números, com 55)'] || '5567991792818',
           email: conf['E-mail para avisos de nova solicitação'] || '',
           servicos, pacotes, pagamentos: formas, dadosPagamento };
}

/** O formulário lê serviços, pacotes e pagamentos daqui. Nunca devolve dados de clientes. */
function doGet(e) {
  const cfg = lerConfig_();
  delete cfg.email;
  return json_(cfg);
}

/** Recebe uma solicitação do formulário. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.site) return json_({ ok: true });                       // robô (campo invisível preenchido)
    const obrig = ['servico', 'nome', 'doc', 'whatsapp', 'email', 'data'];
    const faltando = obrig.filter(k => !String(d[k] || '').trim());
    if (faltando.length) return json_({ ok: false, erro: 'Campos obrigatórios: ' + faltando.join(', ') });

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_PEDIDOS);
    const docN = String(d.doc).replace(/\D/g, '');
    const linhas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, COLUNAS.length).getValues() : [];
    const iDoc = COLUNAS.findIndex(c => c[0] === 'doc'), iData = COLUNAS.findIndex(c => c[0] === 'data');
    const iId = COLUNAS.findIndex(c => c[0] === 'id');
    const dup = linhas.find(r => String(r[iDoc]).replace(/\D/g, '') === docN && fmtData_(r[iData]) === d.data);
    if (dup) return json_({ ok: true, duplicado: true, protocolo: dup[iId] });

    const protocolo = '3S-' + Utilities.formatDate(new Date(), 'America/Campo_Grande', 'yyMMdd') + '-' +
      Math.random().toString(36).slice(2, 6).toUpperCase();
    const v = Object.assign({}, d, { recebido: new Date(), id: protocolo, status: 'Nova solicitação', anotacoes: '' });
    sh.appendRow(COLUNAS.map(([k]) => limpar_(v[k])));

    const cfg = lerConfig_();
    if (cfg.email) {
      MailApp.sendEmail(cfg.email, `Nova solicitação de reserva – ${d.servico} – ${d.data}`,
        `Protocolo: ${protocolo}\nCliente: ${d.nome}\nWhatsApp: ${d.whatsapp}\nServiço: ${d.servico}\nPacote: ${d.pacote}\n` +
        `Data: ${d.data} (${d.inicio || ''} às ${d.termino || ''})\nLocal: ${d.local || ''}\n\n` +
        `Abra a planilha para ver todos os dados: ${SpreadsheetApp.getActiveSpreadsheet().getUrl()}`);
    }
    return json_({ ok: true, protocolo });
  } catch (err) {
    return json_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function limpar_(x) {
  if (x instanceof Date) return x;
  const s = String(x == null ? '' : x).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;   // impede fórmulas injetadas
}
function fmtData_(x) {
  return x instanceof Date ? Utilities.formatDate(x, 'America/Campo_Grande', 'yyyy-MM-dd') : String(x);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
