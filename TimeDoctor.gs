/**
 * Time Doctor -> Planilha de horas
 *
 * Importa as horas de Chegada/Saída do Time Doctor 2 (API api2.timedoctor.com)
 * para a aba do mês aberta na planilha. Cada sequência contínua de trabalho
 * (sem intervalo entre as tarefas) vira um par Chegada/Saída, como fazia a
 * extensão TDCopiarHoras.
 *
 * Instalação e uso: https://github.com/diogoan/TDImportarHoras
 *
 * @OnlyCurrentDoc
 */

const TD_API = 'https://api2.timedoctor.com/api/1.0';

const CONFIG = {
  // Fuso das horas. Vazio = fuso do seu usuário no Time Doctor (ou o da planilha).
  timeZone: '',
  // Intervalos separados por até este tempo contam como contínuos.
  gapToleranceSeconds: 60,
  // Períodos menores que isso são ignorados (ex.: timer ligado 3 segundos por engano).
  minBlockSeconds: 60,
  // Conta o tempo de reuniões (integração com calendário) como trabalhado.
  includeMeetings: true,
  // Modos do worklog que NÃO contam como trabalho.
  nonWorkModes: ['break', 'paidBreak', 'unpaidBreak', 'paidLeave', 'unpaidLeave'],
  // A API recomenda consultas de no máximo 7 dias.
  maxDaysPerRequest: 7,
};

const NOTE_PREFIX = 'Time Doctor:';
const DAY_MS = 24 * 60 * 60 * 1000;

// ---------------------------------------------------------------------------
// Menu
// ---------------------------------------------------------------------------

/**
 * Cria o menu "Time Doctor". Chame dentro do onOpen do projeto:
 *
 *   function onOpen(e) {
 *     addTimeDoctorMenu();
 *   }
 *
 * (Não definimos onOpen aqui para não substituir um onOpen que o projeto já tenha.)
 */
function addTimeDoctorMenu() {
  SpreadsheetApp.getUi()
    .createMenu('Time Doctor')
    .addItem('Importar horas das linhas selecionadas', 'importSelectedRows')
    .addItem('Importar horas do mês (dias vazios até ontem)', 'importMonth')
    .addSeparator()
    .addItem('Conectar ao Time Doctor…', 'showConnectDialog')
    .addItem('Desconectar', 'disconnect')
    .addToUi();
}

/** Importa os dias das linhas selecionadas, substituindo o que já estiver preenchido. */
function importSelectedRows() {
  withErrorAlert_(() => {
    const ui = SpreadsheetApp.getUi();
    const sheet = SpreadsheetApp.getActiveSheet();
    const layout = getLayout_(sheet);

    const rowNumbers = [];
    for (const range of sheet.getActiveRangeList().getRanges()) {
      for (let r = range.getRow(); r <= range.getLastRow(); r++) {
        if (r > layout.headerRow) rowNumbers.push(r);
      }
    }
    const days = readDayRows_(sheet, layout, rowNumbers);
    if (!days.length) {
      ui.alert('Selecione as linhas dos dias que deseja importar (qualquer célula da linha).');
      return;
    }

    const filled = days.filter(d => d.hasTimes);
    if (filled.length) {
      const answer = ui.alert(
        'Substituir horas?',
        `${filled.length} dia(s) selecionado(s) já têm horas (${filled.map(d => d.label).join(', ')}).\n` +
          'Substituir pelas horas do Time Doctor?',
        ui.ButtonSet.YES_NO);
      if (answer !== ui.Button.YES) return;
    }

    const result = importDays_(sheet, layout, days);
    ui.alert('Importação concluída', summary_(result, []), ui.ButtonSet.OK);
  });
}

/** Preenche todos os dias da aba até ontem que ainda estão sem horas. */
function importMonth() {
  withErrorAlert_(() => {
    const ui = SpreadsheetApp.getUi();
    const sheet = SpreadsheetApp.getActiveSheet();
    const layout = getLayout_(sheet);

    const rowNumbers = [];
    for (let r = layout.headerRow + 1; r <= sheet.getLastRow(); r++) rowNumbers.push(r);
    const today = formatDate_(new Date(), spreadsheetTimeZone_(), 'yyyy-MM-dd');
    const days = readDayRows_(sheet, layout, rowNumbers).filter(d => d.key < today);
    if (!days.length) {
      ui.alert('Nenhum dia anterior a hoje encontrado nesta aba.');
      return;
    }

    const kept = days.filter(d => d.hasTimes);
    const toFill = days.filter(d => !d.hasTimes);
    if (!toFill.length) {
      ui.alert('Todos os dias até ontem já estão preenchidos. Para substituir algum, selecione as linhas e use "Importar horas das linhas selecionadas".');
      return;
    }

    const result = importDays_(sheet, layout, toFill);
    ui.alert('Importação concluída', summary_(result, kept), ui.ButtonSet.OK);
  });
}

// ---------------------------------------------------------------------------
// Conexão (token da API)
// ---------------------------------------------------------------------------

function showConnectDialog() {
  const props = ensureExpiry_(PropertiesService.getUserProperties().getProperties());
  const template = HtmlService.createTemplate(CONNECT_DIALOG_HTML);
  template.email = props.email || '';
  template.status = props.token
    ? `Conectado como ${props.userName || props.email} (${props.companyName})` +
      (props.expires ? ` até ${formatIsoDate_(props.expires)}.` : '.')
    : 'Não conectado.';
  SpreadsheetApp.getUi().showModalDialog(
    template.evaluate().setWidth(380).setHeight(330),
    'Conectar ao Time Doctor');
}

/**
 * Chamado pelo diálogo. A senha é usada só nesta chamada para gerar um token
 * de leitura (válido por 6 meses); ela não é armazenada.
 */
function connect(email, password, totpCode) {
  email = String(email || '').trim();
  if (!email || !password) throw new Error('Informe e-mail e senha.');

  const payload = { email: email, password: String(password), permissions: 'read' };
  if (totpCode && String(totpCode).trim()) payload.totpCode = String(totpCode).trim();

  const loginAt = Date.now();
  const response = UrlFetchApp.fetch(TD_API + '/authorization/login', {
    method: 'post',
    contentType: 'application/json',
    headers: { Accept: 'application/json' },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  const body = parseJson_(response.getContentText());
  const code = response.getResponseCode();
  if (code !== 200) {
    const messages = {
      invalidCredentials: 'E-mail ou senha incorretos. Se você entra no Time Doctor pelo Google, crie uma senha em "Forgot password?" na tela de login.',
      totpNeeded: 'Sua conta usa verificação em duas etapas: informe o código 2FA.',
      invalidTotpCode: 'Código 2FA inválido.',
    };
    throw new Error(messages[body.error] || `Erro ${code} do Time Doctor: ${body.message || response.getContentText()}`);
  }

  const data = body.data || {};
  const companies = data.companies || [];
  if (!data.token || !companies.length) throw new Error('O Time Doctor não retornou token ou empresa para esta conta.');
  const company = pickCompany_(companies);

  // A resposta do login não traz a expiração (apesar da documentação): ela vem da lista de tokens.
  const info = tokenInfo_(data.token, loginAt);
  const expires = toIsoDate_(data.expires) || info.expires;

  const props = PropertiesService.getUserProperties();
  const previousToken = props.getProperty('token');
  props.setProperties({
    token: data.token,
    expires: expires,
    userId: data.id,
    userName: data.name || '',
    email: email,
    companyId: company.id,
    companyName: company.name || '',
    timeZone: company.timezone || data.timezones || '',
  });

  // Cada conexão gera um token novo: invalida os que este script criou antes.
  if (previousToken && previousToken !== data.token) logout_(previousToken);
  info.staleIds.forEach(id => apiGet_(data.token, '/logout/by-id?id=' + encodeURIComponent(id)));

  return `Conectado como ${data.name || email} (${company.name}). ` +
    (expires ? `O acesso vale até ${formatIsoDate_(expires)}.` : 'O acesso vale por 6 meses.');
}

function disconnect() {
  const props = PropertiesService.getUserProperties();
  const token = props.getProperty('token');
  if (token) logout_(token);
  ['token', 'expires', 'userId', 'userName', 'companyId', 'companyName', 'timeZone']
    .forEach(k => props.deleteProperty(k));
  SpreadsheetApp.getUi().alert('Desconectado do Time Doctor.');
}

/** Invalida o token no Time Doctor (melhor esforço). */
function logout_(token) {
  apiGet_(token, '/logout');
}

/** GET na API sem lançar erro HTTP; retorna {code, body}. */
function apiGet_(token, path) {
  const response = UrlFetchApp.fetch(TD_API + path, {
    headers: { Authorization: 'JWT ' + token, Accept: 'application/json' },
    muteHttpExceptions: true,
  });
  return { code: response.getResponseCode(), body: parseJson_(response.getContentText()) };
}

/**
 * Procura este token na lista de tokens ativos do usuário (GET /users/tokens) e
 * retorna a expiração dele e os ids dos outros tokens criados por este mesmo
 * script (mesmo User-Agent). A lista só mostra o final de cada token, então o
 * token é reconhecido pelo final. Se não der para reconhecer, usa o único token
 * criado desde createdSince (o login que acabou de acontecer) só para a
 * expiração, sem invalidar nada.
 * @return {{expires:string, staleIds:string[]}}
 */
function tokenInfo_(token, createdSince) {
  const none = { expires: '', staleIds: [] };
  const result = apiGet_(token, '/users/tokens?sort=_createdAt&limit=100');
  if (result.code !== 200 || !Array.isArray(result.body.data)) return none;
  const list = result.body.data;

  const tail = t => String(t.token || '').replace(/^[*•.…\s]+/, '');
  const isThis = t => tail(t).length >= 4 && String(token).slice(-tail(t).length) === tail(t);
  const matches = list.filter(isThis);
  if (matches.length === 1) {
    const self = matches[0];
    const staleIds = self.userAgent
      ? list.filter(t => !isThis(t) && t.id && t.userAgent === self.userAgent).map(t => t.id)
      : [];
    return { expires: toIsoDate_(self.expiresAt), staleIds: staleIds };
  }
  if (createdSince) {
    const recent = list.filter(t => Date.parse(t.createdAt) >= createdSince - 2 * 60 * 1000);
    if (recent.length === 1) return { expires: toIsoDate_(recent[0].expiresAt), staleIds: [] };
  }
  return none;
}

/** Conexões feitas antes desta versão não guardaram a expiração: busca e guarda. */
function ensureExpiry_(props) {
  if (!props.token || toIsoDate_(props.expires)) return props;
  const expires = tokenInfo_(props.token).expires;
  if (expires) {
    PropertiesService.getUserProperties().setProperty('expires', expires);
    props.expires = expires;
  }
  return props;
}

function pickCompany_(companies) {
  if (companies.length === 1) return companies[0];
  // Mais de uma empresa: usa a que teve rastreamento mais recente.
  const lastActive = c => Date.parse((c.lastTrack && (c.lastTrack.activeAt || c.lastTrack.updatedAt)) || 0) || 0;
  return companies.slice().sort((a, b) => lastActive(b) - lastActive(a))[0];
}

function getAuth_() {
  const p = PropertiesService.getUserProperties().getProperties();
  if (!p.token) throw new Error('Conecte-se primeiro: menu Time Doctor > Conectar ao Time Doctor…');
  ensureExpiry_(p);
  if (p.expires && Date.parse(p.expires) < Date.now()) {
    throw new Error('Seu acesso ao Time Doctor expirou. Conecte-se de novo: menu Time Doctor > Conectar ao Time Doctor…');
  }
  return p;
}

// ---------------------------------------------------------------------------
// Importação
// ---------------------------------------------------------------------------

/**
 * Busca o worklog dos dias, monta os pares Chegada/Saída e grava nas linhas.
 * @param {{row:number,key:string,label:string,note:string}[]} days
 */
function importDays_(sheet, layout, days) {
  const auth = getAuth_();
  const tz = CONFIG.timeZone || auth.timeZone || spreadsheetTimeZone_();
  const keys = days.map(d => d.key).sort();

  const intervals = fetchWorklog_(auth, keys[0], keys[keys.length - 1]);
  const blocksByDay = groupBlocksByDay_(buildBlocks_(intervals), tz);

  const maxPairs = layout.pairs.length;
  const result = { filled: [], noData: [], tooMany: [], auth: auth };
  const toWrite = [];
  for (const day of days) {
    const blocks = blocksByDay[day.key] || [];
    if (!blocks.length) {
      const weekDay = new Date(dateKeyToUtc_(day.key)).getUTCDay();
      if (weekDay !== 0 && weekDay !== 6) result.noData.push(day.label); // fim de semana vazio é o normal
    } else if (blocks.length > maxPairs) {
      // Não junta períodos automaticamente: o dia fica como está e é avisado.
      result.tooMany.push({ day: day, blocks: blocks });
    } else {
      toWrite.push({ day: day, blocks: blocks });
    }
  }

  if (result.tooMany.length) {
    const ui = SpreadsheetApp.getUi();
    ui.alert(`Dias com mais de ${maxPairs} períodos`, tooManyMessage_(result.tooMany, maxPairs, tz), ui.ButtonSet.OK);
  }

  for (const item of toWrite) {
    writeDay_(sheet, layout, item.day, item.blocks, tz);
    result.filled.push(item.day.label);
  }
  SpreadsheetApp.flush();
  return result;
}

/** Texto do aviso dos dias com mais períodos do que pares de colunas. */
function tooManyMessage_(tooMany, maxPairs, tz) {
  const time = ms => formatDate_(new Date(ms), tz, 'H:mm');
  const lines = tooMany.map(({ day, blocks }) => {
    const periods = blocks.map(b => `${time(b.s)}–${time(b.e)}`).join(', ');
    const gaps = blocks.slice(1).map((b, i) => `${time(blocks[i].e)}–${time(b.s)} (${formatGap_(b.s - blocks[i].e)})`).join(', ');
    return `${day.label} – ${blocks.length} períodos: ${periods}\n      intervalos: ${gaps}`;
  });
  return `Estes dias têm mais períodos de trabalho no Time Doctor do que os ${maxPairs} pares de ` +
    'Chegada/Saída da planilha e NÃO serão importados (as linhas ficam como estão):\n\n' +
    lines.join('\n\n') +
    '\n\nSe for o caso, junte os períodos no Time Doctor (adicionando tempo no intervalo entre eles) ' +
    'e importe esses dias de novo com "Importar horas das linhas selecionadas". ' +
    'Os demais dias serão importados normalmente.';
}

/** Retorna os intervalos trabalhados [{s, e, mode}] (ms UTC) que cobrem os dias pedidos. */
function fetchWorklog_(auth, firstKey, lastKey) {
  // Janela folgada (±14h) para cobrir qualquer fuso; o agrupamento por dia filtra depois.
  const from = dateKeyToUtc_(firstKey) - 14 * 3600 * 1000;
  const to = Math.min(dateKeyToUtc_(lastKey) + DAY_MS + 14 * 3600 * 1000, Date.now() + 60 * 1000);

  const seen = {};
  const intervals = [];
  for (let start = from; start < to; start += CONFIG.maxDaysPerRequest * DAY_MS) {
    const end = Math.min(start + CONFIG.maxDaysPerRequest * DAY_MS, to);
    const params = {
      company: auth.companyId,
      user: auth.userId,
      from: new Date(start).toISOString(),
      to: new Date(end).toISOString(),
    };
    if (CONFIG.includeMeetings) params['include-meeting'] = 'true';
    const query = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');

    const response = UrlFetchApp.fetch(TD_API + '/activity/worklog?' + query, {
      headers: { Authorization: 'JWT ' + auth.token, Accept: 'application/json' },
      muteHttpExceptions: true,
    });
    const code = response.getResponseCode();
    const body = parseJson_(response.getContentText());
    if (code === 401) {
      PropertiesService.getUserProperties().deleteProperty('token');
      throw new Error('O Time Doctor recusou o acesso (token inválido ou expirado). Conecte-se de novo: menu Time Doctor > Conectar ao Time Doctor…');
    }
    if (code !== 200) throw new Error(`Erro ${code} do Time Doctor: ${body.message || response.getContentText()}`);

    // data vem agrupado por usuário: [[...intervalos]]
    for (const item of [].concat(...(body.data || []))) {
      if (!item || !item.start || !(item.time > 0)) continue;
      const s = Date.parse(item.start);
      const e = s + Math.round(item.time * 1000);
      const id = s + '|' + e + '|' + item.mode;
      if (seen[id]) continue;
      seen[id] = true;
      intervals.push({ s: s, e: e, mode: item.mode });
    }
  }
  return intervals;
}

/** Junta intervalos contínuos (ou sobrepostos) de trabalho em blocos. */
function buildBlocks_(intervals) {
  const tolerance = CONFIG.gapToleranceSeconds * 1000;
  const work = intervals
    .filter(i => CONFIG.nonWorkModes.indexOf(i.mode) < 0)
    .sort((a, b) => a.s - b.s);

  const blocks = [];
  for (const i of work) {
    const last = blocks[blocks.length - 1];
    if (last && i.s - last.e <= tolerance) {
      last.e = Math.max(last.e, i.e);
    } else {
      blocks.push({ s: i.s, e: i.e });
    }
  }
  return blocks.filter(b => b.e - b.s >= CONFIG.minBlockSeconds * 1000);
}

/** Agrupa os blocos pelo dia (no fuso informado) em que começaram. */
function groupBlocksByDay_(blocks, tz) {
  const byDay = {};
  for (const b of blocks) {
    const key = formatDate_(new Date(b.s), tz, 'yyyy-MM-dd');
    (byDay[key] = byDay[key] || []).push(b);
  }
  return byDay;
}

/** Grava os blocos do dia (no máximo um por par de colunas) e limpa os pares que sobrarem. */
function writeDay_(sheet, layout, day, blocks, tz) {
  const time = ms => formatDate_(new Date(ms), tz, 'H:mm') + ':00'; // trunca os segundos, como o Time Doctor exibe
  const values = [];
  layout.pairs.forEach((pair, i) => {
    const block = blocks[i];
    values.push(block ? time(block.s) : '', block ? time(block.e) : '');
  });

  const cols = [].concat(...layout.pairs);
  const contiguous = cols.every((c, i) => c === cols[0] + i);
  if (contiguous) {
    sheet.getRange(day.row, cols[0], 1, cols.length).setValues([values]);
  } else {
    cols.forEach((c, i) => sheet.getRange(day.row, c).setValue(values[i]));
  }

  // Versões anteriores do script deixavam uma nota ao juntar períodos; ela deixa de valer.
  if (day.note && day.note.indexOf(NOTE_PREFIX) === 0) sheet.getRange(day.row, cols[0]).clearNote();
}

// ---------------------------------------------------------------------------
// Leitura da aba
// ---------------------------------------------------------------------------

/**
 * Encontra a linha de cabeçalho (Data ... Chegada | Saída ...) e as colunas.
 * @return {{headerRow:number, dateCol:number, pairs:number[][]}} colunas 1-based
 */
function getLayout_(sheet) {
  const lastRow = Math.min(sheet.getLastRow(), 20);
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) throw new Error('A aba está vazia.');
  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();

  for (let r = 0; r < values.length; r++) {
    const row = values[r].map(v => String(v).trim().toLowerCase());
    const dateCol = row.indexOf('data');
    if (dateCol < 0) continue;
    const ins = [];
    const outs = [];
    row.forEach((v, c) => {
      if (v === 'chegada' || v === 'entrada') ins.push(c + 1);
      else if (v === 'saída' || v === 'saida') outs.push(c + 1);
    });
    if (ins.length && ins.length === outs.length && ins.every((c, i) => c < outs[i])) {
      return { headerRow: r + 1, dateCol: dateCol + 1, pairs: ins.map((c, i) => [c, outs[i]]) };
    }
  }
  throw new Error('Não encontrei o cabeçalho com "Data" e as colunas "Chegada"/"Saída" nesta aba. Abra a aba do mês antes de importar.');
}

/** Linhas (dentre rowNumbers) que têm uma data na coluna Data. */
function readDayRows_(sheet, layout, rowNumbers) {
  const rows = rowNumbers.filter((r, i, all) => all.indexOf(r) === i).sort((a, b) => a - b);
  if (!rows.length) return [];
  const first = rows[0];
  const count = rows[rows.length - 1] - first + 1;
  const cols = [].concat(...layout.pairs);
  const lastCol = Math.max(layout.dateCol, ...cols);

  const values = sheet.getRange(first, 1, count, lastCol).getValues();
  const notes = sheet.getRange(first, cols[0], count, 1).getNotes();
  const tz = spreadsheetTimeZone_();

  const days = [];
  for (const r of rows) {
    const rowValues = values[r - first];
    const date = rowValues[layout.dateCol - 1];
    if (Object.prototype.toString.call(date) !== '[object Date]' || isNaN(date.getTime())) continue;
    days.push({
      row: r,
      key: formatDate_(date, tz, 'yyyy-MM-dd'),
      label: formatDate_(date, tz, 'dd/MM'),
      hasTimes: cols.some(c => rowValues[c - 1] !== '' && rowValues[c - 1] !== null),
      note: notes[r - first][0],
    });
  }
  return days;
}

// ---------------------------------------------------------------------------
// Utilidades
// ---------------------------------------------------------------------------

function summary_(result, kept) {
  const lines = [`Dias preenchidos: ${result.filled.length ? result.filled.join(', ') : 'nenhum'}`];
  if (result.noData.length) lines.push(`Dias úteis sem horas no Time Doctor (não alterados): ${result.noData.join(', ')}`);
  if (kept.length) lines.push(`Já preenchidos (mantidos): ${kept.map(d => d.label).join(', ')}`);
  if (result.tooMany.length) {
    lines.push(`NÃO importados, com períodos demais (veja o aviso anterior): ${result.tooMany.map(t => t.day.label).join(', ')}`);
  }
  const expires = Date.parse(result.auth.expires);
  if (expires && expires - Date.now() < 15 * DAY_MS) {
    lines.push(`\nAtenção: o acesso ao Time Doctor expira em ${formatIsoDate_(result.auth.expires)}. Conecte-se de novo antes disso.`);
  }
  return lines.join('\n');
}

function withErrorAlert_(fn) {
  try {
    fn();
  } catch (err) {
    SpreadsheetApp.getUi().alert('Time Doctor', err.message || String(err), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function spreadsheetTimeZone_() {
  return SpreadsheetApp.getActive().getSpreadsheetTimeZone();
}

function formatDate_(date, tz, pattern) {
  return Utilities.formatDate(date, tz, pattern);
}

/** Data ISO, epoch (s ou ms) ou vazio -> ISO 8601, ou '' se não der para ler. */
function toIsoDate_(value) {
  if (value === null || value === undefined || value === '') return '';
  let ms = /^\d+$/.test(String(value)) ? Number(value) : Date.parse(String(value));
  if (ms && ms < 1e11) ms *= 1000; // epoch em segundos
  return ms ? new Date(ms).toISOString() : '';
}

function formatIsoDate_(iso) {
  const ms = Date.parse(iso);
  return ms ? formatDate_(new Date(ms), spreadsheetTimeZone_(), 'dd/MM/yyyy') : '?';
}

/** Duração de um intervalo: "15 min" ou "1h05". */
function formatGap_(ms) {
  const minutes = Math.round(ms / 60000);
  return minutes < 60 ? `${minutes} min` : `${Math.floor(minutes / 60)}h${String(minutes % 60).padStart(2, '0')}`;
}

function dateKeyToUtc_(key) {
  const p = key.split('-').map(Number);
  return Date.UTC(p[0], p[1] - 1, p[2]);
}

function parseJson_(text) {
  try {
    return JSON.parse(text);
  } catch (e) {
    return {};
  }
}

const CONNECT_DIALOG_HTML = `<!DOCTYPE html>
<html>
<head>
<base target="_top">
<style>
  body { font-family: Arial, sans-serif; font-size: 13px; margin: 0; padding: 4px 2px; color: #202124; }
  label { display: block; margin-top: 10px; font-weight: bold; }
  input { width: 100%; box-sizing: border-box; padding: 6px; margin-top: 4px; font-size: 13px; }
  .status { color: #5f6368; margin-bottom: 4px; }
  .hint { color: #5f6368; font-size: 12px; margin-top: 10px; }
  .msg { margin-top: 10px; min-height: 18px; }
  .error { color: #c5221f; }
  .ok { color: #188038; }
  button { margin-top: 12px; padding: 7px 16px; background: #1a73e8; color: #fff; border: 0; border-radius: 4px; cursor: pointer; }
  button:disabled { background: #9aa0a6; cursor: default; }
</style>
</head>
<body>
  <div class="status"><?= status ?></div>
  <form id="f">
    <label>E-mail do Time Doctor<input id="email" type="email" required value="<?= email ?>"></label>
    <label>Senha<input id="password" type="password" required autocomplete="current-password"></label>
    <label>Código 2FA (se usar)<input id="totp" inputmode="numeric" autocomplete="one-time-code"></label>
    <button id="go" type="submit">Conectar</button>
  </form>
  <div id="msg" class="msg"></div>
  <div class="hint">A senha só é usada para gerar um token de leitura (válido por 6 meses) e não fica salva.</div>
<script>
  document.getElementById('f').addEventListener('submit', function (e) {
    e.preventDefault();
    var go = document.getElementById('go');
    var msg = document.getElementById('msg');
    go.disabled = true;
    msg.className = 'msg';
    msg.textContent = 'Conectando…';
    google.script.run
      .withSuccessHandler(function (text) {
        msg.className = 'msg ok';
        msg.textContent = text;
        document.getElementById('password').value = '';
        setTimeout(function () { google.script.host.close(); }, 2500);
      })
      .withFailureHandler(function (err) {
        msg.className = 'msg error';
        msg.textContent = err.message || String(err);
        go.disabled = false;
      })
      .connect(document.getElementById('email').value,
               document.getElementById('password').value,
               document.getElementById('totp').value);
  });
</script>
</body>
</html>`;
