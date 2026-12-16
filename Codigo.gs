/**
 * ORÇAMENTO FECHADO: formulário + agenda ligados ao seu Google Agenda e a uma planilha
 *
 * COMO INSTALAR (uma vez só, uns 10 minutos):
 * 1. Crie uma Planilha Google nova chamada "Leads Orçamento Fechado".
 * 2. Na planilha: Extensões > Apps Script. Apague o que estiver lá e cole este código inteiro.
 * 3. No menu da esquerda, em "Serviços" (+), adicione "Google Calendar API" e clique em Adicionar.
 *    (É o que cria o link do Google Meet automaticamente.)
 * 4. Clique em Salvar (ícone de disquete).
 * 5. Clique em Implantar > Nova implantação > engrenagem > App da Web.
 *      Executar como: Eu
 *      Quem pode acessar: Qualquer pessoa
 *    Clique em Implantar e autorize com a sua conta Google
 *    (se aparecer "app não verificado": Avançado > Acessar).
 * 6. Copie a "URL do app da Web" e cole no agendar.html, na linha const SCRIPT_URL = "";
 *
 * Se mudar este código depois: Implantar > Gerenciar implantações > lápis > Versão: Nova versão > Implantar.
 * (Assim a URL continua a mesma.)
 */

const CONFIG = {
  CALENDAR_ID: 'primary',                // sua agenda principal do Google
  TIMEZONE: 'America/Sao_Paulo',
  DURATION_MIN: 45,                      // duração da reunião
  DAYS_AHEAD: 14,                        // quantos dias à frente mostrar
  WORK_DAYS: [1, 2, 3, 4, 5],            // 1 = segunda ... 7 = domingo
  TIMES: ['09:00', '10:00', '11:00', '14:00', '15:00', '16:00', '17:00'],
  MIN_NOTICE_HOURS: 12,                  // antecedência mínima para agendar
  SHEET_NAME: 'Leads',
  EVENT_TITLE: 'Reunião Orçamento Fechado'
};

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'slots') {
    return json_({ slots: getFreeSlots_() });
  }
  return json_({ ok: true });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const a = data.answers || {};
    let meetLink = '';

    if (data.qualified && data.slot) {
      if (getFreeSlots_().indexOf(data.slot) === -1) {
        return json_({ ok: false, error: 'slot_taken' });
      }
      meetLink = createEvent_(data.slot, a);
    }

    saveLead_(a, data.qualified, data.slot, meetLink);
    return json_({ ok: true, meet: meetLink });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getFreeSlots_() {
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID) || CalendarApp.getDefaultCalendar();
  const now = new Date();
  const until = new Date(now.getTime() + (CONFIG.DAYS_AHEAD + 1) * 86400000);
  const busy = cal.getEvents(now, until)
    .filter(function (ev) { return !ev.isAllDayEvent(); })
    .map(function (ev) { return [ev.getStartTime().getTime(), ev.getEndTime().getTime()]; });

  const minStart = now.getTime() + CONFIG.MIN_NOTICE_HOURS * 3600000;
  const dur = CONFIG.DURATION_MIN * 60000;
  const out = [];

  for (let i = 0; i <= CONFIG.DAYS_AHEAD; i++) {
    const day = new Date(now.getTime() + i * 86400000);
    const dow = Number(Utilities.formatDate(day, CONFIG.TIMEZONE, 'u'));
    if (CONFIG.WORK_DAYS.indexOf(dow) === -1) continue;
    const ymd = Utilities.formatDate(day, CONFIG.TIMEZONE, 'yyyy-MM-dd');

    CONFIG.TIMES.forEach(function (t) {
      const start = new Date(ymd + 'T' + t + ':00-03:00').getTime();
      const end = start + dur;
      if (start < minStart) return;
      const clash = busy.some(function (b) { return start < b[1] && end > b[0]; });
      if (!clash) out.push(new Date(start).toISOString());
    });
  }
  return out;
}

function createEvent_(slotIso, a) {
  const start = new Date(slotIso);
  const end = new Date(start.getTime() + CONFIG.DURATION_MIN * 60000);
  const title = CONFIG.EVENT_TITLE + ' | ' + (a.nome || '');
  const description = [
    'Nome: ' + (a.nome || ''),
    'WhatsApp: ' + (a.whatsapp || ''),
    'E-mail: ' + (a.email || ''),
    'Papel: ' + (a.papel || ''),
    'Cadeiras: ' + (a.cadeiras || ''),
    'Orçamentos por mês: ' + (a.orcamentos || ''),
    'Investimento: ' + (a.investimento || ''),
    'Tratamento que mais fica parado: ' + (a.tratamento || '')
  ].join('\n');

  // Com Google Meet (precisa do serviço "Google Calendar API" ativado no passo 3)
  try {
    const ev = Calendar.Events.insert({
      summary: title,
      description: description,
      start: { dateTime: start.toISOString(), timeZone: CONFIG.TIMEZONE },
      end: { dateTime: end.toISOString(), timeZone: CONFIG.TIMEZONE },
      attendees: a.email ? [{ email: a.email }] : [],
      conferenceData: { createRequest: { requestId: Utilities.getUuid(), conferenceSolutionKey: { type: 'hangoutsMeet' } } }
    }, CONFIG.CALENDAR_ID, { conferenceDataVersion: 1, sendUpdates: 'all' });
    return ev.hangoutLink || '';
  } catch (err) {
    // Sem o serviço ativado: cria o evento sem link do Meet
    const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR_ID) || CalendarApp.getDefaultCalendar();
    cal.createEvent(title, start, end, { description: description, guests: a.email || '', sendInvites: true });
    return '';
  }
}

function saveLead_(a, qualified, slotIso, meetLink) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEET_NAME);
    sh.appendRow(['Data', 'Nome', 'E-mail', 'WhatsApp', 'Papel', 'Cadeiras', 'Orçamentos/mês',
                  'Investimento', 'Tratamento parado', 'Qualificado', 'Reunião', 'Link Meet']);
    sh.setFrozenRows(1);
  }
  const reuniao = slotIso ? Utilities.formatDate(new Date(slotIso), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm') : '';
  sh.appendRow([
    Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm'),
    a.nome || '', a.email || '', a.whatsapp || '', a.papel || '', a.cadeiras || '',
    a.orcamentos || '', a.investimento || '', a.tratamento || '',
    qualified ? 'Sim' : 'Não', reuniao, meetLink || ''
  ]);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
