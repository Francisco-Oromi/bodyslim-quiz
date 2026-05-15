// ═══════════════════════════════════════════════════════════════════════════
// BODY RESET · Google Apps Script Backend
// ───────────────────────────────────────────────────────────────────────────
// COMO INSTALAR:
//   1. Abra sua planilha do Google Sheets (a mesma do webhook atual)
//   2. Menu: Extensões → Apps Script
//   3. Apague tudo e cole este código
//   4. Salve (Ctrl+S)
//   5. Clique em "Implantar" → "Nova implantação"
//   6. Tipo: "App da Web"
//   7. Executar como: "Eu"
//   8. Quem tem acesso: "Qualquer pessoa"
//   9. Clique em "Implantar" e copie a URL gerada
//  10. No quiz (index.html), substitua WEBHOOK_URL pela nova URL
//  11. No dashboard, cole a URL no campo "URL da API"
// ═══════════════════════════════════════════════════════════════════════════

var LEADS_SHEET  = 'Leads';
var EVENTS_SHEET = 'Eventos';

function getSheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (name === LEADS_SHEET) {
      sh.appendRow([
        'Data/Hora','Session ID','Nome','WhatsApp','Horário',
        'Q1 – Queixa','Q2 – Acorda','Q3 – Comida','Q4 – Tentativas',
        'Q5 – Impediu','IMC','Q7 – Prazo','Q8 – Sentimento',
        'Protocolo','UTM Source','UTM Medium','UTM Campaign',
        'UTM Content','UTM Term','FBClid','GClid','Página'
      ]);
      sh.getRange(1,1,1,22).setFontWeight('bold').setBackground('#C9847A').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
    if (name === EVENTS_SHEET) {
      sh.appendRow([
        'Data/Hora','Session ID','Evento','Step','Dado/Resposta',
        'Nome','WhatsApp','UTM Source','UTM Medium','UTM Campaign','FBClid','Página'
      ]);
      sh.getRange(1,1,1,12).setFontWeight('bold').setBackground('#1E1614').setFontColor('#fff');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

// ── POST: recebe todos os eventos do quiz ───────────────────────────────────
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ts   = Utilities.formatDate(new Date(), 'GMT-3', 'dd/MM/yyyy HH:mm:ss');

    // Sempre grava em Eventos
    getSheet(EVENTS_SHEET).appendRow([
      ts,
      data.session_id   || '',
      data.evento       || 'form_submit',
      data.step         || '',
      data.dado         || data.answer || '',
      data.nome         || '',
      data.phone        || '',
      data.utm_source   || '',
      data.utm_medium   || '',
      data.utm_campaign || '',
      data.fbclid       || '',
      data.pagina       || ''
    ]);

    // Se for submissão final, grava em Leads também
    if (!data.evento || data.evento === 'form_submit') {
      getSheet(LEADS_SHEET).appendRow([
        ts,
        data.session_id    || '',
        data.nome          || '',
        data.phone         || '',
        data.horario       || '',
        data.q1            || '',
        data.q2            || '',
        data.q3            || '',
        data.q4            || '',
        data.q5            || '',
        data.imc           || '',
        data.q7            || '',
        data.q8            || '',
        data.protocolo     || '',
        data.utm_source    || '',
        data.utm_medium    || '',
        data.utm_campaign  || '',
        data.utm_content   || '',
        data.utm_term      || '',
        data.fbclid        || '',
        data.gclid         || '',
        data.pagina        || ''
      ]);
    }

    return ContentService
      .createTextOutput(JSON.stringify({status:'ok'}))
      .setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({status:'error', message:err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── GET: serve dados agregados para o dashboard ─────────────────────────────
function doGet(e) {
  try {
    var tz      = 'GMT-3';
    var now     = new Date();
    var todayStr = Utilities.formatDate(now, tz, 'dd/MM/yyyy');

    // ── Leads ──────────────────────────────────────────────────────────────
    var lSheet = getSheet(LEADS_SHEET);
    var lData  = lSheet.getLastRow() > 1
      ? lSheet.getRange(2, 1, lSheet.getLastRow()-1, 22).getValues()
      : [];

    var leads = [];
    var distQ1 = {}, distImc = {}, distUtm = {}, distHorario = {}, distProtocolo = {};

    lData.forEach(function(row, i) {
      var lead = {
        id:           i + 1,
        timestamp:    row[0]  ? row[0].toString() : '',
        session_id:   row[1]  || '',
        nome:         row[2]  || '',
        phone:        row[3]  || '',
        horario:      row[4]  || '',
        q1:           row[5]  || '',
        q2:           row[6]  || '',
        q3:           row[7]  || '',
        q4:           row[8]  || '',
        q5:           row[9]  || '',
        imc:          row[10] || '',
        q7:           row[11] || '',
        q8:           row[12] || '',
        protocolo:    row[13] || '',
        utm_source:   row[14] || '',
        utm_medium:   row[15] || '',
        utm_campaign: row[16] || '',
        fbclid:       row[19] || '',
        pagina:       row[21] || ''
      };
      leads.push(lead);

      // distribuições
      if (lead.q1)       distQ1[lead.q1]            = (distQ1[lead.q1]||0)            + 1;
      if (lead.protocolo) distProtocolo[lead.protocolo] = (distProtocolo[lead.protocolo]||0) + 1;
      var imcCls = (lead.imc.match(/\(([^)]+)\)/) || [])[1] || lead.imc || 'N/A';
      distImc[imcCls] = (distImc[imcCls]||0) + 1;
      var src = lead.utm_source || 'Direto';
      distUtm[src] = (distUtm[src]||0) + 1;
      if (lead.horario) distHorario[lead.horario] = (distHorario[lead.horario]||0) + 1;
    });

    var totalLeads   = leads.length;
    var todayLeads   = leads.filter(function(l){ return l.timestamp.indexOf(todayStr) === 0; }).length;

    // ── Eventos / Funil ────────────────────────────────────────────────────
    var eSheet = getSheet(EVENTS_SHEET);
    var eData  = eSheet.getLastRow() > 1
      ? eSheet.getRange(2, 1, eSheet.getLastRow()-1, 12).getValues()
      : [];

    var evCount = {};   // evento+step → contagem de sessões únicas
    var evSess  = {};   // evento+step → set de session_ids
    var allSessions = {};
    var midCaptures = 0;

    eData.forEach(function(row) {
      var evento    = row[2] ? row[2].toString() : '';
      var step      = row[3] ? row[3].toString() : '';
      var sessionId = row[1] ? row[1].toString() : '';
      var key       = evento + (step ? '|' + step : '');

      if (sessionId) allSessions[sessionId] = true;

      if (!evSess[key]) evSess[key] = {};
      if (sessionId) evSess[key][sessionId] = true;

      if (evento === 'mid_capture') midCaptures++;
    });

    // contagem única por sessão
    Object.keys(evSess).forEach(function(k){ evCount[k] = Object.keys(evSess[k]).length; });

    var totalSessions = Object.keys(allSessions).length || totalLeads;

    function uniq(key) { return evCount[key] || 0; }

    var funnelBase = totalSessions || 1;
    var funnel = [
      {step:'start',    label:'Início do quiz',           count: uniq('quiz_start'),          pct:100},
      {step:'1',        label:'Q1 – Principal queixa',    count: uniq('step_answer|1'),        pct:0},
      {step:'2',        label:'Q2 – Como acorda',         count: uniq('step_answer|2'),        pct:0},
      {step:'3',        label:'Q3 – Relação com comida',  count: uniq('step_answer|3'),        pct:0},
      {step:'4',        label:'Q4 – Tentativas',          count: uniq('step_answer|4'),        pct:0},
      {step:'mid',      label:'Captura WhatsApp (meio)',  count: Object.keys(evSess['mid_capture']||{}).length, pct:0},
      {step:'5',        label:'Q5 – O que impediu',       count: uniq('step_answer|5'),        pct:0},
      {step:'imc',      label:'IMC calculado',            count: uniq('imc_calculado'),        pct:0},
      {step:'7',        label:'Q7 – Prazo desejado',      count: uniq('step_answer|7'),        pct:0},
      {step:'8',        label:'Q8 – Como se sente',       count: uniq('step_answer|8'),        pct:0},
      {step:'result',   label:'Resultado visualizado',    count: uniq('result_view'),          pct:0},
      {step:'submit',   label:'Formulário enviado',       count: totalLeads,                   pct:0}
    ];

    // usa o maior valor como base (quiz_start ou totalSessions)
    var maxVal = Math.max(funnel[0].count, funnelBase);
    if (maxVal === 0) maxVal = 1;
    funnel.forEach(function(f){ f.pct = Math.round((f.count / maxVal) * 100); });

    // taxa de conclusão
    var conclusionRate = maxVal > 0 ? Math.round((totalLeads / maxVal) * 100) : 0;

    var result = {
      meta: {
        generated_at:    Utilities.formatDate(now, tz, "dd/MM/yyyy 'às' HH:mm:ss"),
        total_sessions:  totalSessions,
        total_leads:     totalLeads,
        today_leads:     todayLeads,
        mid_captures:    midCaptures,
        conclusion_rate: conclusionRate,
        top_source:      Object.keys(distUtm).sort(function(a,b){return distUtm[b]-distUtm[a];})[0] || 'N/A'
      },
      funnel:    funnel,
      leads:     leads.reverse(),
      distributions: {
        q1:        distQ1,
        imc:       distImc,
        utm:       distUtm,
        horario:   distHorario,
        protocolo: distProtocolo
      }
    };

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({error: err.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
