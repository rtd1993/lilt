// ==== CONFIGURA ====
const SHEET_NAME = 'Iscrizioni';
const ADMIN_KEY = 'cambia_questa_chiave'; // deve combaciare con front-end
const FROM_NAME = 'Amiche per la LILT';
const FROM_EMAIL = Session.getActiveUser().getEmail() || 'noreply@script.google.com'; // opzionale

function _sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Timestamp','Nome','Cognome','Email','Lezioni','Consenso_dati','Consenso_media']);
  }
  return sh;
}

function doOptions() {
  return _cors();
}

function doGet(e) {
  const params = e.parameter || {};
  if (params.action === 'list') {
    if (params.key !== ADMIN_KEY) return _json({ ok:false, error:'Unauthorized' });
    const sh = _sheet();
    const values = sh.getDataRange().getValues();
    const header = values.shift();
    const rows = values.filter(r => r[1]).map(r => ({
      ts: r[0],
      nome: r[1],
      cognome: r[2],
      email: r[3],
      lezioni: (r[4] ? String(r[4]).split(' | ') : []).filter(x => x),
      consenso_dati: String(r[5]).toLowerCase() === 'true',
      consenso_media: String(r[6]).toLowerCase() === 'true'
    }));
    return _json({ ok:true, rows });
  }
  return _json({ ok:true, msg:'Up' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (!body || body.key !== ADMIN_KEY) return _json({ ok:false, error:'Unauthorized' });

    if (body.action === 'register') {
      const d = body.data || {};
      // validazioni base lato backend
      if (!d.nome || !d.cognome || !d.email) return _json({ ok:false, error:'Dati mancanti' });
      if (!d.consenso_dati) return _json({ ok:false, error:'Consenso dati obbligatorio' });
      const lez = Array.isArray(d.lezioni) ? d.lezioni.slice(0,2) : [];
      if (lez.length === 0) return _json({ ok:false, error:'Seleziona almeno una lezione' });

      const sh = _sheet();
      sh.appendRow([
        new Date(),
        d.nome,
        d.cognome,
        d.email,
        lez.join(' | '),
        !!d.consenso_dati,
        !!d.consenso_media
      ]);

      // Email di conferma all’iscritto
      const subject = `Conferma iscrizione — Amiche per la LILT`;
      const bodyMail =
`Ciao ${d.nome},

abbiamo ricevuto la tua iscrizione ad "Amiche per la LILT".
Le tue lezioni prenotate:

- ${lez.join('\n- ')}

Dati forniti:
- Nome: ${d.nome} ${d.cognome}
- Email: ${d.email}
- Consenso dati: ${d.consenso_dati ? 'SI' : 'NO'}
- Consenso foto/video: ${d.consenso_media ? 'SI' : 'NO'}

Se hai bisogno di modificare qualcosa, rispondi a questa mail.

A presto!`;
      MailApp.sendEmail({
        to: d.email,
        name: FROM_NAME,
        replyTo: FROM_EMAIL,
        subject,
        body: bodyMail
      });

      return _json({ ok:true });
    }

    return _json({ ok:false, error:'Azione non valida' });
  } catch (err) {
    return _json({ ok:false, error:String(err) });
  }
}

// Helpers
function _json(obj) {
  const out = ContentService.createTextOutput(JSON.stringify(obj));
  out.setMimeType(ContentService.MimeType.JSON);
  return _cors(out);
}
function _cors(resp) {
  const out = resp || ContentService.createTextOutput('');
  out.setMimeType(ContentService.MimeType.JSON);
  const headers = out.getHeaders ? out.getHeaders() : {};
  // CORS headers via HtmlService wrapper
  return HtmlService.createHtmlOutput(out.getContent())
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setContent(out.getContent())
    .setTitle('API')
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
}
