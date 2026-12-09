// ═══════════════════════════════════════════════════════════════════
// email.js — Pannello unificato "Richieste" (lato client)
// Blip Hotel Management — build 18.10.6
//
// Mostra in UN SOLO pannello le richieste in arrivo da DUE canali/
// automazioni diversi, e permette di CONFERMARE o RIFIUTARE entrambe
// direttamente da qui — senza più dover aprire il foglio Google:
//
//   🌐 Sito web ("Mail da Sito Web")
//      - letta su ilborgosrl.montedoro@gmail.com da ScriptSito.gs
//        (progetto Apps Script standalone, fuori da questo repo)
//      - registrata da Codice.gs (bound a "Database prenotazioni",
//        davide.petix@gmail.com) nel tab RICHIESTE SITO, con una
//        camera/prezzo già SUGGERITI e riservati in via provvisoria
//      - il cliente ATTENDE una risposta: confermando da qui si manda
//        anche l'email finale al cliente (testo modificabile prima
//        dell'invio), lasciandone traccia nella casella Inviate
//
//   🏝 Inspiring Tours / Sicily Divide (partner/agenzia)
//      - le "Nuova richiesta: ..." da hotels@sicilydivide.it vengono
//        lette da Codice.gs (stesso script di sopra, stesso foglio),
//        che riserva SUBITO una camera compatibile nel tab
//        RICHIESTE INSPIRING
//      - qui NON si scrive alcuna email al cliente: Inspiring Tours la
//        gestisce già nel suo portale. Da qui si verifica/conferma solo
//        il numero di camera (o la si corregge se necessario)
//
// Confermare o rifiutare da qui NON scrive direttamente sul foglio le
// colonne "pesanti" (quelle lette dal trigger server-side ogni 2
// minuti): scrive solo un flag AZIONE (+ eventuali correzioni) nella
// riga interessata, con lo stesso meccanismo già usato altrove in
// quest'app per CONTI/PAGAMENTI (apiFetch diretto alle Sheets API,
// PUT su un range delimitato — mai scritture non delimitate). Un
// trigger lato Apps Script (Codice.gs, ogni ~2 minuti) legge il flag
// e fa il resto, incluso mandare la mail al cliente per il canale
// sito. Non è istantaneo (max 1-2 minuti di attesa), ma non serve
// mai esporre un segreto nel codice di questa pagina.
//
// Dipende da: core.js, api.js, store.js, billing.js (per il prezzo
// delle richieste dal sito: loadBillSettings/calcolaMoltiplicatoreStagionale,
// già usate per i conti — così il prezzo mostrato qui resta sempre
// coerente col listino vero, mai un valore ricalcolato a parte).
// ═══════════════════════════════════════════════════════════════════

const BLIP_VER_EMAIL = '3';
const RICHIESTE_SITO_SHEET_NAME = 'RICHIESTE SITO';
const RICHIESTE_IT_SHEET_NAME = 'RICHIESTE INSPIRING';

// Ordine colonne del tab RICHIESTE SITO (scritto da Codice.gs v3).
// Le colonne da 24 in poi (prezzo e azione) possono non esistere ancora
// su righe scritte da versioni precedenti dello script: in quel caso
// semplicemente restano vuote, gestito da loadRichiesteSito().
const RS_COLS = ['ID_RICHIESTA','TS_RICEVUTA','GMAIL_MSG_ID','GMAIL_THREAD_ID','NOME','EMAIL',
  'NUM_PERSONE','CHECK_IN','CHECK_OUT','LETTI_MATRIMONIALI','LETTI_SINGOLI','COLAZIONE','BAMBINI_0_3',
  'MESSAGGIO','STANZA_RICHIESTA','STANZA_SUGGERITA','DISPOSIZIONE_SUGGERITA','STATO','DRAFT_RICHIESTA_ID',
  'DRAFT_RICHIESTA_URL','ID_PRENOTAZIONE','TS_ULTIMA_AZIONE','NOTE_OPERATORE','NUM_NOTTI','PREZZO_NOTTE',
  'PREZZO_TOTALE','SCONTO_PCT','ALT_DESCRIZIONE','ALT_PREZZO_NOTTE','ALT_PREZZO_TOTALE',
  'AZIONE','CAMERA_OVERRIDE','TESTO_MAIL_MODIFICATO','OGGETTO_MAIL_MODIFICATO'];
// Indici 1-based delle colonne usate per scrivere le azioni (vedi RS_COLS sopra).
const RS_COL_NOTE_OPERATORE = 23;       // W
const RS_COL_AZIONE_START   = 31;       // AE — AZIONE,CAMERA_OVERRIDE,TESTO_MAIL_MODIFICATO,OGGETTO_MAIL_MODIFICATO (31-34, contigue)

// Ordine colonne del tab RICHIESTE INSPIRING (nuovo, scritto da Codice.gs v3).
const RIT_COLS = ['ID_RICHIESTA','TS_RICEVUTA','PRS_CODE','GMAIL_MSG_ID','CHECK_IN','CHECK_OUT',
  'NUM_PERSONE','STANZA_SUGGERITA','DISPOSIZIONE_SUGGERITA','STATO','ID_PRENOTAZIONE','TS_ULTIMA_AZIONE',
  'NOTE_OPERATORE','OSPITE_RISPOSTO','PORTALE_URL','AZIONE','CAMERA_OVERRIDE','MOTIVO_RIFIUTO'];
const RIT_COL_AZIONE_START = 16; // P — AZIONE,CAMERA_OVERRIDE,MOTIVO_RIFIUTO (16-18, contigue)

let _richiesteSitoCache = [];
let _richiesteItCache = [];
let _emailPanelAutoTimer = null;

function _colLetter(n) {
  let s = '';
  while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

// ═══════════════════════════════════════════════════════════════════
// LETTURA — RICHIESTE SITO (form sito web, in attesa)
// ═══════════════════════════════════════════════════════════════════

async function loadRichiesteSito() {
  if (!DATABASE_SHEET_ID) return [];
  try {
    const lastCol = _colLetter(RS_COLS.length);
    const range = encodeURIComponent(`'${RICHIESTE_SITO_SHEET_NAME}'!A2:${lastCol}9999`);
    const url   = `https://sheets.googleapis.com/v4/spreadsheets/${DATABASE_SHEET_ID}/values/${range}`;
    const r     = await apiFetch(url);
    if (!r.ok) return [];
    const data  = await r.json();
    const rows  = data.values || [];
    return rows.map((row, idx) => {
      const o = { _row: idx + 2 };
      RS_COLS.forEach((c, i) => { o[c] = row[i] !== undefined ? row[i] : ''; });
      return o;
    }).filter(o => o.ID_RICHIESTA && o.STATO !== 'Confermata' && o.STATO !== 'Rifiutata')
      .sort((a, b) => String(b.TS_RICEVUTA).localeCompare(String(a.TS_RICEVUTA)));
  } catch(e) {
    syncLog('⚠ Email: errore lettura RICHIESTE SITO — ' + e.message, 'wrn');
    return [];
  }
}

// ═══════════════════════════════════════════════════════════════════
// LETTURA — RICHIESTE INSPIRING (Inspiring Tours / Sicily Divide)
// ═══════════════════════════════════════════════════════════════════

async function loadRichiesteInspiring() {
  if (!DATABASE_SHEET_ID) return [];
  try {
    const lastCol = _colLetter(RIT_COLS.length);
    const range = encodeURIComponent(`'${RICHIESTE_IT_SHEET_NAME}'!A2:${lastCol}9999`);
    const url   = `https://sheets.googleapis.com/v4/spreadsheets/${DATABASE_SHEET_ID}/values/${range}`;
    const r     = await apiFetch(url);
    if (!r.ok) return []; // il tab potrebbe non esistere ancora (Codice.gs lo crea al primo giro)
    const data  = await r.json();
    const rows  = data.values || [];
    return rows.map((row, idx) => {
      const o = { _row: idx + 2 };
      RIT_COLS.forEach((c, i) => { o[c] = row[i] !== undefined ? row[i] : ''; });
      return o;
    }).filter(o => o.ID_RICHIESTA && o.STATO !== 'Confermata' && o.STATO !== 'Rifiutata')
      .sort((a, b) => String(b.TS_RICEVUTA).localeCompare(String(a.TS_RICEVUTA)));
  } catch(e) {
    syncLog('⚠ Email: errore lettura RICHIESTE INSPIRING — ' + e.message, 'wrn');
    return [];
  }
}

// ═══════════════════════════════════════════════════════════════════
// BADGE — contatore sul menu "Altro" (chiamato dopo il login)
// ═══════════════════════════════════════════════════════════════════

async function aggiornaBadgeRichieste() {
  const badge = document.getElementById('emailBadge');
  if (!badge) return;
  if (window.userRole !== 'admin') { badge.style.display = 'none'; return; }
  try {
    const [sito, it] = await Promise.all([loadRichiesteSito(), loadRichiesteInspiring()]);
    const n = sito.filter(r => !r.AZIONE).length + it.filter(r => !r.AZIONE).length;
    if (n > 0) { badge.textContent = n > 99 ? '99+' : String(n); badge.style.display = 'inline-block'; }
    else badge.style.display = 'none';
  } catch(e) { /* silenzioso: il badge è un di più, non deve mai bloccare nulla */ }
}

// ═══════════════════════════════════════════════════════════════════
// PANNELLO UNIFICATO
// ═══════════════════════════════════════════════════════════════════

async function openEmailPanel() {
  let ov = document.getElementById('emailPanelOv');
  if (!ov) {
    ov = document.createElement('div');
    ov.id = 'emailPanelOv';
    ov.onclick = e => { if (e.target === ov) closeEmailPanel(); };
    ov.style.cssText = 'position:fixed;inset:0;z-index:200;display:flex;align-items:flex-end;justify-content:flex-end;background:rgba(0,0,0,.2)';
    ov.innerHTML = `
      <div style="width:min(460px,100vw);height:min(680px,94vh);background:var(--surface);border-radius:16px 0 0 0;box-shadow:0 -4px 32px rgba(0,0,0,.18);display:flex;flex-direction:column;overflow:hidden">
        <div style="padding:14px 16px 10px;border-bottom:1px solid var(--border);display:flex;align-items:center;gap:10px">
          <span style="font-size:18px">📨</span>
          <div style="flex:1">
            <div style="font-weight:700;font-size:14px">Richieste</div>
            <div style="font-size:10px;color:var(--text3)">Sito web + Inspiring Tours, elaborate automaticamente</div>
          </div>
          <button onclick="refreshEmailPanel()" style="background:var(--surface2);border:1px solid var(--border);border-radius:8px;padding:5px 10px;font-size:12px;cursor:pointer">↺ Aggiorna</button>
          <button onclick="closeEmailPanel()" style="background:transparent;border:none;font-size:20px;cursor:pointer;color:var(--text2);line-height:1">×</button>
        </div>
        <div id="emailPanelList" style="flex:1;overflow-y:auto;padding:10px 14px">
          <div style="color:var(--text3);font-size:12px;text-align:center;padding:30px">⏳ Caricamento...</div>
        </div>
        <div style="padding:10px 14px;border-top:1px solid var(--border);font-size:10px;color:var(--text3);line-height:1.5">
          Dopo "Conferma"/"Rifiuta" la scelta viene eseguita entro 1-2 minuti: la camera resta comunque riservata da subito.
        </div>
      </div>`;
    document.body.appendChild(ov);
  }
  ov.style.display = 'flex';
  await refreshEmailPanel();
}

function closeEmailPanel() {
  const ov = document.getElementById('emailPanelOv');
  if (ov) ov.style.display = 'none';
  if (_emailPanelAutoTimer) { clearTimeout(_emailPanelAutoTimer); _emailPanelAutoTimer = null; }
}

async function refreshEmailPanel() {
  const list = document.getElementById('emailPanelList');
  if (!list) return;
  list.innerHTML = '<div style="color:var(--text3);font-size:12px;text-align:center;padding:30px">⏳ Lettura richieste...</div>';
  if (_emailPanelAutoTimer) { clearTimeout(_emailPanelAutoTimer); _emailPanelAutoTimer = null; }

  const [richiesteSito, richiesteIt] = await Promise.all([loadRichiesteSito(), loadRichiesteInspiring()]);
  _richiesteSitoCache = richiesteSito;
  _richiesteItCache = richiesteIt;

  if (!richiesteSito.length && !richiesteIt.length) {
    list.innerHTML = '<div style="color:var(--text3);font-size:12px;text-align:center;padding:30px">Nessuna richiesta al momento. 🎉</div>';
    aggiornaBadgeRichieste();
    return;
  }

  let html = '';

  html += `<div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:.04em;margin:2px 0 8px">🌐 Dal sito web (${richiesteSito.length})</div>`;
  html += richiesteSito.length
    ? richiesteSito.map((r, i) => _cardSito(r, i)).join('')
    : `<div style="color:var(--text3);font-size:11px;padding:6px 2px 16px">Nessuna richiesta dal sito in attesa.</div>`;

  html += `<div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:.04em;margin:14px 0 8px">🏝 Inspiring Tours / Sicily Divide (${richiesteIt.length})</div>`;
  html += richiesteIt.length
    ? richiesteIt.map((r, i) => _cardInspiring(r, i)).join('')
    : `<div style="color:var(--text3);font-size:11px;padding:6px 2px">Nessuna richiesta Inspiring Tours in attesa.</div>`;

  list.innerHTML = html;
  aggiornaBadgeRichieste();

  // Un solo refresh automatico, un filo dopo il tempo massimo del trigger
  // server (~2 min), così chi lascia il pannello aperto vede l'esito
  // senza dover ricordarsi di premere "Aggiorna".
  const inElaborazione = richiesteSito.some(r => r.AZIONE) || richiesteIt.some(r => r.AZIONE);
  if (inElaborazione) {
    _emailPanelAutoTimer = setTimeout(() => {
      const ov = document.getElementById('emailPanelOv');
      if (ov && ov.style.display !== 'none') refreshEmailPanel();
    }, 130000);
  }
}

// ═══════════════════════════════════════════════════════════════════
// CARD — richiesta dal sito web
// ═══════════════════════════════════════════════════════════════════

function _cardSito(r, i) {
  const nessunaStanza = r.STANZA_SUGGERITA === 'NESSUNA LIBERA' || !r.STANZA_SUGGERITA;
  const inElaborazione = !!r.AZIONE;
  const disposPlain = _rsDescrizionePlain(parseInt(r.LETTI_MATRIMONIALI) || 0, parseInt(r.LETTI_SINGOLI) || 0);

  return `
    <div style="border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:8px;background:var(--surface2);${inElaborazione ? 'opacity:.6' : ''}">
      <div style="display:flex;align-items:center;gap:6px;margin-bottom:3px">
        <span style="font-weight:600;font-size:13px">${_rsEsc(r.NOME)}</span>
        <span style="margin-left:auto;font-size:10px;color:var(--accent);background:var(--accent-light);padding:1px 7px;border-radius:8px;text-transform:uppercase">${_rsEsc(r.STATO || 'Nuova')}</span>
      </div>
      <div style="font-size:10px;color:var(--text3);text-transform:uppercase;letter-spacing:.03em;margin-top:4px">Richiesto dal cliente</div>
      <div style="font-size:11px;color:var(--text2)">${_rsEsc(r.CHECK_IN)} → ${_rsEsc(r.CHECK_OUT)} · ${_rsEsc(r.NUM_PERSONE)} ospiti${r.STANZA_RICHIESTA ? ' · ' + _rsEsc(r.STANZA_RICHIESTA) : ''}</div>
      ${r.MESSAGGIO ? `<div style="font-size:11px;color:var(--text2);margin-top:2px;font-style:italic">"${_rsEsc(r.MESSAGGIO)}"</div>` : ''}
      <div style="font-size:10px;color:var(--text3);text-transform:uppercase;letter-spacing:.03em;margin-top:8px">Suggerito dal sistema</div>
      <div style="font-size:11px;color:var(--text2)">
        ${nessunaStanza ? '<span style="color:var(--danger)">nessuna camera libera — assegnarne una a mano</span>' : `<b>${_rsEsc(r.STANZA_SUGGERITA)}</b> — ${_rsEsc(disposPlain)}`}
      </div>
      ${r.PREZZO_TOTALE ? `<div style="font-size:11px;font-weight:600;color:var(--accent);margin-top:2px">€${_rsFmt(r.PREZZO_NOTTE)}/notte · totale €${_rsFmt(r.PREZZO_TOTALE)}${parseFloat(r.SCONTO_PCT)>0?' (sconto '+r.SCONTO_PCT+'%)':''}</div>` : ''}
      ${inElaborazione
        ? `<div style="font-size:11px;color:var(--text3);margin-top:8px">⏳ "${_rsEsc(r.AZIONE)}" in elaborazione (entro 1-2 minuti)…</div>`
        : `<div style="display:flex;gap:6px;margin-top:8px">
            <button class="btn primary" style="flex:1;justify-content:center;font-size:12px;padding:7px" onclick="openConfermaSito(${i})">✓ Conferma</button>
            <button class="btn" style="flex:1;justify-content:center;font-size:12px;padding:7px;color:var(--danger)" onclick="eseguiRifiutoSito(${i})">✕ Rifiuta</button>
          </div>`}
    </div>`;
}

// ═══════════════════════════════════════════════════════════════════
// CARD — richiesta Inspiring Tours / Sicily Divide
// ═══════════════════════════════════════════════════════════════════

function _cardInspiring(r, i) {
  const nessunaStanza = r.STANZA_SUGGERITA === 'NESSUNA LIBERA' || !r.STANZA_SUGGERITA;
  const inElaborazione = !!r.AZIONE;

  return `
    <div style="border:1px solid var(--border);border-radius:8px;padding:10px;margin-bottom:8px;background:var(--surface2);${inElaborazione ? 'opacity:.6' : ''}">
      <div style="display:flex;align-items:center;gap:6px;margin-bottom:3px">
        <span style="font-weight:600;font-size:13px">${_rsEsc(r.PRS_CODE)}</span>
        ${r.OSPITE_RISPOSTO === true || r.OSPITE_RISPOSTO === 'TRUE' ? '<span style="font-size:10px;color:var(--accent)">ospite ha risposto nel portale</span>' : ''}
        <span style="margin-left:auto;font-size:10px;color:var(--accent);background:var(--accent-light);padding:1px 7px;border-radius:8px;text-transform:uppercase">${_rsEsc(r.STATO || 'Nuova')}</span>
      </div>
      <div style="font-size:10px;color:var(--text3);text-transform:uppercase;letter-spacing:.03em;margin-top:4px">Richiesto (dal portale Inspiring Tours)</div>
      <div style="font-size:11px;color:var(--text2)">${_rsEsc(r.CHECK_IN)} → ${_rsEsc(r.CHECK_OUT)} · ${_rsEsc(r.NUM_PERSONE)} ospiti</div>
      <div style="font-size:10px;color:var(--text3);text-transform:uppercase;letter-spacing:.03em;margin-top:8px">Suggerito dal sistema — già occupata in Gantt, da confermare</div>
      <div style="font-size:11px;color:var(--text2)">
        ${nessunaStanza ? '<span style="color:var(--danger)">nessuna camera libera — assegnarne una a mano</span>' : `<b>${_rsEsc(r.STANZA_SUGGERITA)}</b>`}
      </div>
      ${r.PORTALE_URL ? `<a href="${_rsEsc(r.PORTALE_URL)}" target="_blank" rel="noopener" style="font-size:11px;display:inline-block;margin-top:4px">Apri nel portale Inspiring Tours ↗</a>` : ''}
      ${inElaborazione
        ? `<div style="font-size:11px;color:var(--text3);margin-top:8px">⏳ "${_rsEsc(r.AZIONE)}" in elaborazione (entro 1-2 minuti)…</div>`
        : `<div style="margin-top:8px">
            <input type="text" class="fi" id="itCam${i}" placeholder="${nessunaStanza ? 'nome camera (obbligatorio)' : 'lascia vuoto per confermare ' + _rsEsc(r.STANZA_SUGGERITA)}" style="font-size:12px;padding:6px 9px;margin-bottom:6px;">
            <div style="display:flex;gap:6px">
              <button class="btn primary" style="flex:1;justify-content:center;font-size:12px;padding:7px" onclick="eseguiConfermaInspiring(${i})">✓ Conferma camera</button>
              <button class="btn" style="flex:1;justify-content:center;font-size:12px;padding:7px;color:var(--danger)" onclick="eseguiRifiutoInspiring(${i})">✕ Rifiuta</button>
            </div>
          </div>`}
    </div>`;
}

// ═══════════════════════════════════════════════════════════════════
// AZIONI — richieste dal sito web
// Conferma: apre un piccolo modale con il testo dell'email finale al
// cliente già precompilato (ricalcolato con lo stesso listino usato nei
// conti), interamente modificabile prima di inviarla — come richiesto.
// ═══════════════════════════════════════════════════════════════════

function openConfermaSito(i) {
  const r = _richiesteSitoCache[i];
  if (!r) return;
  const nessunaStanza = r.STANZA_SUGGERITA === 'NESSUNA LIBERA' || !r.STANZA_SUGGERITA;
  const m = parseInt(r.LETTI_MATRIMONIALI) || 0;
  const s = parseInt(r.LETTI_SINGOLI) || 0;
  const disposPlain = _rsDescrizionePlain(m, s);
  const firma = 'Il Borgo S.R.L.\nVia Sacramento, 5 - 93010 Montedoro (CL)\nTel. +39 3474456852';
  const cameraTesto = nessunaStanza ? '[INDICARE CAMERA]' : r.STANZA_SUGGERITA;

  const corpoDefault = `Gentile ${r.NOME},\n\nla sua prenotazione è confermata:\n\n- Sistemazione: ${cameraTesto}\n- Dal ${r.CHECK_IN} al ${r.CHECK_OUT}\n- Disposizione letti: ${disposPlain}\n\nLa aspettiamo!\n\nCordiali saluti,\n${firma}`;
  const oggettoDefault = 'Prenotazione confermata - Il Borgo';

  let ov = document.getElementById('confermaSitoOv');
  if (!ov) {
    ov = document.createElement('div');
    ov.id = 'confermaSitoOv';
    ov.className = 'moverlay';
    ov.onclick = e => { if (e.target === ov) closeConfermaSito(); };
    ov.innerHTML = `<div class="modal" id="confermaSitoModal" style="max-width:480px;"></div>`;
    document.body.appendChild(ov);
  }

  document.getElementById('confermaSitoModal').innerHTML = `
    <div class="mdrag"></div>
    <div class="mtitle" style="font-size:17px;">Conferma — ${_rsEsc(r.NOME)}</div>
    <div class="msub">${_rsEsc(r.CHECK_IN)} → ${_rsEsc(r.CHECK_OUT)} · ${_rsEsc(r.NUM_PERSONE)} persone${r.EMAIL ? ' · ' + _rsEsc(r.EMAIL) : ''}</div>
    ${nessunaStanza ? `
    <div class="fg">
      <label class="fl">Camera (nessuna era libera automaticamente)</label>
      <input type="text" class="fi" id="confSitoCamera" placeholder="es. 3, marasanta...">
    </div>` : ''}
    ${!r.EMAIL ? `<div class="errmsg show">Nessuna email cliente: la prenotazione verrà confermata ma nessuna mail potrà essere inviata.</div>` : ''}
    <div class="fg">
      <label class="fl">Oggetto email</label>
      <input type="text" class="fi" id="confSitoOggetto" value="${_rsEsc(oggettoDefault)}">
    </div>
    <div class="fg">
      <label class="fl">Testo email al cliente (modificabile)</label>
      <textarea class="fi" id="confSitoTesto" style="min-height:160px;resize:vertical;font-size:12.5px;line-height:1.6;">${_rsEsc(corpoDefault)}</textarea>
    </div>
    <div class="mfoot" style="flex-direction:column;align-items:stretch;gap:8px;">
      <button class="btn primary" style="justify-content:center;" onclick="eseguiConfermaSito(${i})">✓ Conferma e invia mail</button>
      <button class="btn" onclick="closeConfermaSito()">Annulla</button>
    </div>
  `;
  ov.classList.add('open');
  ov.style.display = 'flex';
}

function closeConfermaSito() {
  const ov = document.getElementById('confermaSitoOv');
  if (ov) { ov.classList.remove('open'); ov.style.display = 'none'; }
}

async function eseguiConfermaSito(i) {
  const r = _richiesteSitoCache[i];
  if (!r) return;
  const nessunaStanza = r.STANZA_SUGGERITA === 'NESSUNA LIBERA' || !r.STANZA_SUGGERITA;
  const camEl = document.getElementById('confSitoCamera');
  const camera = camEl ? camEl.value.trim() : '';
  if (nessunaStanza && !camera) { showToast('Indica una camera prima di confermare', 'error'); return; }

  const testo = document.getElementById('confSitoTesto').value;
  const oggetto = document.getElementById('confSitoOggetto').value;

  try {
    await _rsScriviColonne(RICHIESTE_SITO_SHEET_NAME, r._row, RS_COL_AZIONE_START, 4,
      ['conferma', camera, testo, oggetto]);
    closeConfermaSito();
    showToast('✓ Conferma in corso (entro 1-2 minuti)', 'success');
    await refreshEmailPanel();
  } catch(e) {
    showToast('❌ Errore: ' + e.message, 'error');
  }
}

async function eseguiRifiutoSito(i) {
  const r = _richiesteSitoCache[i];
  if (!r) return;
  const motivo = prompt('Motivo del rifiuto (facoltativo):', '');
  if (motivo === null) return;
  try {
    await _rsScriviColonne(RICHIESTE_SITO_SHEET_NAME, r._row, RS_COL_NOTE_OPERATORE, 1, [motivo]);
    await _rsScriviColonne(RICHIESTE_SITO_SHEET_NAME, r._row, RS_COL_AZIONE_START, 1, ['rifiuta']);
    showToast('✓ Rifiuto in corso (entro 1-2 minuti)', 'success');
    await refreshEmailPanel();
  } catch(e) {
    showToast('❌ Errore: ' + e.message, 'error');
  }
}

// ═══════════════════════════════════════════════════════════════════
// AZIONI — richieste Inspiring Tours / Sicily Divide
// ═══════════════════════════════════════════════════════════════════

async function eseguiConfermaInspiring(i) {
  const r = _richiesteItCache[i];
  if (!r) return;
  const nessunaStanza = r.STANZA_SUGGERITA === 'NESSUNA LIBERA' || !r.STANZA_SUGGERITA;
  const camEl = document.getElementById('itCam' + i);
  const camera = camEl ? camEl.value.trim() : '';
  if (nessunaStanza && !camera) { showToast('Indica una camera prima di confermare', 'error'); return; }

  try {
    await _rsScriviColonne(RICHIESTE_IT_SHEET_NAME, r._row, RIT_COL_AZIONE_START, 3,
      ['conferma', camera, '']);
    showToast('✓ Conferma in corso (entro 1-2 minuti)', 'success');
    await refreshEmailPanel();
  } catch(e) {
    showToast('❌ Errore: ' + e.message, 'error');
  }
}

async function eseguiRifiutoInspiring(i) {
  const r = _richiesteItCache[i];
  if (!r) return;
  const motivo = prompt('Motivo (es. "non confermata sul portale", "rifiutata dall\'ospite"):', '');
  if (motivo === null) return;
  try {
    await _rsScriviColonne(RICHIESTE_IT_SHEET_NAME, r._row, RIT_COL_AZIONE_START, 3,
      ['rifiuta', '', motivo]);
    showToast('✓ Rifiuto in corso (entro 1-2 minuti)', 'success');
    await refreshEmailPanel();
  } catch(e) {
    showToast('❌ Errore: ' + e.message, 'error');
  }
}

// ═══════════════════════════════════════════════════════════════════
// SCRITTURA — unico punto che tocca le colonne AZIONE/CAMERA_OVERRIDE/...
// Scrive sempre un range CONTIGUO e delimitato di poche colonne sulla
// riga esatta della richiesta (mai spreadsheets.values.append non
// delimitato — quella è la causa nota del bug "colonne sfalsate").
// ═══════════════════════════════════════════════════════════════════

async function _rsScriviColonne(sheetName, rowIndex, startCol, nCols, values) {
  const endCol = startCol + nCols - 1;
  const range = `'${sheetName}'!${_colLetter(startCol)}${rowIndex}:${_colLetter(endCol)}${rowIndex}`;
  const url = `https://sheets.googleapis.com/v4/spreadsheets/${DATABASE_SHEET_ID}/values/${encodeURIComponent(range)}?valueInputOption=RAW`;
  const r = await apiFetch(url, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [values] })
  });
  if (!r.ok) {
    const t = await r.text().catch(() => '');
    throw new Error('Scrittura fallita (HTTP ' + r.status + ') ' + t.slice(0, 200));
  }
}

// ═══════════════════════════════════════════════════════════════════
// HELPER — prezzo/disposizione (porting di Codice.gs, stessa logica)
// ═══════════════════════════════════════════════════════════════════

function _rsEsc(v) {
  return String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function _rsFmt(v) {
  const n = parseFloat(v);
  if (isNaN(n)) return v;
  const r = Math.round(n * 100) / 100;
  const str = r.toFixed(2);
  return str.slice(-3) === '.00' ? str.slice(0, -3) : str.replace('.', ',');
}

function _rsDescrizionePlain(m, s) {
  if (m > 0 && s > 0) return (m === 1 ? 'una camera matrimoniale' : m + ' camere matrimoniali') + ' con ' + s + (s === 1 ? ' letto singolo aggiunto' : ' letti singoli aggiunti');
  if (m > 0) return m === 1 ? 'una camera matrimoniale' : m + ' camere matrimoniali';
  if (s === 1) return 'una camera singola';
  if (s >= 2) return 'una camera con ' + s + ' letti singoli';
  return 'una sistemazione da definire insieme';
}

function _rsParti(m, s, tariffe) {
  const parti = [];
  if (m > 0 && s > 0) { for (let i = 0; i < m; i++) parti.push(tariffe.m); for (let j = 0; j < s; j++) parti.push(tariffe.ag); }
  else if (m > 0) { for (let i = 0; i < m; i++) parti.push(tariffe.m); }
  else if (s === 1) parti.push(tariffe.s);
  else if (s === 2) parti.push(tariffe.m);
  else if (s > 2) { parti.push(tariffe.m); for (let i = 0; i < s - 2; i++) parti.push(tariffe.ag); }
  return parti;
}

function _rsParseDataIt(v) {
  const parti = String(v || '').trim().split('/');
  if (parti.length !== 3) return null;
  const d = parseInt(parti[0], 10), mo = parseInt(parti[1], 10) - 1, y = parseInt(parti[2], 10);
  return new Date(Date.UTC(y, mo, d));
}
