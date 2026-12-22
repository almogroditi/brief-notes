// פתקים לבריף – two boxes: notes for the weekly brief, and incidents for the incident log.
// Both are sent to a Google Apps Script that writes them to the "פתקים לבריף" sheet
// (notes → first tab, incidents → tab "אירועים"). Claude takes them from there.
// Unsent items wait in the phone (localStorage) and are retried automatically.
const $ = id => document.getElementById(id);
const statusEl = $('status'), list = $('list'), empty = $('empty');
const URL_ = (window.BRIEF_CONFIG || {}).scriptUrl || '';

// Guest week runs Sunday → Sunday; an item belongs to the week ending on the next Sunday (today if Sunday)
function weekEnd(d = new Date()) { const x = new Date(d); x.setHours(0,0,0,0); x.setDate(x.getDate() + ((7 - x.getDay()) % 7)); return x; }
const fmt = d => d.getDate() + '/' + (d.getMonth() + 1);
const iso = d => d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
const end = weekEnd(), start = new Date(end); start.setDate(end.getDate() - 7);
const WEEK = iso(end);
$('week').textContent = 'שבוע ⁦' + fmt(start) + '–' + fmt(end) + '⁩';

const store = {
  get(k, f) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : f; } catch (e) { return f; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
};
let editing = null; // an already sent item being edited
let items = store.get('bn-notes', []); // {id,kind,text,at,week,sent}
const save = () => store.set('bn-notes', items);
const SENT_MSG = { note: 'הפתק נשלח ✓ ייכנס לבריף', incident: 'האירוע נשלח ✓ יירשם ביומן האירועים' };

function setStatus(t, cls = '') { statusEl.textContent = t; statusEl.className = 'status ' + cls; }

async function post(body) {
  if (!URL_) throw new Error('no-url');
  const code = store.get('bn-code', ''); // one-time access code, typed once on this phone (not in GitHub)
  const r = await fetch(URL_, { method: 'POST', body: JSON.stringify(Object.assign({ code }, body)) }); // text/plain → no CORS preflight
  const j = await r.json();
  if (!j.ok) throw new Error(j.error || 'failed');
  return j;
}

let flushing = false, askedCode = false, codeFailed = false;
async function flush() {
  if (flushing) return; flushing = true;
  let sentNow = 0; codeFailed = false;
  for (const n of items.filter(n => !n.sent)) {
    try { await post({ kind: n.kind || 'note', id: n.id, text: n.text, at: n.at, week: n.week, date: n.date || '' }); n.sent = true; sentNow++; save(); }
    catch (e) { if (e.message === 'code') { codeFailed = true; break; } }
  }
  flushing = false; render();
  if (codeFailed) {
    if (!askedCode) {
      askedCode = true;
      const c = prompt('קוד גישה לאפליקציה (מזינים פעם אחת בלבד, ונשאר בטלפון):');
      if (c && c.trim()) { store.set('bn-code', c.trim()); askedCode = false; return flush(); }
    }
    setStatus('צריך קוד גישה – סגור ופתח את האפליקציה והזן אותו', 'err'); return;
  }
  if (sentNow && statusEl.classList.contains('err')) setStatus('נשלח ✓ (היה ממתין לחיבור)', 'ok');
  refreshStates();
}

// What happened to each sent item (read from the sheet): waiting / in the brief / logged / needs clarification
async function refreshStates() {
  const list_ = items.filter(n => n.sent && n.week === WEEK).map(n => ({ kind: n.kind || 'note', id: n.id }));
  if (!list_.length || !navigator.onLine) return;
  try {
    const j = await post({ action: 'check', items: list_, week: WEEK }); let ch = false;
    $('banner').textContent = j.banner || ''; $('banner').hidden = !j.banner;
    for (const n of items) {
      const r = j.states && j.states[n.id]; if (!r) continue;
      if (n.state !== r.e) { n.state = r.e; ch = true; }
      if (n.kind === 'incident' && r.f && n.status !== r.f) { n.status = r.f; ch = true; }
    }
    if (ch) { save(); render(); }
  } catch (e) {}
}
function stateText(n) {
  if (!n.sent || n.state === undefined) return '';
  const e = String(n.state).trim();
  if (e.includes('צריך הבהרה')) return '❓ צריך הבהרה – תקבל שאלה';
  if (!e) return n.kind === 'incident' ? '⏳ ממתין – יירשם ביומן ביום ראשון' : '⏳ ממתין – ייכנס לבריף ביום ראשון';
  if (n.kind === 'incident') { const m = e.match(/שורה.*$/); return '✓ נרשם ביומן' + (m ? ' (' + m[0] + ')' : ''); }
  return '✓ נכנס לבריף';
}
window.addEventListener('online', flush);
document.addEventListener('visibilitychange', () => { if (!document.hidden) flush(); });

// Mic: Chrome speech recognition in Hebrew; elsewhere the keyboard's own mic
const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
let activeRec = null;
// Mic language switch (Hebrew / English), remembered on the phone
let micLang = store.get('bn-lang', 'he-IL');
const langBtn = $('lang');
const showLang = () => { langBtn.textContent = micLang === 'en-US' ? '🎤 EN' : '🎤 עב'; };
if (SR) {
  langBtn.hidden = false; showLang();
  langBtn.addEventListener('click', () => {
    micLang = micLang === 'en-US' ? 'he-IL' : 'en-US'; store.set('bn-lang', micLang); showLang();
    if (activeRec) { try { activeRec.stop(); } catch (e) {} }
    setStatus(micLang === 'en-US' ? 'Mic: English' : 'מיקרופון: עברית');
  });
}
const OFFLINE_MIC = 'אין אינטרנט – ההקלטה לא עובדת בלי אינטרנט. אפשר להקליד (או מיקרופון המקלדת) וזה יישלח לבד כשיחזור החיבור';

function setupComposer(kind, prefix) {
  const ta = $(prefix + '-text'), send = $(prefix + '-send'), mic = $(prefix + '-mic'), hint = $(prefix + '-hint'), partial = $(prefix + '-partial');
  const draftKey = 'bn-draft-' + kind;
  const d = store.get(draftKey, kind === 'note' ? store.get('bn-draft', '') : ''); if (d) ta.value = d;
  const onInput = () => { send.disabled = !ta.value.trim(); store.set(draftKey, ta.value); };
  ta.addEventListener('input', onInput); onInput();

  let rec = null, listening = false;
  const stopMic = () => { try { rec && rec.stop(); } catch (e) {} };

  async function doSend() {
    const text = ta.value.trim(); if (!text) return;
    if (listening) stopMic();
    if (editing && editing.kind === kind) {
      const e = editing;
      if (e.sent) {
        try { await post({ kind, action: 'edit', id: e.id, text }); }
        catch (err) { setStatus(err.message === 'used' ? 'כבר נכנס לבריף/ליומן – אי אפשר לערוך' : 'העריכה לא הצליחה, נסה שוב', 'err'); return; }
      }
      e.text = text; save(); editing = null; ta.value = ''; onInput(); render(); setStatus('השינוי נשמר ✓', 'ok'); return;
    }
    const dEl = kind === 'incident' ? $('i-date') : null;
    const n = { id: (crypto.randomUUID ? crypto.randomUUID() : Date.now() + '-' + Math.random().toString(36).slice(2)), kind, text, at: Date.now(), week: WEEK, sent: false, date: dEl ? dEl.value : '' };
    if (dEl) dEl.value = '';
    items.unshift(n); save();
    ta.value = ''; onInput(); render();
    setStatus('שולח…');
    await flush();
    if (n.sent) setStatus(SENT_MSG[kind], 'ok');
    else if (codeFailed) { /* flush already said what is missing */ }
    else setStatus(URL_ ? 'אין חיבור – נשמר בטלפון וישלח לבד כשיהיה אינטרנט' : 'האפליקציה עוד לא מחוברת לגיליון – נשמר בטלפון', 'err');
  }
  send.addEventListener('click', doSend);
  ta.addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); doSend(); } });

  if (!SR) return;
  mic.hidden = false; hint.textContent = '';
  mic.addEventListener('click', () => {
    if (listening) { stopMic(); return; }
    if (!navigator.onLine) { setStatus(OFFLINE_MIC, 'err'); ta.focus(); return; }
    if (activeRec) { try { activeRec.stop(); } catch (e) {} }
    rec = new SR(); activeRec = rec; rec.lang = micLang; rec.interimResults = true; rec.continuous = true;
    rec.onstart = () => { listening = true; mic.classList.add('on'); };
    rec.onresult = e => {
      let interim = '';
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const t = e.results[i][0].transcript;
        if (e.results[i].isFinal) { ta.value = ta.value ? ta.value.replace(/\s*$/, ' ') + t.trim() : t.trim(); onInput(); }
        else interim += t;
      }
      partial.hidden = !interim; partial.textContent = interim;
    };
    rec.onerror = e => {
      if (e.error === 'not-allowed' || e.error === 'service-not-allowed') { mic.hidden = true; hint.textContent = 'אין הרשאה למיקרופון – אפשר ללחוץ על המיקרופון במקלדת'; }
      else if (e.error === 'network') { setStatus(OFFLINE_MIC, 'err'); ta.focus(); }
      else if (e.error !== 'no-speech' && e.error !== 'aborted') setStatus('ההקלטה נעצרה, נסה שוב', 'err');
    };
    rec.onend = () => { listening = false; mic.classList.remove('on'); partial.hidden = true; if (activeRec === rec) activeRec = null; };
    try { rec.start(); } catch (e) {}
  });
}
// Quick buttons: tap to start a note, then dictate the rest
const QUICK = ['אורח ראשון הגיע אליי בשדה', 'אוטובוס יצא', 'אוטובוס הגיע לסולדאו', 'אוטובוס הגיע לפאס'];
for (let q of QUICK) {
  const b = document.createElement('button'); b.type = 'button'; b.className = 'chip'; b.textContent = q; q = q + ' – ';
  b.addEventListener('click', () => {
    const ta = $('n-text'); ta.value = ta.value ? ta.value.replace(/\s*$/, '\n') + q : q;
    ta.dispatchEvent(new Event('input')); ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length);
  });
  $('n-chips').append(b);
}
setupComposer('note', 'n');
setupComposer('incident', 'i');

// A link fills a box: ?note=... or ?incident=... Only with &send=1 does it also press send (Jarvis does that after you say yes)
(function prefill() {
  let q; try { q = new URLSearchParams(location.search); } catch (e) { return; }
  const which = q.get('note') != null ? ['n-text', q.get('note')] : q.get('incident') != null ? ['i-text', q.get('incident')] : null;
  if (!which || !which[1].trim()) return;
  const ta = $(which[0]); ta.value = which[1].trim().slice(0, 5000);
  ta.dispatchEvent(new Event('input'));
  const go = q.get('send') === '1';   // Jarvis asked "should I send it?" and you said yes: press the box's own send button
  if (go) { $(which[0] === 'n-text' ? 'n-send' : 'i-send').click(); }
  else { setStatus('מילאתי לך את הפתק – תבדוק ולחץ שליחה'); ta.scrollIntoView({ block: 'center' }); }
  try { history.replaceState(null, '', location.pathname); } catch (e) {}
})();

function render() {
  const week = items.filter(n => n.week === WEEK);
  list.replaceChildren(); empty.hidden = week.length > 0;
  for (const n of week) {
    const kind = n.kind || 'note';
    const li = document.createElement('li'); if (kind === 'incident') li.className = 'inc';
    const box = document.createElement('div'); box.className = 't';
    const tag = document.createElement('span'); tag.className = 'tag'; tag.textContent = kind === 'incident' ? 'יומן אירועים' : 'בריף';
    const p = document.createElement('div'); p.textContent = n.text; p.dir = 'rtl';
    const s = document.createElement('small'); const dt = new Date(n.at);
    s.textContent = ['א׳','ב׳','ג׳','ד׳','ה׳','ו׳','ש׳'][dt.getDay()] + ' ' + fmt(dt) + ' · ' + dt.toTimeString().slice(0,5) + (n.date ? ' · אירוע ב־' + n.date.split('-').reverse().slice(0,2).join('/') : '') + (n.sent ? '' : ' · ממתין לשליחה');
    if (!n.sent) s.className = 'wait';
    box.append(tag, p, s);
    const stt = stateText(n); if (stt) { const x = document.createElement('small'); x.className = 'state'; x.textContent = stt; box.append(x); }
    if (kind === 'incident') {
      const sel = document.createElement('select'); sel.className = 'st'; sel.setAttribute('aria-label', 'סטטוס דיווח');
      for (const v of ['טרם דווח', 'דווח', 'בטיפול', 'סגור']) { const o = document.createElement('option'); o.value = o.textContent = v; sel.append(o); }
      sel.value = n.status || 'טרם דווח';
      sel.disabled = !n.sent;
      sel.addEventListener('change', async () => {
        const prev = n.status || 'טרם דווח'; sel.disabled = true; setStatus('מעדכן סטטוס…');
        try {
          const j = await post({ kind, action: 'status', id: n.id, status: sel.value });
          n.status = sel.value; save();
          setStatus(j.logged ? 'הסטטוס עודכן ✓ גם ביומן האירועים' : 'הסטטוס נשמר ✓ ייכנס ליומן עם האירוע', 'ok');
        } catch (e) { sel.value = prev; setStatus('עדכון הסטטוס לא הצליח, נסה שוב', 'err'); }
        sel.disabled = false;
      });
      const lab = document.createElement('label'); lab.className = 'stl'; lab.textContent = 'סטטוס דיווח: '; lab.append(sel);
      box.append(lab);
    }
    const del = document.createElement('button'); del.type = 'button'; del.textContent = 'מחיקה';
    del.addEventListener('click', async () => {
      if (!del.classList.contains('confirm')) { del.classList.add('confirm'); del.textContent = 'בטוח?'; setTimeout(() => { del.classList.remove('confirm'); del.textContent = 'מחיקה'; }, 3000); return; }
      if (n.sent) {
        try { await post({ kind, action: 'delete', id: n.id }); }
        catch (e) { setStatus(e.message === 'used' ? (kind === 'incident' ? 'כבר נרשם ביומן – אפשר לתקן ישירות ביומן' : 'הפתק כבר נכנס לבריף – אי אפשר למחוק') : 'המחיקה לא הצליחה, נסה שוב', 'err'); return; }
      }
      items = items.filter(x => x.id !== n.id); save(); render(); setStatus('נמחק');
    });
    const canEdit = !n.sent || n.state === undefined || String(n.state).trim() === '';
    const ed = document.createElement('button'); ed.type = 'button'; ed.textContent = editing && editing.id === n.id ? 'ביטול עריכה' : 'עריכה'; ed.hidden = !canEdit;
    ed.addEventListener('click', () => {
      const ta = $(kind === 'incident' ? 'i-text' : 'n-text');
      if (editing && editing.id === n.id) { editing = null; ta.value = ''; ta.dispatchEvent(new Event('input')); render(); setStatus(''); return; }
      editing = n; ta.value = n.text; ta.dispatchEvent(new Event('input')); render(); ta.focus();
      setStatus('עורך פתק – תקן ולחץ שליחה כדי לשמור את השינוי');
    });
    const acts = document.createElement('div'); acts.className = 'acts'; acts.append(ed, del);
    li.append(box, acts); list.append(li);
  }
  const pend = k => week.filter(n => (n.kind || 'note') === k && n.sent && n.state !== undefined && String(n.state).trim() === '').length;
  const pn = pend('note'), pi = pend('incident');
  $('pend').textContent = (pn || pi) ? 'ממתינים ליום ראשון: ' + pn + ' פתקים · ' + pi + ' אירועים' : '';
  // keep only the last 5 weeks on the phone
  const cutoff = Date.now() - 35 * 864e5; const before = items.length;
  items = items.filter(x => !x.sent || x.at > cutoff); if (items.length !== before) save();
}
// Guest search (list comes from the sheet, never from GitHub): tap a name to put it in the box you used last
let lastBox = $('i-text');
for (const id of ['n-text', 'i-text']) $(id).addEventListener('focus', () => { lastBox = $(id); });
const GROUP = iso(start); // the group that arrived at the start of this week
let guests = (store.get('bn-guests', {}).group === GROUP) ? store.get('bn-guests', {}).list : [];
function renderGuests() {
  const q = $('g-q').value.trim().toLowerCase(), res = $('g-res'); res.replaceChildren();
  $('g-sec').hidden = !guests.length;
  if (!q) return;
  const toks = q.split(/\s+/);
  guests.filter(g => toks.every(t => g.join(' ').toLowerCase().includes(t))).slice(0, 8).forEach(g => {
    const b = document.createElement('button'); b.type = 'button'; b.className = 'chip g';
    b.textContent = g[0] + (g[1] ? ' · ' + g[1] : '') + (g[2] ? ' · ' + g[2] : '');
    b.addEventListener('click', () => {
      const ta = lastBox, add = g[0] + (g[1] ? ' (' + g[1] + ')' : '') + ' – ';
      ta.value = ta.value ? ta.value.replace(/\s*$/, '\n') + add : add; ta.dispatchEvent(new Event('input'));
      ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); $('g-q').value = ''; renderGuests();
    });
    res.append(b);
  });
}
$('g-q').addEventListener('input', renderGuests);
async function fetchGuests() {
  if (!navigator.onLine) return;
  try { const j = await post({ action: 'guests', group: GROUP }); guests = j.guests || []; store.set('bn-guests', { group: GROUP, list: guests }); renderGuests(); } catch (e) {}
}
renderGuests(); fetchGuests();
render(); flush();

if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
