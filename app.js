// פתקים לבריף – notes are sent to a Google Apps Script that writes them to a Google Sheet.
// Unsent notes wait in the phone (localStorage) and are retried automatically.
const $ = id => document.getElementById(id);
const note = $('note'), send = $('send'), mic = $('mic'), statusEl = $('status'), list = $('list'), empty = $('empty'), partial = $('partial');
const URL_ = (window.BRIEF_CONFIG || {}).scriptUrl || '';

// Guest week runs Sunday → Sunday; a note belongs to the week ending on the next Sunday (today if Sunday)
function weekEnd(d = new Date()) { const x = new Date(d); x.setHours(0,0,0,0); x.setDate(x.getDate() + ((7 - x.getDay()) % 7)); return x; }
const fmt = d => d.getDate() + '/' + (d.getMonth() + 1);
const iso = d => d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0');
const end = weekEnd(), start = new Date(end); start.setDate(end.getDate() - 7);
const WEEK = iso(end);
$('week').textContent = 'שבוע \u2066' + fmt(start) + '–' + fmt(end) + '\u2069';

const store = {
  get(k, f) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : f; } catch (e) { return f; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
};
let notes = store.get('bn-notes', []); // {id,text,at,week,sent}
const save = () => store.set('bn-notes', notes);

function setStatus(t, cls = '') { statusEl.textContent = t; statusEl.className = 'status ' + cls; }
const draft = store.get('bn-draft', ''); if (draft) note.value = draft;
function onInput() { send.disabled = !note.value.trim(); store.set('bn-draft', note.value); }
note.addEventListener('input', onInput); onInput();

async function post(body) {
  if (!URL_) throw new Error('no-url');
  const r = await fetch(URL_, { method: 'POST', body: JSON.stringify(body) }); // text/plain → no CORS preflight
  const j = await r.json();
  if (!j.ok) throw new Error(j.error || 'failed');
  return j;
}

let flushing = false;
async function flush() {
  if (flushing) return; flushing = true;
  let failed = 0;
  for (const n of notes.filter(n => !n.sent)) {
    try { await post({ id: n.id, text: n.text, at: n.at, week: n.week }); n.sent = true; save(); }
    catch (e) { failed++; }
  }
  flushing = false; render();
  return failed;
}

async function doSend() {
  const text = note.value.trim(); if (!text) return;
  if (listening) stopMic();
  const n = { id: (crypto.randomUUID ? crypto.randomUUID() : Date.now() + '-' + Math.random().toString(36).slice(2)), text, at: Date.now(), week: WEEK, sent: false };
  notes.unshift(n); save();
  note.value = ''; onInput(); render();
  setStatus('שולח…');
  const failed = await flush();
  if (n.sent) setStatus('נשלח ✓ ייכנס לבריף', 'ok');
  else setStatus(URL_ ? 'אין חיבור – הפתק שמור בטלפון וישלח לבד כשיהיה אינטרנט' : 'האפליקציה עוד לא מחוברת לגיליון – הפתק שמור בטלפון', 'err');
}
send.addEventListener('click', doSend);
note.addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); doSend(); } });
window.addEventListener('online', flush);
document.addEventListener('visibilitychange', () => { if (!document.hidden) flush(); });

function render() {
  const week = notes.filter(n => n.week === WEEK);
  list.replaceChildren(); empty.hidden = week.length > 0;
  for (const n of week) {
    const li = document.createElement('li');
    const box = document.createElement('div'); box.className = 't';
    const p = document.createElement('div'); p.textContent = n.text;
    const s = document.createElement('small'); const dt = new Date(n.at);
    s.textContent = ['א׳','ב׳','ג׳','ד׳','ה׳','ו׳','ש׳'][dt.getDay()] + ' ' + fmt(dt) + ' · ' + dt.toTimeString().slice(0,5) + (n.sent ? '' : ' · ממתין לשליחה');
    if (!n.sent) s.className = 'wait';
    box.append(p, s);
    const del = document.createElement('button'); del.type = 'button'; del.textContent = 'מחיקה';
    del.addEventListener('click', async () => {
      if (!del.classList.contains('confirm')) { del.classList.add('confirm'); del.textContent = 'בטוח?'; setTimeout(() => { del.classList.remove('confirm'); del.textContent = 'מחיקה'; }, 3000); return; }
      if (n.sent) {
        try { await post({ action: 'delete', id: n.id }); }
        catch (e) { setStatus(e.message === 'used' ? 'הפתק כבר נכנס לבריף – אי אפשר למחוק' : 'המחיקה לא הצליחה, נסה שוב', 'err'); return; }
      }
      notes = notes.filter(x => x.id !== n.id); save(); render(); setStatus('נמחק');
    });
    li.append(box, del); list.append(li);
  }
  // keep only the last 5 weeks on the phone
  const cutoff = Date.now() - 35 * 864e5; const before = notes.length;
  notes = notes.filter(x => !x.sent || x.at > cutoff); if (notes.length !== before) save();
}
render(); flush();

// Mic: Chrome speech recognition in Hebrew; elsewhere the keyboard's own mic
const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
let rec = null, listening = false;
function stopMic() { try { rec && rec.stop(); } catch (e) {} }
if (SR) {
  mic.hidden = false; $('hint').textContent = '';
  mic.addEventListener('click', () => {
    if (listening) { stopMic(); return; }
    rec = new SR(); rec.lang = 'he-IL'; rec.interimResults = true; rec.continuous = true;
    rec.onstart = () => { listening = true; mic.classList.add('on'); };
    rec.onresult = e => {
      let interim = '';
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const t = e.results[i][0].transcript;
        if (e.results[i].isFinal) { note.value = note.value ? note.value.replace(/\s*$/, ' ') + t.trim() : t.trim(); onInput(); }
        else interim += t;
      }
      partial.hidden = !interim; partial.textContent = interim;
    };
    rec.onerror = e => {
      if (e.error === 'not-allowed' || e.error === 'service-not-allowed') { mic.hidden = true; $('hint').textContent = 'אין הרשאה למיקרופון – אפשר ללחוץ על המיקרופון במקלדת'; }
      else if (e.error !== 'no-speech' && e.error !== 'aborted') setStatus('ההקלטה נעצרה, נסה שוב', 'err');
    };
    rec.onend = () => { listening = false; mic.classList.remove('on'); partial.hidden = true; };
    try { rec.start(); } catch (e) {}
  });
}

if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
