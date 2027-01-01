'use strict';
const L = window.SeizureLogic;
const $ = (id) => document.getElementById(id);
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const APP_VERSION = '2';

// ---- Storage on the phone ----
let db;
function openDb() {
  return new Promise((ok, fail) => {
    const r = indexedDB.open('seizure-log', 1);
    r.onupgradeneeded = () => {
      r.result.createObjectStore('entries', { keyPath: 'id' });
      r.result.createObjectStore('meta');
    };
    r.onsuccess = () => ok(r.result);
    r.onerror = () => fail(r.error);
  });
}
// Finishes only when the phone reports that the whole change is stored; otherwise none of it is.
function write(change) {
  return new Promise((ok, fail) => {
    const t = db.transaction(['entries', 'meta'], 'readwrite');
    t.oncomplete = () => ok();
    t.onabort = t.onerror = () => fail(t.error || new Error('Storage failed'));
    change(t.objectStore('entries'), t.objectStore('meta'));
  });
}
function read(store, key) {
  return new Promise((ok, fail) => {
    const s = db.transaction(store).objectStore(store);
    const r = key === undefined ? s.getAll() : s.get(key);
    r.onsuccess = () => ok(r.result);
    r.onerror = () => fail(r.error);
  });
}

// ---- State ----
let entries = [];
// What the user's own log already has from this app. See plan() in logic.js.
const NEW_LOG = { logStart: null, noneSent: [], removals: [], lastSend: null };
let log = NEW_LOG;
let editing = null;       // the entry being corrected, or null
let formId = newId();     // fixed until saved, so a double tap cannot make two entries
let touched = false;
let saving = false;
let sending = false;

function newId() {
  return Array.from(crypto.getRandomValues(new Uint8Array(16)), (b) => b.toString(16).padStart(2, '0')).join('');
}
const isSent = (e) => !!e.sentAs && e.sentAs.version === e.version;
const plural = (n, word) => n + ' ' + word + (n === 1 ? '' : 's');
const two = (x) => String(x).padStart(2, '0');
const dayOf = (d) => `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`;
const today = () => dayOf(new Date());
const currentPlan = () => L.plan(entries, log, today());

async function reload() {
  entries = (await read('entries')).map(L.upgrade);
  log = { ...NEW_LOG, ...(await read('meta', 'log')) };
  drawEntries();
}

// ---- Small helpers ----
let toastTimer;
function toast(msg) {
  $('toast').textContent = msg;
  $('toast').classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => $('toast').classList.remove('show'), 4000);
}
function showProblem(msg) {
  $('problem').textContent = msg;
  $('problem').hidden = !msg;
  if (msg) window.scrollTo(0, 0);
}
// Resolves true/false, or the typed text / null when `input` is given.
function ask({ title, text = '', ok, no, input, kind = 'text' }) {
  return new Promise((done) => {
    const d = $('dialog'), box = $('dialog-input');
    $('dialog-title').textContent = title;
    $('dialog-text').textContent = text;
    $('dialog-ok').textContent = ok;
    $('dialog-no').textContent = no;
    box.hidden = input === undefined;
    box.type = kind;
    box.value = input || '';
    const finish = (yes) => {
      d.oncancel = $('dialog-ok').onclick = $('dialog-no').onclick = null;
      d.close();
      done(input === undefined ? yes : yes ? box.value : null);
    };
    d.oncancel = (ev) => { ev.preventDefault(); finish(false); };
    $('dialog-ok').onclick = () => finish(true);
    $('dialog-no').onclick = () => finish(false);
    d.showModal();
  });
}
function when(date, time) {
  const [y, m, d] = date.split('-').map(Number), [h, n] = time.split(':').map(Number);
  return new Date(y, m - 1, d, h, n);
}
const showWhen = (dt) => dt.toLocaleString([], { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' });
const showDay = (s) => when(s, '12:00').toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric' });

// ---- Moving between screens ----
function show(view) {
  for (const v of ['log', 'entries', 'settings']) $('view-' + v).hidden = v !== view;
  document.querySelectorAll('nav button').forEach((b) => {
    if (b.dataset.view === view) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current');
  });
  window.scrollTo(0, 0);
  if (view === 'settings') drawPhoneStatus();
}

// ---- Entry form ----
const picked = (name) => (document.querySelector(`input[name=${name}]:checked`) || {}).value;
function pick(name, value) {
  document.querySelectorAll(`input[name=${name}]`).forEach((r) => { r.checked = r.value === String(value); });
}
function drawTypeChoices(selected) {
  const s = $('type');
  s.replaceChildren(new Option('Choose…', ''), ...L.TYPE_NAMES.map((t) => new Option(t, t)));
  s.value = L.TYPE_NAMES.includes(selected) ? selected : '';
}
function setNow() {
  const n = new Date();
  $('date').value = dayOf(n);
  $('time').value = `${two(n.getHours())}:${two(n.getMinutes())}`;
}
function showVns() { $('vns-more').hidden = picked('vnsUsed') !== 'Y'; }
function clearErrors() { document.querySelectorAll('.err').forEach((p) => { p.textContent = ''; }); }
function fillForm(entry) {
  editing = entry;
  formId = entry ? entry.id : newId();
  touched = false;
  clearErrors();
  $('form-title').textContent = entry ? 'Correct event' : 'New event';
  $('save').textContent = entry ? 'Save changes' : 'Save event';
  $('cancel-edit').hidden = $('delete').hidden = !entry;
  drawTypeChoices(entry ? entry.type : '');
  if (entry) { $('date').value = entry.date; $('time').value = entry.time; } else setNow();
  pick('intensity', entry ? entry.intensity : '');
  pick('unit', entry ? entry.unit : '');
  $('duration').value = entry ? String(entry.duration) : '';
  $('comments').value = entry ? entry.comments : '';
  $('cause').value = entry ? entry.cause : '';
  pick('vnsUsed', entry ? entry.vnsUsed : '');
  pick('vnsEffective', entry ? entry.vnsEffective : '');
  $('vnsBefore').value = entry && entry.vnsBefore !== null ? String(entry.vnsBefore) : '';
  $('vnsAfter').value = entry && entry.vnsAfter !== null ? String(entry.vnsAfter) : '';
  showVns();
}

async function save(ev) {
  ev.preventDefault();
  if (saving) return;
  saving = true;
  try {
    const vns = picked('vnsUsed') === 'Y';
    const minutes = (id) => (vns && $(id).value.trim() ? L.parseDuration($(id).value) : null);
    const e = {
      id: formId,
      date: $('date').value, time: $('time').value.slice(0, 5), type: $('type').value,
      intensity: Number(picked('intensity')), duration: L.parseDuration($('duration').value),
      unit: picked('unit') || '', comments: $('comments').value.trim(),
      createdAt: editing ? editing.createdAt : Date.now(), version: newId(),
      cause: $('cause').value.trim(), vnsUsed: picked('vnsUsed') || '', vnsEffective: vns ? picked('vnsEffective') || '' : '',
      vnsBefore: minutes('vnsBefore'), vnsAfter: minutes('vnsAfter'),
      sentAs: editing ? editing.sentAs : null, updatedAt: Date.now()
    };
    clearErrors();
    const wrong = L.problems(e);
    const fields = Object.keys(wrong);
    if (fields.length) {
      fields.forEach((f) => { $('err-' + f).textContent = wrong[f]; });
      $('err-' + fields[0]).scrollIntoView({ block: 'center' });
      return;
    }
    if (when(e.date, e.time) > Date.now() + 60000 &&
        !await ask({ title: 'This date and time is in the future', text: showWhen(when(e.date, e.time)), ok: 'Save it anyway', no: 'Go back and fix it' })) return;
    await write((s) => s.put(e));
    const wasEdit = !!editing;
    showProblem('');
    fillForm(null);
    await reload();
    if (wasEdit) show('entries'); else window.scrollTo(0, 0);
    toast(wasEdit ? 'Changes saved on this phone.' : 'Event saved on this phone.');
    keepStorage();
  } catch (err) {
    showProblem('This event was NOT saved. What you typed is still on the screen. Try again, and write it down if this keeps happening.');
  } finally { saving = false; }
}

async function removeEntry() {
  const e = editing;
  if (!await ask({ title: 'Delete this event?', text: `${e.type}, ${showWhen(when(e.date, e.time))}. This can’t be undone.`, ok: 'Delete', no: 'Keep it' })) return;
  try {
    await write((s, meta) => {
      s.delete(e.id);
      if (e.sentAs) meta.put({ ...log, removals: [...log.removals, e.sentAs] }, 'log');
    });
    fillForm(null);
    await reload();
    show('entries');
    toast('Event deleted.');
  } catch (err) { showProblem('The event could not be deleted. Try again.'); }
}

// ---- List ----
function drawEntries() {
  const sorted = [...entries].sort(L.byTime).reverse();
  const line = (tag, cls, text) => { const x = document.createElement(tag); x.className = cls; x.textContent = text; return x; };
  $('list').replaceChildren(...sorted.map((e) => {
    const li = document.createElement('li'), b = document.createElement('button');
    b.type = 'button';
    b.append(line('strong', '', e.type),
      line('span', '', showWhen(when(e.date, e.time))),
      line('span', '', `Intensity ${e.intensity}, ${e.duration} ${e.duration === 1 ? e.unit.slice(0, -1) : e.unit}`));
    if (e.comments) b.append(line('span', 'comment', e.comments));
    if (e.cause) b.append(line('span', 'comment', 'Cause: ' + e.cause));
    if (e.vnsUsed) b.append(line('span', '', e.vnsUsed === 'N' ? 'VNS not used' : 'VNS used' + (e.vnsEffective ? (e.vnsEffective === 'Y' ? ', effective' : ', not effective') : '')));
    b.append(line('span', 'meta', !L.TYPE_NAMES.includes(e.type) ? 'This type has no column in your log. Tap to choose another.' : isSent(e) ? 'Sent' : e.sentAs ? 'Changed since last send' : 'Not sent yet'));
    b.onclick = async () => {
      if (touched && !editing && !await ask({ title: 'Leave the event you started?', text: 'You have typed a new event that isn’t saved.', ok: 'Leave it', no: 'Stay here' })) return;
      fillForm(e); show('log');
    };
    li.append(b);
    return li;
  }));
  const p = currentPlan();
  const parts = [];
  if (p.fresh.length) parts.push(plural(p.fresh.length, 'event'));
  if (p.newNone.length) parts.push(plural(p.newNone.length, '“None” day'));
  let s = parts.length ? `Next file: ${parts.join(' and ')}.` : 'Nothing new to send.';
  if (p.fixes.length) s += ` It will also list ${plural(p.fixes.length, 'old row')} to fix in your log.`;
  if (log.lastSend) s += ` Last sent ${showWhen(new Date(log.lastSend))}.`;
  $('send-status').textContent = s;
  $('send').disabled = !parts.length && !p.fixes.length;
  $('send-all').disabled = !entries.length;
  $('none-status').textContent = log.logStart ? `Starting ${showDay(log.logStart)}, a finished day with no events gets a “None” row.` : 'The app will ask how far your log is filled in the first time you send.';
}

// ---- Sending ----
// Opens the iPhone share sheet. Must run directly from a tap. Returns 'shared', 'cancelled' or 'downloaded'; throws on failure.
async function handOver(file) {
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file] }); return 'shared'; }
    catch (err) { if (err && err.name === 'AbortError') return 'cancelled'; throw err; }
  }
  const a = document.createElement('a'), url = URL.createObjectURL(file);
  a.href = url; a.download = file.name;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
  return 'downloaded';
}

// Days before this one never get a "None" row, because the user's own log already covers them.
async function askLogStart() {
  const guess = log.logStart ? L.addDays(log.logStart, -1) : L.addDays(entries.map((e) => e.date).sort()[0] || today(), -1);
  const day = await ask({
    title: 'What is the last day already filled in in your log?',
    text: 'After that day, each finished day with no events in this app gets a “None” row.',
    ok: 'Continue', no: 'Cancel', input: guess, kind: 'date'
  });
  if (day === null) return false;
  if (!L.validDate(day) || day > today() || day < L.addDays(today(), -366)) { toast('Choose a day within the past year.'); return false; }
  await write((s, meta) => meta.put({ ...log, logStart: L.addDays(day, 1) }, 'log'));
  await reload();
  return true;
}

function excelFile(kind, ...content) {
  const n = new Date();
  // The time in the name keeps one file from replacing another.
  const name = `Seizure Log ${kind} ${dayOf(n)} ${two(n.getHours())}${two(n.getMinutes())}.xlsx`;
  return new File([L.makeXlsx(...content)], name, { type: XLSX_TYPE });
}
function typesReady(p) {
  if (!p.noColumn.length) return true;
  showProblem(`${plural(p.noColumn.length, 'event')} can’t be sent yet, because the type has no column in your log (${[...new Set(p.noColumn.map((e) => e.type))].join(', ')}). Tap the event below and choose another type.`);
  return false;
}

// all = false: only what the user's log doesn't have yet, and remember that it was sent.
// all = true: a full copy. It doesn't change what counts as new.
async function send(all) {
  if (sending) return;
  sending = true;
  try {
    if (!typesReady(currentPlan())) return;
    if (!log.logStart) {
      if (!await askLogStart()) return;
      const q = currentPlan(), days = q.newNone.length;
      if (!await ask({ title: 'Ready to send', text: `The file will have ${plural(all ? entries.length : q.fresh.length, 'event')} and ${plural(days, '“None” day')}${days ? `, from ${showDay(q.newNone[0])} to ${showDay(q.newNone[days - 1])}` : ''}.`, ok: 'Send', no: 'Cancel' })) return;
    }
    const p = currentPlan();
    if (!all && !p.fresh.length && !p.newNone.length && !p.fixes.length) { drawEntries(); toast('Nothing new to send.'); return; }
    const snapshot = entries.map((e) => ({ id: e.id, sentAs: { date: e.date, time: e.time, type: e.type, number: p.numbers.get(e.id), version: e.version } }));
    const file = all ? excelFile('full', entries, p.numbers, p.none, []) : excelFile('new', p.fresh, p.numbers, p.newNone, p.fixes);
    const result = await handOver(file);
    if (result === 'cancelled') { toast('Not sent. Your events are still on this phone.'); return; }
    if (all) { showProblem(''); toast('Check that the file is where you put it.'); return; }
    // The phone doesn't tell the app whether the file truly landed, so only the user can confirm it.
    if (!await ask({
      title: 'Did the Excel file save?',
      text: 'Check that it is where you put it. If you aren’t sure, choose No, and the same events will be in your next file.' + (p.fixes.length ? ' The file has a second tab, “Fix old rows”, for your log.' : ''),
      ok: 'Yes, it saved', no: 'No, or not sure'
    })) { toast('Still marked as not sent. Send again when you’re ready.'); return; }
    await write((s, meta) => {
      for (const { id, sentAs } of snapshot) {
        const r = s.get(id);
        r.onsuccess = () => { if (r.result) s.put({ ...r.result, sentAs }); };
      }
      meta.put({ logStart: log.logStart, noneSent: p.none, removals: [], lastSend: Date.now() }, 'log');
    });
    await reload();
    showProblem('');
    toast('Marked as sent. Your events also stay on this phone.');
  } catch (err) {
    showProblem('Sending didn’t work. Nothing was lost: your events are still on this phone. Try again.');
  } finally { sending = false; }
}

// ---- Backup ----
async function backup() {
  try {
    const name = `Seizure Log backup ${today()}.json`;
    const body = JSON.stringify({ app: 'seizure-log', format: 2, log, entries }, null, 1);
    const r = await handOver(new File([body], name, { type: 'application/json' }));
    toast(r === 'cancelled' ? 'No backup was saved.' : 'Check that the backup file is where you put it.');
  } catch (err) { showProblem('The backup didn’t work. Your events are still on this phone. Try again.'); }
}
const goodSent = (s) => s === null || (!!s && L.validDate(s.date) && ['time', 'type', 'version'].every((k) => typeof s[k] === 'string') && Number.isInteger(s.number));
async function restore(ev) {
  const file = ev.target.files[0];
  ev.target.value = '';
  if (!file) return;
  try {
    const data = JSON.parse(await file.text());
    if (data && Array.isArray(data.entries)) data.entries = data.entries.map((e) => (e && typeof e === 'object' ? L.upgrade(e) : null));
    const good = data && data.app === 'seizure-log' && (data.format === 1 || data.format === 2) && Array.isArray(data.entries) &&
      data.entries.every((e) => e && /^[0-9a-f]{32}$/.test(e.id) && typeof e.version === 'string' && Number.isFinite(e.createdAt) && Number.isFinite(e.updatedAt) && !Object.keys(L.problems(e, true)).length && goodSent(e.sentAs));
    if (!good) { toast('That isn’t a backup file from this app. Nothing was changed.'); return; }
    // Same event in both places: keep whichever was changed last.
    const here = new Map(entries.map((e) => [e.id, e]));
    const take = data.entries.filter((e) => !here.has(e.id) || here.get(e.id).updatedAt < e.updatedAt);
    if (!take.length) { toast('Everything in that backup is already here.'); return; }
    // An empty phone also takes over the backup's record of what was sent. Otherwise this phone's own record is the newer one.
    const b = data.log, fresh = !entries.length && !log.logStart && b && L.validDate(b.logStart) &&
      Array.isArray(b.noneSent) && b.noneSent.every(L.validDate) && Array.isArray(b.removals) && b.removals.every((r) => r && goodSent(r));
    if (!await ask({ title: `Restore ${plural(take.length, 'event')}?`, text: 'Events already on this phone are kept. An event you deleted after the backup will come back. Anything you sent after the backup may show as new again, so compare the next file with your log before pasting.', ok: 'Restore', no: 'Cancel' })) return;
    await write((s, meta) => {
      for (const e of take) {
        const sentAs = fresh ? e.sentAs : here.has(e.id) ? here.get(e.id).sentAs : null;
        s.put({ id: e.id, date: e.date, time: e.time, type: e.type, intensity: e.intensity, duration: e.duration, unit: e.unit, comments: e.comments,
          cause: e.cause, vnsUsed: e.vnsUsed, vnsEffective: e.vnsEffective, vnsBefore: e.vnsBefore, vnsAfter: e.vnsAfter,
          createdAt: e.createdAt, updatedAt: e.updatedAt, version: e.version, sentAs });
      }
      if (fresh) meta.put({ logStart: b.logStart, noneSent: b.noneSent, removals: b.removals, lastSend: Number.isFinite(b.lastSend) ? b.lastSend : null }, 'log');
    });
    await reload();
    toast(`${plural(take.length, 'event')} restored.`);
  } catch (err) { toast('That file could not be read. Nothing was changed.'); }
}

// ---- Phone status ----
async function keepStorage() {
  try { if (navigator.storage && navigator.storage.persist && !await navigator.storage.persisted()) await navigator.storage.persist(); } catch (err) { /* shown in Settings */ }
}
async function drawPhoneStatus() {
  let offline = false, kept = false;
  try { offline = !!(await navigator.serviceWorker.getRegistration()).active; } catch (err) { /* stays false */ }
  try { kept = await navigator.storage.persisted(); } catch (err) { /* stays false */ }
  $('version').textContent = `App version ${APP_VERSION}`;
  $('offline-status').textContent = offline ? 'Ready to use without internet.' : 'Not ready for use without internet yet. Keep the app open for a moment while connected, then look here again.';
  $('storage-status').textContent = kept ? 'The phone has agreed not to clear these events automatically.' : 'The phone has not promised to keep these events if it runs very low on space. Send or back up regularly.';
}

// ---- Start ----
// Safari and the Home Screen app keep separate storage, so logging in Safari would strand entries there.
function needsInstall() {
  const apple = /iPhone|iPad|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
  return apple && !navigator.standalone && !matchMedia('(display-mode: standalone)').matches;
}
async function start() {
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  if (needsInstall()) { $('install').hidden = false; return; }
  $('app').hidden = false;
  document.querySelectorAll('nav button').forEach((b) => { b.onclick = () => show(b.dataset.view); });
  $('form').addEventListener('submit', save);
  $('form').addEventListener('input', () => { touched = true; });
  $('cancel-edit').onclick = () => { fillForm(null); show('entries'); };
  $('delete').onclick = removeEntry;
  $('send').onclick = () => send(false);
  $('send-all').onclick = () => send(true);
  $('log-start').onclick = () => askLogStart().catch(() => showProblem('The date could not be saved. Try again.'));
  document.querySelectorAll('input[name=vnsUsed]').forEach((r) => r.addEventListener('change', showVns));
  $('backup').onclick = backup;
  $('restore').onclick = () => $('restore-file').click();
  $('restore-file').onchange = restore;
  // Coming back to an untouched form: show the current time, not the time the app was first opened.
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) return;
    if (!touched && !editing) setNow();
    if (db) drawEntries(); // a new day may have started
  });
  fillForm(null);
  try { db = await openDb(); await reload(); keepStorage(); }
  catch (err) { $('save').disabled = true; showProblem('This phone won’t let the app store events right now, so nothing can be saved. Close the app fully and open it again.'); }
}
start();
