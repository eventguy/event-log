'use strict';
const L = window.SeizureLogic;
const $ = (id) => document.getElementById(id);
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const EXCEL_NAME = 'Seizure Log.xlsx';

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
let types = L.DEFAULT_TYPES;
let lastSend = null;      // { at, count, deletedSince }
let editing = null;       // the entry being corrected, or null
let formId = newId();     // fixed until saved, so a double tap cannot make two entries
let touched = false;
let saving = false;
let sending = false;

function newId() {
  return Array.from(crypto.getRandomValues(new Uint8Array(16)), (b) => b.toString(16).padStart(2, '0')).join('');
}
const isSent = (e) => e.sentVersion === e.version;
const plural = (n) => n === 1 ? '1 event' : n + ' events';

async function reload() {
  entries = await read('entries');
  types = (await read('meta', 'types')) || L.DEFAULT_TYPES;
  lastSend = (await read('meta', 'lastSend')) || null;
  drawEntries(); drawTypes(); drawTypeChoices($('type').value);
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
function ask({ title, text = '', ok, no, input }) {
  return new Promise((done) => {
    const d = $('dialog'), box = $('dialog-input');
    $('dialog-title').textContent = title;
    $('dialog-text').textContent = text;
    $('dialog-ok').textContent = ok;
    $('dialog-no').textContent = no;
    box.hidden = input === undefined;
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
  const names = selected && !types.includes(selected) ? [...types, selected] : types;
  s.replaceChildren(new Option('Choose…', ''), ...names.map((t) => new Option(t, t)));
  s.value = selected || '';
}
function setNow() {
  const n = new Date(), two = (x) => String(x).padStart(2, '0');
  $('date').value = `${n.getFullYear()}-${two(n.getMonth() + 1)}-${two(n.getDate())}`;
  $('time').value = `${two(n.getHours())}:${two(n.getMinutes())}`;
}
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
}

async function save(ev) {
  ev.preventDefault();
  if (saving) return;
  saving = true;
  try {
    const e = {
      id: formId,
      date: $('date').value, time: $('time').value.slice(0, 5), type: $('type').value,
      intensity: Number(picked('intensity')), duration: L.parseDuration($('duration').value),
      unit: picked('unit') || '', comments: $('comments').value.trim(),
      createdAt: editing ? editing.createdAt : Date.now(), version: newId(),
      sentVersion: editing ? editing.sentVersion : null, updatedAt: Date.now()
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
      if (lastSend && e.sentVersion) meta.put({ ...lastSend, deletedSince: true }, 'lastSend');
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
    b.append(line('span', 'meta', isSent(e) ? 'Sent' : e.sentVersion ? 'Changed since last send' : 'Not sent yet'));
    b.onclick = async () => {
      if (touched && !editing && !await ask({ title: 'Leave the event you started?', text: 'You have typed a new event that isn’t saved.', ok: 'Leave it', no: 'Stay here' })) return;
      fillForm(e); show('log');
    };
    li.append(b);
    return li;
  }));
  const waiting = entries.filter((e) => !isSent(e)).length;
  let s;
  if (!entries.length) s = 'No events on this phone yet.';
  else if (waiting) s = `${plural(waiting)} not yet sent, of ${entries.length} on this phone.`;
  else if (lastSend && lastSend.deletedSince) s = 'You deleted an event since the last send. Send again to update Excel.';
  else s = `All ${plural(entries.length)} sent.`;
  if (lastSend) s += ` Last sent ${showWhen(new Date(lastSend.at))}.`;
  $('send-status').textContent = s;
  $('send').disabled = !entries.length;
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

async function send() {
  if (sending) return;
  // With no record of an earlier send, replacing an old file could lose events that only it holds.
  if (!lastSend && !await ask({
    title: 'First send from this app',
    text: `If you already have a file called “${EXCEL_NAME}”, choose Keep Both or a different folder this time. That file may hold events this phone doesn’t have.`,
    ok: 'Continue', no: 'Cancel'
  })) return;
  sending = true;
  try {
    const snapshot = entries.map((e) => ({ id: e.id, version: e.version }));
    const file = new File([L.makeXlsx(entries)], EXCEL_NAME, { type: XLSX_TYPE });
    const result = await handOver(file);
    if (result === 'cancelled') { toast('Not sent. Your events are still on this phone.'); return; }
    // The phone doesn't tell the app whether the file truly landed, so only the user can confirm it.
    if (!await ask({
      title: 'Did the Excel file save?',
      text: 'Check that it is where you put it. If you aren’t sure, choose No. Sending again is safe and never doubles an event inside the file.',
      ok: 'Yes, it saved', no: 'No, or not sure'
    })) { toast('Still marked as not sent. Send again when you’re ready.'); return; }
    await write((s, meta) => {
      for (const { id, version } of snapshot) {
        const r = s.get(id);
        r.onsuccess = () => { if (r.result) s.put({ ...r.result, sentVersion: version }); };
      }
      meta.put({ at: Date.now(), count: snapshot.length, deletedSince: false }, 'lastSend');
    });
    await reload();
    toast(`${plural(snapshot.length)} marked as sent. They also stay on this phone.`);
  } catch (err) {
    showProblem('Sending didn’t work. Nothing was lost: your events are still on this phone. Try again.');
    return;
  } finally { sending = false; }
  showProblem('');
}

// ---- Event types ----
async function saveTypes(next) {
  try { await write((s, meta) => meta.put(next, 'types')); await reload(); }
  catch (err) { showProblem('The list could not be saved. Try again.'); }
}
function cleanType(raw, except) {
  const name = (raw || '').trim().replace(/\s+/g, ' ');
  if (!name) return null;
  if (types.some((t) => t !== except && t.toLowerCase() === name.toLowerCase())) { toast(`“${name}” is already in the list.`); return null; }
  return name;
}
function drawTypes() {
  $('types').replaceChildren(...types.map((t, i) => {
    const li = document.createElement('li'), label = document.createElement('span');
    label.textContent = t;
    const btn = (text, aria, fn, off) => {
      const b = document.createElement('button');
      b.type = 'button'; b.textContent = text; b.setAttribute('aria-label', aria); b.disabled = !!off; b.onclick = fn;
      return b;
    };
    li.append(label,
      btn('↑', `Move ${t} up`, () => { const n = [...types]; [n[i - 1], n[i]] = [n[i], n[i - 1]]; saveTypes(n); }, i === 0),
      btn('Rename', `Rename ${t}`, async () => {
        const name = cleanType(await ask({ title: `Rename “${t}”`, ok: 'Save name', no: 'Cancel', input: t }), t);
        if (name && name !== t) saveTypes(types.map((x) => (x === t ? name : x)));
      }),
      btn('Remove', `Remove ${t}`, async () => {
        if (await ask({ title: `Remove “${t}” from the list?`, text: 'Events already saved with this type are kept.', ok: 'Remove', no: 'Keep it' })) saveTypes(types.filter((x) => x !== t));
      }, types.length === 1));
    return li;
  }));
}

// ---- Backup ----
async function backup() {
  try {
    const n = new Date(), two = (x) => String(x).padStart(2, '0');
    const name = `Seizure Log backup ${n.getFullYear()}-${two(n.getMonth() + 1)}-${two(n.getDate())}.json`;
    const body = JSON.stringify({ app: 'seizure-log', format: 1, types, entries }, null, 1);
    const r = await handOver(new File([body], name, { type: 'application/json' }));
    toast(r === 'cancelled' ? 'No backup was saved.' : 'Check that the backup file is where you put it.');
  } catch (err) { showProblem('The backup didn’t work. Your events are still on this phone. Try again.'); }
}
async function restore(ev) {
  const file = ev.target.files[0];
  ev.target.value = '';
  if (!file) return;
  try {
    const data = JSON.parse(await file.text());
    const good = data && data.app === 'seizure-log' && data.format === 1 && Array.isArray(data.entries) &&
      data.entries.every((e) => e && /^[0-9a-f]{32}$/.test(e.id) && typeof e.version === 'string' && Number.isFinite(e.createdAt) && Number.isFinite(e.updatedAt) && !Object.keys(L.problems(e)).length);
    if (!good) { toast('That isn’t a backup file from this app. Nothing was changed.'); return; }
    // Same event in both places: keep whichever was changed last.
    const here = new Map(entries.map((e) => [e.id, e]));
    const take = data.entries.filter((e) => !here.has(e.id) || here.get(e.id).updatedAt < e.updatedAt);
    if (!take.length) { toast('Everything in that backup is already here.'); return; }
    if (!await ask({ title: `Restore ${plural(take.length)}?`, text: 'Events already on this phone are kept. An event you deleted after the backup will come back.', ok: 'Restore', no: 'Cancel' })) return;
    const extra = Array.isArray(data.types) ? data.types.filter((t) => typeof t === 'string' && t.trim() && t.length <= 80) : [];
    const lower = new Set(types.map((t) => t.toLowerCase()));
    const merged = [...types, ...extra.filter((t) => !lower.has(t.toLowerCase()) && lower.add(t.toLowerCase()))];
    await write((s, meta) => {
      for (const e of take) {
        s.put({ id: e.id, date: e.date, time: e.time, type: e.type, intensity: e.intensity, duration: e.duration, unit: e.unit, comments: e.comments,
          createdAt: e.createdAt, updatedAt: e.updatedAt, version: e.version, sentVersion: null });
      }
      meta.put(merged, 'types');
    });
    await reload();
    toast(`${plural(take.length)} restored.`);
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
  $('send').onclick = send;
  $('backup').onclick = backup;
  $('restore').onclick = () => $('restore-file').click();
  $('restore-file').onchange = restore;
  $('add-type').addEventListener('submit', (ev) => {
    ev.preventDefault();
    const name = cleanType($('new-type').value);
    if (name) { $('new-type').value = ''; saveTypes([...types, name]); }
  });
  // Coming back to an untouched form: show the current time, not the time the app was first opened.
  document.addEventListener('visibilitychange', () => { if (!document.hidden && !touched && !editing) setNow(); });
  fillForm(null);
  try { db = await openDb(); await reload(); keepStorage(); }
  catch (err) { $('save').disabled = true; showProblem('This phone won’t let the app store events right now, so nothing can be saved. Close the app fully and open it again.'); }
}
start();
