import {exercises, templates} from './catalog.js';
import {translate} from './strings.js';
import {
  activities, equipment, exerciseById, timezone, uid, today, shift, monday, inRange,
  load, commit, schedule, exportPlan, inspectRevision, applyRevision, validateBackup, restorePlannerBackup,
  samePlan, isDate, backupData, legacyActivity,
} from './model.js';

const page = document.querySelector('#page');
const dialog = document.querySelector('#dialog');
const navigation = document.querySelector('#navigation');
const status = document.querySelector('#status');
const serverMode = document.documentElement.hasAttribute('data-sylar-server');
const tabs = {calendar: '▦', periods: '◆', review: '▤', library: '◇', locations: '⌖', data: '⇄'};
const readLanguage = () => {
  try {
    return localStorage.getItem('mma-lang') === 'bos' ? 'bs' : 'en';
  } catch {
    return 'en';
  }
};
let locale = readLanguage();
let week = monday(today());
try {
  const storedWeek = sessionStorage.getItem('sylar-week');
  if (isDate(storedWeek)) week = monday(storedWeek);
} catch {}
let state;
let renderedView;
let offlineReady = false;
let noticeTimer;
let planFile;
const t = key => translate(locale, key);
const esc = value => String(value ?? '').replace(/[&<>"']/g, char => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
})[char]);
const localeTag = () => locale === 'bs' ? 'bs-BA' : 'en-GB';
const formatDate = (date, options = {day: 'numeric', month: 'short'}) =>
  new Intl.DateTimeFormat(localeTag(), {...options, timeZone: 'UTC'}).format(new Date(date + 'T00:00:00Z'));
const weekEnd = () => shift(week, 6);
const dateSpan = (first, last) => formatDate(first, first.slice(0, 4) === last.slice(0, 4)
  ? {day: 'numeric', month: 'short'} : {day: 'numeric', month: 'short', year: 'numeric'})
  + ' – ' + formatDate(last, {day: 'numeric', month: 'short', year: 'numeric'});
const weekLabel = () => dateSpan(week, weekEnd());
const minutes = amount => amount + ' ' + t('minutes');
const itemById = (list, id) => list.find(item => item.id === id);
const activityList = () => activities.map(id => [id, t(id)]);
const locationList = () => [['', t('noLocation')], ...state.locations.map(item => [item.id, item.name])];
const periodList = () => [['', t('noPeriod')], ...state.periods.map(item => [item.id, item.name])];
const locationName = id => itemById(state.locations, id)?.name ?? t('noLocation');
const periodName = id => itemById(state.periods, id)?.name ?? t('noPeriod');
const exerciseName = id => exerciseById.get(id)?.[locale] ?? id;
const inWeek = date => inRange(date, week, weekEnd());
const logFor = session => state.logs.find(log => log.sessionId === session.id);
const logStatus = log => log.outcome ?? 'completed';
const sessionStatus = session => {
  const log = logFor(session);
  return log ? logStatus(log) : session.status;
};
const trained = log => !['skipped', 'missed'].includes(logStatus(log));
const durationSum = rows => rows.reduce((total, row) => total + (row.duration ?? 0), 0);
const actualTime = rows => rows.some(row => row.duration !== null) ? minutes(durationSum(rows)) : t('timeNotRecorded');

function button(label, action, args = {}) {
  const {id, date, variant = '', text = t(label), icon = false} = args;
  return `<button type="button" class="${variant}" data-action="${action}"${id ? ` data-id="${esc(id)}"` : ''}
    ${date ? ` data-date="${esc(date)}"` : ''}${icon ? ` aria-label="${esc(t(label))}" title="${esc(t(label))}"` : ''}>${esc(text)}</button>`;
}

function field(label, content, wide = false) {
  return `<label class="field${wide ? ' wide' : ''}"><span>${t(label)}</span>${content}</label>`;
}

function input(name, value = '', type = 'text', options = '') {
  return `<input type="${type}" name="${name}" value="${esc(value)}" ${options}>`;
}

function select(name, options, value = '', attributes = '') {
  return `<select name="${name}" ${attributes}>${options.map(([key, text]) =>
    `<option value="${esc(key)}"${key === value ? ' selected' : ''}>${esc(text)}</option>`).join('')}</select>`;
}

function notes(name, text = '') {
  return `<textarea name="${name}" maxlength="4000" rows="3">${esc(text)}</textarea>`;
}

function check(name, value, label, checked = false) {
  return `<label class="check"><input type="checkbox" name="${name}" value="${esc(value)}"${checked ? ' checked' : ''}> ${esc(label)}</label>`;
}

function sectionTitle(title, subtitle = '', actions = '') {
  return `<div class="page-heading"><div><h1>${t(title)}</h1>${subtitle ? `<p>${esc(subtitle)}</p>` : ''}</div>
    ${actions ? `<div class="actions">${actions}</div>` : ''}</div>`;
}

function route() {
  const key = location.hash.slice(1);
  if (Object.hasOwn(tabs, key)) return key;
  if (!serverMode) return 'calendar';
  if (key === 'week') return 'calendar';
  if (key === 'plan') return 'periods';
  return null;
}

function render() {
  const view = route();
  renderChrome();
  renderedView = null;
  if (!state || !view) return;
  const views = {calendar: renderCalendar, review: renderReview, periods: renderPeriods,
    library: renderLibrary, locations: renderLocations, data: renderData};
  page.innerHTML = views[view]();
  renderedView = view;
  if (view === 'data') updateFeedback();
}

function renderChrome() {
  document.documentElement.lang = locale;
  document.querySelector('#language').value = locale;
  const entries = serverMode ? Object.entries(tabs).filter(([id]) => id !== 'calendar' && id !== 'periods') : Object.entries(tabs);
  navigation.innerHTML = entries.map(([id, icon]) =>
    `<a href="#${id}"${route() === id ? ' aria-current="page"' : ''}><span class="nav-icon" aria-hidden="true">${icon}</span>${t(id)}</a>`).join('');
  if (serverMode) return;
  document.querySelector('#language-label').textContent = t('language');
  navigation.setAttribute('aria-label', t('navigation'));
  document.querySelector('#breadcrumb').textContent = t(route());
  document.querySelector('#reference').href = referenceUrl();
  document.querySelector('#reference').innerHTML = `<span class="nav-icon" aria-hidden="true">↗</span>${t('reference')}`;
  showConnection();
}

function showConnection() {
  const indicator = document.querySelector('#connection');
  indicator.toggleAttribute('data-offline', !navigator.onLine);
  indicator.textContent = t(!navigator.onLine ? 'offline' : offlineReady ? 'offlineReady'
    : 'serviceWorker' in navigator ? 'preparing' : 'online');
}

function weekButtons() {
  return `<div class="week-nav">
    ${button('prev', 'week-back', {text: '‹', icon: true})}
    ${button('today', 'week-today')}
    ${button('next', 'week-next', {text: '›', icon: true})}
  </div>`;
}

function calendarSessions() {
  const toCalendar = item => ({...item, date: item.placement.date, time: item.placement.time ?? '',
    activity: legacyActivity(item.category)});
  return [...state.sessions, ...(state.occurrences ?? []).map(item => ({...item, native: true,
    original: toCalendar(item.original), planned: toCalendar(item.planned)}))];
}

const todaySessionUrl = id => '#today:' + esc(id);

function eventButton(item, id, statusKey, dateText, log = false, native = false) {
  const content = `<span class="event-date">${esc(dateText)}</span>
    <span class="event-title">${esc(item.title)}<span class="event-meta">${t(item.activity)} · ${esc(locationName(item.locationId))} · ${item.duration === null ? t('timeNotRecorded') : minutes(item.duration)}</span></span>
    <span class="chip ${statusKey}">${t(statusKey)}</span>`;
  return native
    ? `<a class="button event" href="${todaySessionUrl(id)}" data-activity="${esc(item.activity)}">${content}</a>`
    : `<button type="button" class="event" data-action="${log ? 'open-log' : 'open-session'}" data-id="${esc(id)}" data-activity="${esc(item.activity)}">${content}</button>`;
}

function renderCalendar() {
  const planned = calendarSessions().filter(item => item.status !== 'removed' && inWeek(item.planned.date));
  const logs = state.logs.filter(item => inWeek(item.date));
  const completed = logs.filter(trained);
  const floating = logs.filter(item => !item.sessionId || !planned.some(session =>
    session.id === item.sessionId && session.planned.date === item.date));
  const days = Array.from({length: 7}, (_, index) => {
    const date = shift(week, index);
    const events = planned.filter(item => item.planned.date === date)
      .sort((a, b) => (a.planned.time || '24:00').localeCompare(b.planned.time || '24:00'));
    const extras = floating.filter(item => item.date === date);
    return `<div class="day${date === today() ? ' today' : ''}">
      <div class="day-label"><strong>${formatDate(date, {day: 'numeric'})}</strong><span>${formatDate(date, {weekday: 'long'})}</span></div>
      <div class="day-events">
        ${events.map(item => eventButton(item.planned, item.id, sessionStatus(item), item.planned.time || t('anyTime'), false, item.native)).join('')}
        ${extras.map(item => eventButton(item, item.id, item.outcome ?? (item.sessionId ? 'completed' : 'unplanned'), trained(item) ? '✓' : '–', true)).join('')}
        <div class="empty-day"><span>${events.length || extras.length ? '' : t('noSessions')}</span>
          ${button('addSession', 'add-session', {date, variant: 'add-day', text: '+', icon: true})}</div>
      </div>
    </div>`;
  }).join('');
  return sectionTitle('week', weekLabel(),
    button('unplannedLog', 'add-log') + button('addSession', 'add-session', {variant: 'primary'}))
    + `<div class="calendar-layout">
      <section class="panel calendar-panel"><div class="calendar-toolbar"><h2>${t('calendar')}</h2>${weekButtons()}</div>${days}</section>
      <aside class="stack">
        <section class="panel"><h2>${t('weekAtGlance')}</h2><div class="stat-list">
          ${stat('sessionCount', planned.length)}
          ${stat('completedCount', completed.length)}
          ${stat('actualTime', completed.length ? actualTime(completed) : minutes(0))}
        </div></section>
        <a class="button" href="#review">${t('review')} →</a>
      </aside>
    </div>`;
}

function stat(label, value) {
  return `<div class="stat"><span>${t(label)}</span><strong>${esc(value)}</strong></div>`;
}

function renderReview() {
  const logged = state.logs.filter(log => inWeek(log.date));
  const sessions = calendarSessions();
  const planned = sessions.filter(session => inWeek(session.original.date));
  const relevant = sessions.filter(session => inWeek(session.original.date) || inWeek(session.planned.date)
    || logged.some(log => log.sessionId === session.id));
  const extra = logged.filter(log => !log.sessionId);
  const totals = activities.map(activity => {
    const actuals = logged.filter(log => log.activity === activity && trained(log));
    return {activity,
      planned: durationSum(planned.filter(session => session.original.activity === activity).map(session => session.original)),
      logged: durationSum(actuals),
      actual: actuals.length ? actualTime(actuals) : minutes(0),
    };
  });
  const max = Math.max(1, ...totals.flatMap(row => [row.planned, row.logged]));
  return sectionTitle('review', weekLabel(), weekButtons()) + `<div class="stack">
    <section class="panel stack"><h2>${t('activityTotals')}</h2>
      <div class="table-scroll"><table><thead><tr><th scope="col">${t('activity')}</th><th scope="col">${t('plannedTime')}</th><th scope="col">${t('actualTime')}</th><th scope="col"><span class="sr-only">${t('activityTotals')}</span></th></tr></thead>
      <tbody>${totals.map(row => `<tr><th scope="row">${t(row.activity)}</th><td>${minutes(row.planned)}</td><td>${row.actual}</td>
        <td style="width:28%"><div class="activity-bars" aria-hidden="true">
        <span style="width:${row.planned / max * 100}%"></span><span style="width:${row.logged / max * 100}%"></span></div></td></tr>`).join('')}</tbody></table></div>
    </section>
    ${!relevant.length && !extra.length ? `<p class="panel muted">${t('noReview')}</p>` : `<div class="cards">
      ${relevant.sort((a, b) => a.original.date.localeCompare(b.original.date)).map(item => {
        const log = logFor(item);
        const moved = item.planned.date !== item.original.date || item.planned.time !== item.original.time;
        const result = sessionStatus(item);
        return `<article class="panel card"><h3>${esc(item.planned.title)}</h3>
          <div class="actions"><span class="chip ${result}">${t(result)}</span>${moved ? `<span class="chip">${t('moved')}</span>` : ''}</div>
          <dl class="details-list"><dt>${t('original')}</dt><dd>${esc(planLine(item.original))}</dd>
          <dt>${t('current')}</dt><dd>${esc(planLine(item.planned))}</dd>
          ${log ? `<dt>${t('actual')}</dt><dd>${esc(logLine(log))}</dd>` : ''}</dl>
          <div class="actions">${item.native ? `<a class="button" href="${todaySessionUrl(item.id)}">${t('view')}</a>`
            : button('view', 'open-session', {id: item.id})}</div></article>`;
      }).join('')}
      ${extra.map(log => `<article class="panel card"><h3>${esc(log.title)}</h3>
        <div><span class="chip unplanned">${t('unplanned')}</span></div>
        <p class="muted">${esc(logLine(log))}</p><div class="actions">${button('view', 'open-log', {id: log.id})}</div></article>`).join('')}
    </div>`}
  </div>`;
}

function renderPeriods() {
  return sectionTitle('periods', '', button('addPeriod', 'add-period', {variant: 'primary'}))
    + (state.periods.length ? `<div class="cards">${state.periods.slice().sort((a, b) => a.start.localeCompare(b.start))
      .map(item => `<article class="panel card"><h2>${esc(item.name)}</h2>
        <p class="muted">${esc(dateSpan(item.start, item.end))}</p>
        ${item.goal ? `<p>${esc(item.goal)}</p>` : ''}
        ${item.competition ? `<p class="muted">${t('competition')} · ${formatDate(item.competition)}</p>` : ''}
        <div class="actions">${button('viewPeriod', 'view-period', {date: item.start})}
        ${button('edit', 'edit-period', {id: item.id})}</div></article>`).join('')}</div>`
      : `<p class="panel muted">${t('noPeriods')}</p>`);
}

function renderLocations() {
  return sectionTitle('locations', '', button('addLocation', 'add-location', {variant: 'primary'}))
    + (state.locations.length ? `<div class="cards">${state.locations.map(item => `<article class="panel card">
      <h2>${esc(item.name)}</h2><p class="muted">${item.equipment.length ? item.equipment.map(t).join(' · ') : t('noEquipment')}</p>
      ${item.notes ? `<p>${esc(item.notes)}</p>` : ''}
      <div class="actions">${button('edit', 'edit-location', {id: item.id})}</div></article>`).join('')}</div>`
      : `<p class="panel muted">${t('noLocations')}</p>`);
}

function renderLibrary() {
  return sectionTitle('library', '', button('timer', 'timer'))
    + `<section class="stack">${field('search', input('search', '', 'search', 'id="exercise-search"'))}
      <div class="cards" id="exercise-results">${libraryResults('')}</div></section>`;
}

function libraryResults(term) {
  const matches = exercises.filter(item => (item.en + ' ' + item.bs).toLocaleLowerCase(localeTag()).includes(term.trim().toLocaleLowerCase(localeTag())));
  return matches.length ? matches.map(item => `<article class="panel card"><h2>${esc(item[locale])}</h2>
    ${item.equipment.length ? `<p class="muted">${item.equipment.map(t).join(' · ')}</p>` : ''}
    <div class="actions">${button('view', 'exercise', {id: item.id})}</div></article>`).join('')
    : `<p class="panel muted">${t('noResults')}</p>`;
}

function renderData() {
  const previous = shift(week, -7);
  return sectionTitle('data') + `<div class="stack">
    <section class="panel stack"><h2>${t('planExport')}</h2><p class="muted">${t('planExportIntro')}</p>
      <form id="export-form" class="form-grid">
        ${field('period', select('periodId', periodList()), true)}
        ${field('start', input('start', week, 'date', 'required'))}
        ${field('end', input('end', weekEnd(), 'date', 'required'))}
        <fieldset class="wide form-grid"><legend>${t('feedbackRange')}</legend>
          ${field('start', input('feedbackStart', previous, 'date', 'required'))}
          ${field('end', input('feedbackEnd', weekEnd(), 'date', 'required'))}
          <div class="wide stack" id="feedback-logs"></div>
        </fieldset>
        ${field('feedback', notes('feedback'), true)}
        <p class="error wide" data-error hidden></p>
        <div class="wide actions"><button class="primary">${t('downloadPlan')}</button>
          <a class="button" href="PLAN-EXCHANGE.md" target="_blank" rel="noopener">${t('formatGuide')} ↗</a></div>
      </form>
    </section>
    <section class="panel stack"><h2>${t('planImport')}</h2><p class="muted">${t('planImportIntro')}</p>
      ${field('selectRevision', '<input type="file" id="revision-file" accept=".json,application/json">')}
      ${planFile ? `<div class="actions">${button('preview', 'preview-revision')}</div>` : ''}
    </section>
    <section class="panel stack"><h2>${t('backup')}</h2><p class="muted">${t('backupIntro')}</p>
      <div class="actions">${button('downloadBackup', 'download-backup')}</div>
      ${field('restoreBackup', '<input type="file" id="backup-file" accept=".json,application/json">')}
    </section></div>`;
}

function updateFeedback(selection) {
  const form = document.querySelector('#export-form');
  const list = document.querySelector('#feedback-logs');
  const values = new FormData(form);
  const checked = selection ?? values.getAll('feedbackId');
  const logs = state.logs.filter(log => inRange(log.date, values.get('feedbackStart'), values.get('feedbackEnd')))
    .sort((a, b) => b.date.localeCompare(a.date));
  list.innerHTML = `<h3>${t('feedbackLogs')}</h3>` + (logs.length
    ? logs.map(log => check('feedbackId', log.id, formatDate(log.date) + ' · ' + log.title, checked.includes(log.id))).join('')
    : `<p class="muted">${t('noFeedbackLogs')}</p>`);
}

function notify(key) {
  clearTimeout(noticeTimer);
  status.textContent = t(key);
  status.hidden = false;
  noticeTimer = setTimeout(() => { status.hidden = true; }, 5200);
}

function errorKey(error, fallback) {
  return ['stale', 'required', 'invalidDates', 'invalidRepeat', 'invalidRevision',
    'missingLocation', 'missingPeriod', 'invalidBackup', 'invalidFile'].includes(error?.message)
    ? error.message : fallback;
}

function showError(container, key) {
  const error = container.querySelector('[data-error]');
  if (!error) return notify(key);
  error.hidden = false;
  error.textContent = t(key);
}

function modal(title, body, submit) {
  dialog.innerHTML = `<header class="dialog-head"><h2 id="dialog-title">${t(title)}</h2>
    ${button('close', 'close', {text: '×', icon: true})}</header>${body}`;
  dialog.onsubmit = submit ?? null;
  if (!dialog.open) dialog.showModal();
  dialog.scrollTop = 0;
  (dialog.querySelector('[autofocus]') ?? dialog.querySelector('.dialog-head button')).focus();
}

function formModal(title, body, handler, saveLabel = 'save') {
  modal(title, `<form class="dialog-body">
    <div class="form-grid">${body}</div><p class="error" data-error role="alert" hidden></p>
    <div class="actions end">${button('cancel', 'close')}<button class="primary">${t(saveLabel)}</button></div>
  </form>`, async event => {
    event.preventDefault();
    const form = event.target;
    const submit = event.submitter ?? form.querySelector('button.primary');
    if (submit.disabled) return;
    submit.disabled = true;
    try {
      await handler(new FormData(form));
    } catch (error) {
      showError(form, errorKey(error, 'writeError'));
    } finally {
      submit.disabled = false;
    }
  });
}

async function save(mutator, message = 'saved', after) {
  const expected = state.revision;
  const next = structuredClone(state);
  mutator(next);
  try {
    state = await commit(next, expected);
    dispatchEvent(new Event('sylar:local-change'));
  } catch (error) {
    if (error?.message === 'stale') {
      state = await load();
      dialog.close();
      render();
      notify('stale');
    }
    throw error;
  }
  if (after) after();
  if (dialog.open) dialog.close();
  render();
  notify(message);
}

function nameValue(data, fieldName) {
  const text = data.get(fieldName).trim();
  if (!text) throw new Error('required');
  return text;
}

function exerciseOptions() {
  return [['', t('pickExercise')], ...exercises.map(item => [item.id, item[locale]])
    .sort((a, b) => a[1].localeCompare(b[1], localeTag()))];
}

function exerciseRow(id = '') {
  return `<div class="exercise-row">${select('exercise', exerciseOptions(), id, `aria-label="${t('exercise')}"`)}
    ${button('removeExercise', 'remove-exercise', {text: '×', icon: true})}</div>`;
}

function exerciseFields(ids) {
  return `<fieldset class="wide"><legend>${t('exercises')}</legend><div class="stack" data-exercise-rows>
    ${ids.map(exerciseRow).join('')}</div><div class="actions">${button('addExercise', 'add-exercise')}</div>
    <p class="muted field-note" data-equipment hidden></p></fieldset>`;
}

function updateEquipment() {
  const form = dialog.querySelector('form');
  const output = form?.querySelector('[data-equipment]');
  if (!output) return;
  const data = new FormData(form);
  const location = itemById(state.locations, data.get('locationId'));
  const required = new Set(data.getAll('exercise').flatMap(id => exerciseById.get(id)?.equipment ?? []));
  const missing = location ? [...required].filter(key => !location.equipment.includes(key)) : [];
  output.hidden = !missing.length;
  output.textContent = t('equipmentMissing') + ' ' + missing.map(t).join(', ');
}

function defaultDetails(date) {
  return {title: '', date, activity: 'club', duration: 60, locationId: null, periodId: null, notes: '', exercises: [], timezone};
}

function sharedFields(plan, includeTime, requireDuration = true) {
  return field('title', input('title', plan.title, 'text', 'maxlength="120" required autofocus'), true)
    + field('date', input('date', plan.date, 'date', 'required'))
    + (includeTime ? field('time', input('time', plan.time, 'time', 'required')) : '')
    + field('activity', select('activity', activityList(), plan.activity))
    + field('duration', input('duration', plan.duration, 'number', `min="1" max="1440"${requireDuration ? ' required' : ''}`))
    + field('location', select('locationId', locationList(), plan.locationId ?? ''))
    + field('period', select('periodId', periodList(), plan.periodId ?? ''));
}

function detailsFrom(data, zone) {
  return {title: nameValue(data, 'title'), date: data.get('date'), activity: data.get('activity'),
    duration: Number(data.get('duration')), notes: data.get('notes'), locationId: data.get('locationId') || null,
    periodId: data.get('periodId') || null, exercises: data.getAll('exercise').filter(Boolean), timezone: zone};
}

function defaultDate() {
  return inWeek(today()) ? today() : week;
}

function openSessionForm(session, date, copy = false) {
  const initial = session?.planned ?? {...defaultDetails(date ?? defaultDate()), time: '18:00'};
  const edit = Boolean(session && !copy);
  const plan = copy ? {...initial, date: date ?? defaultDate()} : initial;
  const repeat = edit ? (session.seriesId ? `<p class="wide muted">${t('occurrence')}</p>` : '')
    : `<fieldset class="wide"><legend>${t('series')}</legend>${check('repeat', 'yes', t('repeat'))}
        <div data-repeat hidden>${field('repeatUntil', input('until', shift(plan.date, 21), 'date', 'disabled'))}</div></fieldset>`;
  formModal(edit ? 'editSession' : copy ? 'copy' : 'addSession',
    sharedFields(plan, true) + exerciseFields(plan.exercises) + field('notes', notes('notes', plan.notes), true) + repeat,
    async data => {
      const updated = {...detailsFrom(data, plan.timezone), time: data.get('time')};
      await save(next => {
        if (edit) itemById(next.sessions, session.id).planned = updated;
        else schedule(next, updated, data.has('repeat') ? data.get('until') : null);
      }, 'saved', () => goToWeek(updated.date, 'calendar'));
    });
  updateEquipment();
}

function openLogForm(log, session) {
  const plan = session?.planned;
  const initial = log ?? (plan ? {...plan, notes: '', effort: 6} : {...defaultDetails(defaultDate()), effort: 6});
  const required = log?.outcome === undefined;
  formModal(log || session ? 'logSession' : 'unplannedLog', sharedFields(initial, false, required)
    + field('effort', input('effort', initial.effort, 'number', `min="1" max="10"${required ? ' required' : ''}`))
    + exerciseFields(initial.exercises) + field('notes', notes('notes', initial.notes), true),
  async data => {
    const record = {...log, ...detailsFrom(data, log?.timezone ?? timezone),
      duration: data.get('duration') === '' ? null : Number(data.get('duration')),
      effort: data.get('effort') === '' ? null : Number(data.get('effort')),
      sessionId: log?.sessionId ?? session?.id ?? null, id: log?.id ?? uid()};
    await save(next => {
      if (log) next.logs[next.logs.findIndex(item => item.id === log.id)] = record;
      else next.logs.push(record);
    }, 'saved', () => goToWeek(record.date, route() === 'review' ? 'review' : 'calendar'));
  });
  updateEquipment();
}

function planLine(plan) {
  return [formatDate(plan.date), plan.time || t('anyTime'), plan.duration === null ? t('timeNotRecorded') : minutes(plan.duration),
    t(plan.activity), locationName(plan.locationId)].join(' · ');
}

function logLine(log) {
  return [formatDate(log.date), actualTime([log]), log.effort === null ? '' : t('effortShort') + ' ' + log.effort + '/10',
    t(log.activity), locationName(log.locationId)].filter(Boolean).join(' · ');
}

function sectionDetails(label, data, line) {
  const exerciseButtons = data.exercises.map(id =>
    button('exercise', 'exercise', {id, text: exerciseName(id)})).join('');
  return `<section class="panel stack"><h3>${t(label)}</h3><p>${esc(data.title)}</p>
    <p class="muted">${esc(line)} · ${esc(data.timezone)}</p><p class="muted">${esc(periodName(data.periodId))}</p>
    ${data.notes ? `<p class="field-note">${esc(data.notes)}</p>` : ''}
    ${exerciseButtons ? `<div class="actions">${exerciseButtons}</div>` : ''}</section>`;
}

function openSession(session) {
  const log = logFor(session);
  modal('viewSession', `<div class="dialog-body">
    <div class="actions"><span class="chip ${sessionStatus(session)}">${t(sessionStatus(session))}</span>
      ${session.seriesId ? `<span class="chip">${t('series')}</span>` : ''}</div>
    ${sectionDetails('original', session.original, planLine(session.original))}
    ${!samePlan(session.original, session.planned) ? sectionDetails('current', session.planned, planLine(session.planned)) : ''}
    ${log ? sectionDetails('actual', log, logLine(log)) : ''}
    <div class="actions">
      ${log || session.status === 'planned' ? button('logSession', 'log-for', {id: session.id, variant: 'primary'}) : ''}
      ${session.status !== 'removed' ? button('editSession','edit-session', {id: session.id}) : ''}
      ${button('copy','copy-session', {id: session.id})}
      ${!log && session.status === 'planned' ? button('skip','skip-session', {id: session.id}) : ''}
      ${session.status !== 'planned' ? button('restoreSession','restore-session', {id: session.id}) : ''}
      ${!log && session.status !== 'removed' ? button('delete','delete-session', {id: session.id, variant: 'danger'}) : ''}
    </div><p class="error" data-error hidden></p></div>`);
}

function openLog(log) {
  const session = itemById(state.sessions, log.sessionId);
  if (session) return openSession(session);
  modal('viewSession', `<div class="dialog-body">${sectionDetails('actual', log, logLine(log))}
    <div class="actions">${button('edit', 'edit-log', {id: log.id})}</div></div>`);
}

function openLocationForm(item) {
  formModal(item ? 'editLocation' : 'addLocation',
    field('locationName', input('name', item?.name, 'text', 'maxlength="120" required autofocus'), true)
    + `<fieldset class="wide form-grid"><legend>${t('equipment')}</legend>${equipment.map(key =>
      check('equipment', key, t(key), item?.equipment.includes(key))).join('')}</fieldset>`
    + field('notes', notes('notes', item?.notes), true),
    async data => {
      const updated = {id: item?.id ?? uid(), name: nameValue(data, 'name'),
        equipment: data.getAll('equipment'), notes: data.get('notes')};
      await save(next => {
        if (item) next.locations[next.locations.findIndex(location => location.id === item.id)] = updated;
        else next.locations.push(updated);
      });
    });
}

function openPeriodForm(period) {
  const start = period?.start ?? week;
  const end = period?.end ?? shift(start, 27);
  const starter = templates[0];
  formModal(period ? 'editPeriod' : 'addPeriod',
    (period ? '' : field('template', select('template', [['', t('blank')], ...templates.map(item => [item.id, item.name[locale]])]), true))
    + field('periodName', input('name', period?.name, 'text', 'maxlength="120" required autofocus'), true)
    + field('start', input('start', start, 'date', 'required'))
    + field('end', input('end', end, 'date', 'required'))
    + field('goal', notes('goal', period?.goal), true)
    + field('competition', input('competition', period?.competition ?? '', 'date'), true),
    async data => {
      const updated = {id: period?.id ?? uid(), name: nameValue(data, 'name'), start: data.get('start'), end: data.get('end'),
        goal: data.get('goal'), competition: data.get('competition') || null};
      if (updated.start > updated.end) throw new Error('invalidDates');
      await save(next => {
        if (period) next.periods[next.periods.findIndex(item => item.id === period.id)] = updated;
        else next.periods.push(updated);
        if (data.get('template') === starter.id) {
          const end = updated.end < shift(updated.start, starter.weeks * 7 - 1)
            ? updated.end : shift(updated.start, starter.weeks * 7 - 1);
          for (const example of starter.sessions) {
            const date = shift(updated.start, example.day);
            if (date > end) continue;
            schedule(next, {...defaultDetails(date), title: example.title[locale], duration: example.duration,
              time: example.time, activity: example.activity, exercises: example.exercises, periodId: updated.id},
            shift(date, 7) <= end ? end : null);
          }
        }
      });
    });
}

function referenceUrl(hash = '') {
  return 'camp.html?lang=' + (locale === 'bs' ? 'bos' : 'en') + hash;
}

function openExercise(id) {
  const exercise = exerciseById.get(id);
  const diagrams = globalThis.EXERCISE_SVGS?.[id] ?? [];
  const figures = Array.isArray(diagrams) ? diagrams.join('') : diagrams;
  modal('exercise', `<div class="dialog-body"><h3>${esc(exercise[locale])}</h3>
    <div class="figures" aria-hidden="true">${figures}</div>
    ${exercise.equipment.length ? `<p class="muted">${exercise.equipment.map(t).join(' · ')}</p>` : ''}
    <div class="actions"><a class="button" href="${esc(referenceUrl('#exercise-detail:' + exercise.anchor[locale]))}" target="_blank" rel="noopener">${t('guide')} ↗</a>
      ${button('timer','timer')}</div></div>`);
}

const restTimer = globalThis.createRestTimer((remaining, finished) => {
  const display = dialog.querySelector('[data-timer]');
  if (!display) return;
  display.textContent = String(Math.floor(remaining / 60)).padStart(2, '0') + ':' + String(remaining % 60).padStart(2, '0');
  dialog.querySelector('[data-timer-done]').textContent = finished ? t('timerDone') : '';
});

function openTimer() {
  modal('timer', `<form class="dialog-body">
    <strong class="timer-display" data-timer></strong><p role="status" data-timer-done></p>
    ${field('seconds', input('seconds', 60, 'number', 'min="1" max="3600" required autofocus'))}
    <div class="actions"><button class="primary">${t('startTimer')}</button>
    ${button('stopTimer', 'stop-timer')}</div></form>`,
    event => {
      event.preventDefault();
      restTimer.start(Number(new FormData(event.target).get('seconds')));
    });
  restTimer.refresh();
}

function goToWeek(date, tab) {
  week = monday(date);
  try { sessionStorage.setItem('sylar-week', week); } catch {}
  if (tab && route() !== tab) location.hash = tab;
}

function download(name, data) {
  const url = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2) + '\n'], {type: 'application/json'}));
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = name;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function readFile(input) {
  const file = input.files[0];
  input.value = '';
  if (!file) return null;
  if (file.size > 25_000_000) throw new Error('invalidFile');
  try {
    return JSON.parse(await file.text());
  } catch {
    throw new Error('invalidFile');
  }
}

async function showRevision() {
  const revisionAtPreview = state.revision;
  const revision = await inspectRevision(state, planFile);
  const changes = revision.changes;
  const applicable = changes.filter(item => !item.conflict);
  const hasConflicts = applicable.length !== changes.length;
  modal('preview', `<form class="dialog-body">
    ${!changes.length ? `<p>${t(revision.applied ? 'alreadyApplied' : 'noChanges')}</p>` : ''}
    ${changes.map(item => `<article class="panel card">
      <h3>${t(item.kind)} · ${esc((item.proposed ?? item.original).title)}</h3>
      ${item.conflict ? `<p class="error">${t('conflict')} · ${t('conflictHint')}</p>` : ''}
      ${item.original ? sectionDetails('revisionBase', item.original, planLine(item.original)) : ''}
      ${item.conflict ? (item.live ? sectionDetails('current', item.live, planLine(item.live))
        : `<p class="muted">${t('current')} · ${t('none')}</p>`) : ''}
      ${item.proposed ? sectionDetails('proposed', item.proposed, planLine(item.proposed)) : ''}
    </article>`).join('')}
    <p class="error" data-error role="alert" hidden></p>
    <div class="actions end">${button('close', 'close')}
      ${applicable.length ? `<button class="primary">${t(hasConflicts ? 'applyAvailable' : 'apply')}</button>` : ''}</div>
  </form>`, async event => {
    event.preventDefault();
    const submit = event.submitter ?? event.target.querySelector('button.primary');
    if (!submit || submit.disabled) return;
    submit.disabled = true;
    try {
      if (state.revision !== revisionAtPreview) {
        await showRevision();
        return;
      }
      await save(next => applyRevision(next, revision), 'applied');
    } catch (error) {
      showError(event.target, errorKey(error, 'writeError'));
    } finally {
      submit.disabled = false;
    }
  });
}

function confirmAction(title, message, action) {
  modal(title, `<form class="dialog-body"><p>${t(message)}</p><p class="error" data-error hidden></p>
    <div class="actions end">${button('cancel', 'close')}<button class="danger">${t(title)}</button></div></form>`,
    async event => {
      event.preventDefault();
      const submit = event.submitter ?? event.target.querySelector('button.danger');
      if (submit.disabled) return;
      submit.disabled = true;
      try {
        await action();
      } catch (error) {
        showError(event.target, errorKey(error, 'writeError'));
      } finally {
        submit.disabled = false;
      }
    });
}

const actions = {
  'week-back': () => { goToWeek(shift(week, -7)); render(); },
  'week-next': () => { goToWeek(shift(week, 7)); render(); },
  'week-today': () => { goToWeek(today()); render(); },
  'view-period': ({date}) => { goToWeek(date, 'calendar'); render(); },
  'add-session': ({date}) => openSessionForm(null, date),
  'edit-session': ({session}) => openSessionForm(session),
  'copy-session': ({session}) => openSessionForm(session, null, true),
  'open-session': ({session}) => openSession(session),
  'log-for': ({session}) => openLogForm(logFor(session), session),
  'skip-session': ({id}) => save(next => { itemById(next.sessions, id).status = 'skipped'; }),
  'restore-session': ({id}) => save(next => { itemById(next.sessions, id).status = 'planned'; }),
  'delete-session': ({id}) => confirmAction('delete', 'deleteConfirm',
    () => save(next => { itemById(next.sessions, id).status = 'removed'; })),
  'add-log': () => openLogForm(),
  'open-log': ({id}) => openLog(itemById(state.logs, id)),
  'edit-log': ({id}) => openLogForm(itemById(state.logs, id)),
  'add-location': () => openLocationForm(),
  'edit-location': ({id}) => openLocationForm(itemById(state.locations, id)),
  'add-period': () => openPeriodForm(),
  'edit-period': ({id}) => openPeriodForm(itemById(state.periods, id)),
  'add-exercise': () => {
    const rows = dialog.querySelector('[data-exercise-rows]');
    if (rows.children.length >= 100) return;
    rows.insertAdjacentHTML('beforeend', exerciseRow());
    rows.lastElementChild.querySelector('select').focus();
  },
  'remove-exercise': ({control}) => {
    control.closest('.exercise-row').remove();
    updateEquipment();
    dialog.querySelector('[data-action="add-exercise"]').focus();
  },
  exercise: ({id}) => openExercise(id),
  timer: () => openTimer(),
  'stop-timer': () => restTimer.stop(),
  'preview-revision': () => showRevision(),
  'download-backup': () => {
    const data = backupData(state);
    download('sylar-mma-backup-' + today() + '.json', {format: 'sylar-mma-backup', version: 1, data});
  },
  close: () => dialog.close(),
};

document.addEventListener('click', async event => {
  const control = event.target.closest('[data-action]');
  if (!state || !control) return;
  if (serverMode && !page.contains(control) && !dialog.contains(control)) return;
  const {action, id, date} = control.dataset;
  try {
    await actions[action]?.({control, id, date, session: id ? itemById(state.sessions, id) : null});
  } catch (error) {
    showError(dialog, errorKey(error, 'writeError'));
  }
});

document.addEventListener('input', event => {
  if (serverMode && !page.contains(event.target) && !dialog.contains(event.target)) return;
  if (event.target.id === 'exercise-search') {
    document.querySelector('#exercise-results').innerHTML = libraryResults(event.target.value);
  }
  if (event.target.name === 'feedbackStart' || event.target.name === 'feedbackEnd') updateFeedback();
});

document.addEventListener('change', async event => {
  const target = event.target;
  if (serverMode && target.id !== 'language' && !page.contains(target) && !dialog.contains(target)) return;
  const form = target.form;
  if (target.id === 'language') {
    const exportForm = document.querySelector('#export-form');
    const draft = exportForm ? new FormData(exportForm) : null;
    const searchQuery = document.querySelector('#exercise-search')?.value;
    locale = target.value;
    status.hidden = true;
    try { localStorage.setItem('mma-lang', locale === 'bs' ? 'bos' : 'en'); } catch {}
    render();
    const restored = document.querySelector('#export-form');
    if (draft && restored) {
      for (const [key, value] of draft) {
        if (key !== 'feedbackId') restored.elements[key].value = value;
      }
      updateFeedback(draft.getAll('feedbackId'));
    }
    if (searchQuery) {
      document.querySelector('#exercise-search').value = searchQuery;
      document.querySelector('#exercise-results').innerHTML = libraryResults(searchQuery);
    }
  } else if (target.name === 'repeat') {
    const until = form.elements.until;
    until.disabled = !target.checked;
    until.required = target.checked;
    form.querySelector('[data-repeat]').hidden = !target.checked;
    if (target.checked && until.value < form.elements.date.value) until.value = shift(form.elements.date.value, 21);
  } else if (target.name === 'template') {
    const template = itemById(templates, target.value);
    if (!template) return;
    form.elements.name.value ||= template.name[locale];
    form.elements.goal.value ||= template.goal[locale];
    if (form.elements.start.value) form.elements.end.value = shift(form.elements.start.value, template.weeks * 7 - 1);
  } else if (target.name === 'start' && form?.elements.template?.value && target.value) {
    const template = itemById(templates, form.elements.template.value);
    form.elements.end.value = shift(target.value, template.weeks * 7 - 1);
  } else if (target.name === 'locationId' || target.name === 'exercise') {
    updateEquipment();
  } else if (target.id === 'revision-file' || target.id === 'backup-file') {
    try {
      const file = await readFile(target);
      if (file === null) return;
      if (target.id === 'revision-file') {
        await inspectRevision(state, file);
        planFile = file;
        render();
        await showRevision();
      } else {
        const backup = validateBackup(file);
        confirmAction('restoreBackup', 'replaceConfirm', () => save(next => {
          Object.assign(next, restorePlannerBackup(next, backup));
          planFile = null;
        }, 'restored'));
      }
    } catch (error) {
      notify(errorKey(error, 'invalidFile'));
    }
  }
});

page.addEventListener('submit', event => {
  if (event.target.id !== 'export-form') return;
  event.preventDefault();
  const form = event.target;
  const data = new FormData(form);
  const scope = {periodId: data.get('periodId') || null, start: data.get('start'), end: data.get('end')};
  if (scope.start > scope.end || data.get('feedbackStart') > data.get('feedbackEnd')) {
    return showError(form, 'invalidDates');
  }
  form.querySelector('[data-error]').hidden = true;
  download('sylar-mma-plan-' + scope.start + '.json',
    exportPlan(state, scope, data.getAll('feedbackId'), data.get('feedback')));
});

addEventListener('hashchange', () => {
  if (redirectLegacyRoute()) return;
  if (!serverMode || (route() && route() !== renderedView)) render();
  else renderChrome();
});
async function refreshPlanner() {
  if (dialog.open) return;
  const latest = await load();
  if (state && latest.revision <= state.revision) return;
  state = latest;
  render();
}
addEventListener('sylar:cloud-change', refreshPlanner);
if (serverMode) addEventListener('sylar:local-change', refreshPlanner);
dialog.addEventListener('close', async () => {
  if (!state) return;
  const latest = await load();
  if (latest.revision === state.revision) return;
  state = latest;
  render();
});
if (!serverMode) {
  addEventListener('online', showConnection);
  addEventListener('offline', showConnection);
}

function redirectLegacyRoute() {
  const hash = location.hash;
  if (!/^#(?:dashboard|overview|schedule|phase-[1-4]|week-[1-4]|exercises|exercise-detail|warmups|conditioning-tests|fight-prep|nutrition(?:-plan|-recovery-supplements)?|weight-management|training-tools|safety|sources)(?::|$)/.test(hash)) return false;
  location.replace('camp.html' + hash);
  return true;
}

if (!redirectLegacyRoute()) {
  renderChrome();
  try {
    state = await load();
    render();
  } catch {
    page.innerHTML = `<p class="panel error" role="alert">${t('loadError')}</p>`;
  }
  if (!serverMode && 'serviceWorker' in navigator) {
    const registration = navigator.serviceWorker.register('./sw.js');
    registration.then(() => navigator.serviceWorker.ready).then(() => {
      offlineReady = true;
      showConnection();
    }).catch(() => {
      document.querySelector('#connection').textContent = t('online');
    });
  }
}
