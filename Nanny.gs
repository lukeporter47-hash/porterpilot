// ---------- Nanny week planner ----------
var NW_DAYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
var NW_SLOTS = ['Morning', 'Afternoon'];
var NW_TYPES = ['Chore', 'Baby routine', 'Play activity'];
var NW_TPL_HEADERS = ['Id', 'Day', 'Slot', 'Task', 'Type'];
var NW_PLAN_HEADERS = ['Id', 'Date', 'Slot', 'Task', 'Type', 'Status', 'DoneBy', 'DoneAt', 'Note', 'AddedBy'];

function nwTplSheet_() { return ss_().getSheetByName('NannyWeekTemplate') || ensureSheet_('NannyWeekTemplate', NW_TPL_HEADERS); }
function nwPlanSheet_() { return ss_().getSheetByName('NannyWeek') || ensureSheet_('NannyWeek', NW_PLAN_HEADERS); }

function nwRow_(sh, id) {
  const last = sh.getLastRow();
  if (last >= 2) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  }
  throw new Error('That job has changed. Please refresh.');
}

function nwDate_(ds) {
  ds = String(ds || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ds)) throw new Error('Please pick a date');
  return ds;
}

function nwAddDays_(ds, n) {
  const d = Utilities.parseDate(ds, tz_(), 'yyyy-MM-dd');
  return dayStr_(new Date(d.getTime() + n * 86400000));
}

function nwClean_(f) {
  const task = String(f.task || '').trim().slice(0, 100);
  if (!task) throw new Error('Please enter the job');
  return {
    task: task,
    slot: NW_SLOTS.indexOf(f.slot) >= 0 ? f.slot : 'Morning',
    type: NW_TYPES.indexOf(f.type) >= 0 ? f.type : 'Chore'
  };
}

function nwReadPlan_(from, to) {
  const sh = nwPlanSheet_(), n = sh.getLastRow(), out = [];
  if (n < 2) return out;
  sh.getRange(2, 1, n - 1, NW_PLAN_HEADERS.length).getValues().forEach(v => {
    if (!v[0]) return;
    const ds = dateCell_(v[1]);
    if (!ds || ds < from || ds > to) return;
    out.push({ id: String(v[0]), date: ds, slot: String(v[2] || 'Morning'), task: String(v[3] || ''),
      type: String(v[4] || 'Chore'), done: String(v[5]) === 'Done', by: String(v[6] || ''), note: String(v[8] || '') });
  });
  return out;
}

// ----- Reading -----
function getNannyWeek(weekStart) {
  weekStart = nwDate_(weekStart);
  const weekEnd = nwAddDays_(weekStart, 6);
  const tsh = nwTplSheet_(), tn = tsh.getLastRow(), template = [];
  if (tn >= 2) tsh.getRange(2, 1, tn - 1, NW_TPL_HEADERS.length).getValues().forEach(v => {
    if (!v[0] || !v[3]) return;
    template.push({ id: String(v[0]), day: String(v[1] || 'Mon'), slot: String(v[2] || 'Morning'),
      task: String(v[3]), type: String(v[4] || 'Chore') });
  });
  return { weekStart: weekStart, template: template, items: nwReadPlan_(weekStart, weekEnd) };
}

function getNannyToday() {
  const t = dayStr_(new Date());
  return nwReadPlan_(t, t);
}

// ----- This week's jobs -----
function addNannyTask(f) {
  const ds = nwDate_(f.date), r = nwClean_(f), sh = nwPlanSheet_();
  return withLock_(() => {
    sh.appendRow([Utilities.getUuid(), Utilities.parseDate(ds, tz_(), 'yyyy-MM-dd'), r.slot, r.task, r.type, 'Planned', '', '', '', who_()]);
    return true;
  });
}

function updateNannyTask(id, f) {
  const r = nwClean_(f), sh = nwPlanSheet_();
  return withLock_(() => { sh.getRange(nwRow_(sh, id), 3, 1, 3).setValues([[r.slot, r.task, r.type]]); return true; });
}

function deleteNannyTask(id) {
  const sh = nwPlanSheet_();
  return withLock_(() => { sh.deleteRow(nwRow_(sh, id)); return true; });
}

function completeNannyTask(id, note) {
  const sh = nwPlanSheet_();
  return withLock_(() => {
    const at = nwRow_(sh, id);
    sh.getRange(at, 6, 1, 4).setValues([['Done', who_(), new Date(), String(note || '').trim().slice(0, 300)]]);
    logActivity_('did ' + sh.getRange(at, 4).getValue());
    return true;
  });
}

function undoNannyTask(id) {
  const sh = nwPlanSheet_();
  return withLock_(() => { sh.getRange(nwRow_(sh, id), 6, 1, 4).setValues([['Planned', '', '', '']]); return true; });
}

// ----- Standard week -----
function addTemplateTask(f) {
  const r = nwClean_(f), day = NW_DAYS.indexOf(f.day) >= 0 ? f.day : 'Mon', sh = nwTplSheet_();
  return withLock_(() => { sh.appendRow([Utilities.getUuid(), day, r.slot, r.task, r.type]); return true; });
}

function updateTemplateTask(id, f) {
  const r = nwClean_(f), day = NW_DAYS.indexOf(f.day) >= 0 ? f.day : 'Mon', sh = nwTplSheet_();
  return withLock_(() => { sh.getRange(nwRow_(sh, id), 2, 1, 4).setValues([[day, r.slot, r.task, r.type]]); return true; });
}

function deleteTemplateTask(id) {
  const sh = nwTplSheet_();
  return withLock_(() => { sh.deleteRow(nwRow_(sh, id)); return true; });
}

// ----- Fill a week from the standard week (skips jobs already there) -----
function applyNannyTemplate(weekStart) {
  weekStart = nwDate_(weekStart);
  const data = getNannyWeek(weekStart), sh = nwPlanSheet_();
  return withLock_(() => {
    const have = {}, rows = [], me = who_();
    data.items.forEach(x => { have[x.date + '|' + x.slot + '|' + x.task.toLowerCase()] = true; });
    data.template.forEach(t => {
      const ds = nwAddDays_(weekStart, Math.max(0, NW_DAYS.indexOf(t.day)));
      const key = ds + '|' + t.slot + '|' + t.task.toLowerCase();
      if (have[key]) return;
      have[key] = true;
      rows.push([Utilities.getUuid(), Utilities.parseDate(ds, tz_(), 'yyyy-MM-dd'), t.slot, t.task, t.type, 'Planned', '', '', '', me]);
    });
    if (rows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      logActivity_('planned the nanny week from the standard week');
    }
    return rows.length;
  });
}
