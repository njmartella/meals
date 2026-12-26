/**
 * Meal planner: data service (Google Apps Script).
 *
 * The screen lives on GitHub Pages and talks to this script over the web.
 * Every request must carry the household passcode, which is kept in the
 * Settings tab of the Sheet (cell B1).
 *
 * - Every meal, takeaway and eating-out night is one row in the "Meals" sheet.
 * - Unscheduled meals sit in a queue per meal type (breakfast, lunch, dinner)
 *   and fill the next open slots in order. Meals with a pinDate are fixed to
 *   that day.
 * - When a slot's cut-off passes, the meal in it is fixed to that day, so it
 *   waits in the check stack until someone answers it.
 * - The "Meals" Google Calendar mirrors the plan as all-day events. Only the
 *   events that changed are touched.
 */

const CONFIG = {
  TZ: 'Australia/Perth',
  CALENDAR_NAME: 'Meals',
  SYNC_DAYS_AHEAD: 31,   // how far ahead the calendar is filled
  SYNC_DAYS_BACK: 7,     // how far back the calendar keeps a record of what you ate
  LIST_DAYS: 14,         // how many days the list on screen shows
  PICK_DAYS: 28,         // how far ahead the day pickers go
  HISTORY_DAYS: 14,      // how far back the history screen goes
  WARN_LEFTOVER_DAYS: 3, // leftovers this old (or older) get a warning
  WARN_FRESH_DAYS: 4,    // fresh meals moved this many days ahead get a warning
  // When each meal becomes overdue: [days after the meal's date, hour of day]
  CUTOFF: { BR: [0, 12], LU: [0, 16], DIN: [1, 5] },
};

const TYPES = ['BR', 'LU', 'DIN'];
const TYPE_WORD = { BR: 'breakfast', LU: 'lunch', DIN: 'dinner' };
const FLAG_NAME = { TA: 'Takeaway', OUT: 'Eating out' };
const EMOJI = { BR: '🍳', LU: '🥪', DIN: '🍽️', TA: '🥡', OUT: '🍴', AWAY: '✈️' };
const COLS = ['id', 'name', 'type', 'kind', 'status', 'pinDate', 'pos', 'leftover', 'cookedDate',
  'round', 'note', 'eatenDate', 'from', 'created', 'updated', 'early', 'planFrom', 'loCheck', 'until'];
// early: '' | 'E' (ticked off before its cut-off, so it holds its slot) |
//        'C|date|type|swapId' (cooked early: eaten today, swapped with today's meal)
// kind: 'meal' | 'TA' (takeaway) | 'OUT' (eating out) | 'AWAY' (a trip: pinDate/type to until 'date|type')
// planFrom: for planned leftovers, the meal they come from. loCheck: '' | 'deleted|…' | 'composted|…' | 'before|…' | 'ok|…'
// status: 'queued' | 'done' | 'composted' | 'removed'

/* ------------------------------------------------------------------ */
/* Web app and setup                                                   */
/* ------------------------------------------------------------------ */

/** Opening the web app address in a browser just confirms the service is running. */
function doGet() {
  return json_({ ok: true, app: 'meals', note: 'This is the data service. Open the app from GitHub Pages.' });
}

/**
 * The screen sends POST requests with a JSON body: {passcode, action, args}.
 * Replies are JSON: {ok: true, data} or {ok: false, error, code}.
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expected = passcode_();
    if (!expected) return json_({ ok: false, code: 'NO_PASSCODE', error: 'No passcode is set yet. Add one in the Settings tab of the Sheet (cell B1).' });
    if (String(body.passcode || '') !== expected) {
      Utilities.sleep(1000); // slows down guessing
      return json_({ ok: false, code: 'BAD_PASSCODE', error: 'That passcode isn\'t right.' });
    }
    if (body.action === 'sync') {
      syncCalendar();
      return json_({ ok: true });
    }
    return json_({ ok: true, data: api(body.action || 'get', body.args || {}) });
  } catch (err) {
    return json_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** The household passcode, from the Settings tab (cell B1). */
function passcode_() {
  const sh = sheetByName_('Settings');
  return sh ? String(sh.getRange('B1').getDisplayValue() || '').trim() : '';
}

/** Run once from the editor: creates the sheets, the Meals calendar and the hourly trigger. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());

  let meals = ss.getSheetByName('Meals');
  if (!meals) {
    meals = ss.insertSheet('Meals');
    meals.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    meals.setFrozenRows(1);
  }
  let settings = ss.getSheetByName('Settings');
  if (!settings) {
    settings = ss.insertSheet('Settings');
    settings.getRange('A1:A2').setValues([['Passcode'], ['Put the household passcode in B1. Change it any time; each phone will ask for the new one.']]);
  }
  let map = ss.getSheetByName('CalendarSync');
  if (!map) {
    map = ss.insertSheet('CalendarSync');
    map.getRange(1, 1, 1, 3).setValues([['key', 'eventId', 'title']]);
    map.setFrozenRows(1);
  }
  if (!props.getProperty('CAL_ID')) {
    const cal = CalendarApp.createCalendar(CONFIG.CALENDAR_NAME, { timeZone: CONFIG.TZ });
    props.setProperty('CAL_ID', cal.getId());
  }
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'hourly')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();

  const items = load_();
  freeze_(items, now_());
  save_(items);
  Logger.log('Setup done. Calendar id: ' + props.getProperty('CAL_ID'));
}

/** Runs every hour: fixes passed slots and keeps the calendar up to date. */
function hourly() {
  syncCalendar();
}

/* ------------------------------------------------------------------ */
/* Single entry point for the screen                                   */
/* ------------------------------------------------------------------ */

/**
 * Called from the page with an action name and its arguments.
 * Returns the fresh state for the screen.
 */
function api(action, args) {
  args = args || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const items = load_();
    const now = now_();
    let dirty = freeze_(items, now);
    if (action && action !== 'get') {
      if (!ACTIONS[action]) throw new Error('Unknown action: ' + action);
      // Undo only covers the last check-off, so other changes clear it.
      if (['done', 'compost', 'postpone', 'leftovers', 'undo', 'eaten', 'eatenLeftovers', 'cookedEarly', 'drop'].indexOf(action) < 0) {
        PropertiesService.getScriptProperties().deleteProperty('UNDO');
      }
      ACTIONS[action](items, args, now);
      dirty = true;
    }
    if (reconcile_(items, now)) dirty = true;
    if (dirty) save_(items);
    return state_(items, now);
  } finally {
    lock.releaseLock();
  }
}

const ACTIONS = {
  /** {name, type, pos: 'end'|'next'|'date', date} */
  addMeal(items, a) {
    const name = String(a.name || '').trim().slice(0, 120);
    if (!name || TYPES.indexOf(a.type) < 0) throw new Error('A meal needs a name and a type.');
    const it = newItem_({ name: name, type: a.type, kind: 'meal' });
    if (a.leftover) {
      it.leftover = true;
      it.cookedDate = a.cookedDate || now_().date;
      it.round = 1;
    }
    if (a.pos === 'date' && a.date) it.pinDate = a.date;
    else it.pos = a.pos === 'next' ? minPos_(items, a.type) - 1 : maxPos_(items, a.type) + 1;
    items.push(it);
  },

  /** {kind: 'TA'|'OUT', type, date, note} */
  addFlag(items, a) {
    if (!FLAG_NAME[a.kind] || TYPES.indexOf(a.type) < 0 || !a.date) throw new Error('Missing details.');
    items.push(newItem_({
      name: FLAG_NAME[a.kind], type: a.type, kind: a.kind, pinDate: a.date,
      note: String(a.note || '').trim().slice(0, 80),
    }));
  },

  /** {id} */
  done(items, a) {
    const it = get_(items, a.id);
    snapshot_([it], [], display_(it) + ' marked done.');
    it.status = 'done';
    it.eatenDate = it.pinDate;
    touch_(it);
  },

  /** {id} */
  compost(items, a) {
    const it = get_(items, a.id);
    snapshot_([it], [], display_(it) + ' composted.');
    it.status = 'composted';
    touch_(it);
  },

  /** {id, target: {mode: 'next'|'date', type, date}, instead: ''|'TA'|'OUT'} */
  postpone(items, a) {
    const it = get_(items, a.id);
    const fromDate = it.pinDate;
    const fromType = it.type;
    const created = [];
    let text = display_(it) + ' moved to ' + targetLabel_(items, a.target) + '.';
    if (FLAG_NAME[a.instead]) {
      const flag = newItem_({ name: FLAG_NAME[a.instead], type: fromType, kind: a.instead, pinDate: fromDate });
      flag.status = 'done';
      flag.eatenDate = fromDate;
      items.push(flag);
      created.push(flag.id);
      text += ' ' + FLAG_NAME[a.instead] + ' logged.';
    }
    snapshot_([it], created, text);
    it.from = 'Postponed from ' + slotLabel_(fromDate, fromType);
    place_(items, it, a.target);
  },

  /** {id, target} — eaten, with the rest saved as leftovers */
  leftovers(items, a) {
    const it = get_(items, a.id);
    const lo = newItem_({
      name: it.name,
      type: it.type, kind: 'meal',
    });
    lo.leftover = true;
    lo.cookedDate = it.leftover ? it.cookedDate : it.pinDate;
    lo.round = it.leftover ? Number(it.round || 1) + 1 : 1;
    snapshot_([it], [lo.id], display_(it) + ' done. L/O ' + lo.name + (lo.round >= 2 ? ' (' + ordinal_(lo.round) + ' round)' : '') +
      ' added to ' + targetLabel_(items, a.target) + '.');
    it.status = 'done';
    it.eatenDate = it.pinDate;
    touch_(it);
    items.push(lo);
    place_(items, lo, a.target);
  },

  /** {id, target, fromLabel} — reschedule an upcoming meal or flag */
  move(items, a) {
    const it = get_(items, a.id);
    if (it.kind === 'AWAY') throw new Error('Change an away block\'s dates instead.');
    if (it.loCheck && it.loCheck.indexOf('ok|') !== 0) it.loCheck = 'ok|' + it.loCheck.split('|').slice(1).join('|');
    if (it.kind === 'meal' && a.fromLabel && !it.from) it.from = 'Moved from ' + a.fromLabel;
    if (it.kind !== 'meal' && a.target.mode === 'next') {
      a.target = { mode: 'date', type: a.target.type, date: a.target.date };
    }
    place_(items, it, a.target);
  },

  /** {id, dir: -1|1} — swap with the neighbouring meal in the same queue */
  /**
   * {id, date, type} — drag and drop. The meal takes that slot (and that meal type). The meal already
   * there moves down to the next slot of that type, and so on, until a free slot absorbs the ripple.
   * Takeaway and eating-out bookings, ticked-off meals and trip slots stay put; bumped meals skip them.
   */
  drop(items, a, now) {
    const it = get_(items, a.id);
    if (it.kind !== 'meal' || it.status !== 'queued') throw new Error('That meal can\'t be moved.');
    if (TYPES.indexOf(a.type) < 0 || !a.date) throw new Error('No slot chosen.');
    const t = a.type;
    const lane = plan_(items, now, CONFIG.PICK_DAYS).slots.filter((s) => s.type === t);
    const ti = lane.findIndex((s) => s.date === a.date);
    if (ti < 0) throw new Error('That slot has already passed.');
    const target = lane[ti];
    if (target.held) throw new Error('That meal has already been eaten.');
    if (target.item && !target.away && target.item.kind !== 'meal') throw new Error('There\'s a ' + FLAG_NAME[target.item.kind].toLowerCase() + ' booked there. Remove it first.');
    if (target.item && target.item.id === it.id) return;
    const isMeal = (s) => !!s.item && !s.away && !s.held && s.item.kind === 'meal';
    const occ = lane.map((s) => (isMeal(s) ? s.item : null));
    const wall = lane.map((s, i) => i !== ti && (s.held || s.away || (!!s.item && s.item.kind !== 'meal')));
    const from = occ.findIndex((x) => x && x.id === it.id);
    if (from >= 0) occ[from] = null;
    let carry = it;
    for (let i = ti; i < lane.length && carry; i++) {
      if (wall[i]) continue;
      const prev = occ[i];
      occ[i] = carry;
      carry = prev;
    }
    // Fix every meal in this lane to where it now sits, so what you see is what's saved.
    const change = [];
    occ.forEach((m, i) => { if (m && (m.pinDate !== lane[i].date || m.type !== t)) change.push([m, lane[i].date]); });
    const touched = change.map((c) => c[0]).concat(carry ? [carry] : []);
    snapshot_(touched.filter((x, i) => touched.indexOf(x) === i), [], display_(it) + ' moved to ' + slotLabel_(a.date, t) + '.');
    change.forEach((c) => { c[0].pinDate = c[1]; c[0].type = t; c[0].from = ''; touch_(c[0]); });
    if (carry) { carry.pinDate = ''; carry.type = t; carry.pos = maxPos_(items, t) + 1; touch_(carry); } // ran off the end of the plan
  },

  reorder(items, a) {
    const it = get_(items, a.id);
    const q = queue_(items, it.type);
    const i = q.indexOf(it);
    const j = i + Number(a.dir);
    if (i < 0 || j < 0 || j >= q.length) return;
    const tmp = q[i].pos;
    q[i].pos = q[j].pos;
    q[j].pos = tmp;
    touch_(q[i]);
    touch_(q[j]);
  },

  /** {id} — remove a takeaway or eating-out night */
  remove(items, a) {
    const it = get_(items, a.id);
    if (it.kind === 'meal') throw new Error('Only takeaway and eating-out nights can be removed.');
    it.status = 'removed';
    touch_(it);
  },

  /** {id, name, type, leftover, cookedDate} — change a meal's details */
  edit(items, a) {
    const it = get_(items, a.id);
    if (it.kind !== 'meal') throw new Error('Only meals can be edited.');
    const name = String(a.name || '').trim().slice(0, 120);
    if (!name || TYPES.indexOf(a.type) < 0) throw new Error('A meal needs a name and a type.');
    if (a.type !== it.type && !it.pinDate) it.pos = maxPos_(items, a.type) + 1; // joins the end of its new queue
    it.name = name;
    it.type = a.type;
    if (a.leftover) {
      if (!it.leftover) it.round = 1;
      it.leftover = true;
      it.cookedDate = a.cookedDate || it.cookedDate || now_().date;
    } else {
      it.leftover = false;
      it.cookedDate = '';
      it.round = 0;
    }
    touch_(it);
  },

  /** {id} — removes a meal or night completely (it doesn't go to History) */
  delete(items, a) {
    const i = items.findIndex((x) => x.id === a.id);
    if (i < 0) throw new Error('That meal no longer exists.');
    items.splice(i, 1);
  },

  /** {id, target: {date, type}} — leftovers expected from a meal that hasn't been eaten yet */
  planLeftovers(items, a, now) {
    const src = get_(items, a.id);
    if (src.kind !== 'meal' || src.status !== 'queued') throw new Error('Leftovers can only be planned from an upcoming meal.');
    const at = slotOf_(items, now, src.id);
    if (!at) throw new Error('That meal isn\'t in the next few weeks of the plan.');
    if (!a.target || TYPES.indexOf(a.target.type) < 0 || !a.target.date) throw new Error('No slot chosen.');
    if (slotKey_(a.target.date, a.target.type) <= slotKey_(at.date, at.type)) throw new Error('Pick a slot after the meal itself.');
    const lo = newItem_({ name: src.name, type: a.target.type, kind: 'meal', pinDate: a.target.date, planFrom: src.id });
    lo.leftover = true;
    lo.round = 1;
    lo.cookedDate = at.date;
    items.push(lo);
  },

  /** {id} — keep planned leftovers as they are, even though their meal changed */
  loKeep(items, a) {
    const it = get_(items, a.id);
    const parts = String(it.loCheck || '').split('|');
    it.loCheck = 'ok|' + parts.slice(1).join('|');
    touch_(it);
  },

  /** {fromDate, fromType, toDate, toType, note} — block out a trip */
  addAway(items, a, now) {
    const f = awayFields_(a, now);
    items.push(newItem_(Object.assign({ name: 'Away', kind: 'AWAY' }, f)));
  },

  /** {id, fromDate, fromType, toDate, toType, note} */
  editAway(items, a, now) {
    const it = get_(items, a.id);
    if (it.kind !== 'AWAY') throw new Error('That isn\'t an away block.');
    Object.assign(it, awayFields_(a, now));
    touch_(it);
  },

  /** {id, date, type} — one of today's meals ticked off before its cut-off. It holds its slot. */
  eaten(items, a, now) {
    const it = eatNow_(items, a, now);
    snapshot_([it.before], [], display_(it.item) + ' marked as eaten.');
  },

  /** {id, date, type, target} — eaten now, and the rest saved as leftovers */
  eatenLeftovers(items, a, now) {
    if (get_(items, a.id).kind !== 'meal') throw new Error('Only meals can have leftovers.');
    const r = eatNow_(items, a, now);
    const it = r.item;
    const lo = newItem_({ name: it.name, type: it.type, kind: 'meal' });
    lo.leftover = true;
    lo.cookedDate = it.leftover ? it.cookedDate : now.date;
    lo.round = it.leftover ? Number(it.round || 1) + 1 : 1;
    items.push(lo);
    place_(items, lo, a.target);
    snapshot_([r.before], [lo.id], display_(it) + ' eaten. L/O ' + lo.name + (lo.round >= 2 ? ' (' + ordinal_(lo.round) + ' round)' : '') +
      ' added to ' + targetLabel_(items, a.target) + '.');
  },

  /** {id, date, type} — a later meal cooked today, in today's date/type slot. Today's meal there takes its place. */
  cookedEarly(items, a, now) {
    const p = plan_(items, now, CONFIG.PICK_DAYS);
    const from = p.slots.find((s) => s.item && !s.held && s.item.id === a.id);
    const here = p.slots.find((s) => s.date === a.date && s.type === a.type);
    if (!from) throw new Error('That meal isn\'t in the plan any more. Pull down to refresh.');
    if (!here) throw new Error('That slot has already passed.');
    if (here.held) throw new Error('That meal has already been eaten.');
    const other = here.item && here.item.id !== a.id ? here.item : null;
    if (other && other.kind !== 'meal') throw new Error('Remove the ' + FLAG_NAME[other.kind].toLowerCase() + ' night first.');
    const it = from.item;
    const sameType = !!other && other.type === from.type;
    snapshot_(other ? [it, other] : [it], [], display_(it) + ' cooked early.' +
      (other ? ' ' + display_(other) + ' moved to ' + (sameType ? slotLabel_(from.date, from.type) : 'the next ' + TYPE_WORD[other.type]) + '.' : ''));
    it.early = 'C|' + from.date + '|' + from.type + '|' + (other ? other.id : '');
    it.pinDate = a.date;
    it.type = a.type;
    it.status = 'done';
    it.eatenDate = now.date;
    touch_(it);
    if (other) {
      other.from = 'Moved from ' + slotLabel_(a.date, a.type);
      if (sameType) {
        other.pinDate = from.date; // a straight swap
      } else {
        other.pinDate = '';        // a different meal type: it goes to the next slot of its own type
        other.pos = minPos_(items, other.type) - 1;
      }
      touch_(other);
    }
  },

  /** {id} — puts an eaten or composted meal back where it was */
  restore(items, a, now) {
    const it = get_(items, a.id);
    // Takeaway and eating-out nights can only be put back when they were ticked off early (their slot hasn't passed).
    if (it.kind === 'AWAY' || (it.kind !== 'meal' && !it.early)) throw new Error('Only meals can be put back.');
    if (it.status !== 'done' && it.status !== 'composted') return;
    const early = String(it.early || '');
    if (early.indexOf('C|') === 0) {
      // Reverse the swap, if the other meal is still where the swap left it.
      const part = early.split('|');
      const other = part[3] ? items.find((x) => x.id === part[3]) : null;
      const swapped = other && other.status === 'queued' &&
        ((other.pinDate === part[1] && other.type === part[2]) || (!other.pinDate && other.type === it.type && part[2] !== it.type));
      if (swapped) {
        other.pinDate = it.pinDate;
        other.type = it.type;
        other.from = '';
        touch_(other);
      }
      it.pinDate = part[1];
      it.type = part[2];
    }
    it.status = 'queued';
    it.eatenDate = '';
    it.early = '';
    touch_(it);
  },

  /** Reverts the last answer from the check stack. */
  undo(items) {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty('UNDO');
    if (!raw) return;
    const u = JSON.parse(raw);
    u.restore.forEach((row) => {
      const i = items.findIndex((x) => x.id === row.id);
      if (i >= 0) items[i] = row;
    });
    u.remove.forEach((id) => {
      const i = items.findIndex((x) => x.id === id);
      if (i >= 0) items.splice(i, 1);
    });
    props.deleteProperty('UNDO');
  },
};

/** Marks the meal in an open slot as eaten now; it stays in that slot. */
function eatNow_(items, a, now) {
  const it = get_(items, a.id);
  if (it.kind === 'AWAY' || it.status !== 'queued') throw new Error('That meal can\'t be marked as eaten.');
  if (TYPES.indexOf(a.type) < 0 || !a.date || closed_(a.date, a.type, now)) throw new Error('That slot has already passed. Check it off from the top card instead.');
  if (a.date > now.date) throw new Error('Only today\'s meals can be marked as eaten. Use Cooked early instead.');
  const before = JSON.parse(JSON.stringify(it));
  it.pinDate = a.date;
  it.type = a.type;
  it.status = 'done';
  it.eatenDate = now.date;
  it.early = 'E';
  touch_(it);
  return { item: it, before: before };
}

/** Sortable key for a slot: date then meal order. */
function slotKey_(date, type) { return date + TYPES.indexOf(type); }

/** Where an item sits in the plan right now: {date, type} or null. */
function slotOf_(items, now, id) {
  const p = plan_(items, now, CONFIG.PICK_DAYS);
  const s = p.slots.find((x) => x.item && !x.away && x.item.id === id);
  if (s) return { date: s.date, type: s.type };
  const o = p.overdue.find((x) => x.id === id);
  return o ? { date: o.pinDate, type: o.type } : null;
}

function awayFields_(a, now) {
  if (TYPES.indexOf(a.fromType) < 0 || TYPES.indexOf(a.toType) < 0 || !a.fromDate || !a.toDate) throw new Error('Pick the first and last meal away.');
  if (slotKey_(a.toDate, a.toType) < slotKey_(a.fromDate, a.fromType)) throw new Error('The last meal away is before the first.');
  if (closed_(a.toDate, a.toType, now)) throw new Error('That trip has already finished.');
  return { pinDate: a.fromDate, type: a.fromType, until: a.toDate + '|' + a.toType, note: String(a.note || '').trim().slice(0, 60) };
}

/** Active away blocks, and the one covering a slot (if any). */
function aways_(items) { return items.filter((i) => i.kind === 'AWAY' && i.status === 'queued'); }
function awayAt_(aways, date, type) {
  const k = slotKey_(date, type);
  return aways.find((a) => { const u = a.until.split('|'); return k >= slotKey_(a.pinDate, a.type) && k <= slotKey_(u[0], u[1]); }) || null;
}
function awayLabel_(a) {
  const u = a.until.split('|');
  let n = 0;
  for (let d = a.pinDate; d <= u[0]; d = addDays_(d, 1)) TYPES.forEach((t) => { const k = slotKey_(d, t); if (k >= slotKey_(a.pinDate, a.type) && k <= slotKey_(u[0], u[1])) n++; });
  return slotLabel_(a.pinDate, a.type) + ' to ' + slotLabel_(u[0], u[1]) + ' · ' + n + ' meal' + (n === 1 ? '' : 's');
}

/**
 * Planned leftovers follow their meal: their cooked day tracks it. When the meal is deleted or
 * composted, or ends up after them, they're flagged so the screen can ask what to do.
 */
function reconcile_(items, now) {
  let changed = false;
  aways_(items).forEach((a) => {
    const u = a.until.split('|');
    if (closed_(u[0], u[1], now)) { a.status = 'done'; touch_(a); changed = true; }
  });
  const los = items.filter((i) => i.status === 'queued' && i.planFrom);
  if (!los.length) return changed;
  const p = plan_(items, now, CONFIG.PICK_DAYS);
  const where = {};
  p.slots.forEach((s) => { if (s.item && !s.away) where[s.item.id] = { date: s.date, type: s.type }; });
  p.overdue.forEach((o) => { where[o.id] = { date: o.pinDate, type: o.type }; });
  los.forEach((lo) => {
    const src = items.find((x) => x.id === lo.planFrom);
    const at = where[lo.id] || (lo.pinDate ? { date: lo.pinDate, type: lo.type } : null);
    let check = '', sig = '', cooked = lo.cookedDate;
    if (!src || src.status === 'composted' || src.status === 'removed') {
      check = src && src.status === 'composted' ? 'composted' : 'deleted';
      sig = 'gone';
    } else if (src.status === 'done') {
      cooked = src.eatenDate || src.pinDate;
    } else {
      const ss = where[src.id];
      if (ss) {
        if (at && slotKey_(ss.date, ss.type) >= slotKey_(at.date, at.type)) { check = 'before'; sig = ss.date + '|' + ss.type; }
        else cooked = ss.date;
      }
    }
    const want = !check ? '' : lo.loCheck === 'ok|' + sig ? lo.loCheck : check + '|' + sig;
    if (want !== lo.loCheck || cooked !== lo.cookedDate) { lo.loCheck = want; lo.cookedDate = cooked; touch_(lo); changed = true; }
  });
  return changed;
}

/** Meals eaten before their slot's cut-off: they keep the slot until it passes. */
function heldKey_(items, now) {
  const held = {};
  items.forEach((i) => {
    if (i.status === 'done' && i.kind !== 'AWAY' && i.early && i.pinDate && !closed_(i.pinDate, i.type, now)) held[i.pinDate + '|' + i.type] = i;
  });
  return held;
}

/* ------------------------------------------------------------------ */
/* Planning                                                            */
/* ------------------------------------------------------------------ */

/**
 * Walks every slot whose cut-off has passed since the last run, in order.
 * - Takeaway and eating-out nights in it are marked done.
 * - If no meal is fixed there, the next meal in that type's queue is fixed to it,
 *   so it shows up in the check stack.
 * - If several meals were fixed to the same slot, the extras go back to the
 *   front of the queue.
 * Returns true if anything changed.
 */
function freeze_(items, now) {
  const props = PropertiesService.getScriptProperties();
  const last = props.getProperty('FROZEN') || (addDays_(now.date, -2) + '|DIN');
  let parts = last.split('|');
  let d = parts[0];
  let idx = TYPES.indexOf(parts[1]);
  let processed = last;
  let changed = false;
  for (let guard = 0; guard < 3 * 400; guard++) {
    idx++;
    if (idx > 2) { idx = 0; d = addDays_(d, 1); }
    const t = TYPES[idx];
    if (!closed_(d, t, now)) break;
    const awayHere = !!awayAt_(aways_(items), d, t); // during a trip the queue isn't pulled in; planned things are checked as usual
    const here = items.filter((i) => i.status === 'queued' && i.pinDate === d && i.type === t && i.kind !== 'AWAY');
    const flags = here.filter((i) => i.kind !== 'meal');
    const meals = here.filter((i) => i.kind === 'meal').sort(byPos_);
    const eatenHere = items.some((i) => i.status === 'done' && i.kind !== 'AWAY' && i.early && i.pinDate === d && i.type === t);
    flags.forEach((f) => { f.status = 'done'; f.eatenDate = d; touch_(f); changed = true; });
    if (!meals.length && !flags.length && !eatenHere && !awayHere) {
      const q = queue_(items, t);
      if (q.length) { q[0].pinDate = d; touch_(q[0]); changed = true; }
    } else if (meals.length > 1) {
      meals.slice(1).reverse().forEach((m) => {
        m.pinDate = '';
        m.pos = minPos_(items, t) - 1;
        touch_(m);
        changed = true;
      });
    }
    processed = d + '|' + t;
  }
  props.setProperty('FROZEN', processed);
  return changed;
}

/**
 * Works out what sits in each open slot for the next `days` days, and which
 * meals are overdue.
 */
function plan_(items, now, days) {
  const queued = items.filter((i) => i.status === 'queued');
  const queues = { BR: [], LU: [], DIN: [] };
  const pinned = {};
  const aways = aways_(items);
  queued.forEach((i) => {
    if (i.kind === 'AWAY') return;
    if (i.pinDate) {
      const k = i.pinDate + '|' + i.type;
      (pinned[k] = pinned[k] || []).push(i);
    } else if (i.kind === 'meal') {
      queues[i.type].push(i);
    }
  });
  TYPES.forEach((t) => queues[t].sort(byPos_));
  Object.keys(pinned).forEach((k) => pinned[k].sort((a, b) =>
    (a.kind === 'meal' ? 1 : 0) - (b.kind === 'meal' ? 1 : 0) || byPos_(a, b)));

  const overdue = queued
    .filter((i) => i.kind === 'meal' && i.pinDate && closed_(i.pinDate, i.type, now))
    .sort((a, b) => (a.pinDate < b.pinDate ? -1 : a.pinDate > b.pinDate ? 1 : TYPES.indexOf(a.type) - TYPES.indexOf(b.type)));

  const held = heldKey_(items, now);
  const slots = [];
  const end = addDays_(now.date, days);
  for (let d = addDays_(now.date, -1); d <= end; d = addDays_(d, 1)) {
    TYPES.forEach((t) => {
      if (closed_(d, t, now)) return;
      const here = (pinned[d + '|' + t] || []).slice();
      const aw = awayAt_(aways, d, t); // a trip: the queue skips it, but anything planned here stays
      let item = null;
      let pinnedHere = false;
      let isHeld = false;
      if (here.length) {
        item = here.shift();
        pinnedHere = true;
        here.reverse().forEach((x) => queues[t].unshift(x)); // extras roll to the next slot
      } else if (held[d + '|' + t]) {
        item = held[d + '|' + t]; // eaten early: the slot stays ticked off
        isHeld = true;
      } else if (!aw && queues[t].length) {
        item = queues[t].shift();
      }
      if (aw && !item) {
        slots.push({ date: d, type: t, item: aw, pinned: false, held: false, away: true, trip: aw });
        return;
      }
      slots.push({ date: d, type: t, item: item, pinned: pinnedHere, held: isHeld, trip: aw });
    });
  }
  return { overdue: overdue, slots: slots };
}

/** The first open slot date for each meal type (where "next breakfast" etc. lands). */
function nextSlots_(now) {
  const out = {};
  TYPES.forEach((t) => {
    let d = addDays_(now.date, -1);
    while (closed_(d, t, now)) d = addDays_(d, 1);
    out[t] = d;
  });
  return out;
}

/** Puts an item into a slot: 'next' = front of that type's queue, 'date' = fixed to a day. */
function place_(items, it, target) {
  if (!target || TYPES.indexOf(target.type) < 0) throw new Error('No slot chosen.');
  it.type = target.type;
  if (target.mode === 'date' && target.date) {
    it.pinDate = target.date;
  } else {
    it.pinDate = '';
    it.pos = minPos_(items, target.type) - 1;
  }
  touch_(it);
}

/* ------------------------------------------------------------------ */
/* State for the screen                                                */
/* ------------------------------------------------------------------ */

function state_(items, now) {
  const p = plan_(items, now, CONFIG.LIST_DAYS);
  const qIndex = {};
  TYPES.forEach((t) => { const q = queue_(items, t); q.forEach((it, i) => { qIndex[it.id] = { i: i, n: q.length }; }); });

  const overdue = p.overdue.map((it) => {
    const age = it.leftover ? diffDays_(it.cookedDate, now.date) : 0;
    let warn = '';
    if (it.leftover) {
      const round = Number(it.round || 1);
      if (round >= 2) warn = ordinal_(round) + ' round of leftovers' + (age >= CONFIG.WARN_LEFTOVER_DAYS ? ', cooked ' + age + ' days ago' : '');
      else if (age >= CONFIG.WARN_LEFTOVER_DAYS) warn = 'Leftovers cooked ' + age + ' days ago';
    }
    return {
      id: it.id, name: display_(it), baseName: it.name, type: it.type, date: it.pinDate,
      when: plannedLabel_(it.pinDate, now), slotLabel: slotLabel_(it.pinDate, it.type),
      leftover: !!it.leftover, cookedDate: it.cookedDate || '', round: Number(it.round || 0), warn: warn,
    };
  });

  const srcWhere = {};
  p.slots.forEach((s) => { if (s.item && !s.away) srcWhere[s.item.id] = { date: s.date, type: s.type }; });
  p.overdue.forEach((o) => { srcWhere[o.id] = { date: o.pinDate, type: o.type }; });
  const days = [];
  p.slots.forEach((s) => {
    let day = days[days.length - 1];
    if (!day || day.date !== s.date) {
      day = { date: s.date, title: dayTitle_(s.date, now), sub: dayShortDate_(s.date), slots: [] };
      days.push(day);
    }
    const it = s.item;
    const slot = { date: s.date, type: s.type, slotLabel: slotLabel_(s.date, s.type), empty: !it };
    if (s.trip) {
      const u = s.trip.until.split('|');
      slot.trip = { id: s.trip.id, name: 'Away' + (s.trip.note ? ' · ' + s.trip.note : ''), note: s.trip.note, range: awayLabel_(s.trip),
        fromDate: s.trip.pinDate, fromType: s.trip.type, toDate: u[0], toType: u[1] };
    }
    if (it && s.away) {
      Object.assign(slot, { away: true, id: it.id, kind: 'AWAY' });
      day.slots.push(slot);
      return;
    }
    if (it) {
      slot.id = it.id;
      slot.kind = it.kind;
      slot.name = it.kind === 'meal' ? display_(it) : (it.note || FLAG_NAME[it.kind]);
      slot.baseName = it.name;
      slot.round = Number(it.round || 0);
      slot.leftover = !!it.leftover;
      slot.cookedDate = it.cookedDate || '';
      let status = it.from || '';
      let risky = false;
      if (it.kind !== 'meal') {
        status = it.note ? FLAG_NAME[it.kind] + ' · ' + TYPE_WORD[s.type] : capital_(TYPE_WORD[s.type]);
      } else if (it.leftover && it.planFrom) {
        const src = items.find((x) => x.id === it.planFrom);
        const at = src ? (src.status === 'queued' ? srcWhere[src.id] : { date: src.pinDate, type: src.type }) : null;
        const old = diffDays_(it.cookedDate, s.date) >= CONFIG.WARN_LEFTOVER_DAYS;
        risky = old;
        status = (at ? 'Leftovers from ' + slotLabel_(at.date, at.type) : 'Planned leftovers') + (old ? '. May be past its best' : '');
      } else if (it.leftover) {
        const round = Number(it.round || 1);
        const old = diffDays_(it.cookedDate, s.date) >= CONFIG.WARN_LEFTOVER_DAYS;
        risky = old || round >= 2;
        status = (status ? status + '. ' : '') + (round >= 2 ? ordinal_(round) + ' round, cooked ' : 'Cooked ') +
          weekday_(it.cookedDate) + (old ? '. May be past its best' : '');
      }
      if (s.held) { status = 'Eaten'; risky = false; slot.eaten = true; }
      slot.status = status;
      slot.risky = risky;
      const qi = !s.pinned && !s.held && it.kind === 'meal' ? qIndex[it.id] : null;
      slot.movable = !!qi;
      slot.canUp = !!qi && qi.i > 0;
      slot.canDown = !!qi && qi.i < qi.n - 1;
    }
    day.slots.push(slot);
  });

  const pickDays = [];
  for (let i = 0; i < CONFIG.PICK_DAYS; i++) {
    const d = addDays_(now.date, i);
    pickDays.push({
      date: d, wd: i === 0 ? 'Today' : weekday_(d), num: Number(d.slice(8)),
      closed: TYPES.filter((t) => closed_(d, t, now)),
    });
  }

  const since = addDays_(now.date, -CONFIG.HISTORY_DAYS);
  const history = items
    .filter((i) => i.kind !== 'AWAY' && (i.status === 'done' || i.status === 'composted') && (i.eatenDate || i.pinDate) >= since)
    .map((i) => {
      const date = i.eatenDate || i.pinDate;
      return {
        id: i.id, date: date, type: i.type, kind: i.kind, leftover: !!i.leftover,
        name: i.kind === 'meal' ? display_(i) : FLAG_NAME[i.kind] + (i.note ? ': ' + i.note : ''),
        status: i.status === 'composted' ? 'Composted' : i.kind !== 'meal' ? 'Logged' :
          String(i.early || '').indexOf('C|') === 0 ? 'Cooked early' : i.early ? 'Eaten' : 'Done',
        canRestore: i.kind === 'meal' || (!!i.early && !closed_(i.pinDate, i.type, now)), updated: i.updated,
      };
    })
    .sort((a, b) => (a.date !== b.date ? (a.date < b.date ? 1 : -1) : TYPES.indexOf(b.type) - TYPES.indexOf(a.type)));
  const historyDays = [];
  history.forEach((h) => {
    let day = historyDays[historyDays.length - 1];
    if (!day || day.date !== h.date) {
      day = { date: h.date, title: dayTitle_(h.date, now), sub: dayShortDate_(h.date), rows: [] };
      historyDays.push(day);
    }
    day.rows.push(h);
  });

  const ask = items.find((i) => i.status === 'queued' && i.loCheck && i.loCheck.indexOf('ok|') !== 0);
  let loAsk = null;
  if (ask) {
    const part = ask.loCheck.split('|');
    const at = srcWhere[ask.id] || { date: ask.pinDate, type: ask.type };
    loAsk = {
      id: ask.id, name: display_(ask), slotLabel: slotLabel_(at.date, at.type), date: at.date, type: at.type,
      text: part[0] === 'before' ? 'The meal is now ' + slotLabel_(part[1], part[2]) + ', after these leftovers, so they won\'t exist yet.'
        : 'These were planned from a meal that was ' + part[0] + ', so they may not happen.',
      srcDate: part[0] === 'before' ? part[1] : '',
    };
  }
  const undoRaw = PropertiesService.getScriptProperties().getProperty('UNDO');
  return {
    today: now.date,
    overdue: overdue,
    days: days,
    next: nextSlots_(now),
    pickDays: pickDays,
    undoText: undoRaw ? JSON.parse(undoRaw).text : '',
    history: historyDays,
    loAsk: loAsk,
    warnLeftoverDays: CONFIG.WARN_LEFTOVER_DAYS,
    warnFreshDays: CONFIG.WARN_FRESH_DAYS,
  };
}

/* ------------------------------------------------------------------ */
/* Calendar                                                            */
/* ------------------------------------------------------------------ */

/**
 * Makes the Meals calendar match the plan: the last week of what you actually
 * ate, and the next month of what's planned. Only changed events are touched.
 */
function syncCalendar() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const cal = CalendarApp.getCalendarById(props.getProperty('CAL_ID'));
    if (!cal) throw new Error('Meals calendar not found. Run setup() again.');
    const items = load_();
    const now = now_();
    if (freeze_(items, now)) save_(items);

    const from = addDays_(now.date, -CONFIG.SYNC_DAYS_BACK);
    const to = addDays_(now.date, CONFIG.SYNC_DAYS_AHEAD);
    const want = {};
    const add = (date, type, title) => {
      let n = 0;
      while (want[date + '|' + type + '|' + n]) n++;
      want[date + '|' + type + '|' + n] = title;
    };
    // What happened: eaten meals, takeaway and eating-out nights
    items.filter((i) => i.status === 'done' && i.eatenDate >= from && i.eatenDate <= to)
      .forEach((i) => add(i.eatenDate, i.type, title_(i)));
    // Still waiting to be checked
    plan_(items, now, 0).overdue.filter((i) => i.pinDate >= from)
      .forEach((i) => add(i.pinDate, i.type, title_(i)));
    // Planned
    plan_(items, now, CONFIG.SYNC_DAYS_AHEAD).slots
      .filter((s) => s.item && !s.held && !s.away && s.date <= to)
      .forEach((s) => add(s.date, s.type, title_(s.item)));

    // Trips: one event across the days away
    items.filter((i) => i.kind === 'AWAY' && (i.status === 'queued' || i.status === 'done'))
      .forEach((i) => {
        const end = i.until.split('|')[0];
        if (end < from || i.pinDate > to) return;
        want[i.pinDate + '|AWAY|' + i.id + '|' + end] = EMOJI.AWAY + ' Away' + (i.note ? ': ' + i.note : '');
      });
    const mapSheet = sheetByName_('CalendarSync');
    const n = mapSheet.getLastRow() - 1;
    const rows = n > 0 ? mapSheet.getRange(2, 1, n, 3).getDisplayValues() : [];
    const keep = [];
    let calls = 0;
    const pause = () => { if (++calls % 10 === 0) Utilities.sleep(500); };
    rows.forEach((r) => {
      const key = r[0], id = r[1], title = r[2];
      const date = key.split('|')[0];
      if (date < from || date > to) { keep.push(r); return; } // outside the window: leave alone
      const ev = safeEvent_(cal, id);
      if (!ev) return; // deleted by hand; recreated below if still wanted
      if (want[key] === undefined) { ev.deleteEvent(); pause(); return; }
      if (want[key] !== title) { ev.setTitle(want[key]); pause(); }
      keep.push([key, id, want[key]]);
      delete want[key];
    });
    Object.keys(want).forEach((key) => {
      const k = key.split('|');
      const p = k[0].split('-').map(Number);
      let ev;
      if (k[1] === 'AWAY') {
        const e = addDays_(k[3], 1).split('-').map(Number); // the end date is exclusive
        ev = cal.createAllDayEvent(want[key], new Date(p[0], p[1] - 1, p[2]), new Date(e[0], e[1] - 1, e[2]));
      } else {
        ev = cal.createAllDayEvent(want[key], new Date(p[0], p[1] - 1, p[2]));
      }
      keep.push([key, ev.getId(), want[key]]);
      pause();
    });
    if (n > 0) mapSheet.getRange(2, 1, n, 3).clearContent();
    if (keep.length) {
      const rng = mapSheet.getRange(2, 1, keep.length, 3);
      rng.setNumberFormat('@');
      rng.setValues(keep);
    }
  } finally {
    lock.releaseLock();
  }
}

function safeEvent_(cal, id) {
  try { return cal.getEventById(id); } catch (e) { return null; }
}

function title_(it) {
  if (it.kind !== 'meal') return EMOJI[it.kind] + ' ' + FLAG_NAME[it.kind] + (it.note ? ': ' + it.note : '');
  return EMOJI[it.type] + ' ' + display_(it);
}

/** A meal's name as shown: leftovers get an "L/O" prefix. */
function display_(it) {
  return (it.leftover ? 'L/O ' : '') + it.name;
}

/* ------------------------------------------------------------------ */
/* Storage                                                             */
/* ------------------------------------------------------------------ */

function sheetByName_(name) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
  return ss ? ss.getSheetByName(name) : null;
}

function load_() {
  const sh = sheetByName_('Meals');
  if (!sh) throw new Error('The Meals sheet is missing. In Apps Script, choose setup in the function menu and click Run.');
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, COLS.length).getDisplayValues()
    .filter((r) => r[0])
    .map((r) => {
      const o = {};
      COLS.forEach((c, i) => { o[c] = r[i]; });
      o.pos = Number(o.pos || 0);
      o.round = Number(o.round || 0);
      o.leftover = o.leftover === 'true' || o.leftover === 'TRUE';
      return o;
    });
}

function save_(items) {
  const sh = sheetByName_('Meals');
  const last = sh.getLastRow();
  if (sh.getRange(1, COLS.length).getDisplayValue() !== COLS[COLS.length - 1]) sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  if (last > 1) sh.getRange(2, 1, last - 1, COLS.length).clearContent();
  if (!items.length) return;
  const rng = sh.getRange(2, 1, items.length, COLS.length);
  rng.setNumberFormat('@');
  rng.setValues(items.map((o) => COLS.map((c) => (o[c] === undefined || o[c] === null ? '' : String(o[c])))));
}

/** Remembers how to reverse the last answer (rows as they were, rows to delete). */
function snapshot_(rows, createdIds, text) {
  PropertiesService.getScriptProperties().setProperty('UNDO', JSON.stringify({
    restore: rows.map((r) => JSON.parse(JSON.stringify(r))),
    remove: createdIds,
    text: text,
  }));
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function newItem_(o) {
  const stamp = new Date().toISOString();
  return Object.assign({
    id: Utilities.getUuid().slice(0, 8), name: '', type: 'DIN', kind: 'meal', status: 'queued', pinDate: '',
    pos: 0, leftover: false, cookedDate: '', round: 0, note: '', eatenDate: '', from: '', created: stamp, updated: stamp, early: '', planFrom: '', loCheck: '', until: '',
  }, o);
}
function touch_(it) { it.updated = new Date().toISOString(); }
function get_(items, id) {
  const it = items.find((x) => x.id === id);
  if (!it) throw new Error('That meal no longer exists. Pull down to refresh.');
  return it;
}
function queue_(items, t) {
  return items.filter((i) => i.status === 'queued' && !i.pinDate && i.kind === 'meal' && i.type === t).sort(byPos_);
}
function byPos_(a, b) { return a.pos - b.pos || (a.created < b.created ? -1 : 1); }
function minPos_(items, t) { const q = queue_(items, t); return q.length ? q[0].pos : 0; }
function maxPos_(items, t) { const q = queue_(items, t); return q.length ? q[q.length - 1].pos : 0; }

function now_() {
  const d = new Date();
  return {
    date: Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd'),
    hour: Number(Utilities.formatDate(d, CONFIG.TZ, 'H')) + Number(Utilities.formatDate(d, CONFIG.TZ, 'm')) / 60,
  };
}
function addDays_(ymd, n) {
  const p = ymd.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2] + n)).toISOString().slice(0, 10);
}
function diffDays_(a, b) {
  const pa = a.split('-').map(Number), pb = b.split('-').map(Number);
  return Math.round((Date.UTC(pb[0], pb[1] - 1, pb[2]) - Date.UTC(pa[0], pa[1] - 1, pa[2])) / 86400000);
}
/** Has this slot's cut-off passed? */
function closed_(date, type, now) {
  const c = CONFIG.CUTOFF[type];
  const cutDate = addDays_(date, c[0]);
  if (now.date !== cutDate) return now.date > cutDate;
  return now.hour >= c[1];
}
function weekday_(ymd) {
  const p = ymd.split('-').map(Number);
  return ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay()];
}
function dayShortDate_(ymd) {
  const p = ymd.split('-').map(Number);
  return p[2] + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][p[1] - 1];
}
function dayTitle_(ymd, now) {
  const n = diffDays_(now.date, ymd);
  if (n === 0) return 'Today';
  if (n === 1) return 'Tomorrow';
  if (n === -1) return 'Yesterday';
  return ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'].indexOf(weekday_(ymd))];
}
function slotLabel_(ymd, type) { return weekday_(ymd) + ' ' + TYPE_WORD[type]; }
function plannedLabel_(ymd, now) {
  const n = diffDays_(ymd, now.date);
  if (n === 0) return 'Planned for today';
  if (n === 1) return 'Planned yesterday';
  return 'Planned ' + weekday_(ymd) + ' ' + dayShortDate_(ymd);
}
function targetLabel_(items, target) {
  if (target.mode === 'date') return slotLabel_(target.date, target.type);
  return 'the next ' + TYPE_WORD[target.type];
}
function ordinal_(n) { return n === 2 ? '2nd' : n === 3 ? '3rd' : n + 'th'; }
function capital_(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
