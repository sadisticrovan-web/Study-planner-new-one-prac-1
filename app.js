/* ==========================================================
   STUDY PLANNER - Phase 1
   Task tracker + Today screen + Calendar. Data is saved on
   your phone (localStorage), so it works offline.
   Sections:  1 Settings | 2 Helpers | 3 Data | 4 Screens
              5 Bottom sheets | 6 Clicks & typing | 7 Start
   ========================================================== */
(() => {
  'use strict';

  /* ---------- 1. SETTINGS you can safely change ---------- */
  const CONFIG = {
    quarter: 3,            // the quarter you are in right now
    soonHours: 72,         // "Due soon" strip shows tasks due within this many hours
    urgentHours: 24,       // cards turn red when due within this many hours
    defaultDueHour: 17,    // new tasks default to 5 PM (24-hour clock)
    skeletonMs: 350,       // how long the grey loading boxes show at start
    leaveMs: 250,          // card slide-out time (match --t-std in tokens.css)
    heavyDayCount: 3,      // a day with this many open tasks is called "heavy"
    heavyDayMin: 180,      // ...or when the estimated time adds up to this many minutes
    aiDailyLimit: 25,      // AI chat messages per day (keeps you inside the free quota)
    aiUrl: '',             // your Cloudflare Worker link. Easier: paste it in Settings inside the app
  };

  const TYPES = ['Homework', 'Assignment', 'Project', 'Performance Task', 'Written Work', 'Group Activity', 'Exam/Quiz', 'Other'];
  const STATUSES = ['Not started', 'In progress', 'Done', 'Submitted'];
  const PRIORITIES = ['Low', 'Medium', 'High'];
  const SUBTASK_TYPES = ['Project', 'Group Activity', 'Performance Task']; // these get a checklist
  const GROUP_TYPES = ['Group Activity'];                                  // these also get group members
  const COLORS = ['s1', 's2', 's3', 's4', 's5', 's6', 's7', 's8'];          // pastel colors from tokens.css

  // Starter subjects. Rename them any time in the Subjects tab.
  const DEFAULT_SUBJECTS = [
    { id: 'sub1', name: '21st Century Literature', color: 's1' },
    { id: 'sub2', name: 'Media & Info Literacy', color: 's2' },
    { id: 'sub3', name: 'Contemporary Arts', color: 's3' },
    { id: 'sub4', name: 'PE & Health', color: 's4' },
    { id: 'sub5', name: 'Culture, Society & Politics', color: 's5' },
    { id: 'sub6', name: 'Strand Subject 1', color: 's6' },
    { id: 'sub7', name: 'Strand Subject 2', color: 's7' },
  ];

  /* ---------- 2. HELPERS ---------- */
  const $ = (sel, root = document) => root.querySelector(sel);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const pad = (n) => String(n).padStart(2, '0');
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  const clone = (o) => JSON.parse(JSON.stringify(o));

  // Dates are stored as text like "2026-12-12T17:00" (your local time)
  const toInput = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
  const dayKey = (d) => toInput(d).slice(0, 10);
  const startOfDay = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const dueOf = (t) => new Date(t.due);
  const isDone = (t) => t.status === 'Done' || t.status === 'Submitted';
  const byDue = (a, b) => dueOf(a) - dueOf(b);
  const fmtTime = (d) => d.toLocaleTimeString('en-PH', { hour: 'numeric', minute: '2-digit' });
  const fmtDate = (d) => d.toLocaleDateString('en-PH', { weekday: 'short', month: 'short', day: 'numeric' });
  const HOUR = 36e5;

  function dueLabel(d) {
    const diff = Math.round((startOfDay(d) - startOfDay(new Date())) / 864e5);
    const day = diff === 0 ? 'Today' : diff === 1 ? 'Tomorrow' : diff === -1 ? 'Yesterday' : fmtDate(d);
    return `${day}, ${fmtTime(d)}`;
  }

  const ICON = {
    check: '<svg viewBox="0 0 24 24"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>',
    left: '<svg viewBox="0 0 24 24"><path d="M15 5l-7 7 7 7"/></svg>',
    right: '<svg viewBox="0 0 24 24"><path d="M9 5l7 7-7 7"/></svg>',
    gear: '<svg viewBox="0 0 24 24"><path d="M4 7h10M18 7h2M4 17h2M10 17h10"/><circle cx="16" cy="7" r="2"/><circle cx="8" cy="17" r="2"/></svg>',
  };

  /* ---------- 3. DATA (saved on your phone) ---------- */
  const store = {
    load(key, fallback) { try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : fallback; } catch { return fallback; } },
    save(key, val) { try { localStorage.setItem(key, JSON.stringify(val)); } catch { /* storage full or blocked */ } },
  };

  const state = {
    tasks: store.load('sp.tasks', []),
    classes: store.load('sp.classes', []),   // weekly class timetable
    subjects: store.load('sp.subjects', DEFAULT_SUBJECTS),
    tab: 'today',
    filter: 'today',       // Today / week / overdue switch on the Today screen
    calView: 'month',      // Calendar: month or week
    weekStart: null,
    month: new Date(new Date().getFullYear(), new Date().getMonth(), 1),
    loading: true,
    enter: true, // play the "fade in" animation on the next draw
  };
  const persist = () => { store.save('sp.tasks', state.tasks); store.save('sp.subjects', state.subjects); store.save('sp.classes', state.classes); };
  // Your preferences (reminders on/off, quarter). "fired" remembers which reminders were already shown.
  const settings = Object.assign({ notify: false, dayBefore: true, hoursBefore: true, quarter: CONFIG.quarter, aiUrl: '', aiDay: '', aiCount: 0, theme: 'auto' }, store.load('sp.settings', {}));
  let fired = store.load('sp.fired', {});
  const saveSettings = () => store.save('sp.settings', settings);
  const subj = (id) => state.subjects.find((s) => s.id === id) || { id: '', name: 'No subject', color: 's0' };
  const findTask = (id) => state.tasks.find((t) => t.id === id);

  function toggleDone(id) {
    const t = findTask(id); if (!t) return;
    if (isDone(t)) { t.status = 'Not started'; delete t.completedAt; }
    else { t.status = 'Done'; t.completedAt = Date.now(); }
    persist();
  }

  function loadSample() {
    const n = new Date();
    const mk = (title, type, si, dayOff, hour, priority, extra = {}) => ({
      id: uid(), title, type, subject: state.subjects[si % state.subjects.length].id,
      due: toInput(new Date(n.getFullYear(), n.getMonth(), n.getDate() + dayOff, hour, 0)),
      status: 'Not started', priority, estMin: 45, notes: '', links: [], subtasks: [], members: [],
      createdAt: Date.now(), ...extra,
    });
    state.tasks.push(
      mk('Essay draft', 'Written Work', 0, -1, 17, 'High'),
      mk('Reading journal', 'Homework', 1, 0, 20, 'Medium'),
      mk('Group presentation', 'Group Activity', 2, 1, 15, 'High', {
        members: [{ name: 'Ana', role: 'Slides' }, { name: 'Ben', role: 'Script' }],
        subtasks: [{ text: 'Outline', done: true }, { text: 'Make slides', done: false }, { text: 'Practice', done: false }],
      }),
      mk('Research paper outline', 'Assignment', 4, 2, 12, 'Medium'),
      mk('Quiz: Philosophy', 'Exam/Quiz', 5, 4, 9, 'High'),
      mk('Performance task video', 'Performance Task', 3, 6, 23, 'Low'),
    );
    persist(); render(); toast('Sample tasks added');
  }

  /* ---------- 3b. THEME, TRANSITIONS & CLASS HELPERS ---------- */
  // Smooth cross-fade between screens/themes (a Chrome feature). Falls back to an instant change.
  const reduceMotion = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
  const vt = (fn) => (document.startViewTransition && !reduceMotion() ? document.startViewTransition(fn) : fn());
  if (document.startViewTransition) document.documentElement.classList.add('vt');

  function applyTheme(mode, animate) {
    const apply = () => {
      const r = document.documentElement;
      if (mode === 'light' || mode === 'dark') r.dataset.theme = mode; else delete r.dataset.theme;
      const bg = getComputedStyle(r).getPropertyValue('--bg').trim(), m = document.querySelector('meta[name=theme-color]');
      if (m && bg) m.content = bg; // colors the phone's browser bar too
    };
    if (animate) vt(apply); else apply();
  }
  matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => applyTheme(settings.theme, false));

  const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const clsOnDay = (dow) => state.classes.filter((c) => c.day === dow).sort((a, b) => a.start.localeCompare(b.start));
  const fmtClock = (hhmm) => { const [h, m] = hhmm.split(':').map(Number); return new Date(2000, 0, 1, h, m).toLocaleTimeString('en-PH', { hour: 'numeric', minute: '2-digit' }); };
  const classRange = (c) => `${fmtClock(c.start)}–${fmtClock(c.end)}`;
  const mins = (hhmm) => { const [h, m] = hhmm.split(':').map(Number); return h * 60 + m; };
  const classNow = (c, now) => c.day === now.getDay() && now.getHours() * 60 + now.getMinutes() >= mins(c.start) && now.getHours() * 60 + now.getMinutes() < mins(c.end);
  function classRowHtml(c, now, editable) {
    const tag = editable ? 'button' : 'div';
    return `<${tag} class="cls" style="--c:var(--${subj(c.subject).color})"${editable ? ` data-act="editclass" data-id="${c.id}"` : ''}><span class="swatch sm"></span><span><b>${esc(subj(c.subject).name)}</b><small>${classRange(c)}${c.room ? ` · ${esc(c.room)}` : ''}</small></span>${now && classNow(c, now) ? '<i class="now">Now</i>' : ''}</${tag}>`;
  }

  /* ---------- 4. SCREENS ---------- */
  function card(t, i = 0) {
    const s = subj(t.subject), d = dueOf(t), now = new Date();
    const done = isDone(t);
    const over = !done && d < now;
    const urgent = !done && d - now < CONFIG.urgentHours * HOUR;
    const steps = t.subtasks && t.subtasks.length ? ` · ${t.subtasks.filter((x) => x.done).length}/${t.subtasks.length} steps` : '';
    return `<article class="card${urgent ? ' urgent' : ''}${done ? ' done' : ''}" style="--c:var(--${s.color});--i:${i}">
      <span class="stripe"></span>
      <button class="card-main" data-act="open" data-id="${t.id}">
        <span class="card-title">${esc(t.title)}</span>
        <span class="card-meta"><span class="chip">${esc(t.type)}</span><span class="subj">${esc(s.name)}</span></span>
        <span class="card-due${over ? ' over' : ''}">${over ? 'Overdue · ' : ''}${dueLabel(d)}${steps}</span>
      </button>
      <button class="check${done ? ' on' : ''}" data-act="check" data-id="${t.id}" aria-label="${done ? 'Mark not done' : 'Mark done'}">
        <span class="box">${ICON.check}</span></button>
    </article>`;
  }

  const skeleton = () => '<div class="skel tall" style="height:92px"></div><div class="skel"></div><div class="skel"></div><div class="skel"></div>';

  let lastPct = 0; // remembers the ring's last fill so it animates smoothly
  const RING_C = 2 * Math.PI * 34;

  // Tasks that belong on "Today": due today, overdue and unfinished, or finished today
  const todayTasks = (now = new Date()) => {
    const sod = startOfDay(now), k = dayKey(now);
    return state.tasks.filter((t) => dayKey(dueOf(t)) === k || (!isDone(t) && dueOf(t) < sod) ||
      (isDone(t) && t.completedAt && dayKey(new Date(t.completedAt)) === k));
  };

  const dayName = (d) => { const diff = Math.round((startOfDay(d) - startOfDay(new Date())) / 864e5); return diff === 0 ? 'Today' : diff === 1 ? 'Tomorrow' : fmtDate(d); };
  const fmtMins = (m) => (m >= 60 ? `${Math.floor(m / 60)}h${m % 60 ? ` ${m % 60}m` : ''}` : `${m}m`);

  // Days (next `span` days) with too much to do. Change the limits in CONFIG at the top.
  function heavyDays(from = new Date(), span = 7) {
    const out = [];
    for (let i = 0; i < span; i++) {
      const d = new Date(from.getFullYear(), from.getMonth(), from.getDate() + i), k = dayKey(d);
      const list = state.tasks.filter((t) => !isDone(t) && dayKey(dueOf(t)) === k);
      const mins = list.reduce((a, t) => a + (Number(t.estMin) || 0), 0);
      if (list.length >= CONFIG.heavyDayCount || mins >= CONFIG.heavyDayMin) out.push({ date: d, count: list.length, mins });
    }
    return out;
  }

  function viewToday() {
    const now = new Date(), h = now.getHours();
    const relevant = todayTasks(now);
    const open = relevant.filter((t) => !isDone(t)).sort(byDue);
    const done = relevant.filter(isDone).sort(byDue);
    const total = relevant.length;
    const overdue = state.tasks.filter((t) => !isDone(t) && dueOf(t) < now).sort(byDue);
    const soon = state.tasks.filter((t) => !isDone(t) && dueOf(t) >= now && dueOf(t) - now <= CONFIG.soonHours * HOUR).sort(byDue).slice(0, 8);
    const greet = h < 12 ? 'Good morning' : h < 18 ? 'Good afternoon' : 'Good evening';
    const long = now.toLocaleDateString('en-PH', { weekday: 'long', month: 'long', day: 'numeric' });

    let html = `<section class="hero">
      <div><p class="eyebrow">${long} · Quarter ${settings.quarter}</p><h1>${greet}!</h1>
        <p class="sub">${open.length ? `${open.length} task${open.length > 1 ? 's' : ''} to go today` : total ? 'All done for today 🎉' : 'Nothing due today'}</p></div>
      <div class="ring-wrap"><svg class="ring" viewBox="0 0 80 80"><circle class="ring-bg" cx="40" cy="40" r="34"/>
        <circle class="ring-fg" id="ringFg" cx="40" cy="40" r="34" transform="rotate(-90 40 40)"
          style="stroke-dasharray:${RING_C};stroke-dashoffset:${RING_C * (1 - lastPct)}"/></svg>
        <span class="ring-txt">${done.length}/${total}</span></div></section>`;

    if (!state.tasks.length) {
      return html + `<div class="empty"><div class="big">📚</div><h2>No tasks yet</h2>
        <p class="muted">Tap the + button to add your first task.</p>
        <button class="link" data-act="sample">Or try some sample tasks</button></div>`;
    }

    const heavy = heavyDays(now).slice(0, 2);
    if (heavy.length) {
      html += `<div class="banner"><span aria-hidden="true">⚠️</span><span><b>Heavy workload ahead.</b> ${heavy.map((x) =>
        `${dayName(x.date)} has ${x.count} task${x.count > 1 ? 's' : ''}${x.mins ? ` (about ${fmtMins(x.mins)})` : ''}`).join(' · ')}. Try starting early!</span></div>`;
    }

    const seg = [['today', 'Today'], ['week', 'This week'], ['overdue', 'Overdue']];
    html += `<div class="seg" role="tablist">${seg.map(([k, l]) =>
      `<button class="seg-b${state.filter === k ? ' on' : ''}" role="tab" aria-selected="${state.filter === k}" data-act="filter" data-v="${k}">${l}${k === 'overdue' && overdue.length ? `<i class="badge">${overdue.length}</i>` : ''}</button>`).join('')}</div>`;

    if (state.filter === 'week') {
      const end = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 7);
      const list = state.tasks.filter((t) => !isDone(t) && dueOf(t) >= now && dueOf(t) < end).sort(byDue);
      if (!list.length) return html + '<p class="muted" style="padding:8px 4px">Nothing due in the next 7 days. 🎈</p>';
      let lastKey = '', i = 0;
      list.forEach((t) => {
        const k = dayKey(dueOf(t));
        if (k !== lastKey) { lastKey = k; html += `<div class="section-title"><h2>${dayName(dueOf(t))}</h2><span>${list.filter((x) => dayKey(dueOf(x)) === k).length}</span></div>`; }
        html += card(t, i++);
      });
      return html;
    }

    if (state.filter === 'overdue') {
      return html + (overdue.length ? overdue.map((t, i) => card(t, i)).join('') : '<p class="muted" style="padding:8px 4px">Nothing overdue. You\'re on track! 🎉</p>');
    }

    const todays = clsOnDay(now.getDay());
    if (todays.length) {
      html += `<div class="section-title"><h2>Classes today</h2><span>${todays.length}</span></div><div class="strip">${todays.map((c) =>
        `<div class="soon" style="--c:var(--${subj(c.subject).color})">${classNow(c, now) ? '<i class="now">Now</i>' : ''}<b>${esc(subj(c.subject).name)}</b><span>${classRange(c)}${c.room ? ` · ${esc(c.room)}` : ''}</span></div>`).join('')}</div>`;
    }

    if (soon.length) {
      html += `<div class="section-title"><h2>Due soon</h2></div><div class="strip">${soon.map((t) => {
        const s = subj(t.subject);
        return `<button class="soon" style="--c:var(--${s.color})" data-act="open" data-id="${t.id}"><b>${esc(t.title)}</b><span>${dueLabel(dueOf(t))}</span></button>`;
      }).join('')}</div>`;
    }

    html += `<div class="section-title"><h2>Today</h2><span>${open.length} left</span></div>`;
    html += open.length ? open.map((t, i) => card(t, i)).join('') : '<p class="muted" style="padding:8px 4px">Nothing left for today. Nice work!</p>';
    if (done.length) html += `<div class="section-title"><h2>Completed</h2><span>${done.length}</span></div>${done.map((t) => card(t)).join('')}`;
    return html;
  }

  function viewMonth() {
    const m = state.month, y = m.getFullYear(), mo = m.getMonth();
    const firstDow = new Date(y, mo, 1).getDay(), days = new Date(y, mo + 1, 0).getDate();
    const todayKey = dayKey(new Date());
    const byDay = {};
    state.tasks.forEach((t) => { const k = dayKey(dueOf(t)); (byDay[k] = byDay[k] || []).push(t); });

    let cells = ['S', 'M', 'T', 'W', 'T', 'F', 'S'].map((d) => `<span class="wd">${d}</span>`).join('');
    for (let i = 0; i < firstDow; i++) cells += '<span></span>';
    let monthCount = 0, monthOpen = 0;
    for (let d = 1; d <= days; d++) {
      const key = `${y}-${pad(mo + 1)}-${pad(d)}`, list = byDay[key] || [];
      monthCount += list.length; monthOpen += list.filter((t) => !isDone(t)).length;
      const colors = [...new Set(list.map((t) => subj(t.subject).color))].slice(0, 3);
      cells += `<button class="day${key === todayKey ? ' today' : ''}" data-act="day" data-key="${key}" aria-label="${d}, ${list.length} tasks">
        <span class="num">${d}</span><span class="dots">${colors.map((c) => `<i style="background:var(--${c})"></i>`).join('')}</span></button>`;
    }
    const label = m.toLocaleDateString('en-PH', { month: 'long', year: 'numeric' });
    return `<div class="cal-head"><h1>${label}</h1><div class="cal-nav">
      <button class="round" data-act="prev" aria-label="Previous month">${ICON.left}</button>
      <button class="round" data-act="next" aria-label="Next month">${ICON.right}</button></div></div>
      ${calSeg()}
      <div class="cal-grid">${cells}</div>
      <p class="muted" style="margin-top:16px;text-align:center">${monthCount} task${monthCount === 1 ? '' : 's'} this month · ${monthOpen} still open<br>Tap a day to see its tasks.</p>`;
  }

  function calSeg() {
    const wk = state.calView === 'week';
    return `<div class="seg"><button class="seg-b${wk ? '' : ' on'}" data-act="calview" data-v="month">Month</button><button class="seg-b${wk ? ' on' : ''}" data-act="calview" data-v="week">Week</button></div>`;
  }
  const weekStartOf = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate() - d.getDay());
  function shiftCal(n) {
    if (state.calView === 'week') { const w = state.weekStart; state.weekStart = new Date(w.getFullYear(), w.getMonth(), w.getDate() + 7 * n); }
    else state.month = new Date(state.month.getFullYear(), state.month.getMonth() + n, 1);
    render();
  }

  function viewCalendar() { return state.calView === 'week' ? viewWeek() : viewMonth(); }

  function viewWeek() {
    if (!state.weekStart) state.weekStart = weekStartOf(new Date());
    const ws = state.weekStart, we = new Date(ws.getFullYear(), ws.getMonth(), ws.getDate() + 6), todayKey = dayKey(new Date());
    const f = (d, y) => d.toLocaleDateString('en-PH', { month: 'short', day: 'numeric', ...(y ? { year: 'numeric' } : {}) });
    let html = `<div class="cal-head"><h1 style="font-size:var(--fs-lg)">${f(ws)} – ${f(we, true)}</h1><div class="cal-nav">
      <button class="round" data-act="prev" aria-label="Previous week">${ICON.left}</button>
      <button class="round" data-act="next" aria-label="Next week">${ICON.right}</button></div></div>${calSeg()}`;
    let i = 0;
    for (let n = 0; n < 7; n++) {
      const d = new Date(ws.getFullYear(), ws.getMonth(), ws.getDate() + n), k = dayKey(d);
      const tasks = state.tasks.filter((t) => dayKey(dueOf(t)) === k).sort(byDue), cls = clsOnDay(d.getDay());
      html += `<section class="wk-day${k === todayKey ? ' today' : ''}"><button class="wk-head" data-act="day" data-key="${k}"><b>${fmtDate(d)}</b><span>${tasks.length ? `${tasks.length} task${tasks.length > 1 ? 's' : ''}` : ''}</span></button>
        ${cls.map((c) => `<div class="wk-cls" style="--c:var(--${subj(c.subject).color})"><i></i>${classRange(c)} · ${esc(subj(c.subject).name)}</div>`).join('')}
        ${tasks.map((t) => card(t, i++)).join('')}
        ${!tasks.length && !cls.length ? '<p class="muted" style="padding:0 4px 4px">Free day 🎈</p>' : ''}</section>`;
    }
    return html;
  }

  // Done-per-day for the last 7 days (today is the last bar)
  function weekDone() {
    const now = new Date(), days = [];
    for (let i = 6; i >= 0; i--) { const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - i); days.push({ d, key: dayKey(d), n: 0 }); }
    state.tasks.forEach((t) => {
      if (!isDone(t) || !t.completedAt) return;
      const x = days.find((y) => y.key === dayKey(new Date(t.completedAt)));
      if (x) x.n++;
    });
    return days;
  }

  function dashboard() {
    const now = new Date(), open = state.tasks.filter((t) => !isDone(t));
    const days = weekDone(), doneWeek = days.reduce((a, x) => a + x.n, 0), max = Math.max(1, ...days.map((x) => x.n));
    const overdue = open.filter((t) => dueOf(t) < now).length;
    const dueWeek = open.filter((t) => dueOf(t) >= now && dueOf(t) - now <= 7 * 24 * HOUR).length;
    const bars = days.map((x, i) => `<div class="col"><div class="bar-wrap"><span class="bar${x.n ? ' has' : ''}" style="--h:${Math.max(x.n / max, 0.06)};--i:${i}"></span></div>
      <b>${x.n || ''}</b><small>${x.d.toLocaleDateString('en-PH', { weekday: 'narrow' })}</small></div>`).join('');
    const load = state.subjects.map((s) => {
      const l = open.filter((t) => t.subject === s.id);
      return { s, n: l.length, mins: l.reduce((a, t) => a + (Number(t.estMin) || 0), 0) };
    });
    const maxN = Math.max(1, ...load.map((x) => x.n));
    const rows = load.map((x, i) => `<div class="wl" style="--c:var(--${x.s.color});--w:${Math.max(x.n / maxN, 0.03)};--i:${i}">
      <div class="wl-top"><b>${esc(x.s.name)}</b><span>${x.n} open${x.mins ? ` · ${fmtMins(x.mins)}` : ''}</span></div>
      <div class="wl-track"><span class="wl-fill"></span></div></div>`).join('');
    const upcoming = open.filter((t) => dueOf(t) >= now).sort(byDue).slice(0, 4);
    const heavy = heavyDays(now, 14).slice(0, 3);

    return `<div class="stats">
        <div class="stat"><b>${doneWeek}</b><span>Done this week</span></div>
        <div class="stat"><b>${dueWeek}</b><span>Due in 7 days</span></div>
        <div class="stat${overdue ? ' bad' : ''}"><b>${overdue}</b><span>Overdue</span></div></div>
      <div class="panel"><h2>Done this week</h2><div class="bars">${bars}</div></div>
      <div class="panel"><h2>Workload by subject</h2>${state.tasks.length ? rows : '<p class="muted">Add tasks to see your workload.</p>'}</div>
      ${heavy.length ? `<div class="banner"><span aria-hidden="true">⚠️</span><span><b>Heavy days coming:</b> ${heavy.map((x) => `${dayName(x.date)} (${x.count} task${x.count > 1 ? 's' : ''}${x.mins ? `, ${fmtMins(x.mins)}` : ''})`).join(' · ')}</span></div>` : ''}
      <div class="section-title"><h2>Upcoming deadlines</h2></div>
      ${upcoming.length ? upcoming.map((t, i) => card(t, i)).join('') : '<p class="muted">No upcoming deadlines. 🎈</p>'}`;
  }

  function viewSubjects() {
    const rows = state.subjects.map((s) => {
      const l = state.tasks.filter((t) => t.subject === s.id && !isDone(t));
      const mins = l.reduce((a, t) => a + (Number(t.estMin) || 0), 0);
      return `<button class="subj-row" style="--c:var(--${s.color})" data-act="subject" data-id="${s.id}">
        <span class="swatch"></span><span><b>${esc(s.name)}</b><small>${l.length} open task${l.length === 1 ? '' : 's'}${mins ? ` · ${fmtMins(mins)}` : ''}</small></span></button>`;
    }).join('');
    return `<div class="cal-head"><div><p class="eyebrow">Quarter ${settings.quarter}</p><h1>Progress</h1></div>
        <button class="round" data-act="settings" aria-label="Settings">${ICON.gear}</button></div>
      ${dashboard()}
      <div class="section-title"><h2>Subjects</h2></div>${rows}
      <button class="btn soft wide" data-act="addsubj">+ Add subject</button>
      <button class="btn soft wide" data-act="timetable">🗓 Class timetable</button>
      <p class="muted" style="margin-top:12px">Tap a subject to rename it, change its color or see its tasks.</p>`;
  }

  function viewAI() {
    return `<div class="cal-head"><div><p class="eyebrow" id="aiLeft">${aiLeftText()}</p><h1>AI Chat</h1></div>
        <button class="round" data-act="settings" aria-label="Settings">${ICON.gear}</button></div>
      <div id="chatLog">${chatHtml()}</div>`;
  }

  function render() {
    const v = $('#view');
    v.className = 'view' + (state.enter ? ' enter' : '') + (state.tab === 'ai' ? ' chat' : '');
    if (state.enter) v.scrollTop = 0;
    state.enter = false;
    v.innerHTML = state.loading ? skeleton()
      : { today: viewToday, calendar: viewCalendar, subjects: viewSubjects, ai: viewAI }[state.tab]();
    document.querySelectorAll('.tab').forEach((b) => (b.dataset.tab === state.tab ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current')));
    $('#aiFab').classList.toggle('hide', state.tab === 'ai');
    const isAI = state.tab === 'ai';
    $('#composer').hidden = !isAI; $('#fab').classList.toggle('hide', isAI);
    if (isAI && !state.loading) v.scrollTop = v.scrollHeight;
    const fg = $('#ringFg');
    if (fg) { // animate the ring from its old fill to the new one
      const rel = todayTasks();
      const pct = rel.length ? rel.filter(isDone).length / rel.length : 0;
      void fg.getBoundingClientRect();
      fg.style.strokeDashoffset = RING_C * (1 - pct);
      lastPct = pct;
    }
  }

  function setTab(t) { if (state.tab === t) return; state.tab = t; state.enter = true; vt(render); }

  /* ---------- 5. BOTTOM SHEETS ---------- */
  let sheet = null;      // { el, body, refresh }
  let form = null;       // the task being edited
  let subjDraft = null;  // the subject being edited

  function openSheet(title, bodyFn) {
    if (sheet) { sheet.el.remove(); sheet = null; history.replaceState({ sheet: 1 }, ''); }
    else history.pushState({ sheet: 1 }, '');
    const el = document.createElement('div');
    el.className = 'backdrop'; el.dataset.act = 'backdrop';
    el.innerHTML = `<div class="sheet" role="dialog" aria-modal="true"><div class="grab"></div>
      <div class="sheet-head"><h2>${esc(title)}</h2><button class="x" data-act="close" aria-label="Close">×</button></div>
      <div class="sheet-body"></div></div>`;
    document.body.appendChild(el);
    const body = $('.sheet-body', el);
    sheet = { el, body, refresh: () => { body.innerHTML = bodyFn(); } };
    sheet.refresh();
    requestAnimationFrame(() => requestAnimationFrame(() => el.classList.add('open')));
  }

  function removeSheet() {
    if (!sheet) return;
    const el = sheet.el; sheet = null; form = null; subjDraft = null; clsForm = null;
    el.classList.remove('open');
    setTimeout(() => el.remove(), 300);
  }
  function closeSheet() {
    if (!sheet) return;
    if (history.state && history.state.sheet) history.back(); else removeSheet();
  }
  window.addEventListener('popstate', removeSheet); // phone's Back button closes the sheet

  function toast(msg) {
    const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg; document.body.appendChild(t);
    requestAnimationFrame(() => t.classList.add('show'));
    setTimeout(() => { t.classList.remove('show'); setTimeout(() => t.remove(), 300); }, 1800);
  }

  // ---- Day sheet (calendar) ----
  const dayBody = (key) => {
    const [y, m, d] = key.split('-').map(Number);
    const cls = clsOnDay(new Date(y, m - 1, d).getDay());
    const list = state.tasks.filter((t) => dayKey(dueOf(t)) === key).sort(byDue);
    return (cls.length ? `<div class="section-title" style="margin-top:0"><h2>Classes</h2><span>${cls.length}</span></div>${cls.map((c) => classRowHtml(c, null, false)).join('')}<div class="section-title"><h2>Tasks</h2><span>${list.length}</span></div>` : '') +
      (list.length ? list.map((t) => card(t)).join('') : '<p class="muted" style="margin-bottom:12px">Nothing due this day. 🎈</p>') +
      `<button class="btn soft wide" data-act="addday" data-key="${key}">+ Add task for this day</button>`;
  };
  function openDaySheet(key) {
    const [y, m, d] = key.split('-').map(Number);
    openSheet(fmtDate(new Date(y, m - 1, d)), () => dayBody(key));
  }

  // ---- Subject sheet ----
  function openSubjectSheet(id) {
    subjDraft = clone(subj(id));
    openSheet('Edit subject', () => {
      const list = state.tasks.filter((t) => t.subject === id && !isDone(t)).sort(byDue);
      return `<div class="field"><label>Name</label><input class="inp" data-f="sname" value="${esc(subjDraft.name)}"></div>
        <div class="field"><label>Color</label><div class="opts">${COLORS.map((c) =>
          `<button class="opt${subjDraft.color === c ? ' on' : ''}" style="--c:var(--${c})" data-act="color" data-v="${c}" aria-label="Color"><i class="dot"></i></button>`).join('')}</div></div>
        <div class="row" style="gap:12px;margin-top:8px">${state.subjects.length > 1 ? `<button class="btn danger" data-act="delsubj" data-id="${id}">Delete</button>` : ''}<button class="btn primary" data-act="savesubj" data-id="${id}">Save</button></div>
        <div class="section-title"><h2>Open tasks</h2></div>
        ${list.length ? list.map((t) => card(t)).join('') : '<p class="muted">No open tasks for this subject.</p>'}`;
    });
  }

  // ---- Task form (add / edit) ----
  function newDraft(presetKey) {
    const tm = new Date(); tm.setDate(tm.getDate() + 1);
    const due = presetKey ? `${presetKey}T${pad(CONFIG.defaultDueHour)}:00`
      : `${dayKey(tm)}T${pad(CONFIG.defaultDueHour)}:00`;
    return { title: '', subject: state.subjects[0].id, type: 'Homework', due, status: 'Not started', priority: 'Medium',
      estMin: '', notes: '', linksText: '', subtasks: [], members: [] };
  }

  function openTaskSheet(id, presetKey) {
    const existing = id ? findTask(id) : null;
    if (existing) { form = { draft: clone(existing), existing }; form.draft.linksText = (existing.links || []).join('\n'); form.draft.subtasks = form.draft.subtasks || []; form.draft.members = form.draft.members || []; }
    else form = { draft: newDraft(presetKey), existing: null };
    openSheet(existing ? 'Edit task' : 'New task', formHtml);
  }

  const optBtns = (field, list, cur) => list.map((v) =>
    `<button type="button" class="opt${v === cur ? ' on' : ''}" data-act="chip" data-field="${field}" data-v="${esc(v)}">${esc(v)}</button>`).join('');

  function formHtml() {
    const d = form.draft;
    const subs = state.subjects.map((s) => `<button type="button" class="opt${s.id === d.subject ? ' on' : ''}" style="--c:var(--${s.color})"
      data-act="chip" data-field="subject" data-v="${s.id}"><i class="dot"></i>${esc(s.name)}</button>`).join('');
    let html = `<div class="field"><label>Title</label><input id="fTitle" class="inp" data-f="title" placeholder="e.g. Science project" value="${esc(d.title)}"></div>
      <div class="field"><label>Type</label><div class="opts">${optBtns('type', TYPES, d.type)}</div></div>
      <div class="field"><label>Subject</label><div class="opts">${subs}</div></div>
      <div class="field"><label>Due date &amp; time</label><input class="inp" type="datetime-local" data-f="due" value="${esc(d.due)}"></div>
      <div class="field"><label>Status</label><div class="opts">${optBtns('status', STATUSES, d.status)}</div></div>
      <div class="field"><label>Priority</label><div class="opts">${optBtns('priority', PRIORITIES, d.priority)}</div></div>
      <div class="field"><label>Estimated time (minutes)</label><input class="inp" type="number" inputmode="numeric" min="0" step="5" data-f="estMin" value="${esc(d.estMin)}" placeholder="e.g. 60"></div>`;

    if (SUBTASK_TYPES.includes(d.type)) {
      html += `<div class="field"><label>Checklist / steps</label>${d.subtasks.map((s, i) => `<div class="row">
        <button type="button" class="mini${s.done ? ' on' : ''}" data-act="togsub" data-i="${i}" aria-label="Toggle step"><span>${ICON.check}</span></button>
        <input class="inp" data-f="subtext" data-i="${i}" value="${esc(s.text)}" placeholder="Step">
        <button type="button" class="x" data-act="rmsub" data-i="${i}" aria-label="Remove step">×</button></div>`).join('')}
        <div class="row"><input id="newSub" class="inp" placeholder="Add a step…"><button type="button" class="btn soft" data-act="addsub">Add</button></div></div>`;
    }
    if (GROUP_TYPES.includes(d.type)) {
      html += `<div class="field"><label>Group members &amp; who does what</label>${d.members.map((m, i) => `<div class="row">
        <input class="inp" data-f="mem" data-k="name" data-i="${i}" value="${esc(m.name)}" placeholder="Name" style="flex:1">
        <input class="inp" data-f="mem" data-k="role" data-i="${i}" value="${esc(m.role)}" placeholder="Doing what?" style="flex:1.3">
        <button type="button" class="x" data-act="rmmem" data-i="${i}" aria-label="Remove member">×</button></div>`).join('')}
        <button type="button" class="btn soft wide" data-act="addmem">+ Add member</button></div>`;
    }
    html += `<div class="field"><label>Links (one per line)</label><textarea class="inp" data-f="linksText" placeholder="https://…">${esc(d.linksText)}</textarea></div>
      <div class="field"><label>Notes</label><textarea class="inp" data-f="notes" placeholder="Anything to remember">${esc(d.notes)}</textarea></div>
      <div class="sheet-foot">${form.existing ? '<button class="btn danger" data-act="delete">Delete</button>' : ''}<button class="btn primary" data-act="save">Save</button></div>`;
    return html;
  }

  function saveForm() {
    const d = form.draft;
    const titleEl = $('#fTitle');
    if (!d.title.trim()) { titleEl.classList.remove('err'); void titleEl.offsetWidth; titleEl.classList.add('err'); titleEl.focus(); return; }
    if (!d.due) { toast('Please pick a due date'); return; }
    const out = { ...d, title: d.title.trim(), estMin: Number(d.estMin) || 0,
      links: d.linksText.split('\n').map((s) => s.trim()).filter(Boolean),
      subtasks: d.subtasks.filter((s) => s.text.trim()), members: d.members.filter((m) => m.name.trim()) };
    delete out.linksText;
    if (isDone(out)) out.completedAt = (form.existing && form.existing.completedAt) || Date.now(); else delete out.completedAt;
    if (form.existing) Object.assign(form.existing, out);
    else state.tasks.push({ ...out, id: uid(), createdAt: Date.now() });
    persist(); closeSheet(); render(); toast('Saved ✓');
  }

  /* ---------- 5a. CLASS TIMETABLE ---------- */
  let ttDay = 1;      // weekday shown in the timetable sheet (1 = Monday)
  let clsForm = null; // the class being added/edited

  function openTimetable() {
    openSheet('Class timetable', () => {
      const tabs = [1, 2, 3, 4, 5, 6, 0].map((d) => `<button class="seg-b${ttDay === d ? ' on' : ''}" data-act="ttday" data-v="${d}">${DAYS[d]}</button>`).join('');
      const list = clsOnDay(ttDay);
      return `<div class="seg">${tabs}</div>
        ${list.length ? list.map((c) => classRowHtml(c, null, true)).join('') : '<p class="muted" style="margin-bottom:12px">No classes on this day.</p>'}
        <button class="btn primary wide" data-act="addclass">+ Add class</button>
        <p class="muted" style="margin-top:12px">Classes repeat every week. They show on Today and the Calendar, and the AI uses them to tell when you're free.</p>`;
    });
  }

  function openClassForm(id) {
    const ex = id ? state.classes.find((c) => c.id === id) : null;
    clsForm = ex ? { id, subject: ex.subject, days: [ex.day], start: ex.start, end: ex.end, room: ex.room || '' }
      : { subject: state.subjects[0].id, days: [ttDay], start: '08:00', end: '09:00', room: '' };
    openSheet(ex ? 'Edit class' : 'New class', () => `
      <div class="field"><label>Subject</label><div class="opts">${state.subjects.map((x) =>
        `<button type="button" class="opt${clsForm.subject === x.id ? ' on' : ''}" style="--c:var(--${x.color})" data-act="clsubj" data-v="${x.id}"><i class="dot"></i>${esc(x.name)}</button>`).join('')}</div></div>
      <div class="field"><label>${clsForm.id ? 'Day' : 'Days (tap all that apply)'}</label><div class="opts">${[1, 2, 3, 4, 5, 6, 0].map((d) =>
        `<button type="button" class="opt${clsForm.days.includes(d) ? ' on' : ''}" data-act="cldays" data-v="${d}">${DAYS[d]}</button>`).join('')}</div></div>
      <div class="field"><label>Time</label><div class="row"><input class="inp" type="time" data-f="clstart" value="${clsForm.start}"><span class="muted">to</span><input class="inp" type="time" data-f="clend" value="${clsForm.end}"></div></div>
      <div class="field"><label>Room (optional)</label><input class="inp" data-f="clroom" value="${esc(clsForm.room)}" placeholder="e.g. Room 204"></div>
      <div class="sheet-foot">${ex ? '<button class="btn danger" data-act="delclass">Delete</button>' : ''}<button class="btn soft" data-act="cancelclass">Back</button><button class="btn primary" data-act="saveclass">Save</button></div>`);
  }

  function saveClass() {
    const f = clsForm;
    if (!f.start || !f.end || f.end <= f.start) { toast('End time must be after the start time'); return; }
    if (f.id) {
      const c = state.classes.find((x) => x.id === f.id);
      if (c) Object.assign(c, { subject: f.subject, day: f.days[0], start: f.start, end: f.end, room: f.room.trim() });
    } else f.days.forEach((d) => state.classes.push({ id: uid(), subject: f.subject, day: d, start: f.start, end: f.end, room: f.room.trim() }));
    if (f.days[0] !== undefined) ttDay = f.days[0];
    persist(); toast('Class saved ✓'); openTimetable(); render();
  }

  /* ---------- 5b. REMINDERS, SETTINGS & BACKUP ----------
     Reminders are checked while the app is open (on start, every minute, and
     whenever you come back to it). A free app with no server cannot wake your
     phone while it is closed. */
  const REMINDERS = [
    { key: 'dayBefore', min: 24 * 60 },   // 1 day before
    { key: 'hoursBefore', min: 2 * 60 },  // 2 hours before
  ];

  function timeLeft(ms) {
    const m = Math.max(1, Math.round(ms / 60000));
    if (m < 60) return `${m} min`;
    const hrs = Math.round(m / 60);
    if (hrs < 48) return `${hrs} hour${hrs > 1 ? 's' : ''}`;
    return `${Math.round(hrs / 24)} days`;
  }

  async function sendNotice(title, body, tag) {
    if (!document.hidden) toast(`⏰ ${title}`);
    try {
      if (Notification.permission !== 'granted') return;
      const reg = await navigator.serviceWorker.getRegistration();
      if (reg) await reg.showNotification(title, { body, tag, icon: 'icon-192.png', badge: 'icon-192.png' });
    } catch { /* notifications not supported here */ }
  }

  function checkReminders() {
    if (!settings.notify || !('Notification' in window)) return;
    const now = Date.now(), hits = [];
    state.tasks.forEach((t) => {
      if (isDone(t) || now >= dueOf(t).getTime()) return;
      REMINDERS.forEach((r) => {
        const key = `${t.id}|${r.min}|${t.due}`;
        if (!settings[r.key] || fired[key]) return;
        if (now >= dueOf(t).getTime() - r.min * 60000) { fired[key] = now; hits.push({ t, r }); }
      });
    });
    Object.keys(fired).forEach((k) => { if (now - fired[k] > 60 * 864e5) delete fired[k]; }); // forget old ones
    if (!hits.length) return;
    store.save('sp.fired', fired);
    const best = new Map(); // one message per task (the most urgent one)
    hits.forEach((x) => { const c = best.get(x.t.id); if (!c || x.r.min < c.r.min) best.set(x.t.id, x); });
    const list = [...best.values()].sort((a, b) => dueOf(a.t) - dueOf(b.t));
    if (list.length > 3) sendNotice(`${list.length} deadlines coming up`, `${list.slice(0, 3).map((x) => x.t.title).join(', ')}…`, 'summary');
    else list.forEach(({ t }) => sendNotice(t.title, `Due in ${timeLeft(dueOf(t) - now)} · ${dueLabel(dueOf(t))}`, `task-${t.id}`));
  }

  const toggleRow = (k, label) => `<button class="tog" role="switch" aria-checked="${!!settings[k]}" data-act="tog" data-k="${k}"><span>${label}</span><i class="sw"><b></b></i></button>`;

  function openSettings() {
    openSheet('Settings', () => `
      <div class="field"><label>Current quarter</label><div class="opts">${[1, 2, 3].map((q) =>
        `<button class="opt${settings.quarter === q ? ' on' : ''}" data-act="setq" data-v="${q}">Quarter ${q}</button>`).join('')}</div></div>
      <div class="field"><label>Theme</label><div class="opts">${[['auto', 'Auto'], ['light', 'Light'], ['dark', 'Dark']].map(([k, l]) =>
        `<button class="opt${settings.theme === k ? ' on' : ''}" data-act="theme" data-v="${k}">${l}</button>`).join('')}</div></div>
      <div class="field"><label>Class timetable</label><button class="btn soft wide" style="margin-top:0" data-act="timetable">Edit weekly classes</button></div>
      <div class="field"><label>Reminders</label>
        ${toggleRow('notify', 'Notify me before deadlines')}
        ${toggleRow('dayBefore', '1 day before')}
        ${toggleRow('hoursBefore', '2 hours before')}
        <p class="muted" style="margin-top:8px">Reminders show up while the app is open or in the background. A free app can't wake a fully closed phone, so open the planner now and then.</p></div>
      <div class="field"><label>AI assistant</label>
        <input class="inp" data-f="aiurl" type="url" inputmode="url" autocapitalize="off" placeholder="https://study-planner-ai.yourname.workers.dev" value="${esc(settings.aiUrl || '')}">
        <button class="btn soft wide" data-act="aitest">Test connection</button>
        <p class="muted" style="margin-top:8px">${esc(aiLeftText())}. The AI runs through your own free Cloudflare Worker, so your Google key never sits in this app.</p></div>
      <div class="field"><label>Backup</label>
        <button class="btn soft wide" data-act="export">Download backup</button>
        <button class="btn soft wide" data-act="import">Restore from backup</button>
        <input type="file" id="importFile" accept="application/json,.json" hidden>
        <p class="muted" style="margin-top:8px">Your data lives only in this browser. Download a backup now and then, especially before clearing browser data.</p></div>`);
  }

  async function toggleSetting(k) {
    if (k === 'notify' && !settings.notify) {
      if (!('Notification' in window)) { toast("This browser can't show notifications"); return; }
      let p = Notification.permission;
      if (p === 'default') p = await Notification.requestPermission();
      if (p !== 'granted') { toast('Notifications are blocked. Allow them in Chrome site settings.'); return; }
      settings.notify = true; saveSettings(); checkReminders();
    } else { settings[k] = !settings[k]; saveSettings(); }
    if (sheet) sheet.refresh();
  }

  function exportBackup() {
    const data = { app: 'study-planner', version: 2, exportedAt: new Date().toISOString(), tasks: state.tasks, subjects: state.subjects, classes: state.classes, settings };
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' }));
    a.download = `study-planner-backup-${dayKey(new Date())}.json`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000);
    toast('Backup downloaded ✓');
  }

  document.addEventListener('change', (e) => {
    if (e.target.id !== 'importFile' || !e.target.files[0]) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const data = JSON.parse(reader.result);
        if (!Array.isArray(data.tasks) || !Array.isArray(data.subjects)) throw new Error('bad');
        const tasks = data.tasks.filter((t) => t && t.id && t.title && t.due && !isNaN(new Date(t.due)));
        const subjects = data.subjects.filter((x) => x && x.id && x.name);
        if (!subjects.length) throw new Error('bad');
        if (!confirm(`Replace everything on this phone with the backup (${tasks.length} tasks)?`)) return;
        state.tasks = tasks; state.subjects = subjects;
        state.classes = (Array.isArray(data.classes) ? data.classes : []).filter((c) => c && c.id && /^\d{2}:\d{2}$/.test(c.start) && /^\d{2}:\d{2}$/.test(c.end) && c.day >= 0 && c.day <= 6);
        if (data.settings && [1, 2, 3].includes(data.settings.quarter)) settings.quarter = data.settings.quarter;
        fired = {}; store.save('sp.fired', fired); saveSettings(); persist(); closeSheet(); render(); toast('Backup restored ✓');
      } catch { toast("That file isn't a valid backup"); }
    };
    reader.readAsText(e.target.files[0]);
  });

  /* ---------- 5c. AI ASSISTANT ----------
     The app sends your question + a small snapshot of upcoming tasks (no notes, no links)
     to YOUR Cloudflare Worker, which adds your secret Gemini key and asks Gemini.
     Gemini can ask the app to look things up or SUGGEST changes. Nothing is changed
     until you tap Approve. The conversation lives only in memory (gone when you close the app). */
  const chat = { msgs: [], contents: [], busy: false, id: 1 };
  const CHIPS = ["What's due this week?", 'Plan my night', 'What should I do first tonight?', 'Am I free this weekend?'];
  const AI_MSG = {
    setup: "AI isn't connected yet. Tap the settings button (top right), paste your Worker link under AI assistant, then try again. 🔌",
    offline: "I need the internet to think 📶. Your tasks and calendar still work offline. Try again when you're back online.",
    limit: `That's my ${CONFIG.aiDailyLimit} messages for today 🌙 The limit keeps this free. I'll be back tomorrow!`,
    quota: "I've hit Gemini's free quota for now 😅 Try again in a few minutes, or tomorrow. Everything else in the app works as usual.",
    daily: "The server's daily safety limit was reached. Try again tomorrow.",
    origin: "The server doesn't recognise this app's address. Check ALLOWED_ORIGIN in Cloudflare.",
    nokey: 'The server has no Gemini key yet. Add GEMINI_API_KEY in Cloudflare.',
    net: "I couldn't reach the server. Check the Worker link in Settings (use Test connection).",
    other: 'Something went wrong while thinking. Please try again in a moment.',
  };

  const aiUrl = () => (settings.aiUrl || CONFIG.aiUrl || '').trim().replace(/\/+$/, '');
  const aiUsed = () => (settings.aiDay === dayKey(new Date()) ? settings.aiCount : 0);
  function aiLeftText() { return `${Math.max(0, CONFIG.aiDailyLimit - aiUsed())} of ${CONFIG.aiDailyLimit} messages left today`; }

  // ---- what the AI is allowed to do (tool list sent to Gemini) ----
  const S = (description, extra = {}) => ({ type: 'STRING', description, ...extra });
  const AI_TOOLS = [
    { name: 'list_tasks', description: 'Look up tasks that are NOT in the snapshot: finished tasks, far-future dates, one subject, or a keyword. Returns compact tasks (no notes).',
      parameters: { type: 'OBJECT', properties: {
        status: S('open (default), done or all', { enum: ['open', 'done', 'all'] }),
        from: S('Earliest due date, YYYY-MM-DD'), to: S('Latest due date, YYYY-MM-DD, inclusive'),
        subject: S('Subject name'), query: S('Word to look for in the title') } } },
    { name: 'add_task', description: 'SUGGEST a new task. The student must approve it before it is saved.',
      parameters: { type: 'OBJECT', properties: {
        title: S('Short task title'), due: S('Local time, YYYY-MM-DDTHH:MM'), subject: S('Subject name'),
        type: S('Task type', { enum: TYPES }), priority: S('Priority', { enum: PRIORITIES }),
        est_minutes: { type: 'INTEGER', description: 'Estimated minutes' }, notes: S('Optional note'),
        steps: { type: 'ARRAY', items: { type: 'STRING' }, description: 'Optional checklist steps' } }, required: ['title', 'due'] } },
    { name: 'edit_task', description: 'SUGGEST changes to an existing task (use its id). Needs approval.',
      parameters: { type: 'OBJECT', properties: {
        id: S('Task id'), title: S('New title'), due: S('New due, YYYY-MM-DDTHH:MM'), subject: S('Subject name'),
        type: S('Task type', { enum: TYPES }), priority: S('Priority', { enum: PRIORITIES }),
        status: S('Status', { enum: STATUSES }), est_minutes: { type: 'INTEGER', description: 'Estimated minutes' }, notes: S('Note') }, required: ['id'] } },
    { name: 'complete_task', description: 'SUGGEST marking a task as done (use its id). Needs approval.',
      parameters: { type: 'OBJECT', properties: { id: S('Task id') }, required: ['id'] } },
    { name: 'delete_task', description: 'SUGGEST deleting a task (use its id). Only when the student clearly asked. Needs explicit confirmation.',
      parameters: { type: 'OBJECT', properties: { id: S('Task id') }, required: ['id'] } },
  ];

  // ---- the small snapshot of tasks sent with every request ----
  function snapshot() {
    const now = new Date(), end = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 15);
    const wd = (d) => d.toLocaleDateString('en-US', { weekday: 'short' });
    const rel = state.tasks.filter((t) => !isDone(t) && dueOf(t) < end).sort(byDue);
    const lines = rel.slice(0, 30).map((t) => {
      const d = dueOf(t);
      return `${t.id} | ${t.title} | ${subj(t.subject).name} | ${t.type} | ${wd(d)} ${t.due.replace('T', ' ')}${d < now ? ' OVERDUE' : ''} | ${t.status} | ${t.priority} | ${Number(t.estMin) || 0}min`;
    });
    const days = [];
    for (let i = 0; i < 14; i++) {
      const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() + i), k = dayKey(d);
      const l = state.tasks.filter((t) => !isDone(t) && dayKey(dueOf(t)) === k);
      const mins = l.reduce((a, t) => a + (Number(t.estMin) || 0), 0);
      const heavy = l.length >= CONFIG.heavyDayCount || mins >= CONFIG.heavyDayMin;
      days.push(`${wd(d)} ${k}: ${l.length ? `${l.length} due, ${mins} min${heavy ? ' HEAVY' : ''}` : 'nothing due'}`);
    }
    const tt = [1, 2, 3, 4, 5, 6, 0].map((d) => { const l = clsOnDay(d); return l.length ? `${DAYS[d]}: ${l.map((c) => `${c.start}-${c.end} ${subj(c.subject).name}`).join(', ')}` : ''; }).filter(Boolean);
    return `OPEN TASKS due within 15 days or overdue (id | title | subject | type | due | status | priority | estimate)${rel.length > 30 ? ` [first 30 of ${rel.length}]` : ''}:\n${lines.join('\n') || '(none)'}\n\nLOAD PER DAY (next 14 days):\n${days.join('\n')}\n\nWEEKLY CLASS TIMETABLE (repeats every week):\n${tt.join('\n') || '(not entered)'}`;
  }

  function systemPrompt() {
    const now = new Date(), tz = Intl.DateTimeFormat().resolvedOptions().timeZone || 'local time';
    return `You are the built-in study assistant of a Senior High School student's personal planner app (Philippines, quarter ${settings.quarter} of 3). Be warm, brief and practical. Use short bullet points ("- "), plain text, **bold** sparingly, no tables or headings. Reply in the student's language (English, Filipino or Taglish).
Now: ${now.toLocaleString('en-US', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric', hour: 'numeric', minute: '2-digit' })} (${tz}); ISO ${toInput(now)}.
Subjects: ${state.subjects.map((x) => x.name).join('; ')}.
Task types: ${TYPES.join(', ')}.

RULES
1. Answer from the SNAPSHOT below. For tasks outside it (done tasks, far dates, a keyword) call list_tasks. Never invent tasks or ids.
2. You can only SUGGEST changes. add_task, edit_task, complete_task and delete_task create a suggestion card the student approves or skips. Afterwards say "I suggested..." and never claim it is done. Call delete_task only when the student clearly asked to delete.
3. Write due dates as local time YYYY-MM-DDTHH:MM and work out "tomorrow", "next Friday" etc. from Now. If no time is given use 17:00. Mention the exact date you chose so the student can check it.
4. A day is HEAVY at ${CONFIG.heavyDayCount}+ tasks or ${CONFIG.heavyDayMin}+ minutes. Warn about heavy days when relevant and suggest moving work to lighter days.
5. Study plans: split a big task into steps on the days before its deadline, 30-90 minutes each, preferably on lighter days around 19:00, finishing the day before the deadline. Suggest each step with add_task (max 8 per reply) and summarise the plan in text.
6. "What should I do first?": rank by due time, priority and effort and give 2-4 items with a one-line reason.
7. Use the WEEKLY CLASS TIMETABLE to judge free time (classes block those hours; evenings are usually free). If it says (not entered), say you only know deadlines and estimates.
8. You only see title, subject, type, due, status, priority and estimate (no notes or attachments). Stay on schoolwork and planning.

SNAPSHOT
${snapshot()}`;
  }

  // ---- tool helpers ----
  const compactTask = (t) => ({ id: t.id, title: t.title, subject: subj(t.subject).name, type: t.type, due: t.due, status: t.status, priority: t.priority, est_minutes: Number(t.estMin) || 0 });
  function findSubject(v) {
    const q = String(v || '').trim().toLowerCase(); if (!q) return null;
    return state.subjects.find((x) => x.id === v) || state.subjects.find((x) => x.name.toLowerCase() === q) ||
      state.subjects.find((x) => x.name.toLowerCase().includes(q) || q.includes(x.name.toLowerCase())) || null;
  }
  function parseDue(v) {
    let x = String(v || '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(x)) x += `T${pad(CONFIG.defaultDueHour)}:00`;
    if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(x) || isNaN(new Date(x))) return null;
    return x;
  }
  const num = (v) => Math.max(0, Math.min(1440, Math.round(Number(v) || 0)));
  const FIELD = { title: 'Title', subject: 'Subject', type: 'Type', due: 'Due', status: 'Status', priority: 'Priority', estMin: 'Estimate', notes: 'Notes' };
  const showVal = (k, v) => (k === 'due' ? dueLabel(new Date(v)) : k === 'subject' ? subj(v).name : k === 'estMin' ? (v ? fmtMins(v) : 'none') : k === 'notes' ? (v ? 'updated' : 'cleared') : String(v));
  const PENDING = 'Suggestion shown to the student; waiting for their approval. Do not say it is done yet.';

  function runTool(name, a, turn) {
    a = a || {};
    const propose = (p) => {
      if (turn.proposals.length >= 10) return { error: 'Too many suggestions in one reply (max 10).' };
      turn.proposals.push({ id: `p${chat.id++}`, status: 'pending', ...p });
      return { status: 'suggested', note: PENDING };
    };
    if (name === 'list_tasks') {
      let l = state.tasks.slice();
      const st = a.status || 'open';
      if (st === 'open') l = l.filter((t) => !isDone(t)); else if (st === 'done') l = l.filter(isDone);
      if (a.from) l = l.filter((t) => t.due.slice(0, 10) >= String(a.from));
      if (a.to) l = l.filter((t) => t.due.slice(0, 10) <= String(a.to));
      if (a.subject) { const sj = findSubject(a.subject); if (!sj) return { error: `Unknown subject. Valid: ${state.subjects.map((x) => x.name).join('; ')}` }; l = l.filter((t) => t.subject === sj.id); }
      if (a.query) l = l.filter((t) => t.title.toLowerCase().includes(String(a.query).toLowerCase()));
      l.sort(byDue);
      return { total: l.length, tasks: l.slice(0, 30).map(compactTask) };
    }
    if (name === 'add_task') {
      const title = String(a.title || '').trim().slice(0, 120); if (!title) return { error: 'title is required' };
      const due = parseDue(a.due); if (!due) return { error: 'due must look like 2026-12-18T15:00' };
      let subject = '';
      if (a.subject) { const sj = findSubject(a.subject); if (!sj) return { error: `Unknown subject. Valid: ${state.subjects.map((x) => x.name).join('; ')}` }; subject = sj.id; }
      return propose({ kind: 'add', title, data: { title, due, subject, type: TYPES.includes(a.type) ? a.type : 'Homework',
        priority: PRIORITIES.includes(a.priority) ? a.priority : 'Medium', estMin: num(a.est_minutes), notes: String(a.notes || '').slice(0, 500),
        subtasks: (Array.isArray(a.steps) ? a.steps : []).slice(0, 12).map((x) => ({ text: String(x).slice(0, 120), done: false })) } });
    }
    const t = findTask(String(a.id || ''));
    if (!t) return { error: 'Unknown task id. Use an id from the snapshot or list_tasks.' };
    if (name === 'edit_task') {
      const c = {};
      if (a.title && String(a.title).trim() !== t.title) c.title = String(a.title).trim().slice(0, 120);
      if (a.due !== undefined) { const d = parseDue(a.due); if (!d) return { error: 'due must look like 2026-12-18T15:00' }; if (d !== t.due) c.due = d; }
      if (a.subject) { const sj = findSubject(a.subject); if (!sj) return { error: `Unknown subject. Valid: ${state.subjects.map((x) => x.name).join('; ')}` }; if (sj.id !== t.subject) c.subject = sj.id; }
      if (TYPES.includes(a.type) && a.type !== t.type) c.type = a.type;
      if (PRIORITIES.includes(a.priority) && a.priority !== t.priority) c.priority = a.priority;
      if (STATUSES.includes(a.status) && a.status !== t.status) c.status = a.status;
      if (a.est_minutes !== undefined && num(a.est_minutes) !== (Number(t.estMin) || 0)) c.estMin = num(a.est_minutes);
      if (a.notes !== undefined && String(a.notes).slice(0, 500) !== (t.notes || '')) c.notes = String(a.notes).slice(0, 500);
      if (!Object.keys(c).length) return { error: 'No valid changes.' };
      const before = {}; Object.keys(c).forEach((k) => { before[k] = t[k]; });
      return propose({ kind: 'edit', taskId: t.id, title: t.title, changes: c, before });
    }
    if (name === 'complete_task') return isDone(t) ? { status: 'already done' } : propose({ kind: 'complete', taskId: t.id, title: t.title });
    if (name === 'delete_task') return propose({ kind: 'delete', taskId: t.id, title: t.title });
    return { error: 'Unknown tool.' };
  }

  function applyProposal(p) {
    if (p.kind === 'add') {
      state.tasks.push({ ...p.data, id: uid(), status: 'Not started', links: [], members: [], createdAt: Date.now() });
    } else {
      const t = findTask(p.taskId); if (!t) { p.status = 'failed'; return; }
      if (p.kind === 'edit') {
        Object.assign(t, p.changes);
        if (p.changes.status) { if (isDone(t)) t.completedAt = t.completedAt || Date.now(); else delete t.completedAt; }
      } else if (p.kind === 'complete') { t.status = 'Done'; t.completedAt = Date.now(); }
      else if (p.kind === 'delete') state.tasks = state.tasks.filter((x) => x.id !== t.id);
    }
    p.status = 'approved'; persist();
  }

  function resolveProposal(mid, pid, ok) {
    const m = chat.msgs.find((x) => String(x.id) === String(mid)); if (!m) return;
    const list = pid === 'all' ? m.proposals.filter((p) => p.status === 'pending' && p.kind !== 'delete') : m.proposals.filter((p) => p.id === pid && p.status === 'pending');
    list.forEach((p) => { if (ok) applyProposal(p); else p.status = 'skipped'; });
    renderChat(); if (ok && list.length) toast(list.length > 1 ? `${list.length} changes saved ✓` : 'Saved ✓');
  }

  // ---- calling the Worker ----
  async function callAI(contents) {
    const ctrl = new AbortController(), timer = setTimeout(() => ctrl.abort(), 45000);
    try {
      const r = await fetch(aiUrl(), { method: 'POST', headers: { 'Content-Type': 'application/json' }, signal: ctrl.signal,
        body: JSON.stringify({ systemInstruction: { parts: [{ text: systemPrompt() }] }, tools: [{ functionDeclarations: AI_TOOLS }], contents }) });
      let data = {}; try { data = await r.json(); } catch { /* not JSON */ }
      if (!r.ok) { const e = new Error('ai'); e.code = data.error || 'other'; throw e; }
      return data;
    } finally { clearTimeout(timer); }
  }

  // Keep only the most recent part of the conversation (starts at a real user message)
  function trimContents() {
    const c = chat.contents; if (c.length <= 24) return;
    let i = c.length - 24;
    while (i < c.length && !(c[i].role === 'user' && c[i].parts.some((p) => p.text))) i++;
    chat.contents = c.slice(i);
  }

  function pushAI(text, proposals = []) { chat.msgs.push({ id: chat.id++, role: 'ai', text, proposals, fresh: true }); }

  async function sendChat(text) {
    text = String(text || '').trim();
    if (!text || chat.busy) return;
    chat.msgs.push({ id: chat.id++, role: 'me', text, fresh: true });
    const fail = (k) => { pushAI(AI_MSG[k]); renderChat(); };
    if (!aiUrl()) return fail('setup');
    if (!navigator.onLine) return fail('offline');
    if (aiUsed() >= CONFIG.aiDailyLimit) return fail('limit');
    settings.aiDay = dayKey(new Date()); settings.aiCount = aiUsed() + 1; saveSettings();

    const mark = chat.contents.length, turn = { proposals: [] };
    chat.contents.push({ role: 'user', parts: [{ text }] });
    trimContents();
    chat.busy = true; renderChat();
    let reply = '';
    try {
      for (let step = 0; step < 5; step++) {
        const data = await callAI(chat.contents);
        const parts = (data.content && data.content.parts) || [];
        chat.contents.push({ role: 'model', parts }); // kept exactly as Gemini sent it
        const calls = parts.filter((p) => p.functionCall);
        reply = parts.filter((p) => p.text && !p.thought).map((p) => p.text).join('').trim() || reply;
        if (!calls.length) { if (!reply) reply = data.blocked ? "I can't help with that one. Try asking another way." : "Hmm, I couldn't come up with an answer. Try rephrasing?"; break; }
        chat.contents.push({ role: 'user', parts: calls.map((c) => ({ functionResponse: { id: c.functionCall.id, name: c.functionCall.name, response: runTool(c.functionCall.name, c.functionCall.args, turn) } })) });
        if (step === 4) reply = reply || 'That took too many steps. Try a simpler question?';
      }
      if (!reply && turn.proposals.length) reply = 'Here is what I suggest:';
      pushAI(reply, turn.proposals);
    } catch (e) {
      chat.contents.length = mark; // forget the failed question so the next one starts clean
      pushAI(AI_MSG[e.code] || (e.name === 'AbortError' ? AI_MSG.net : e instanceof TypeError ? AI_MSG.net : AI_MSG.other));
    } finally { chat.busy = false; renderChat(); }
  }

  // ---- drawing the chat ----
  function mdLite(text) {
    let out = '', list = false;
    esc(text).split('\n').forEach((ln) => {
      const m = ln.match(/^\s*[-*•]\s+(.*)$/);
      if (m) { if (!list) { out += '<ul>'; list = true; } out += `<li>${m[1]}</li>`; }
      else { if (list) { out += '</ul>'; list = false; } if (ln.trim()) out += `<p>${ln}</p>`; }
    });
    return (out + (list ? '</ul>' : '')).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
  }

  function proposalHtml(m, p) {
    const label = { add: 'Suggested: add task', edit: 'Suggested: change task', complete: 'Suggested: mark done', delete: 'Suggested: delete task' }[p.kind];
    const lines = [];
    if (p.kind === 'add') {
      const d = p.data;
      lines.push([dueLabel(new Date(d.due)), d.subject ? subj(d.subject).name : '', d.type, d.estMin ? fmtMins(d.estMin) : ''].filter(Boolean).join(' · '));
      if (d.subtasks.length) lines.push(`${d.subtasks.length} checklist step${d.subtasks.length > 1 ? 's' : ''}`);
    } else if (p.kind === 'edit') Object.keys(p.changes).forEach((k) => lines.push(`${FIELD[k]}: ${showVal(k, p.before[k])} → ${showVal(k, p.changes[k])}`));
    const doneTxt = { add: '✓ Added', edit: '✓ Updated', complete: '✓ Marked done', delete: '✓ Deleted' }[p.kind], del = p.kind === 'delete';
    const foot = p.status === 'pending'
      ? `<div class="acts"><button class="btn ${del ? 'danger' : 'primary'}" data-act="approve" data-m="${m.id}" data-p="${p.id}">${del ? 'Yes, delete' : 'Approve'}</button><button class="btn soft" data-act="skip" data-m="${m.id}" data-p="${p.id}">Skip</button></div>`
      : p.status === 'approved' ? `<p class="state">${doneTxt}</p>` : p.status === 'failed' ? '<p class="state no">Couldn\'t apply (task not found)</p>' : '<p class="state no">Skipped</p>';
    return `<div class="prop${del ? ' del' : ''}"><small class="k">${label}</small><b>${esc(p.title)}</b>${lines.map((l) => `<div class="pl">${esc(l)}</div>`).join('')}${foot}</div>`;
  }

  function chatHtml() {
    let h = chat.msgs.length ? '' : '<div class="bubble ai">Hi! I can see your tasks and deadlines. Ask me what\'s due, what to do first, or to plan a project. I\'ll always ask before changing anything. 🤖</div>';
    chat.msgs.forEach((m) => {
      const pop = m.fresh ? ' pop' : ''; m.fresh = false;
      if (m.role === 'me') { h += `<div class="bubble me${pop}">${esc(m.text)}</div>`; return; }
      const n = (m.proposals || []).filter((p) => p.status === 'pending' && p.kind !== 'delete').length;
      h += `<div class="bubble ai${pop}">${mdLite(m.text)}${(m.proposals || []).map((p) => proposalHtml(m, p)).join('')}${n > 1 ? `<button class="btn soft wide" data-act="approveall" data-m="${m.id}">Approve all (${n})</button>` : ''}</div>`;
    });
    h += chat.busy ? '<div class="bubble ai typing pop" aria-label="Assistant is typing"><i></i><i></i><i></i></div>'
      : `<div class="chips-row">${CHIPS.map((q) => `<button class="qchip" data-act="ask" data-q="${esc(q)}">${esc(q)}</button>`).join('')}</div>`;
    return h;
  }

  function renderChat() {
    const log = $('#chatLog'); if (!log) return; // not on the chat screen right now
    log.innerHTML = chatHtml();
    const left = $('#aiLeft'); if (left) left.textContent = aiLeftText();
    const send = $('#composer .send'); if (send) send.disabled = chat.busy;
    const v = $('#view'); v.scrollTop = v.scrollHeight;
  }

  async function testAI() {
    if (!aiUrl()) { toast('Paste your Worker link first'); return; }
    try {
      const d = await (await fetch(aiUrl())).json();
      toast(d.ok ? (d.hasKey ? 'Connected ✓' : 'Connected, but no Gemini key yet') : 'Unexpected reply');
    } catch { toast("Couldn't reach it. Check the link."); }
  }

  $('#composer').addEventListener('submit', (e) => {
    e.preventDefault();
    const i = $('#chatInput'), t = i.value;
    if (!t.trim() || chat.busy) return;
    i.value = ''; sendChat(t);
  });

  /* ---------- 6. CLICKS & TYPING ---------- */
  function onCheck(btn, id) {
    const t = findTask(id); if (!t) return;
    const cardEl = btn.closest('.card');
    if (!isDone(t) && !sheet) {
      // Play: tick animation -> slide card out -> update list and ring
      btn.classList.add('on');
      if (navigator.vibrate) navigator.vibrate(12); // tiny buzz
      setTimeout(() => cardEl.classList.add('leaving'), 180);
      setTimeout(() => { toggleDone(id); render(); }, 180 + CONFIG.leaveMs);
    } else {
      toggleDone(id); render(); if (sheet) sheet.refresh();
    }
  }

  document.addEventListener('click', (e) => {
    const el = e.target.closest('[data-act]'); if (!el) return;
    const a = el.dataset.act, id = el.dataset.id, d = form && form.draft;
    if (a === 'backdrop' && e.target !== el) return;
    switch (a) {
      case 'tab': setTab(el.dataset.tab); break;
      case 'ai': setTab('ai'); break;
      case 'add': openTaskSheet(null, state.tab === 'calendar' ? null : null); break;
      case 'addday': openTaskSheet(null, el.dataset.key); break;
      case 'open': openTaskSheet(id); break;
      case 'check': onCheck(el, id); break;
      case 'prev': shiftCal(-1); break;
      case 'next': shiftCal(1); break;
      case 'day': openDaySheet(el.dataset.key); break;
      case 'subject': openSubjectSheet(id); break;
      case 'sample': loadSample(); break;
      case 'close': case 'backdrop': closeSheet(); break;
      case 'ask': sendChat(el.dataset.q); break;
      case 'approve': resolveProposal(el.dataset.m, el.dataset.p, true); break;
      case 'skip': resolveProposal(el.dataset.m, el.dataset.p, false); break;
      case 'approveall': resolveProposal(el.dataset.m, 'all', true); break;
      case 'aitest': testAI(); break;
      case 'filter': state.filter = el.dataset.v; state.enter = true; vt(render); break;
      case 'theme': settings.theme = el.dataset.v; saveSettings(); applyTheme(settings.theme, true); if (sheet) sheet.refresh(); break;
      case 'timetable': openTimetable(); break;
      case 'ttday': ttDay = +el.dataset.v; if (sheet) sheet.refresh(); break;
      case 'addclass': openClassForm(null); break;
      case 'editclass': openClassForm(id); break;
      case 'clsubj': if (clsForm) { clsForm.subject = el.dataset.v; sheet.refresh(); } break;
      case 'cldays': if (clsForm) {
        const v = +el.dataset.v;
        if (clsForm.id) clsForm.days = [v];
        else { clsForm.days = clsForm.days.includes(v) ? clsForm.days.filter((x) => x !== v) : [...clsForm.days, v]; if (!clsForm.days.length) clsForm.days = [v]; }
        sheet.refresh();
      } break;
      case 'saveclass': if (clsForm) saveClass(); break;
      case 'cancelclass': openTimetable(); break;
      case 'delclass':
        if (clsForm && clsForm.id && confirm('Delete this class?')) {
          state.classes = state.classes.filter((c) => c.id !== clsForm.id); persist(); toast('Class deleted'); openTimetable(); render();
        } break;
      case 'calview': {
        const v = el.dataset.v, nowD = new Date();
        if (v === 'week') state.weekStart = weekStartOf(state.month.getFullYear() === nowD.getFullYear() && state.month.getMonth() === nowD.getMonth() ? nowD : state.month);
        else if (state.weekStart) state.month = new Date(state.weekStart.getFullYear(), state.weekStart.getMonth(), 1);
        state.calView = v; state.enter = true; vt(render);
      } break;
      case 'settings': openSettings(); break;
      case 'setq': settings.quarter = +el.dataset.v; saveSettings(); render(); if (sheet) sheet.refresh(); break;
      case 'tog': toggleSetting(el.dataset.k); break;
      case 'export': exportBackup(); break;
      case 'import': { const f = $('#importFile'); if (f) f.click(); } break;
      case 'addsubj': {
        const n = { id: uid(), name: 'New subject', color: COLORS[state.subjects.length % COLORS.length] };
        state.subjects.push(n); persist(); render(); openSubjectSheet(n.id);
      } break;
      case 'delsubj':
        if (state.subjects.length > 1 && confirm('Delete this subject? Its tasks stay, but show as "No subject".')) {
          state.subjects = state.subjects.filter((x) => x.id !== id); persist(); closeSheet(); render(); toast('Subject deleted');
        } break;
      // --- task form ---
      case 'chip': if (d) { d[el.dataset.field] = el.dataset.v; sheet.refresh(); } break;
      case 'togsub': if (d) { const s = d.subtasks[+el.dataset.i]; s.done = !s.done; sheet.refresh(); } break;
      case 'rmsub': if (d) { d.subtasks.splice(+el.dataset.i, 1); sheet.refresh(); } break;
      case 'addsub': if (d) addSubtask(); break;
      case 'addmem': if (d) { d.members.push({ name: '', role: '' }); sheet.refresh(); } break;
      case 'rmmem': if (d) { d.members.splice(+el.dataset.i, 1); sheet.refresh(); } break;
      case 'save': if (d) saveForm(); break;
      case 'delete':
        if (form && form.existing && confirm('Delete this task? This cannot be undone.')) {
          state.tasks = state.tasks.filter((t) => t.id !== form.existing.id); persist(); closeSheet(); render(); toast('Task deleted');
        } break;
      // --- subject sheet ---
      case 'color': if (subjDraft) { subjDraft.color = el.dataset.v; sheet.refresh(); } break;
      case 'savesubj': if (subjDraft) {
        const s = subj(id); s.name = subjDraft.name.trim() || s.name; s.color = subjDraft.color;
        persist(); closeSheet(); render(); toast('Subject saved ✓');
      } break;
    }
  });

  function addSubtask() {
    const inp = $('#newSub'); const text = inp ? inp.value.trim() : '';
    if (!text) { if (inp) inp.focus(); return; }
    form.draft.subtasks.push({ text, done: false }); sheet.refresh(); const n = $('#newSub'); if (n) n.focus();
  }

  // Typing in form boxes updates the draft right away
  document.addEventListener('input', (e) => {
    const t = e.target, f = t.dataset && t.dataset.f; if (!f) return;
    if (f === 'aiurl') { settings.aiUrl = t.value.trim(); saveSettings(); return; }
    if (clsForm && (f === 'clstart' || f === 'clend' || f === 'clroom')) { clsForm[{ clstart: 'start', clend: 'end', clroom: 'room' }[f]] = t.value; return; }
    if (f === 'sname' && subjDraft) subjDraft.name = t.value;
    else if (form) {
      if (f === 'subtext') form.draft.subtasks[+t.dataset.i].text = t.value;
      else if (f === 'mem') form.draft.members[+t.dataset.i][t.dataset.k] = t.value;
      else form.draft[f] = t.value;
    }
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && e.target.id === 'newSub') { e.preventDefault(); addSubtask(); }
    if (e.key === 'Escape' && sheet) closeSheet();
  });

  /* ---------- 7. START ---------- */
  applyTheme(settings.theme, false);
  render(); // shows the grey loading boxes first
  setTimeout(() => { state.loading = false; state.enter = true; render(); checkReminders(); }, CONFIG.skeletonMs);

  // Keep "overdue / due within 24h" colors fresh
  const refreshIfIdle = () => { checkReminders(); if (!sheet && !state.loading && state.tab !== 'ai') render(); };
  setInterval(refreshIfIdle, 60000);
  document.addEventListener('visibilitychange', () => { if (!document.hidden) refreshIfIdle(); });

  // Offline support: remember the app files on the phone
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
})();
