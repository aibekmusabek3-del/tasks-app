/* Taskflow — оптимизированный трекер задач (Excel-таблица + мобильные карточки, 120 Гц) */
let state = null;
let activeSheet = 'all'; // 'all' | 'today' | 'daily' | 'done'
let toastTimer = null;
let searchTimer = null;

const RING_CIRC = 2 * Math.PI * 17; // r = 17 -> 106.81
const $ = (s) => document.querySelector(s);
const $$ = (s) => Array.from(document.querySelectorAll(s));

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function showToast(msg) {
  const el = $('#toast');
  el.textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.add('hidden'), 2100);
}

async function persist() {
  try { await saveState(state); }
  catch (e) { console.error(e); showToast('Ошибка сохранения'); }
}

function getCat(id) {
  return (state.categories || []).find((c) => c.id === id) || state.categories[0] || { id: '', name: 'Без категории', color: '#94a3b8' };
}

function renderCategorySelects() {
  const opts = (state.categories || []).map((c) => `<option value="${esc(c.id)}">${esc(c.name)}</option>`).join('');
  const addCat = $('#add-cat');
  const prevAdd = addCat.value;
  addCat.innerHTML = opts;
  if (prevAdd && state.categories.some((c) => c.id === prevAdd)) addCat.value = prevAdd;

  const fc = $('#filter-cat');
  const prevF = fc.value || 'all';
  fc.innerHTML = `<option value="all">Все категории</option>` + opts;
  fc.value = state.categories.some((c) => c.id === prevF) ? prevF : 'all';
}

function renderKPIs() {
  const tasks = state.tasks || [];
  const total = tasks.length;
  let done = 0, doing = 0, todayLeft = 0;
  const today = todayIso();
  for (let i = 0; i < total; i++) {
    const t = tasks[i];
    if (t.status === 'done') done++;
    else {
      if (t.status === 'doing') doing++;
      if (t.due === today) todayLeft++;
    }
  }
  const todo = total - done - doing;
  const pct = total > 0 ? Math.round((done / total) * 100) : 0;

  requestAnimationFrame(() => {
    $('#kpi-total').textContent = total;
    $('#kpi-todo').textContent = todo;
    $('#kpi-doing').textContent = doing;
    $('#kpi-done').textContent = done;
    $('#kpi-pct-val').textContent = pct + '%';
    $('#kpi-bar').style.width = pct + '%';
    const ring = $('#kpi-ring-fg');
    if (ring) ring.style.strokeDashoffset = String(RING_CIRC * (1 - pct / 100));
    $('#sub-summary').textContent = todayLeft > 0 ? `На сегодня осталось: ${todayLeft}` : 'На сегодня всё сделано';
  });
}

function getFilteredTasks() {
  const q = ($('#search-inp').value || '').trim().toLowerCase();
  const catF = $('#filter-cat').value || 'all';
  const sortM = $('#filter-sort').value || 'order';
  const today = todayIso();

  const list = (state.tasks || []).filter((t) => {
    if (activeSheet === 'today' && t.due !== today) return false;
    if (activeSheet === 'daily' && !t.daily) return false;
    if (activeSheet === 'done' && t.status !== 'done') return false;
    if (catF !== 'all' && t.categoryId !== catF) return false;
    if (q && !(t.title || '').toLowerCase().includes(q) && !(t.note || '').toLowerCase().includes(q)) return false;
    return true;
  });

  if (sortM === 'due') list.sort((a, b) => (a.due || '9999').localeCompare(b.due || '9999'));
  else if (sortM === 'prio') list.sort((a, b) => (PRIORITIES[a.priority]?.order ?? 1) - (PRIORITIES[b.priority]?.order ?? 1));
  else if (sortM === 'status') list.sort((a, b) => (STATUSES[a.status]?.order ?? 0) - (STATUSES[b.status]?.order ?? 0));
  return list;
}

function renderContent() {
  renderKPIs();
  const mode = state.settings.viewMode || 'table';
  $('#btn-view-toggle').textContent = mode === 'table' ? 'Таблица' : 'Карточки';
  const tasks = getFilteredTasks();
  const area = $('#content-area');

  const catOptions = (selId) => (state.categories || [])
    .map((c) => `<option value="${esc(c.id)}" ${c.id === selId ? 'selected' : ''}>${esc(c.name)}</option>`).join('');
  const prioOptions = (sel) => Object.entries(PRIORITIES)
    .map(([k, v]) => `<option value="${k}" ${k === sel ? 'selected' : ''}>${v.label}</option>`).join('');
  const statusOptions = (sel) => Object.entries(STATUSES)
    .map(([k, v]) => `<option value="${k}" ${k === sel ? 'selected' : ''}>${v.label}</option>`).join('');

  if (mode === 'table') {
    const rows = tasks.map((t, i) => {
      const done = t.status === 'done';
      const pCol = (PRIORITIES[t.priority] || PRIORITIES.medium).color;
      const sCol = (STATUSES[t.status] || STATUSES.todo).color;
      return `<tr class="${done ? 'row-done' : ''}" data-tid="${esc(t.id)}">
        <td class="col-chk"><input type="checkbox" class="cell-chk" data-act="toggle" ${done ? 'checked' : ''} aria-label="Выполнено" /></td>
        <td class="col-num">${i + 1}</td>
        <td class="col-title"><input type="text" class="cell-inp cell-title" data-field="title" value="${esc(t.title)}" placeholder="Название задачи…" /></td>
        <td class="col-cat"><select class="cell-sel" data-field="categoryId">${catOptions(t.categoryId)}</select></td>
        <td class="col-due"><input type="date" class="cell-inp" data-field="due" value="${esc(t.due || '')}" /></td>
        <td class="col-prio"><select class="cell-sel" data-field="priority" style="color:${pCol};font-weight:700">${prioOptions(t.priority)}</select></td>
        <td class="col-status"><select class="cell-sel" data-field="status" style="color:${sCol};font-weight:700">${statusOptions(t.status)}</select></td>
        <td class="col-daily"><button type="button" class="cell-daily-btn ${t.daily ? 'on' : ''}" data-act="daily" title="Повторять каждый день">↻</button></td>
        <td class="col-note"><input type="text" class="cell-inp" data-field="note" value="${esc(t.note || '')}" placeholder="Комментарий…" /></td>
        <td class="col-del"><button type="button" class="cell-del-btn" data-act="del" title="Удалить">×</button></td>
      </tr>`;
    }).join('');

    area.innerHTML = `<div class="table-wrap">
      <table class="excel-table">
        <thead>
          <tr>
            <th class="col-chk">✓</th>
            <th class="col-num">#</th>
            <th class="col-title">Задача</th>
            <th class="col-cat">Категория</th>
            <th class="col-due">Срок</th>
            <th class="col-prio">Важность</th>
            <th class="col-status">Статус</th>
            <th class="col-daily" title="Повторять каждый день">↻</th>
            <th class="col-note">Заметка</th>
            <th class="col-del"></th>
          </tr>
        </thead>
        <tbody>
          ${rows || `<tr><td colspan="10" style="text-align:center;color:var(--text-2);padding:24px">В этом листе пока нет задач</td></tr>`}
        </tbody>
      </table>
      <button type="button" class="btn-add-row" id="btn-add-blank-row">+ Добавить пустую строку</button>
    </div>`;
  } else {
    if (!tasks.length) {
      area.innerHTML = `<div class="empty-state"><h3>Задач нет</h3><p>Добавь новую задачу выше — например, «Помыть посуду».</p></div>`;
    } else {
      area.innerHTML = `<div class="cards-list">
        ${tasks.map((t) => {
          const done = t.status === 'done';
          const pCol = (PRIORITIES[t.priority] || PRIORITIES.medium).color;
          const sCol = (STATUSES[t.status] || STATUSES.todo).color;
          return `<div class="task-card ${done ? 'row-done' : ''}" data-tid="${esc(t.id)}">
            <div class="task-card-top">
              <input type="checkbox" class="cell-chk" data-act="toggle" ${done ? 'checked' : ''} />
              <input type="text" class="card-title-inp" data-field="title" value="${esc(t.title)}" />
              <button type="button" class="cell-daily-btn ${t.daily ? 'on' : ''}" data-act="daily" title="Каждый день">↻</button>
              <button type="button" class="cell-del-btn" data-act="del" title="Удалить">×</button>
            </div>
            <div class="task-card-meta">
              <select data-field="categoryId">${catOptions(t.categoryId)}</select>
              <input type="date" data-field="due" value="${esc(t.due || '')}" />
              <select data-field="priority" style="color:${pCol};font-weight:700">${prioOptions(t.priority)}</select>
              <select data-field="status" style="color:${sCol};font-weight:700">${statusOptions(t.status)}</select>
            </div>
            <input type="text" class="task-card-note" data-field="note" value="${esc(t.note || '')}" placeholder="Заметка…" />
          </div>`;
        }).join('')}
      </div>`;
    }
  }

  // Event delegation-light binding: in-place DOM updates prevent focus loss & thrashing!
  area.querySelectorAll('[data-tid]').forEach((row) => {
    const id = row.dataset.tid;
    const find = () => (state.tasks || []).find((x) => x.id === id);

    row.querySelector('[data-act="toggle"]')?.addEventListener('change', async (e) => {
      const t = find(); if (!t) return;
      t.status = e.target.checked ? 'done' : 'todo';
      t.doneAt = e.target.checked ? Date.now() : null;
      await persist();
      if (activeSheet === 'done') renderContent();
      else {
        row.classList.toggle('row-done', e.target.checked);
        const stSel = row.querySelector('[data-field="status"]');
        if (stSel) { stSel.value = t.status; stSel.style.color = (STATUSES[t.status] || STATUSES.todo).color; }
        renderKPIs();
      }
    });

    row.querySelector('[data-act="daily"]')?.addEventListener('click', async (e) => {
      const t = find(); if (!t) return;
      t.daily = !t.daily;
      await persist();
      if (activeSheet === 'daily' && !t.daily) renderContent();
      else e.currentTarget.classList.toggle('on', t.daily);
      showToast(t.daily ? 'Будет повторяться каждый день' : 'Повтор снят');
    });

    row.querySelector('[data-act="del"]')?.addEventListener('click', async () => {
      state.tasks = (state.tasks || []).filter((x) => x.id !== id);
      await persist();
      renderContent();
      showToast('Задача удалена');
    });

    row.querySelectorAll('[data-field]').forEach((inp) => {
      inp.addEventListener('change', async () => {
        const t = find(); if (!t) return;
        const field = inp.dataset.field;
        t[field] = field === 'title' || field === 'note' ? inp.value.trim() : inp.value;

        if (field === 'title' || field === 'note') {
          await persist();
          return; // No DOM rebuild — keyboard Tab focus stays crisp!
        }
        if (field === 'priority') {
          inp.style.color = (PRIORITIES[t.priority] || PRIORITIES.medium).color;
          await persist();
          if ($('#filter-sort').value === 'prio') renderContent();
          return;
        }
        if (field === 'status') {
          t.doneAt = t.status === 'done' ? Date.now() : null;
          inp.style.color = (STATUSES[t.status] || STATUSES.todo).color;
          row.classList.toggle('row-done', t.status === 'done');
          const chk = row.querySelector('[data-act="toggle"]');
          if (chk) chk.checked = t.status === 'done';
          await persist();
          renderKPIs();
          if (activeSheet === 'done' || $('#filter-sort').value === 'status') renderContent();
          return;
        }
        await persist();
        renderKPIs();
        if (activeSheet === 'today' || $('#filter-sort').value === 'due' || $('#filter-cat').value !== 'all') renderContent();
      });
    });
  });

  $('#btn-add-blank-row')?.addEventListener('click', async () => {
    const nt = {
      id: uid('tk'), title: '', categoryId: state.categories[0]?.id || '',
      due: todayIso(), priority: 'medium', status: 'todo', daily: activeSheet === 'daily',
      note: '', createdAt: Date.now(), doneAt: null
    };
    state.tasks.push(nt);
    await persist(); renderContent();
    area.querySelector(`[data-tid="${nt.id}"] [data-field="title"]`)?.focus();
  });
}

function openModal(html) { $('#modal-content').innerHTML = html; $('#modal-backdrop').classList.remove('hidden'); }
function closeModal() { $('#modal-backdrop').classList.add('hidden'); $('#modal-content').innerHTML = ''; }

function openCategoriesModal() {
  const render = () => {
    openModal(`
      <h2 class="sheet-title">Категории Taskflow</h2>
      <div>
        ${state.categories.map((c) => `
          <div class="cat-row">
            <button type="button" class="cat-dot-btn" data-cc="${esc(c.id)}" style="background:${esc(c.color)}" title="Сменить цвет"></button>
            <input type="text" class="cat-name-inp" data-cn="${esc(c.id)}" value="${esc(c.name)}" />
            <button type="button" class="cell-del-btn" data-cd="${esc(c.id)}" title="Удалить">×</button>
          </div>`).join('')}
      </div>
      <div class="add-cat-row">
        <input id="new-cat-name" type="text" placeholder="Новая категория…" />
        <button type="button" class="btn-add" id="btn-add-cat">+ Добавить</button>
      </div>
    `);
    $('#modal-content').querySelectorAll('[data-cc]').forEach((b) => b.addEventListener('click', async () => {
      const c = getCat(b.dataset.cc);
      c.color = CAT_COLORS[(CAT_COLORS.indexOf(c.color) + 1) % CAT_COLORS.length];
      b.style.background = c.color;
      await persist(); renderCategorySelects(); renderContent();
    }));
    $('#modal-content').querySelectorAll('[data-cn]').forEach((inp) => inp.addEventListener('change', async () => {
      const v = inp.value.trim(); if (!v) return;
      getCat(inp.dataset.cn).name = v;
      await persist(); renderCategorySelects(); renderContent(); showToast('Категория обновлена');
    }));
    $('#modal-content').querySelectorAll('[data-cd]').forEach((b) => b.addEventListener('click', async () => {
      if (state.categories.length <= 1) return showToast('Нужна хотя бы 1 категория');
      state.categories = state.categories.filter((x) => x.id !== b.dataset.cd);
      for (const t of state.tasks) if (t.categoryId === b.dataset.cd) t.categoryId = state.categories[0].id;
      await persist(); renderCategorySelects(); renderContent(); render();
    }));
    $('#btn-add-cat').addEventListener('click', async () => {
      const name = $('#new-cat-name').value.trim(); if (!name) return;
      state.categories.push({ id: uid('c'), name, color: CAT_COLORS[state.categories.length % CAT_COLORS.length] });
      await persist(); renderCategorySelects(); render(); showToast('Категория добавлена');
    });
  };
  render();
}

function openMenu() {
  const dailyCount = (state.tasks || []).filter((t) => t.daily).length;
  const doneCount = (state.tasks || []).filter((t) => t.status === 'done' && !t.daily).length;
  openModal(`
    <h2 class="sheet-title">Меню Taskflow</h2>
    <div class="menu-list">
      <button type="button" class="menu-item" id="m-new-day"><span>Новый день: сбросить ежедневные (${dailyCount})</span><span>↻</span></button>
      <button type="button" class="menu-item" id="m-cats"><span>Категории (править / добавить)</span><span>›</span></button>
      <button type="button" class="menu-item" id="m-csv"><span>Экспорт в Excel (.csv)</span><span>↓</span></button>
      <button type="button" class="menu-item" id="m-json-out"><span>Сохранить бэкап (JSON)</span><span>↓</span></button>
      <button type="button" class="menu-item" id="m-json-in"><span>Восстановить из бэкапа (JSON)</span><span>↑</span></button>
      <button type="button" class="menu-item danger" id="m-clear-done"><span>Удалить выполненные (${doneCount})</span><span>×</span></button>
    </div>
  `);
  $('#m-new-day').addEventListener('click', async () => {
    const today = todayIso();
    let cnt = 0;
    for (const t of state.tasks) {
      if (t.daily) { t.status = 'todo'; t.doneAt = null; t.due = today; cnt++; }
    }
    await persist(); closeModal(); renderContent();
    showToast(cnt ? `Сброшено ежедневных задач: ${cnt}` : 'Нет ежедневных задач (отметь ↻)');
  });
  $('#m-cats').addEventListener('click', openCategoriesModal);
  $('#m-csv').addEventListener('click', () => { downloadExcelCsv(state); closeModal(); showToast('Скачан файл для Excel (.csv)'); });
  $('#m-json-out').addEventListener('click', () => { downloadJson(state); closeModal(); showToast('Бэкап сохранён'); });
  $('#m-json-in').addEventListener('click', () => { closeModal(); $('#input-import-json').click(); });
  $('#m-clear-done').addEventListener('click', async () => {
    const keep = state.tasks.filter((t) => t.status !== 'done' || t.daily);
    const removed = state.tasks.length - keep.length;
    if (!removed) return showToast('Нет обычных выполненных задач');
    if (!confirm(`Удалить выполненные задачи (${removed} шт.)? Ежедневные останутся.`)) return;
    state.tasks = keep;
    await persist(); closeModal(); renderContent(); showToast(`Удалено: ${removed}`);
  });
}

async function init() {
  state = await loadState();
  await persist();
  $('#add-due').value = todayIso();
  renderCategorySelects();
  renderContent();

  $('#quick-add-form').addEventListener('submit', async (e) => {
    e.preventDefault();
    const title = $('#add-title').value.trim();
    if (!title) return;
    state.tasks.unshift({
      id: uid('tk'),
      title,
      categoryId: $('#add-cat').value || state.categories[0]?.id || '',
      due: $('#add-due').value || todayIso(),
      priority: $('#add-prio').value || 'medium',
      status: 'todo',
      daily: $('#add-daily').checked,
      note: '',
      createdAt: Date.now(),
      doneAt: null
    });
    $('#add-title').value = '';
    $('#add-daily').checked = false;
    await persist();
    renderContent();
    showToast('Задача добавлена');
  });

  $$('.sheet-tab').forEach((b) => b.addEventListener('click', () => {
    activeSheet = b.dataset.sheet;
    $$('.sheet-tab').forEach((x) => x.classList.toggle('active', x === b));
    renderContent();
  }));

  // Debounced search for zero lag even with hundreds of rows
  $('#search-inp').addEventListener('input', () => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(renderContent, 80);
  });
  $('#filter-cat').addEventListener('change', renderContent);
  $('#filter-sort').addEventListener('change', renderContent);

  $('#btn-view-toggle').addEventListener('click', async () => {
    state.settings.viewMode = state.settings.viewMode === 'table' ? 'cards' : 'table';
    await persist(); renderContent();
  });
  $('#btn-export-csv').addEventListener('click', () => { downloadExcelCsv(state); showToast('Скачан файл для Excel (.csv)'); });
  $('#btn-menu').addEventListener('click', openMenu);

  $('#input-import-json').addEventListener('change', async (e) => {
    const f = e.target.files?.[0]; e.target.value = ''; if (!f) return;
    try {
      const parsed = JSON.parse(await f.text());
      if (!parsed || !Array.isArray(parsed.tasks) || !Array.isArray(parsed.categories)) throw new Error('Неверный файл');
      state = normalizeState(parsed);
      await persist(); renderCategorySelects(); renderContent(); showToast('Бэкап восстановлен');
    } catch (err) { showToast('Ошибка: ' + err.message); }
  });

  $('#modal-backdrop').addEventListener('click', (e) => { if (e.target.id === 'modal-backdrop') closeModal(); });

  // Desktop keyboard shortcuts (Alt+N -> new task, Ctrl+K -> search, Esc -> close modal)
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !$('#modal-backdrop').classList.contains('hidden')) {
      closeModal();
      return;
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
      e.preventDefault();
      $('#search-inp')?.focus();
      return;
    }
    if (e.altKey && e.key.toLowerCase() === 'n') {
      e.preventDefault();
      $('#add-title')?.focus();
    }
  });

  document.addEventListener('visibilitychange', () => {
    document.body.classList.toggle('tab-hidden', document.hidden);
  });

  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').then((reg) => { reg.update().catch(() => {}); }).catch(() => {});
  }
}

init();
