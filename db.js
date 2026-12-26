/* Taskflow — IndexedDB хранилище + валидация + CSV/JSON экспорт для Excel */
const DB_NAME = 'tasks_table_db_v1';
const DB_VER = 1;
const STORE_STATE = 'state';
const STATE_KEY = 'main';

const PRIORITIES = {
  high: { label: 'Высокая', color: '#e58e93', order: 0 },
  medium: { label: 'Обычная', color: '#d4b886', order: 1 },
  low: { label: 'Низкая', color: '#94a3b8', order: 2 }
};

const STATUSES = {
  todo: { label: 'Не начато', color: '#94a3b8', order: 0 },
  doing: { label: 'В процессе', color: '#d4b886', order: 1 },
  done: { label: 'Готово', color: '#7cc4a0', order: 2 }
};

const CAT_COLORS = ['#d4b886', '#7cc4a0', '#8ab4f8', '#c4a6b8', '#94a3b8', '#b8c0b4'];

function uid(p = 't') {
  return `${p}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function tomorrowIso() {
  const d = new Date();
  d.setDate(d.getDate() + 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function formatDateLabel(iso) {
  if (!iso) return 'Без срока';
  if (iso === todayIso()) return 'Сегодня';
  if (iso === tomorrowIso()) return 'Завтра';
  const [y, m, d] = iso.split('-');
  if (!y || !m || !d) return iso;
  return `${d}.${m}`;
}

function getDefaultState() {
  const today = todayIso();
  const tom = tomorrowIso();
  const now = Date.now();
  return {
    version: 1,
    settings: {
      viewMode: 'table' // 'table' | 'cards'
    },
    categories: [
      { id: 'c_home', name: 'Дом', color: '#d4b886' },
      { id: 'c_study', name: 'Учёба', color: '#8ab4f8' },
      { id: 'c_work', name: 'Работа', color: '#7cc4a0' },
      { id: 'c_shop', name: 'Покупки', color: '#c4a6b8' },
      { id: 'c_life', name: 'Личное', color: '#94a3b8' }
    ],
    tasks: [
      { id: 'tk_1', title: 'Помыть посуду', categoryId: 'c_home', due: today, priority: 'medium', status: 'todo', daily: true, note: 'После ужина', createdAt: now - 5000, doneAt: null },
      { id: 'tk_2', title: 'Вынести мусор', categoryId: 'c_home', due: today, priority: 'low', status: 'todo', daily: false, note: '', createdAt: now - 4000, doneAt: null },
      { id: 'tk_3', title: 'Повторить конспект / дз', categoryId: 'c_study', due: today, priority: 'high', status: 'doing', daily: false, note: '1–2 главы', createdAt: now - 3000, doneAt: null },
      { id: 'tk_4', title: 'Купить хлеб и молоко', categoryId: 'c_shop', due: tom, priority: 'medium', status: 'todo', daily: false, note: '', createdAt: now - 2000, doneAt: null },
      { id: 'tk_5', title: 'Проверить план на неделю', categoryId: 'c_work', due: today, priority: 'medium', status: 'done', daily: false, note: 'Пример выполненной задачи', createdAt: now - 1000, doneAt: now }
    ]
  };
}

function openDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VER);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_STATE)) db.createObjectStore(STORE_STATE);
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function normalizeState(raw) {
  const base = getDefaultState();
  if (!raw || typeof raw !== 'object') return base;
  const cats = Array.isArray(raw.categories) && raw.categories.length
    ? raw.categories.map((c) => ({
        id: String(c.id || uid('c')),
        name: String(c.name || 'Категория').trim(),
        color: String(c.color || '#d4b886')
      }))
    : base.categories;
  const validCatIds = new Set(cats.map((c) => c.id));
  const fallbackCat = cats[0].id;
  const tasks = Array.isArray(raw.tasks)
    ? raw.tasks.map((t) => ({
        id: String(t.id || uid('tk')),
        title: String(t.title ?? ''),
        categoryId: validCatIds.has(t.categoryId) ? t.categoryId : fallbackCat,
        due: String(t.due || ''),
        priority: PRIORITIES[t.priority] ? t.priority : 'medium',
        status: STATUSES[t.status] ? t.status : 'todo',
        daily: !!t.daily,
        note: String(t.note ?? ''),
        createdAt: Number(t.createdAt) || Date.now(),
        doneAt: t.doneAt ? Number(t.doneAt) : null
      }))
    : base.tasks;
  return {
    version: 1,
    settings: {
      viewMode: raw.settings?.viewMode === 'cards' ? 'cards' : 'table'
    },
    categories: cats,
    tasks
  };
}

async function loadState() {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_STATE, 'readonly');
      const req = tx.objectStore(STORE_STATE).get(STATE_KEY);
      req.onsuccess = () => {
        db.close();
        if (req.result && Array.isArray(req.result.tasks) && Array.isArray(req.result.categories)) {
          resolve(normalizeState(req.result));
        } else {
          resolve(getDefaultState());
        }
      };
      req.onerror = () => { db.close(); reject(req.error); };
    });
  } catch {
    return getDefaultState();
  }
}

async function saveState(state) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_STATE, 'readwrite');
    const req = tx.objectStore(STORE_STATE).put(state, STATE_KEY);
    req.onsuccess = () => { db.close(); resolve(); };
    req.onerror = () => { db.close(); reject(req.error); };
  });
}

function downloadJson(state) {
  const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `taskflow-backup-${todayIso()}.json`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1500);
}

/* Экспорт в настоящий CSV с UTF-8 BOM — корректно открывается в Microsoft Excel с кириллицей */
function downloadExcelCsv(state) {
  const catMap = Object.fromEntries((state.categories || []).map((c) => [c.id, c.name]));
  const cell = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
  const header = ['№', 'Задача', 'Категория', 'Срок', 'Важность', 'Статус', 'Ежедневно', 'Заметка'];
  const rows = (state.tasks || []).map((t, i) => [
    i + 1,
    t.title,
    catMap[t.categoryId] || '—',
    t.due || '',
    (PRIORITIES[t.priority] || PRIORITIES.medium).label,
    (STATUSES[t.status] || STATUSES.todo).label,
    t.daily ? 'Да' : 'Нет',
    t.note || ''
  ].map(cell).join(';'));
  const csv = '\uFEFF' + [header.map(cell).join(';'), ...rows].join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `taskflow-${todayIso()}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1500);
}
