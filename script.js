const STORAGE_KEY = 'kassa_simple_v1';
const URL_KEY = 'kassa_sheets_url_v1';

let state = JSON.parse(localStorage.getItem(STORAGE_KEY) || 'null') || {
  selected: 'Kaspi',
  items: []
};

const dateFilter = document.getElementById('dateFilter');
const amountInput = document.getElementById('amountInput');
const confirmBtn = document.getElementById('confirmBtn');
const statusText = document.getElementById('statusText');
const methodBtns = document.querySelectorAll('.method-btn');

function todayISO() {
  const d = new Date();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${d.getFullYear()}-${m}-${day}`;
}

function isoToRu(iso) {
  const [y, m, d] = iso.split('-');
  return `${d}.${m}.${y}`;
}

function saveState() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
}

function fmt(n) {
  return Number(n || 0).toLocaleString('ru-RU') + ' ₸';
}

function getDayItems() {
  const activeIso = dateFilter.value || todayISO();
  const activeRu = isoToRu(activeIso);
  return state.items.filter(
    i => i.dateIso === activeIso || (!i.dateIso && i.date === activeRu)
  );
}

function render() {
  methodBtns.forEach(btn => {
    btn.classList.toggle('active', btn.dataset.type === state.selected);
  });

  const dayItems = getDayItems();
  const kaspiItems = dayItems.filter(i => i.type === 'Kaspi');
  const cashItems = dayItems.filter(i => i.type === 'Наличные');

  const kaspiTotal = kaspiItems.reduce((s, i) => s + i.amount, 0);
  const cashTotal = cashItems.reduce((s, i) => s + i.amount, 0);

  document.getElementById('kaspiSum').textContent = fmt(kaspiTotal);
  document.getElementById('cashSum').textContent = fmt(cashTotal);
  document.getElementById('totalSum').textContent = fmt(kaspiTotal + cashTotal);

  document.getElementById('kaspiList').innerHTML = kaspiItems
    .slice()
    .reverse()
    .map(i => `<div class="row"><span class="row-time">${i.time}</span><strong>${fmt(i.amount)}</strong></div>`)
    .join('');

  document.getElementById('cashList').innerHTML = cashItems
    .slice()
    .reverse()
    .map(i => `<div class="row"><span class="row-time">${i.time}</span><strong>${fmt(i.amount)}</strong></div>`)
    .join('');
}

methodBtns.forEach(btn => {
  btn.addEventListener('click', () => {
    state.selected = btn.dataset.type;
    saveState();
    render();
  });
});

dateFilter.addEventListener('change', render);

function sendToSheets(entry) {
  const url = (localStorage.getItem(URL_KEY) || '').trim();
  if (!url) {
    statusText.textContent = 'Сохранено локально (URL Sheets не задан)';
    return;
  }
  const params = new URLSearchParams({
    date: entry.date,
    time: entry.time,
    type: entry.type,
    amount: String(entry.amount)
  });
  const img = new Image();
  img.src = `${url}?${params.toString()}&_t=${Date.now()}`;
  statusText.textContent = 'Отправлено в Google Таблицу';
}

function addEntry() {
  const val = Number(amountInput.value);
  if (!val || val <= 0) {
    statusText.textContent = 'Введите корректную сумму';
    return;
  }
  const activeIso = dateFilter.value || todayISO();
  const now = new Date();
  const entry = {
    dateIso: activeIso,
    date: isoToRu(activeIso),
    time: now.toLocaleTimeString('ru-RU', { hour: '2-digit', minute: '2-digit' }),
    type: state.selected,
    amount: val
  };
  state.items.push(entry);
  saveState();
  render();
  sendToSheets(entry);
  amountInput.value = '';
  amountInput.focus();
}

confirmBtn.addEventListener('click', addEntry);

amountInput.addEventListener('keydown', e => {
  if (e.key === 'Enter') addEntry();
});

document.getElementById('setUrlBtn').addEventListener('click', () => {
  const current = localStorage.getItem(URL_KEY) || '';
  const next = prompt('Вставьте Web App URL (Apps Script /exec):', current);
  if (next !== null) {
    localStorage.setItem(URL_KEY, next.trim());
    statusText.textContent = 'URL сохранён';
  }
});

function exportCsvFallback(activeIso, activeRu, dayItems, kaspiSum, cashSum, totalSum) {
  const lines = [
    'Дата;Время;Kaspi;Наличные;Итого',
    ...dayItems.map(i => {
      const k = i.type === 'Kaspi' ? i.amount : '';
      const c = i.type === 'Наличные' ? i.amount : '';
      return `${i.date};${i.time};${k};${c};${i.amount}`;
    }),
    '',
    `Итого Kaspi;;${kaspiSum};;`,
    `Итого Наличные;;;${cashSum};`,
    `Общий итог;;;;${totalSum}`
  ];
  const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `kassa_${activeIso}.csv`;
  a.click();
  statusText.textContent = `Скачан CSV за ${activeRu}`;
}

document.getElementById('exportExcelBtn').addEventListener('click', async () => {
  const activeIso = dateFilter.value || todayISO();
  const activeRu = isoToRu(activeIso);
  const dayItems = getDayItems();

  const kaspiItems = dayItems.filter(i => i.type === 'Kaspi');
  const cashItems = dayItems.filter(i => i.type === 'Наличные');
  const kaspiSum = kaspiItems.reduce((s, i) => s + i.amount, 0);
  const cashSum = cashItems.reduce((s, i) => s + i.amount, 0);
  const totalSum = kaspiSum + cashSum;

  try {
    if (!window.XLSX) {
      await new Promise((resolve, reject) => {
        const s = document.createElement('script');
        s.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
        s.onload = resolve;
        s.onerror = reject;
        document.head.appendChild(s);
      });
    }

    const maxLen = Math.max(kaspiItems.length, cashItems.length, 1);
    const rows = [
      [`КАССА — ${activeRu}`, '', '', '', ''],
      ['Время (Kaspi)', 'Kaspi', '', 'Время (Наличные)', 'Наличные']
    ];

    for (let i = 0; i < maxLen; i++) {
      rows.push([
        kaspiItems[i] ? kaspiItems[i].time : '',
        kaspiItems[i] ? kaspiItems[i].amount : '',
        '',
        cashItems[i] ? cashItems[i].time : '',
        cashItems[i] ? cashItems[i].amount : ''
      ]);
    }

    rows.push([]);
    rows.push(['Итого Kaspi', kaspiSum, '', 'Итого Наличные', cashSum]);
    rows.push(['Общий итог', totalSum, '', '', '']);

    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [
      { wch: 16 },
      { wch: 16 },
      { wch: 4 },
      { wch: 18 },
      { wch: 16 }
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, activeRu.replace(/\./g, '-'));
    XLSX.writeFile(wb, `kassa_${activeIso}.xlsx`);
    statusText.textContent = `Скачан Excel (.xlsx) за ${activeRu}`;
  } catch (err) {
    exportCsvFallback(activeIso, activeRu, dayItems, kaspiSum, cashSum, totalSum);
  }
});

document.getElementById('resetBtn').addEventListener('click', () => {
  const activeIso = dateFilter.value || todayISO();
  const activeRu = isoToRu(activeIso);
  if (!confirm(`Очистить суммы за ${activeRu}?`)) return;
  state.items = state.items.filter(
    i => !(i.dateIso === activeIso || (!i.dateIso && i.date === activeRu))
  );
  saveState();
  render();
  statusText.textContent = `Очищено за ${activeRu}`;
});

dateFilter.value = todayISO();
render();
