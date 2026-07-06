
const WEEKDAYS_JP = ["月","火","水","木","金"];
const PERIODS     = ["第1時限","第2時限","第3時限","第4時限","第5時限","第6時限"];
const TIMES       = ["09:40-10:30","10:40-11:30","11:40-12:30",
                     "13:20-14:10","14:20-15:10","15:20-16:10"];

let student        = null;
let recordsByDate  = {};   // { "YYYY-MM-DD": [{period,time,period_idx,start,end,note}] }
let allRecords     = {};   // 曜日別（統計用フォールバック）
let viewYear       = 0;
let viewMonth      = 0;    // 0-indexed

// ── 戻る ─────────────────────────────────
function goBack() {
  if (student) sessionStorage.setItem('student', JSON.stringify(student));
}

// ══════════════════════════════════════════
// 起動
// ══════════════════════════════════════════
window.addEventListener('DOMContentLoaded', async () => {
  const raw = sessionStorage.getItem('student');
  if (raw) student = JSON.parse(raw);

  if (!student) {
    alert('学生情報がありません。登録画面から遷移してください。');
    window.location.href = '/register';
    return;
  }

  document.getElementById('b-name').textContent   = student.name;
  document.getElementById('b-course').textContent = student.course || '—';
  document.getElementById('b-id').textContent     = student.id    || '—';

  await loadRecords();

  const now = new Date();
  viewYear  = now.getFullYear();
  viewMonth = now.getMonth();
  renderCalendar();
  updateStats();
});

// ══════════════════════════════════════════
// 記録データ取得
// ══════════════════════════════════════════
async function loadRecords() {
  // 日付別データ（カレンダー表示用）
  const r1 = await fetch('/api/records_by_date/' + encodeURIComponent(student.name));
  recordsByDate = await r1.json();

  // 曜日別データ（統計フォールバック用）
  const r2 = await fetch('/api/records/' + encodeURIComponent(student.name));
  allRecords = await r2.json();
}

// ══════════════════════════════════════════
// 統計集計
// ══════════════════════════════════════════
function updateStats() {
  let present = 0, absent = 0, partial = 0;

  // 日付別データが存在する場合はそちらを優先
  if (Object.keys(recordsByDate).length > 0) {
    for (const periods of Object.values(recordsByDate)) {
      for (const p of periods) {
        if (p.start && p.end)        present++;
        else if (p.start && !p.end)  partial++;
        else if (!p.start && p.end)  absent++;
      }
    }
  } else {
    // フォールバック: 曜日別データで集計
    for (const day of WEEKDAYS_JP) {
      const periods = allRecords[day] || [];
      for (const p of periods) {
        if (p.start && p.end)        present++;
        else if (p.start && !p.end)  partial++;
        else if (!p.start && p.end)  absent++;
      }
    }
  }

  document.getElementById('stat-present').textContent = present;
  document.getElementById('stat-absent').textContent  = absent;
  document.getElementById('stat-partial').textContent = partial;
}

// ══════════════════════════════════════════
// カレンダー描画
// ══════════════════════════════════════════
function changeMonth(delta) {
  viewMonth += delta;
  if (viewMonth > 11) { viewMonth = 0;  viewYear++; }
  if (viewMonth < 0)  { viewMonth = 11; viewYear--; }
  renderCalendar();
}

function renderCalendar() {
  const monthNames = ["1月","2月","3月","4月","5月","6月",
                      "7月","8月","9月","10月","11月","12月"];
  document.getElementById('cal-month').textContent =
    `${viewYear}年${monthNames[viewMonth]}`;

  const today    = new Date();
  const firstDay = new Date(viewYear, viewMonth, 1);
  const lastDay  = new Date(viewYear, viewMonth + 1, 0);
  const startDow = firstDay.getDay();
  const grid     = document.getElementById('cal-grid');
  grid.innerHTML = "";

  // 前月の余白セル
  const prevLastDay = new Date(viewYear, viewMonth, 0);
  for (let i = 0; i < startDow; i++) {
    const d   = prevLastDay.getDate() - (startDow - 1 - i);
    const cell = makeCell(d, i, true, false, null, null);
    grid.appendChild(cell);
  }

  // 当月セル
  for (let d = 1; d <= lastDay.getDate(); d++) {
    const date    = new Date(viewYear, viewMonth, d);
    const dow     = date.getDay();
    const isToday = (viewYear === today.getFullYear() &&
                     viewMonth === today.getMonth() &&
                     d === today.getDate());

    const wdJP    = ["日","月","火","水","木","金","土"][dow];
    const isWeekday = ["月","火","水","木","金"].includes(wdJP);

    // YYYY-MM-DD キー
    const mm      = String(viewMonth + 1).padStart(2, '0');
    const dd      = String(d).padStart(2, '0');
    const dateKey = `${viewYear}-${mm}-${dd}`;

    // 日付別データを優先、なければ曜日別データ
    let dayRec = null;
    if (isWeekday) {
      if (recordsByDate[dateKey] !== undefined) {
        dayRec = recordsByDate[dateKey];  // 空配列でも「記録あり日」として扱う
      } else {
        // 日付別データがない日（旧データ or 未来）: 曜日別を参照
        dayRec = allRecords[wdJP] || [];
        // ただし allRecords が曜日ベースで混在するため、
        // 未来日・過去の未記録日には dot を出さない制御をする
        // → dateKeyがrecordsByDateに1件以上ある月なら非表示、なければフォールバック
        const hasDatedData = Object.keys(recordsByDate).length > 0;
        if (hasDatedData) dayRec = null; // 日付別データ有り月は曜日フォールバック無効
      }
    }

    const cell = makeCell(d, dow, false, isToday, dayRec, dateKey);
    cell.onclick = () => openDetail(d, dow, wdJP, dayRec, dateKey);
    grid.appendChild(cell);
  }

  // 翌月の余白セル
  const endDow  = lastDay.getDay();
  const fillEnd = endDow === 6 ? 0 : 6 - endDow;
  for (let i = 1; i <= fillEnd; i++) {
    const cell = makeCell(i, (endDow + i) % 7, true, false, null, null);
    grid.appendChild(cell);
  }
}

function makeCell(day, dow, otherMonth, isToday, dayRec, dateKey) {
  const cell = document.createElement('div');
  cell.className = 'cal-cell' +
    (otherMonth ? ' other-month' : '') +
    (isToday    ? ' today'       : '');

  const dowClass = dow === 0 ? 'sun' : dow === 6 ? 'sat' : '';
  cell.innerHTML = `<div class="cal-day ${dowClass}">${day}</div>`;

  if (!otherMonth && dayRec && dayRec.length > 0) {
    const indWrap = document.createElement('div');
    indWrap.className = 'cal-indicators';

    for (const p of dayRec) {
      const dot = document.createElement('div');
      if (p.start && p.end) {
        dot.className = 'ind-dot present';
        dot.title = `${p.period} 出席済`;
      } else if (p.start && !p.end) {
        dot.className = 'ind-dot partial';
        dot.title = `${p.period} 退席未記録`;
      } else if (p.start || p.end) {
        dot.className = 'ind-dot absent';
        dot.title = `${p.period} 記録不完全`;
      } else {
        continue;
      }
      indWrap.appendChild(dot);
    }
    cell.appendChild(indWrap);
  }
  return cell;
}

// ══════════════════════════════════════════
// 日付詳細モーダル
// ══════════════════════════════════════════
function openDetail(day, dow, wdJP, dayRec, dateKey) {
  const monthNames = ["1月","2月","3月","4月","5月","6月",
                      "7月","8月","9月","10月","11月","12月"];
  const dowNames   = ["日","月","火","水","木","金","土"];
  document.getElementById('detail-date').textContent =
    `${viewYear}年${monthNames[viewMonth]} ${day}日（${dowNames[dow]}）`;

  const body = document.getElementById('detail-body');

  if (!["月","火","水","木","金"].includes(wdJP)) {
    body.innerHTML = `<div class="detail-empty">
      <div style="font-size:32px;margin-bottom:8px">📅</div>
      授業のない日です
    </div>`;
    document.getElementById('detail-overlay').style.display = 'flex';
    return;
  }

  // 日付別データが存在する日かどうか判定
  const hasDateRecord = recordsByDate[dateKey] !== undefined;

  if (!dayRec || dayRec.length === 0) {
    const msg = hasDateRecord
      ? 'この日の出席記録はありません'
      : '出席記録がありません';
    body.innerHTML = `<div class="detail-empty">
      <div style="font-size:32px;margin-bottom:8px">📋</div>
      ${msg}
    </div>`;
    document.getElementById('detail-overlay').style.display = 'flex';
    return;
  }

  // 時限順にソート（period_idxで並べる）
  const sorted = [...dayRec].sort((a, b) => a.period_idx - b.period_idx);

  body.innerHTML = sorted.map(p => {
    const inChip  = p.start
      ? `<span class="time-chip in">🟢 ${p.start}</span>`
      : `<span class="time-chip none">出席 —</span>`;
    const outChip = p.end
      ? `<span class="time-chip out">🔴 ${p.end}</span>`
      : `<span class="time-chip none">退席 —</span>`;
    const noteHtml = p.note
      ? `<div class="detail-note">📝 ${p.note}</div>` : '';
    return `
      <div class="detail-row">
        <div>
          <div class="detail-period">${p.period}</div>
          <div class="detail-time-range">${p.time}</div>
        </div>
        <div>
          <div class="detail-times">${inChip}${outChip}</div>
          ${noteHtml}
        </div>
      </div>`;
  }).join('');

  document.getElementById('detail-overlay').style.display = 'flex';
}

function closeDetail(event) {
  if (event && event.target !== document.getElementById('detail-overlay')) return;
  document.getElementById('detail-overlay').style.display = 'none';
}

// ↓↓↓ここから追加↓↓↓

function setTheme(theme){
    document.body.classList.remove("light","dark");
    document.body.classList.add(theme);
}

const savedTheme = localStorage.getItem("theme") || "dark";
setTheme(savedTheme);