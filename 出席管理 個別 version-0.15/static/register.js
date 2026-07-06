// ══════════════════════════════════════════
// 設定（app.pyのTIMESと必ず合わせること）
// ══════════════════════════════════════════
const WEEKDAYS = ["月","火","水","木","金"];
const PERIODS  = ["第1時限","第2時限","第3時限","第4時限","第5時限","第6時限"];
const TIMES    = ["09:40-10:30","10:40-11:30","11:40-12:30",
                  "13:20-14:10","14:20-15:10","15:20-16:10"];

// 各時限の開始・終了（分に変換済み）
const PERIOD_RANGES = TIMES.map(t => {
  const [s, e] = t.split("-").map(hm => {
    const [h, m] = hm.split(":").map(Number);
    return h * 60 + m;
  });
  return { start: s, end: e };
});

// ══════════════════════════════════════════
// 状態
// ══════════════════════════════════════════
let student    = null;
let allRecords = {};
let autoCheckoutAttempted = new Set();  // このページを開いてから自動退席を試みた「曜日-時限」の記録（重複送信防止）
const AUTO_CHECKOUT_NOTE = "⏰自動退席";

// ══════════════════════════════════════════
// 起動
// ══════════════════════════════════════════
window.addEventListener('DOMContentLoaded', async () => {
  // 学生情報をsessionStorageまたはURLパラメータから取得
  const raw = sessionStorage.getItem('student');
  if (raw) {
    student = JSON.parse(raw);
  } else {
    const name = new URLSearchParams(location.search).get('name');
    if (name) {
      const list = await fetch('/api/students').then(r => r.json());
      student = list.find(s => s.name === name) || null;
    }
  }

  if (!student) {
    document.getElementById('student-name').textContent = '学生情報がありません';
    document.getElementById('auto-panel').innerHTML =
      `<div class="no-period-card">
         <div class="no-period-icon">⚠️</div>
         <div class="no-period-msg">スキャン画面から学生を選択してください</div>
       </div>`;
    return;
  }

  // 学生情報を表示
  document.getElementById('student-name').textContent   = student.name;
  document.getElementById('student-course').textContent = student.course || '—';
  document.getElementById('student-id').textContent     = student.id    || '—';
  document.getElementById('card-tag').textContent       = student.card_tag || '未登録';

  // 記録データ取得
  await loadRecords();

  // 時計開始（1秒ごとに時限判定も再描画）
  startClock();
});

// ══════════════════════════════════════════
// 時計 & 自動時限判定
// ══════════════════════════════════════════
let lastPeriodIdx = -99;  // 前回描画した時限（変化があった時だけ再描画）
let lastWeekday   = "";

function startClock() {
  function tick() {
    const now     = new Date();
    const dayIdx  = now.getDay();                      // 0=日, 1=月...
    const dayMap  = {1:"月",2:"火",3:"水",4:"木",5:"金"};
    const weekday = dayMap[dayIdx] || null;
    const nowMin  = now.getHours() * 60 + now.getMinutes();

    // 日付・時刻表示
    document.getElementById('dt-date').textContent =
      `${now.getFullYear()}/${String(now.getMonth()+1).padStart(2,'0')}/${String(now.getDate()).padStart(2,'0')} (${['日','月','火','水','木','金','土'][dayIdx]})`;
    document.getElementById('dt-time').textContent =
      `${String(now.getHours()).padStart(2,'0')}:${String(now.getMinutes()).padStart(2,'0')}:${String(now.getSeconds()).padStart(2,'0')}`;

    // 現在の時限インデックスを判定
    const periodIdx = detectPeriod(nowMin);

    // 授業終了時刻を過ぎても退席が未登録なら、自動でボタンを押した扱いにする
    autoCheckoutIfNeeded(weekday, nowMin);

    // ボタン状態を毎秒更新するため、平日は常にauto-panelを再描画
    renderAutoPanel(weekday, nowMin, periodIdx);

    // タイムライン・曜日表示は曜日または時限が変わったときだけ更新
    if (periodIdx !== lastPeriodIdx || weekday !== lastWeekday) {
      lastPeriodIdx = periodIdx;
      lastWeekday   = weekday;
      if (weekday) {
        document.getElementById('today-day').textContent = weekday;
        renderTimeline(weekday);
      }
    }
  }
  tick();
  setInterval(tick, 1000);

  // サーバー側の自動退席（アプリを閉じている間に発生した分）を取りこぼさないよう、
  // 定期的に記録を再取得して画面に反映する
  setInterval(async () => {
    if (!student) return;
    await loadRecords();
    if (lastWeekday) renderTimeline(lastWeekday);
  }, 30000);
}

// ── 現在時刻がどの時限か判定 ──────────────
// 返り値: 0〜5 = 授業中の時限index
//        -1   = 授業時間外（休憩・昼休みなど）
function detectPeriod(nowMin) {
  for (let i = 0; i < PERIOD_RANGES.length; i++) {
    const { start, end } = PERIOD_RANGES[i];
    if (nowMin >= start && nowMin <= end) return i;
  }
  return -1;
}

// ── 直前・直後の時限を取得（授業時間外用）──
function getAdjacentPeriods(nowMin) {
  let prev = null, next = null;
  for (let i = 0; i < PERIOD_RANGES.length; i++) {
    if (nowMin > PERIOD_RANGES[i].end)   prev = i;
    if (next === null && nowMin < PERIOD_RANGES[i].start) next = i;
  }
  return { prev, next };
}

// ══════════════════════════════════════════
// 自動退席（退席ボタン押し忘れ対策）
// 授業終了時刻を過ぎても「退席」が記録されていない場合、
// アプリが自動でボタンを押したのと同じ処理を行う
// ══════════════════════════════════════════
async function autoCheckoutIfNeeded(weekday, nowMin) {
  if (!weekday || !student) return;
  const recs = allRecords[weekday] || [];

  for (let i = 0; i < PERIOD_RANGES.length; i++) {
    const rec = recs[i] || {};
    const key = `${weekday}-${i}`;

    if (rec.end) {
      autoCheckoutAttempted.delete(key);   // すでに退席済みなら対象外
      continue;
    }
    if (!rec.start) continue;                       // 出席していない時限は対象外
    if (nowMin <= PERIOD_RANGES[i].end) continue;    // まだ授業中
    if (autoCheckoutAttempted.has(key)) continue;    // このページ内ですでに試行済み

    autoCheckoutAttempted.add(key);
    await autoRecordEnd(weekday, i);
  }
}

// 退席ボタンを自動で「押す」処理（実際のボタンクリックと同じAPIを呼ぶ）
async function autoRecordEnd(weekday, periodIdx) {
  try {
    const res = await fetch('/api/record', {
      method:  'POST',
      headers: { 'Content-Type': 'application/json' },
      body:    JSON.stringify({
        student_name: student.name,
        weekday,
        period_idx:   periodIdx,
        action:       'end',
      }),
    });
    const data = await res.json();
    if (!data.ok) return;   // すでに他経路で退席済み等 → 何もしない

    showToast(`⏰ ${PERIODS[periodIdx]}の退席が未登録だったため、自動で退席を記録しました（${data.time}）`, 'success');

    // 備考欄に自動退席の印を残す
    const rec = (allRecords[weekday] || [])[periodIdx] || {};
    const existingNote = (rec.note || "").trim();
    if (!existingNote.includes(AUTO_CHECKOUT_NOTE)) {
      const newNote = existingNote ? `${existingNote} ${AUTO_CHECKOUT_NOTE}` : AUTO_CHECKOUT_NOTE;
      await fetch('/api/note', {
        method:  'POST',
        headers: { 'Content-Type': 'application/json' },
        body:    JSON.stringify({
          student_name: student.name,
          weekday,
          period_idx:   periodIdx,
          note:         newNote,
        }),
      });
    }

    await loadRecords();
    renderTimeline(weekday);
  } catch (e) {
    console.error('自動退席の記録に失敗しました:', e);
  }
}

// ══════════════════════════════════════════
// 自動判定パネルの描画（授業カード）
// ══════════════════════════════════════════
function renderAutoPanel(weekday, nowMin, periodIdx) {
  const panel = document.getElementById('auto-panel');

  // 土日
  if (!weekday) {
    panel.innerHTML = `
      <div class="no-period-card">
        <div class="no-period-icon">📅</div>
        <div class="no-period-msg">本日は土日のため授業がありません</div>
        <div class="no-period-sub">手動で記録が必要な場合は下の履歴から確認できます</div>
      </div>`;
    return;
  }

  // 授業時間中
  if (periodIdx >= 0) {
    const rec   = (allRecords[weekday] || [])[periodIdx] || {};
    const range = PERIOD_RANGES[periodIdx];
    const endMin = range.end;
    panel.innerHTML = buildClassCard({
      weekday, periodIdx, rec,
      statusLabel: "進行中",
      statusClass: "live",
      remainMin: endMin - nowMin,
    });
    return;
  }

  // 授業時間外（休憩・昼休みなど）
  const { prev, next } = getAdjacentPeriods(nowMin);
  let html = `<div class="class-cards-group">`;

  if (next !== null) {
    const rec = (allRecords[weekday] || [])[next] || {};
    const startMin = PERIOD_RANGES[next].start;
    html += buildClassCard({
      weekday, periodIdx: next, rec,
      statusLabel: "開始前",
      statusClass: "upcoming",
      untilMin: startMin - nowMin,
    });
  }
  if (prev !== null) {
    const rec = (allRecords[weekday] || [])[prev] || {};
    html += buildClassCard({
      weekday, periodIdx: prev, rec,
      statusLabel: "終了",
      statusClass: "ended",
    });
  }
  if (prev === null && next === null) {
    html += `<div class="no-period-card">
      <div class="no-period-icon">🌙</div>
      <div class="no-period-msg">本日の授業はすべて終了しました</div>
    </div>`;
  }
  html += `</div>`;
  panel.innerHTML = html;
}

// ── 授業カードのHTML生成（写真のレイアウトに合わせた横並びカード） ──
function buildClassCard({ weekday, periodIdx, rec, statusLabel, statusClass,
                           remainMin = null, untilMin = null }) {
  const period = PERIODS[periodIdx];
  const time   = TIMES[periodIdx];
  const note   = rec.note || "";

  // ── 出席ボタンの時刻チェック ──
  // 出席可能：授業開始0〜10分以内のみ
  const now      = new Date();
  const nowMin   = now.getHours() * 60 + now.getMinutes();
  const nowSec   = nowMin * 60 + now.getSeconds();
  const startStr = TIMES[periodIdx].split("-")[0];   // "09:40"
  const [sh, sm] = startStr.split(":").map(Number);
  const startSec = sh * 3600 + sm * 60;
  const diffSec  = nowSec - startSec;                // 開始から何秒経ったか
  const canAttend = diffSec >= 0 && diffSec <= 600;  // 0〜600秒（10分）

  // ── ボタン状態を決定 ──
  let btnClass, btnLabel, btnDisabled, btnTitle;
  if (rec.start && rec.end) {
    // 出席・退席ともに記録済み
    btnClass    = "btn-pill-register done-btn";
    btnLabel    = "✅ 記録済み";
    btnDisabled = "disabled";
    btnTitle    = "";
  } else if (rec.start && !rec.end) {
    // 退席待ち（時刻制限なし）
    btnClass    = "btn-pill-register end-btn";
    btnLabel    = "退席登録";
    btnDisabled = "";
    btnTitle    = "";
  } else {
    // 未出席 → 時刻で有効・無効を切り替え
    btnClass    = "btn-pill-register start-btn";
    if (canAttend) {
      btnLabel    = "出席登録";
      btnDisabled = "";
      btnTitle    = "";
    } else if (diffSec < 0) {
      btnLabel    = "出席登録";
      btnDisabled = "disabled";
      btnTitle    = "授業開始前は登録できません";
    } else {
      btnLabel    = "出席登録";
      btnDisabled = "disabled";
      btnTitle    = "授業開始から10分を過ぎたため登録できません";
    }
  }

  // 残り時間・開始までの時間（授業終了までのタイマー）
  let timerHtml = "";
  if (remainMin !== null && remainMin >= 0) {
    timerHtml = `<div class="class-timer">残り <strong>${remainMin}</strong> 分</div>`;
  }
  if (untilMin !== null && untilMin >= 0) {
    timerHtml = `<div class="class-timer until">開始まで <strong>${untilMin}</strong> 分</div>`;
  }

  // 記録済み時刻の補足
  let recInfo = "";
  if (rec.start) recInfo += `<span class="class-rec in">🟢${rec.start}</span>`;
  if (rec.end)   recInfo += `<span class="class-rec out">🔴${rec.end}</span>`;

  return `
    <div class="class-card">
      <div class="class-card-left">
        <div class="class-icon">📖</div>
        <div class="class-text">
          <div class="class-card-top">
            <span class="status-pill ${statusClass}">${statusLabel}</span>
            ${timerHtml}
          </div>
          <div class="class-title">${period}</div>
          <div class="class-meta">${time}</div>
          ${recInfo ? `<div class="class-rec-row">${recInfo}</div>` : ""}
          ${note ? `<div class="class-note">📝 ${note}</div>` : ""}
        </div>
      </div>
      <button class="${btnClass}${btnDisabled ? ' btn-disabled-time' : ''}"
              ${btnDisabled} title="${btnTitle}"
              onclick="recordAttendance('${weekday}', ${periodIdx})">
        <span>${btnLabel}</span>
        ${btnDisabled && !rec.start && !rec.end && btnTitle
          ? `<span class="btn-disabled-reason">${btnTitle}</span>` : ""}
      </button>
    </div>`;
}

// ══════════════════════════════════════════
// 出席・退席の記録
// ══════════════════════════════════════════
async function recordAttendance(weekday, periodIdx) {
  if (!student) return;

  const rec    = (allRecords[weekday] || [])[periodIdx] || {};
  const action = !rec.start ? 'start' : 'end';

  // ボタンを一時無効化
  if (window.event && window.event.target) {
    window.event.target.closest('button').disabled = true;
  }

  const res  = await fetch('/api/record', {
    method:  'POST',
    headers: { 'Content-Type': 'application/json' },
    body:    JSON.stringify({
      student_name: student.name,
      weekday,
      period_idx:   periodIdx,
      action,
    }),
  });
  const data = await res.json();

  if (data.ok) {
    showToast(`✅ ${data.label}を記録しました（${data.time}）`, 'success');
    await loadRecords();
    // パネルと履歴を即再描画
    const now    = new Date();
    const nowMin = now.getHours() * 60 + now.getMinutes();
    const dayIdx = now.getDay();
    const dayMap = {1:"月",2:"火",3:"水",4:"木",5:"金"};
    const wd     = dayMap[dayIdx] || null;
    renderAutoPanel(wd, nowMin, detectPeriod(nowMin));
    if (wd) renderTimeline(wd);
  } else {
    showToast(`❌ ${data.error}`, 'error');
    if (window.event && window.event.target) {
      window.event.target.closest('button').disabled = false;
    }
  }
}

// ══════════════════════════════════════════
// 記録データ取得
// ══════════════════════════════════════════
async function loadRecords() {
  if (!student) return;
  const r    = await fetch('/api/records/' + encodeURIComponent(student.name));
  allRecords = await r.json();
}

// 更新ボタン（手動更新）
async function manualRefresh() {
  if (!student) return;
  await loadRecords();
  if (lastWeekday) renderTimeline(lastWeekday);
  showToast('🔄 最新の記録に更新しました', 'success');
}

// ══════════════════════════════════════════
// 本日の記録テーブル描画
// ══════════════════════════════════════════
function renderTimeline(weekday) {
  const body = document.getElementById('timeline-body');
  const recs = allRecords[weekday];

  if (!recs) {
    body.innerHTML = '<tr><td colspan="4" class="records-loading">記録がありません</td></tr>';
    updateStats([]);
    return;
  }

  body.innerHTML = recs.map((r, i) => {
    const inT  = r.start || null;
    const outT = r.end   || null;
    const note = r.note || "";

    let statusHtml;
    if (inT && outT) {
      statusHtml = `<span class="status-badge done">完了</span>`;
    } else if (inT && !outT) {
      statusHtml = `<span class="status-badge active">出席中</span>`;
    } else {
      statusHtml = `<span class="status-badge none">未記録</span>`;
    }

    return `
      <tr title="${note ? '📝 ' + note : ''}">
        <td class="col-period">${PERIODS[i]}</td>
        <td class="col-time ${inT ? 't-in' : 't-empty'}">${inT || '-'}</td>
        <td class="col-time ${outT ? 't-out' : 't-empty'}">${outT || '-'}</td>
        <td class="col-status">${statusHtml}</td>
      </tr>`;
  }).join('');

  updateStats(recs);
}

// 出席/退席/未記録の人数（＝時限数）サマリーを更新
function updateStats(recs) {
  let inCount = 0, outCount = 0, noneCount = 0;
  recs.forEach(r => {
    if (r.start && r.end)      outCount++;
    else if (r.start)          inCount++;
    else                       noneCount++;
  });
  document.getElementById('stat-in-count').textContent   = `${inCount}人`;
  document.getElementById('stat-out-count').textContent  = `${outCount}人`;
  document.getElementById('stat-none-count').textContent = `${noneCount}人`;
}

// ══════════════════════════════════════════
// カレンダー画面へ遷移
// ══════════════════════════════════════════
function openCalendar() {
  if (!student) return;
  sessionStorage.setItem('student', JSON.stringify(student));
  window.location.href = '/calendar';
}

// ══════════════════════════════════════════
// トースト通知
// ══════════════════════════════════════════
function showToast(msg, type = 'success') {
  let toast = document.getElementById('toast-msg');
  if (!toast) {
    toast = document.createElement('div');
    toast.id = 'toast-msg';
    document.body.appendChild(toast);
  }
  toast.textContent = msg;
  toast.className   = `toast-msg show ${type}`;
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => { toast.className = 'toast-msg'; }, 3500);
}

//===========================
// ダークモード切替
//===========================

const themeBtn = document.getElementById("theme-toggle");

function setTheme(theme){

    document.body.classList.remove("light","dark");
    document.body.classList.add(theme);

    localStorage.setItem("theme",theme);

    themeBtn.querySelector(".theme-toggle-icon").textContent =
        theme==="dark" ? "☀️" : "🌙";
    themeBtn.querySelector(".theme-toggle-text").textContent =
        theme==="dark" ? "ライトモード" : "ダークモード";
}

themeBtn.addEventListener("click",()=>{

    const dark =
        document.body.classList.contains("dark");

    setTheme(dark ? "light" : "dark");

});

window.addEventListener("DOMContentLoaded",()=>{

    const saved =
        localStorage.getItem("theme") || "light";

    setTheme(saved);

});