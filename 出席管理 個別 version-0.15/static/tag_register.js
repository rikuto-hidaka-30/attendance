
// pollStatus();
let currentTag   = "";
let scanRunning  = false;
let pollTimer    = null;
let tagOwnerMap  = {};  // { TAGID: studentName } 重複チェック用

// ════════════════════════════════
// 初期化
// ════════════════════════════════
window.addEventListener('DOMContentLoaded', async () => {
  await loadStudents();
  // ページを開いた際、未登録タグが直前のステートに残っていれば自動セット
  try {
    const r = await fetch('/api/status');
    const s = await r.json();
    if (s.error && s.error.startsWith('unregistered:')) {
      const tagId = s.error.replace('unregistered:', '');
      setTag(tagId, 'from-state');
    }
  } catch(e) {}
});

// ════════════════════════════════
// 学生リスト読み込み
// ════════════════════════════════
async function loadStudents() {
  try {
    const r = await fetch('/api/students');
    const students = await r.json();
    renderStudentTable(students);
  } catch(e) {
    console.error(e);
  }
}

let allStudentNames = [];

function onStudentInput() {
  const val = document.getElementById('student-name-input').value.trim();
  const note = document.getElementById('new-student-note');
  if (val && allStudentNames.length) {
    const isNew = !allStudentNames.includes(val);
    note.style.display = isNew ? 'block' : 'none';
  } else {
    note.style.display = 'none';
  }
  checkReady();
}

function renderStudentTable(students) {
  allStudentNames = students.map(s => s.name);
  tagOwnerMap = {};
  students.forEach(s => {
    if (s.card_tag) tagOwnerMap[s.card_tag.toUpperCase()] = s.name;
  });
  const tbody = document.getElementById('student-table-body');
  if (!students.length) {
    tbody.innerHTML = '<tr><td colspan="4" style="color:var(--muted-soft);text-align:center;padding:20px">学生データなし</td></tr>';
    return;
  }
  tbody.innerHTML = students.map(s => `
    <tr>
      <td>${s.id}</td>
      <td>${s.name}</td>
      <td><span class="badge-course">${s.course}</span></td>
      <td>${s.card_tag
        ? `<span class="tag-mono">${s.card_tag}</span>`
        : `<span class="tag-empty">未登録</span>`
      }</td>
    </tr>
  `).join('');
}

// ════════════════════════════════
// NFC スキャン制御
// ════════════════════════════════
async function startScan() {
  await fetch('/api/nfc/start', { method: 'POST' });
  scanRunning = true;
  document.getElementById('btn-scan-start').style.display = 'none';
  document.getElementById('btn-scan-stop').style.display  = '';
  setScanState('scanning', 'NFCタグをかざしてください...');
  startPoll();
}

async function stopScan() {
  await fetch('/api/nfc/stop', { method: 'POST' });
  scanRunning = false;
  stopPoll();
  document.getElementById('btn-scan-start').style.display = '';
  document.getElementById('btn-scan-stop').style.display  = 'none';
  setScanState('idle', 'スキャン待機中');
}

function startPoll() {
  if (pollTimer) return;
  pollTimer = setInterval(pollStatus, 700);
}

function stopPoll() {
  if (pollTimer) { clearInterval(pollTimer); pollTimer = null; }
}

async function pollStatus() {
  try {
    const r = await fetch('/api/status');
    const s = await r.json();

    // 登録済み学生が検出された場合もタグIDは取れる
    if (s.just_detected && s.detected_student) {
      setTag(s.detected_student.card_tag, 'scan');
      stopScan();
      return;
    }

    // 未登録タグ検出
    if (s.error && s.error.startsWith('unregistered:')) {
      const tagId = s.error.replace('unregistered:', '');
      setTag(tagId, 'scan');
      stopScan();
      return;
    }

    // NFC が外部で止まった場合
    if (!s.nfc_running && scanRunning) {
      stopScan();
    }
  } catch(e) {}
}

// ════════════════════════════════
// タグ ID 管理
// ════════════════════════════════
function checkTagDuplicate() {
  const note       = document.getElementById('tag-duplicate-note');
  const studentName = document.getElementById('student-name-input').value.trim();
  const owner = tagOwnerMap[currentTag];

  if (currentTag && owner && owner !== studentName) {
    note.textContent = `⚠️ このタグIDはすでに「${owner}」に登録されています`;
    note.style.display = 'block';
    return true; // 重複あり
  }
  note.style.display = 'none';
  return false;
}

function setTag(id, source) {
  currentTag = id.toUpperCase();
  const disp = document.getElementById('tag-id-display');
  disp.textContent = currentTag;
  disp.classList.add('has-value');

  if (source === 'scan') {
    setScanState('detected', `✅ タグを検出しました`);
    document.getElementById('manual-tag-input').value = currentTag;
  }
  checkTagDuplicate();
  checkReady();
}

function clearTag() {
  currentTag = '';
  document.getElementById('tag-id-display').textContent = '—';
  document.getElementById('tag-id-display').classList.remove('has-value');
  document.getElementById('manual-tag-input').value = '';
  document.getElementById('tag-duplicate-note').style.display = 'none';
  setScanState('idle', 'スキャン待機中');
  checkReady();
}

function onManualInput(val) {
  currentTag = val.trim().toUpperCase();
  const disp = document.getElementById('tag-id-display');
  if (currentTag) {
    disp.textContent = currentTag;
    disp.classList.add('has-value');
  } else {
    disp.textContent = '—';
    disp.classList.remove('has-value');
  }
  checkTagDuplicate();
  checkReady();
}

// ════════════════════════════════
// UI ヘルパー
// ════════════════════════════════
function setScanState(state, label) {
  const area = document.getElementById('scan-area');
  area.className = 'scan-area' + (state !== 'idle' ? ' ' + state : '');
  document.getElementById('scan-label').textContent = label;
}

function checkReady() {
  const tagOk     = currentTag.length >= 4;
  const studentOk = document.getElementById('student-name-input').value.trim() !== '';
  const isDup     = checkTagDuplicate();
  document.getElementById('btn-register').disabled = !(tagOk && studentOk) || isDup;
}

// ════════════════════════════════
// 登録実行
// ════════════════════════════════
async function doRegister() {
  const studentName = document.getElementById('student-name-input').value.trim();
  const studentId   = document.getElementById('student-id-input').value.trim();
  const course      = document.getElementById('student-course-input').value.trim();
  if (!studentName || !currentTag) return;

  const btn = document.getElementById('btn-register');
  btn.disabled = true;
  btn.textContent = '登録中...';

  try {
    const res = await fetch('/api/tag/register', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        student_name: studentName,
        card_tag:     currentTag,
        student_id:   studentId,
        course:       course
      })
    });
    const data = await res.json();

    if (data.ok) {
      const msg = data.created
        ? `✅ ${studentName} を新規追加してタグを登録しました`
        : `✅ ${studentName} のタグを更新しました`;
      showToast(msg, 'success');
      clearTag();
      document.getElementById('student-name-input').value   = '';
      document.getElementById('student-id-input').value     = '';
      document.getElementById('student-course-input').value = '';
      document.getElementById('new-student-note').style.display = 'none';
      await loadStudents();
    } else {
      showToast(`❌ エラー: ${data.error}`, 'error');
      // サーバー側で重複拒否された場合も警告欄に表示
      if (data.error && data.error.includes('登録されています')) {
        const note = document.getElementById('tag-duplicate-note');
        note.textContent = `⚠️ ${data.error}`;
        note.style.display = 'block';
      }
    }
  } catch(e) {
    showToast('❌ 通信エラーが発生しました', 'error');
  }

  btn.textContent = 'タグを登録する';
  checkReady();
}

// ════════════════════════════════
// トースト通知
// ════════════════════════════════
function showToast(msg, type) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.className = `toast ${type} show`;
  setTimeout(() => { t.classList.remove('show'); }, 3500);
}