const scanStatus = document.getElementById("scan-status");
const scanDetail = document.getElementById("scan-detail");
const statusDot = document.getElementById("status-dot");
const startButton = document.getElementById("start-button");
const stopButton = document.getElementById("stop-button");

let lastScanKey = "";
let pollTimer = null;

function setStatus(message, detail = "", mode = "waiting") {
  scanStatus.textContent = message;
  scanDetail.textContent = detail;
  statusDot.dataset.mode = mode;
}

async function startReader() {
  setStatus("NFC リーダーを起動しています...", "RC-S380 に登録済みタグをかざしてください。");
  try {
    await fetch("/api/attendance/start", { method: "POST" });
  } catch {
    setStatus("NFC リーダーを起動できません", "アプリの実行環境を確認してください。", "error");
  }
}

async function stopReader() {
  await fetch("/api/nfc/stop", { method: "POST" }).catch(() => {});
  setStatus("停止中", "読み取り開始を押すと再開します。", "error");
}

async function pollStatus() {
  try {
    const response = await fetch("/api/status");
    const status = await response.json();

    if (status.pending_student) {
      const key = `${status.pending_student.id}-${status.last_card_id}-${status.scanned_at}`;
      if (key !== lastScanKey) {
        lastScanKey = key;
        sessionStorage.setItem("scanCardId", status.last_card_id || "");
        await fetch("/api/consume_scan", { method: "POST" }).catch(() => {});
        window.location.href = `/register?student_id=${encodeURIComponent(status.pending_student.id)}`;
        return;
      }
    }

    if (status.unknown_card_id) {
      setStatus("未登録タグです", `カードID: ${status.unknown_card_id}`, "error");
    } else if (status.error) {
      setStatus("NFC エラー", status.error, "error");
    } else {
      setStatus(status.status || "タグをかざしてください", "登録済みタグを読み取ると個別画面へ進みます。", "waiting");
    }
  } catch {
    setStatus("状態を取得できません", "Flask アプリが起動しているか確認してください。", "error");
  } finally {
    pollTimer = window.setTimeout(pollStatus, 700);
  }
}

startButton.addEventListener("click", startReader);
stopButton.addEventListener("click", stopReader);

startReader();
pollStatus();
