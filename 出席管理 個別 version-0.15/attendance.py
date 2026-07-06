"""
授業出席管理システム
RC-S380 ICカードリーダー対応
使い方:
  1回目タッチ → 授業開始時刻を記録
  2回目タッチ → 授業終了時刻を記録（同じ行に追記）
"""

import nfc
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
import time

# ===================== 設定 =====================
EXCEL_FILE = "attendance.xlsx"   # 出席記録ファイル名
SUBJECT_NAME = "情報処理"        # 授業名（任意に変更）
BEEP_ON_READ = True              # 読み取り時に音を鳴らす（Windowsのみ）
# ================================================

HEADER_COLOR = "4472C4"   # ヘッダー背景色（青）
START_COLOR  = "E2EFDA"   # 開始時刻セル背景色（薄緑）
END_COLOR    = "FCE4D6"   # 終了時刻セル背景色（薄橙）


def beep():
    """読み取り成功音（Windowsのみ）"""
    if BEEP_ON_READ:
        try:
            import winsound
            winsound.Beep(1000, 200)
        except Exception:
            print("\a", end="", flush=True)


def thin_border():
    side = Side(style="thin")
    return Border(left=side, right=side, top=side, bottom=side)


def init_excel(filename: str, subject: str) -> openpyxl.Workbook:
    """Excelファイルを新規作成してヘッダーを設定する"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = subject

    headers = ["学生ID（カードID）", "名前", "授業開始", "授業終了", "備考"]
    col_widths = [22, 16, 18, 18, 20]

    header_font  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill  = PatternFill("solid", start_color=HEADER_COLOR)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col, (h, w) in enumerate(zip(headers, col_widths), start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        cell.border    = thin_border()
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"
    wb.save(filename)
    print(f"[初期化] {filename} を作成しました。")
    return wb


def load_excel(filename: str, subject: str):
    """Excelを開く（なければ新規作成）"""
    if not os.path.exists(filename):
        return init_excel(filename, subject), True
    wb = openpyxl.load_workbook(filename)
    if subject not in wb.sheetnames:
        ws = wb.create_sheet(subject)
        wb.save(filename)
    return wb, False


def find_row_by_card_id(ws, card_id: str, today: str):
    """今日の日付 & カードIDで行を検索し行番号を返す（なければ None）"""
    for row in ws.iter_rows(min_row=2, values_only=False):
        id_cell   = row[0]   # 列A: カードID
        start_cell = row[2]  # 列C: 授業開始
        if id_cell.value == card_id and start_cell.value:
            # 同日かチェック
            if isinstance(start_cell.value, datetime):
                if start_cell.value.strftime("%Y-%m-%d") == today:
                    return id_cell.row
    return None


def find_open_row(ws, card_id: str, today: str):
    """
    同カードIDで今日の終了時刻が未記録の行を探す。
    （2回目タッチで終了時刻を書き込む対象行）
    """
    for row in ws.iter_rows(min_row=2, values_only=False):
        id_cell    = row[0]   # 列A
        start_cell = row[2]   # 列C
        end_cell   = row[3]   # 列D
        if (id_cell.value == card_id
                and start_cell.value is not None
                and end_cell.value is None):
            if isinstance(start_cell.value, datetime):
                if start_cell.value.strftime("%Y-%m-%d") == today:
                    return id_cell.row
    return None


def write_start(ws, card_id: str, now: datetime):
    """新しい行に開始時刻を書き込む"""
    next_row = ws.max_row + 1
    now_fmt  = Font(name="Arial", size=10)
    center   = Alignment(horizontal="center", vertical="center")
    start_fill = PatternFill("solid", start_color=START_COLOR)

    ws.cell(row=next_row, column=1, value=card_id).font = now_fmt
    ws.cell(row=next_row, column=2, value="")          # 名前（手動入力用）
    c = ws.cell(row=next_row, column=3, value=now)
    c.number_format = "YYYY/MM/DD HH:MM:SS"
    c.font      = now_fmt
    c.fill      = start_fill
    c.alignment = center
    c.border    = thin_border()

    # D列（終了）・E列（備考）も枠だけ設定
    for col in [4, 5]:
        ws.cell(row=next_row, column=col).border = thin_border()

    ws.row_dimensions[next_row].height = 18
    print(f"  ▶ 開始時刻を記録: {now.strftime('%Y/%m/%d %H:%M:%S')} （行 {next_row}）")


def write_end(ws, row: int, now: datetime):
    """指定行の終了時刻列に書き込む"""
    end_fill = PatternFill("solid", start_color=END_COLOR)
    c = ws.cell(row=row, column=4, value=now)
    c.number_format = "YYYY/MM/DD HH:MM:SS"
    c.font      = Font(name="Arial", size=10)
    c.fill      = end_fill
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = thin_border()
    print(f"  ▶ 終了時刻を記録: {now.strftime('%Y/%m/%d %H:%M:%S')} （行 {row}）")


def on_card_connect(tag):
    """ICカードが読み取られたときのコールバック"""
    now     = datetime.now()
    today   = now.strftime("%Y-%m-%d")
    card_id = str(tag.identifier.hex()).upper()

    print(f"\n{'='*50}")
    print(f"  カード検出: {card_id}")
    print(f"  時刻      : {now.strftime('%Y/%m/%d %H:%M:%S')}")

    wb, _ = load_excel(EXCEL_FILE, SUBJECT_NAME)
    ws = wb[SUBJECT_NAME]

    open_row = find_open_row(ws, card_id, today)

    if open_row is None:
        # 今日まだ開始記録がない → 開始を記録
        print("  ✅ 授業開始として記録します")
        write_start(ws, card_id, now)
    else:
        # 開始済みで終了未記録 → 終了を記録
        print(f"  ✅ 授業終了として記録します（開始行: {open_row}）")
        write_end(ws, open_row, now)

    wb.save(EXCEL_FILE)
    print(f"  💾 保存完了: {EXCEL_FILE}")
    beep()
    return True   # タグをリリース


def main():
    print("=" * 50)
    print("  授業出席管理システム")
    print(f"  対象授業: {SUBJECT_NAME}")
    print(f"  記録ファイル: {EXCEL_FILE}")
    print("=" * 50)
    print("  カードをリーダーにかざしてください...")
    print("  （終了: Ctrl+C）\n")

    # Excelファイルを初期化（なければ作成）
    load_excel(EXCEL_FILE, SUBJECT_NAME)

    # RC-S380 に接続してループ
    with nfc.ContactlessFrontend("usb:054c:06c3") as clf:
        while True:
            try:
                clf.connect(rdwr={"on-connect": on_card_connect})
                time.sleep(0.5)   # 連続読み取り防止
            except KeyboardInterrupt:
                print("\n\n終了します。")
                break
            except Exception as e:
                print(f"[警告] {e}")
                time.sleep(1)


if __name__ == "__main__":
    main()
