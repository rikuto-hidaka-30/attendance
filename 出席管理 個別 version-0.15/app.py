"""
授業出席管理システム — NTAGタグ個別認証版
フロー:
  1. NFCスキャン待機画面でタグをかざす
  2. カードIDが学生データと一致 → その学生の登録画面へ自動遷移
  3. 「出席」ボタン → 出席時刻をExcelに記録
  4. 「退席」ボタン → 退席時刻をExcelに記録
起動: python app.py → http://localhost:5000
"""

import nfc, openpyxl, threading, time, os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, jsonify, render_template, request, redirect, url_for
from datetime import datetime

# ══════════════════════════════════════════
# 設定
# ══════════════════════════════════════════
EXCEL_FILE = "attendance.xlsx"
NFC_DEVICE = "usb:054c:06c3"

WEEKDAYS = ["月", "火", "水", "木", "金"]
PERIODS  = ["第1時限", "第2時限", "第3時限", "第4時限", "第5時限", "第6時限"]
TIMES    = ["09:40-10:30", "10:40-11:30", "11:40-12:30",
            "13:20-14:10", "14:20-15:10", "15:20-16:10"]

# ──────────────────────────────────────────
# 学生マスタ
# card_tag: NTAG215のカードID（16進数大文字）
# 初回スキャン時に自動登録される。事前に設定する場合はここに記載。
# ──────────────────────────────────────────
STUDENTS = [
    {"id": "20261101", "name": "佐藤 悠真",  "course": "情報システム科", "card_tag": "044CCD67CE2A81"},
    {"id": "20261102", "name": "鈴木 陽斗",  "course": "情報システム科", "card_tag": "044DCD67CE2A81"},
    {"id": "20261103", "name": "高橋 湊",    "course": "情報システム科", "card_tag": ""},
    {"id": "20261104", "name": "田中 蒼空",  "course": "情報システム科", "card_tag": ""},
    {"id": "20261201", "name": "伊藤 蓮",    "course": "総合ビジネス科", "card_tag": ""},
    {"id": "20261202", "name": "渡辺 結菜",  "course": "総合ビジネス科", "card_tag": ""},
    {"id": "20261203", "name": "山本 莉子",  "course": "総合ビジネス科", "card_tag": ""},
    {"id": "20261301", "name": "中村 美月",  "course": "スポーツ科",     "card_tag": ""},
    {"id": "20261302", "name": "小林 咲希",  "course": "スポーツ科",     "card_tag": ""},
    {"id": "20261303", "name": "加藤 心春",  "course": "スポーツ科",     "card_tag": ""},
]

# ══════════════════════════════════════════
# カラー定数
# ══════════════════════════════════════════
C_TITLE    = "1F3864"
C_HEADER   = "2F5496"
C_IN       = "E2EFDA"
C_OUT      = "FCE4D6"
C_PERIOD   = "EEF2FF"
C_ALT      = "F7F9FF"
DAY_COLORS = ["1E5799", "8B1A1A", "1A6B3A", "7B5E00", "4B1A7B"]

# ══════════════════════════════════════════
# アプリ状態
# ══════════════════════════════════════════
app        = Flask(__name__)
state_lock = threading.Lock()
excel_lock = threading.Lock()   # ← Excelファイルへの同時書き込み防止用（自動退席スレッドと排他制御）
state = {
    "nfc_running":    False,
    "status":         "待機中 — タグをかざしてください",
    "error":          None,
    # スキャンで検出された学生（遷移用）
    "detected_student": None,  # {id, name, course, card_tag}
    "just_detected":    False, # フロントへの通知フラグ
}

# ══════════════════════════════════════════
# Excel ユーティリティ
# ══════════════════════════════════════════
def bdr():
    s = Side(style="thin", color="B0B8D0")
    return Border(left=s, right=s, top=s, bottom=s)

def sc(ws, row, col, value="", bold=False, fg="1A1A2E", bg=None,
       align="center", fmt=None, size=10, italic=False):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=bold, italic=italic, color=fg, size=size)
    c.alignment = Alignment(horizontal=align, vertical="center")
    c.border    = bdr()
    if bg:  c.fill = PatternFill("solid", start_color=bg)
    if fmt: c.number_format = fmt
    return c

# ══════════════════════════════════════════
# 全員記録シート定数
# ══════════════════════════════════════════
ALL_SHEET_NAME = "📊 全員記録"

# 列番号（1-indexed）
AC_DATE    = 1   # A: 日付
AC_ID      = 2   # B: 学生ID
AC_NAME    = 3   # C: 名前
AC_COURSE  = 4   # D: コース
AC_WEEKDAY = 5   # E: 曜日
AC_PERIOD  = 6   # F: 時限
AC_TIME    = 7   # G: 時間帯
AC_IN      = 8   # H: 出席時間
AC_OUT     = 9   # I: 退席時間
AC_NOTE    = 10  # J: 備考

ALL_SHEET_HEADER_ROW = 2
ALL_SHEET_DATA_START = 3

def _make_all_sheet(wb):
    """全員記録シートを新規作成する"""
    # 学生一覧(index=0)の直後に挿入
    wa = wb.create_sheet(title=ALL_SHEET_NAME, index=1)
    wa.sheet_properties.tabColor = "375623"
    wa.sheet_view.showGridLines   = False

    # 列幅
    col_widths = {
        "A": 13, "B": 12, "C": 14, "D": 18,
        "E":  7, "F": 10, "G": 14, "H": 13, "I": 13, "J": 28,
    }
    for col, w in col_widths.items():
        wa.column_dimensions[col].width = w

    # 行1: タイトル
    wa.merge_cells("A1:J1")
    c = wa.cell(row=1, column=1, value="📊 全員出席記録")
    c.font      = Font(name="Arial", bold=True, color="FFFFFF", size=13)
    c.fill      = PatternFill("solid", start_color="1E3A1E")
    c.alignment = Alignment(horizontal="center", vertical="center")
    wa.row_dimensions[1].height = 34

    # 行2: 列ヘッダー
    headers = [
        (AC_DATE,    "日付",     "2F5496"),
        (AC_ID,      "学生ID",   "2F5496"),
        (AC_NAME,    "名前",     "2F5496"),
        (AC_COURSE,  "コース",   "2F5496"),
        (AC_WEEKDAY, "曜日",     "375623"),
        (AC_PERIOD,  "時限",     "375623"),
        (AC_TIME,    "時間帯",   "375623"),
        (AC_IN,      "出席時間", "1A7A3C"),
        (AC_OUT,     "退席時間", "C04010"),
        (AC_NOTE,    "備考",     "5C4A00"),
    ]
    for col, label, color in headers:
        sc(wa, ALL_SHEET_HEADER_ROW, col, label, bold=True, fg="FFFFFF", bg=color, size=10)
    wa.row_dimensions[ALL_SHEET_HEADER_ROW].height = 22
    wa.freeze_panes = "A3"
    return wa


def _ensure_all_sheet(wb):
    """全員記録シートがなければ作成して返す"""
    if ALL_SHEET_NAME in wb.sheetnames:
        return wb[ALL_SHEET_NAME]
    return _make_all_sheet(wb)


def _find_all_sheet_row(wa, date_str: str, student_name: str, period_idx: int) -> int | None:
    """全員記録シートから date×name×period の既存行を検索。なければ None"""
    period_label = PERIODS[period_idx]
    row = ALL_SHEET_DATA_START
    while True:
        d = wa.cell(row=row, column=AC_DATE).value
        n = wa.cell(row=row, column=AC_NAME).value
        p = wa.cell(row=row, column=AC_PERIOD).value
        if d is None and n is None:
            break
        if str(d) == date_str and n == student_name and p == period_label:
            return row
        row += 1
    return None


def _next_all_sheet_row(wa) -> int:
    """全員記録シートの次の空き行番号を返す"""
    row = ALL_SHEET_DATA_START
    while wa.cell(row=row, column=AC_DATE).value is not None:
        row += 1
    return row


def _write_all_sheet_row(wa, row: int, date_str: str, student: dict,
                         weekday: str, period_idx: int,
                         start_val=None, end_val=None, note_val=None):
    """全員記録シートの1行を書き込む"""
    period_label = PERIODS[period_idx]
    time_label   = TIMES[period_idx]
    bg = "F4FFF4" if (row % 2 == 0) else "FFFFFF"

    def _c(col, val, fill=None, fmt=None, align="center", fc="1A1A2E"):
        c = wa.cell(row=row, column=col, value=val)
        c.font      = Font(name="Arial", size=10, color=fc)
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border    = bdr()
        c.fill      = PatternFill("solid", start_color=fill or bg)
        if fmt:
            c.number_format = fmt
        return c

    _c(AC_DATE,    date_str,             fill="EEF4FF")
    _c(AC_ID,      student.get("id",""), fill="EEF4FF")
    _c(AC_NAME,    student.get("name",""), fill="EEF4FF", align="left")
    _c(AC_COURSE,  student.get("course",""), fill="EEF4FF", align="left")
    _c(AC_WEEKDAY, weekday,              fill="F0FAF0")
    _c(AC_PERIOD,  period_label,         fill="F0FAF0")
    _c(AC_TIME,    time_label,           fill="F0FAF0")

    if start_val is not None:
        _c(AC_IN,  start_val, fill=C_IN,  fmt="HH:MM:SS", fc="1A7A3C")
    else:
        _c(AC_IN,  "",        fill=C_IN)

    if end_val is not None:
        _c(AC_OUT, end_val,   fill=C_OUT, fmt="HH:MM:SS", fc="C04010")
    else:
        _c(AC_OUT, "",        fill=C_OUT)

    note_c = wa.cell(row=row, column=AC_NOTE, value=note_val or "")
    note_c.font      = Font(name="Arial", size=10)
    note_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_c.border    = bdr()
    note_c.fill      = PatternFill("solid", start_color="FFFDEB")
    wa.row_dimensions[row].height = 20


def record_all_sheet(wb, student_name: str, date_str: str,
                     weekday: str, period_idx: int, action: str, now):
    """全員記録シートへ出席/退席を書き込む。record_attendance() から呼ばれる。"""
    wa = _ensure_all_sheet(wb)

    # 学生情報を取得
    student = next((s for s in STUDENTS if s["name"] == student_name),
                   {"id": "", "name": student_name, "course": ""})

    row = _find_all_sheet_row(wa, date_str, student_name, period_idx)
    if row is None:
        row = _next_all_sheet_row(wa)
        _write_all_sheet_row(wa, row, date_str, student, weekday, period_idx)

    col = AC_IN if action == "start" else AC_OUT
    fc  = "1A7A3C" if action == "start" else "C04010"
    bg  = C_IN    if action == "start" else C_OUT
    c   = wa.cell(row=row, column=col, value=now)
    c.number_format = "HH:MM:SS"
    c.font          = Font(name="Arial", size=10, color=fc)
    c.fill          = PatternFill("solid", start_color=bg)
    c.alignment     = Alignment(horizontal="center", vertical="center")
    c.border        = bdr()


def save_note_all_sheet(wb, student_name: str, date_str: str,
                        weekday: str, period_idx: int, note: str):
    """全員記録シートへ備考を保存。api_save_note() から呼ばれる。"""
    wa = _ensure_all_sheet(wb)
    student = next((s for s in STUDENTS if s["name"] == student_name),
                   {"id": "", "name": student_name, "course": ""})

    row = _find_all_sheet_row(wa, date_str, student_name, period_idx)
    if row is None:
        row = _next_all_sheet_row(wa)
        _write_all_sheet_row(wa, row, date_str, student, weekday, period_idx, note_val=note)
        return
    c = wa.cell(row=row, column=AC_NOTE, value=note)
    c.font      = Font(name="Arial", size=10)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c.border    = bdr()
    c.fill      = PatternFill("solid", start_color="FFFDEB")


def ensure_excel():
    if os.path.exists(EXCEL_FILE):
        return
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    _make_master_sheet(wb)
    _make_all_sheet(wb)          # ← 全員記録シートを初期作成
    for s in STUDENTS:
        _make_student_sheet(wb, s["name"], s["id"])
    wb.save(EXCEL_FILE)

def _make_master_sheet(wb):
    wm = wb.create_sheet("📋 学生一覧", 0)
    wm.sheet_properties.tabColor = "C00000"
    wm.sheet_view.showGridLines   = False
    for cl, w in {"A": 6, "B": 16, "C": 14, "D": 22, "E": 22, "F": 14}.items():
        wm.column_dimensions[cl].width = w
    wm.merge_cells("A1:F1")
    c = wm.cell(row=1, column=1, value="学生マスタ")
    c.font = Font(name="Arial", bold=True, color="FFFFFF", size=14)
    c.fill = PatternFill("solid", start_color=C_TITLE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    wm.row_dimensions[1].height = 34
    for col, h in enumerate(["#", "学生ID", "名前", "タグID(NTAG215)", "コース", "備考"], 1):
        sc(wm, 2, col, h, bold=True, fg="FFFFFF", bg=C_HEADER)
    wm.row_dimensions[2].height = 22
    for i, s in enumerate(STUDENTS):
        r  = 3 + i
        bg = C_ALT if i % 2 == 0 else "FFFFFF"
        sc(wm, r, 1, i + 1,         bg=bg)
        sc(wm, r, 2, s["id"],       bg=bg, align="left")
        sc(wm, r, 3, s["name"],     bg=bg, align="left")
        sc(wm, r, 4, s["card_tag"], bg=bg, align="left")
        sc(wm, r, 5, s["course"],   bg=bg, align="left")
        sc(wm, r, 6, "",            bg=bg, align="left")
        wm.row_dimensions[r].height = 22
    wm.freeze_panes = "A3"

def _make_student_sheet(wb, name, student_id):
    """
    列構成: A=時限, B=時間帯,
            C,D=月(出席,退席), E,F=火, G,H=水, I,J=木, K,L=金,
            M=出席数, N=欠席数
    行構成: 1=タイトル, 2=曜日ヘッダー, 3=サブヘッダー,
            4〜9=第1〜6時限, 10=週集計
    """
    tab_colors = ["1F3864","2E5090","3A6BC7","4A7DD9","5A8FEB",
                  "1F5799","2E6BAA","3A7BC0","4A8BD5","5A9BEA"]
    ws = wb.create_sheet(title=name)
    ws.sheet_properties.tabColor = tab_colors[len(wb.sheetnames) % len(tab_colors)]
    ws.sheet_view.showGridLines   = False
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 15
    # 列構成: A=時限, B=時間帯
    # 曜日ごとに3列: [出席時間, 退席時間, 備考] × 5曜日
    # 月: C,D,E  火: F,G,H  水: I,J,K  木: L,M,N  金: O,P,Q
    # S=出席数, T=欠席数
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 15
    for d in range(5):
        base = 3 + d * 3  # C=3, F=6, I=9, L=12, O=15
        ws.column_dimensions[get_column_letter(base)    ].width = 12  # 出席
        ws.column_dimensions[get_column_letter(base + 1)].width = 12  # 退席
        ws.column_dimensions[get_column_letter(base + 2)].width = 18  # 備考
    ws.column_dimensions[get_column_letter(18)].width = 8   # S: 出席数
    ws.column_dimensions[get_column_letter(19)].width = 8   # T: 欠席数

    ws.merge_cells("A1:T1")
    c = ws.cell(row=1, column=1, value=f"出席管理表  —  {name}")
    c.font = Font(name="Arial", bold=True, color="FFFFFF", size=13)
    c.fill = PatternFill("solid", start_color=C_TITLE)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34

    ws.row_dimensions[2].height = 24
    sc(ws, 2, 1, "時限",   bold=True, fg="FFFFFF", bg=C_TITLE)
    sc(ws, 2, 2, "時間帯", bold=True, fg="FFFFFF", bg=C_TITLE)
    for d, (wday, dc) in enumerate(zip(WEEKDAYS, DAY_COLORS)):
        base = 3 + d * 3   # 3列ごと（出席/退席/備考）
        ws.merge_cells(start_row=2, start_column=base, end_row=2, end_column=base + 2)
        c = ws.cell(row=2, column=base, value=f"{wday}曜日")
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        c.fill = PatternFill("solid", start_color=dc)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr()
    sc(ws, 2, 18, "出席", bold=True, fg="FFFFFF", bg=C_TITLE)
    sc(ws, 2, 19, "欠席", bold=True, fg="FFFFFF", bg=C_TITLE)

    ws.row_dimensions[3].height = 20
    sc(ws, 3, 1, "", bold=True, fg="FFFFFF", bg=C_HEADER)
    sc(ws, 3, 2, "", bold=True, fg="FFFFFF", bg=C_HEADER)
    for d, dc in enumerate(DAY_COLORS):
        base = 3 + d * 3
        sc(ws, 3, base,     "出席時間", bold=True, fg="FFFFFF", bg=dc, size=9)
        sc(ws, 3, base + 1, "退席時間", bold=True, fg="FFFFFF", bg=dc, size=9)
        sc(ws, 3, base + 2, "備考",     bold=True, fg="FFFFFF", bg=dc, size=9)
    sc(ws, 3, 18, "回数", bold=True, fg="FFFFFF", bg=C_HEADER, size=9)
    sc(ws, 3, 19, "回数", bold=True, fg="FFFFFF", bg=C_HEADER, size=9)


    for i, (period, t) in enumerate(zip(PERIODS, TIMES)):
        r  = 4 + i
        bg = C_ALT if i % 2 == 0 else "FFFFFF"
        ws.row_dimensions[r].height = 24
        sc(ws, r, 1, period, bold=True, bg=C_PERIOD, fg="1F3864")
        sc(ws, r, 2, t, italic=True, bg=C_PERIOD, fg="444466", size=9)
        for d in range(5):
            base = 3 + d * 3   # 月:3, 火:6, 水:9, 木:12, 金:15
            cin  = ws.cell(row=r, column=base)
            cin.number_format = "HH:MM:SS"
            cin.fill      = PatternFill("solid", start_color=C_IN)
            cin.alignment = Alignment(horizontal="center", vertical="center")
            cin.border    = bdr()
            cout = ws.cell(row=r, column=base + 1)
            cout.number_format = "HH:MM:SS"
            cout.fill      = PatternFill("solid", start_color=C_OUT)
            cout.alignment = Alignment(horizontal="center", vertical="center")
            cout.border    = bdr()
            cnote = ws.cell(row=r, column=base + 2)
            cnote.fill      = PatternFill("solid", start_color="FFFDEB")
            cnote.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cnote.border    = bdr()

        in_cols = [get_column_letter(3 + d * 3) for d in range(5)]
        cnt = "+".join([f'IF({c}{r}<>"",1,0)' for c in in_cols])
        cm = ws.cell(row=r, column=18, value=f"={cnt}")
        cm.font = Font(name="Arial", size=10, bold=True, color="1A7A3C")
        cm.fill = PatternFill("solid", start_color="D6F0D6")
        cm.alignment = Alignment(horizontal="center", vertical="center")
        cm.border = bdr()
        cn = ws.cell(row=r, column=19, value=f"=5-({cnt})")
        cn.font = Font(name="Arial", size=10, bold=True, color="C0392B")
        cn.fill = PatternFill("solid", start_color="FFE0E0")
        cn.alignment = Alignment(horizontal="center", vertical="center")
        cn.border = bdr()

    r = 10
    ws.row_dimensions[r].height = 22
    ws.merge_cells(f"A{r}:B{r}")
    sc(ws, r, 1, "週合計", bold=True, fg="FFFFFF", bg=C_TITLE)
    for d in range(5):
        base = 3 + d * 3
        for offset, (bg_c, tc) in enumerate([(C_IN, "1A7A3C"), (C_OUT, "C04010")]):
            col   = base + offset
            col_l = get_column_letter(col)
            c = ws.cell(row=r, column=col, value=f'=COUNTA({col_l}4:{col_l}9)')
            c.font = Font(name="Arial", size=10, bold=True, color=tc)
            c.fill = PatternFill("solid", start_color=bg_c)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = bdr()
            c.number_format = '0"件"'
        sc(ws, r, base + 2, "", bg="FFFDEB")
    for col_idx, (bg_c, tc, formula) in enumerate(
        [("D6F0D6", "1A7A3C", "=SUM(R4:R9)"),
         ("FFE0E0", "C0392B", "=SUM(S4:S9)")], 18
    ):
        c = ws.cell(row=r, column=col_idx, value=formula)
        c.font = Font(name="Arial", size=10, bold=True, color=tc)
        c.fill = PatternFill("solid", start_color=bg_c)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr()
        c.number_format = '0"回"'
    ws.freeze_panes = "C4"

# ══════════════════════════════════════════
# 日付別セクション（学生シート内・行12以降）
# ══════════════════════════════════════════
# 列構成（既存表と同じA〜T列を流用）:
#   A=日付, B=曜日, C=時限, D=時間帯,
#   E=出席時間, F=退席時間, G=備考
# 行12: セクションタイトル
# 行13: 列ヘッダー
# 行14〜: 記録データ（登録順に追記）

DATE_SECTION_TITLE_ROW  = 12
DATE_SECTION_HEADER_ROW = 13
DATE_SECTION_DATA_START = 14

# 日付別セクションで使う列番号（1-indexed）
DC_DATE    = 1   # A: 日付
DC_WEEKDAY = 2   # B: 曜日
DC_PERIOD  = 3   # C: 時限
DC_TIME    = 4   # D: 時間帯
DC_IN      = 5   # E: 出席時間
DC_OUT     = 6   # F: 退席時間
DC_NOTE    = 7   # G: 備考

def _ensure_date_section(ws):
    """
    学生シートに日付別セクションが未作成なら作成する。
    行12: タイトル行
    行13: 列ヘッダー行
    """
    # 既にタイトルが書かれていれば何もしない
    if ws.cell(row=DATE_SECTION_TITLE_ROW, column=1).value == "📅 日付別出席記録":
        return

    # ── 行11: 空白スペーサー ──
    ws.row_dimensions[11].height = 10

    # ── 行12: セクションタイトル ──
    ws.merge_cells(
        start_row=DATE_SECTION_TITLE_ROW, start_column=1,
        end_row=DATE_SECTION_TITLE_ROW,   end_column=7
    )
    c = ws.cell(row=DATE_SECTION_TITLE_ROW, column=1,
                value="📅 日付別出席記録")
    c.font      = Font(name="Arial", bold=True, color="FFFFFF", size=12)
    c.fill      = PatternFill("solid", start_color="1F4E79")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = bdr()
    ws.row_dimensions[DATE_SECTION_TITLE_ROW].height = 28

    # ── 行13: 列ヘッダー ──
    headers = [
        (DC_DATE,    "日付",     "2F5496", 14),
        (DC_WEEKDAY, "曜日",     "2F5496",  7),
        (DC_PERIOD,  "時限",     "2F5496", 10),
        (DC_TIME,    "時間帯",   "2F5496", 14),
        (DC_IN,      "出席時間", "1A7A3C", 13),
        (DC_OUT,     "退席時間", "C04010", 13),
        (DC_NOTE,    "備考",     "5C4A00", 24),
    ]
    for col, label, color, width in headers:
        sc(ws, DATE_SECTION_HEADER_ROW, col,
           label, bold=True, fg="FFFFFF", bg=color, size=9)
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[DATE_SECTION_HEADER_ROW].height = 18


def _find_dated_row_in_sheet(ws, date_str: str, period_idx: int) -> int | None:
    """
    学生シートの日付別セクションから date_str × period_label の行を検索。
    見つかれば行番号、なければ None。
    """
    period_label = PERIODS[period_idx]
    row = DATE_SECTION_DATA_START
    while True:
        val_date   = ws.cell(row=row, column=DC_DATE).value
        val_period = ws.cell(row=row, column=DC_PERIOD).value
        if val_date is None and val_period is None:
            break   # 空行 = データ終端
        if str(val_date) == date_str and val_period == period_label:
            return row
        row += 1
    return None


def _next_dated_row_in_sheet(ws) -> int:
    """日付別セクションの次の空き行番号を返す"""
    row = DATE_SECTION_DATA_START
    while ws.cell(row=row, column=DC_DATE).value is not None:
        row += 1
    return row


def _write_dated_row(ws, row: int, date_str: str, weekday: str,
                     period_idx: int, start_val=None, end_val=None, note_val=None):
    """日付別セクションの1行を書き込む（新規行の初期化）"""
    period_label = PERIODS[period_idx]
    time_label   = TIMES[period_idx]
    bg = "F0F6FF" if (row % 2 == 0) else "FFFFFF"

    def _cell(col, val, fill_color=None, fmt=None, align="center", font_color="1A1A2E"):
        c = ws.cell(row=row, column=col, value=val)
        c.font      = Font(name="Arial", size=10, color=font_color)
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border    = bdr()
        c.fill      = PatternFill("solid", start_color=fill_color or bg)
        if fmt:
            c.number_format = fmt
        return c

    _cell(DC_DATE,    date_str,     fill_color="EEF4FF")
    _cell(DC_WEEKDAY, weekday,      fill_color="EEF4FF")
    _cell(DC_PERIOD,  period_label, fill_color="EEF4FF")
    _cell(DC_TIME,    time_label)

    if start_val is not None:
        _cell(DC_IN,  start_val, fill_color=C_IN,  fmt="HH:MM:SS", font_color="1A7A3C")
    else:
        _cell(DC_IN,  "",        fill_color=C_IN)

    if end_val is not None:
        _cell(DC_OUT, end_val,   fill_color=C_OUT, fmt="HH:MM:SS", font_color="C04010")
    else:
        _cell(DC_OUT, "",        fill_color=C_OUT)

    note_c = ws.cell(row=row, column=DC_NOTE, value=note_val or "")
    note_c.font      = Font(name="Arial", size=10)
    note_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    note_c.border    = bdr()
    note_c.fill      = PatternFill("solid", start_color="FFFDEB")
    ws.row_dimensions[row].height = 20


def record_attendance_dated(wb, student_name: str, date_str: str,
                            weekday: str, period_idx: int, action: str, now):
    """
    学生シート内の日付別セクション（行12以降）へ出席/退席を記録。
    record_attendance() から呼ばれる。
    """
    ws = wb[student_name]
    _ensure_date_section(ws)

    row = _find_dated_row_in_sheet(ws, date_str, period_idx)
    if row is None:
        row = _next_dated_row_in_sheet(ws)
        _write_dated_row(ws, row, date_str, weekday, period_idx)

    col = DC_IN if action == "start" else DC_OUT
    fc  = "1A7A3C" if action == "start" else "C04010"
    bg  = C_IN    if action == "start" else C_OUT
    c   = ws.cell(row=row, column=col, value=now)
    c.number_format = "HH:MM:SS"
    c.font          = Font(name="Arial", size=10, color=fc)
    c.fill          = PatternFill("solid", start_color=bg)
    c.alignment     = Alignment(horizontal="center", vertical="center")
    c.border        = bdr()


def save_note_dated(wb, student_name: str, date_str: str,
                    weekday: str, period_idx: int, note: str):
    """
    学生シート内の日付別セクションへ備考を保存。
    api_save_note() から呼ばれる。
    """
    ws = wb[student_name]
    _ensure_date_section(ws)

    row = _find_dated_row_in_sheet(ws, date_str, period_idx)
    if row is None:
        row = _next_dated_row_in_sheet(ws)
        _write_dated_row(ws, row, date_str, weekday, period_idx, note_val=note)
        return
    c = ws.cell(row=row, column=DC_NOTE, value=note)
    c.font      = Font(name="Arial", size=10)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c.border    = bdr()
    c.fill      = PatternFill("solid", start_color="FFFDEB")


def get_student_records_by_date(name: str) -> dict:
    """
    学生シートの日付別セクション（行14以降）から
    { "YYYY-MM-DD": [ {period, time, period_idx, weekday, start, end, note} ] }
    を返す。セクション未作成の場合は空辞書。
    """
    ensure_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    if name not in wb.sheetnames:
        return {}
    ws = wb[name]

    # タイトル行が存在しなければセクション未作成
    if ws.cell(row=DATE_SECTION_TITLE_ROW, column=1).value != "📅 日付別出席記録":
        return {}

    def fmt(v):
        return v.strftime("%H:%M:%S") if hasattr(v, "strftime") else (str(v) if v else "")

    result = {}
    row = DATE_SECTION_DATA_START
    while True:
        date_val   = ws.cell(row=row, column=DC_DATE).value
        period_val = ws.cell(row=row, column=DC_PERIOD).value
        if date_val is None and period_val is None:
            break
        if date_val is None:
            row += 1
            continue

        date_key    = str(date_val).strip()
        weekday_val = ws.cell(row=row, column=DC_WEEKDAY).value or ""
        time_val    = ws.cell(row=row, column=DC_TIME).value    or ""
        start_val   = ws.cell(row=row, column=DC_IN).value
        end_val     = ws.cell(row=row, column=DC_OUT).value
        note_val    = ws.cell(row=row, column=DC_NOTE).value    or ""

        try:
            period_idx = PERIODS.index(period_val)
        except (ValueError, TypeError):
            period_idx = -1

        if date_key not in result:
            result[date_key] = []
        result[date_key].append({
            "period":     period_val  or "",
            "time":       time_val,
            "period_idx": period_idx,
            "weekday":    weekday_val,
            "start":      fmt(start_val),
            "end":        fmt(end_val),
            "note":       note_val,
        })
        row += 1
    return result

# ══════════════════════════════════════════
# タグID ↔ 学生 の照合
# ══════════════════════════════════════════
def find_student_by_tag(card_id: str):
    """
    カードIDに一致する学生を返す。
    Excelのタグ列も参照してマスタと照合する。
    """
    # まずメモリ上のSTUDENTSで検索
    for s in STUDENTS:
        if s["card_tag"] and s["card_tag"].upper() == card_id.upper():
            return s

    # 次にExcel（📋 学生一覧）のタグ列で検索
    if not os.path.exists(EXCEL_FILE):
        return None
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
        ws = wb["📋 学生一覧"]
        for row in ws.iter_rows(min_row=3, values_only=True):
            # row: [#, id, name, tag_id, course, note]
            if row[3] and str(row[3]).upper() == card_id.upper():
                return {"id": row[1], "name": row[2],
                        "course": row[4] or "", "card_tag": row[3]}
    except Exception:
        pass
    return None

def is_tag_already_used(card_id: str, exclude_student_name: str = "") -> str | None:
    """
    指定したタグIDがすでに別の学生に登録されているか確認する。
    exclude_student_name に一致する学生は重複チェックから除外する
    （＝本人のタグ更新は許可するため）。
    重複していれば使用中の学生名を返す。なければ None。
    """
    ensure_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb["📋 学生一覧"]
    for row in ws.iter_rows(min_row=3, values_only=True):
        name = row[2]
        tag  = row[3]
        if not name or not tag:
            continue
        if name == exclude_student_name:
            continue
        if str(tag).upper() == card_id.upper():
            return name
    return None


def register_tag_to_student(student_name: str, card_id: str,
                            student_id: str = "", course: str = "") -> bool:
    """
    学生一覧シートのタグID列にカードIDを書き込む。
    学生が存在しない場合は新規行を追加して学生シートも作成する。
    戻り値: True=既存更新, False=新規追加
    """
    with excel_lock:
        ensure_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["📋 学生一覧"]

        # 既存学生を検索
        for row in ws.iter_rows(min_row=3):
            if row[2].value == student_name:
                row[3].value = card_id
                wb.save(EXCEL_FILE)
                return True  # 既存更新

        # 見つからない → 新規追加
        next_row = 3
        while ws.cell(row=next_row, column=3).value is not None:
            next_row += 1

        seq = next_row - 2  # 連番（1始まり）
        bg  = C_ALT if (seq % 2 == 1) else "FFFFFF"
        sc(ws, next_row, 1, seq,          bg=bg)
        sc(ws, next_row, 2, student_id,   bg=bg, align="left")
        sc(ws, next_row, 3, student_name, bg=bg, align="left")
        sc(ws, next_row, 4, card_id,      bg=bg, align="left")
        sc(ws, next_row, 5, course,       bg=bg, align="left")
        sc(ws, next_row, 6, "",           bg=bg, align="left")
        ws.row_dimensions[next_row].height = 22

        # 学生個別シートも作成
        if student_name not in wb.sheetnames:
            _make_student_sheet(wb, student_name, student_id)

        wb.save(EXCEL_FILE)
        return False  # 新規追加

def get_students():
    ensure_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb["📋 学生一覧"]
    return [
        {"id": row[1] or "", "name": row[2] or "",
         "card_tag": row[3] or "", "course": row[4] or ""}
        for row in ws.iter_rows(min_row=3, values_only=True)
        if row[2]
    ]

def get_student_records(name: str):
    ensure_excel()
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    if name not in wb.sheetnames:
        return {}
    ws = wb[name]
    def fmt(v, f):
        return v.strftime(f) if hasattr(v, "strftime") else (str(v) if v else "")
    result = {}
    for d, wday in enumerate(WEEKDAYS):
        base = 3 + d * 3   # 月:3, 火:6, 水:9, 木:12, 金:15
        periods = []
        for i, (period, t) in enumerate(zip(PERIODS, TIMES)):
            r = 4 + i
            periods.append({
                "period":     period,
                "time":       t,
                "period_idx": i,
                "start": fmt(ws.cell(row=r, column=base).value,     "%H:%M:%S"),
                "end":   fmt(ws.cell(row=r, column=base + 1).value, "%H:%M:%S"),
                "note":       ws.cell(row=r, column=base + 2).value or "",
            })
        result[wday] = periods
    return result

# ══════════════════════════════════════════
# 出席記録
# ══════════════════════════════════════════

#追加：授業時間外登録無効
def can_attend(period_idx):
    """
    授業開始から10分以内だけ出席可能
    """

    start_str = TIMES[period_idx].split("-")[0]

    now = datetime.now()

    start_time = datetime.strptime(
        f"{now:%Y-%m-%d} {start_str}",
        "%Y-%m-%d %H:%M"
    )

    diff = (now - start_time).total_seconds()

    return 0 <= diff <= 600

def record_attendance(student_name: str, weekday: str,
                      period_idx: int, action: str):
    """
    action: "start" → 出席時刻を記録
            "end"   → 退席時刻を記録
    """
    with excel_lock:
        ensure_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        if student_name not in wb.sheetnames:
            _make_student_sheet(wb, student_name, "")
        ws      = wb[student_name]
        now     = datetime.now()
        day_idx = WEEKDAYS.index(weekday)
        base    = 3 + day_idx * 3   # 月:3, 火:6, 水:9, 木:12, 金:15
        row     = 4 + period_idx

        in_cell  = ws.cell(row=row, column=base)
        out_cell = ws.cell(row=row, column=base + 1)

        def style_time(c, bg):
            c.number_format = "HH:MM:SS"
            c.font          = Font(name="Arial", size=10)
            c.fill          = PatternFill("solid", start_color=bg)
            c.alignment     = Alignment(horizontal="center", vertical="center")
            c.border        = bdr()

        if action == "start":
            if not can_attend(period_idx):
                return False, ("出席登録可能時間外です") #追加：授業時間外登録
            if in_cell.value is not None:
                return False, "この時限の出席はすでに記録されています"
            in_cell.value = now
            style_time(in_cell, C_IN)
        elif action == "end":
            if in_cell.value is None:
                return False, "出席が記録されていません。先に出席登録してください"
            if out_cell.value is not None:
                return False, "この時限の退席はすでに記録されています"
            out_cell.value = now
            style_time(out_cell, C_OUT)
        else:
            return False, "不正なアクションです"

        # 学生シート内の日付別セクション（行12以降）にも記録
        date_str = now.strftime("%Y-%m-%d")
        record_attendance_dated(wb, student_name, date_str, weekday, period_idx, action, now)

        # 全員記録シートにも記録
        record_all_sheet(wb, student_name, date_str, weekday, period_idx, action, now)

        wb.save(EXCEL_FILE)
        return True, now.strftime("%H:%M:%S")

# ══════════════════════════════════════════
# 自動退席（退席ボタン押し忘れ対策）
# ══════════════════════════════════════════
AUTO_CHECKOUT_NOTE = "⏰自動退席"
AUTO_CHECKOUT_INTERVAL_SEC = 60   # 何秒ごとにチェックするか

def auto_checkout_all():
    """
    現在時刻が各時限の授業終了時刻を過ぎているのに退席が未記録の学生を、
    自動的に「退席」扱いにする。退席時刻は実行時刻ではなく、
    その時限の授業終了時刻（TIMES の終了側）を記録する。
    バックグラウンドスレッド（auto_checkout_loop）から定期的に呼ばれる。
    """
    now      = datetime.now()
    wday_idx = now.weekday()          # 0=月 … 4=金, 5=土, 6=日
    if wday_idx >= len(WEEKDAYS):
        return                        # 土日は対象外
    weekday  = WEEKDAYS[wday_idx]
    date_str = now.strftime("%Y-%m-%d")

    with excel_lock:
        ensure_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        changed = False

        for s in STUDENTS:
            name = s["name"]
            if name not in wb.sheetnames:
                continue
            ws   = wb[name]
            base = 3 + wday_idx * 3   # 月:3, 火:6, 水:9, 木:12, 金:15

            for period_idx, time_range in enumerate(TIMES):
                end_str = time_range.split("-")[1]
                end_dt  = datetime.strptime(f"{now:%Y-%m-%d} {end_str}", "%Y-%m-%d %H:%M")
                if now < end_dt:
                    continue   # まだその時限は終了していない

                row      = 4 + period_idx
                in_cell  = ws.cell(row=row, column=base)
                out_cell = ws.cell(row=row, column=base + 1)

                if in_cell.value is None or out_cell.value is not None:
                    continue   # 出席していない、またはすでに退席記録済み

                # ── 自動退席処理 ──
                out_cell.value       = end_dt
                out_cell.number_format = "HH:MM:SS"
                out_cell.font         = Font(name="Arial", size=10, color="C04010")
                out_cell.fill         = PatternFill("solid", start_color=C_OUT)
                out_cell.alignment    = Alignment(horizontal="center", vertical="center")
                out_cell.border       = bdr()

                # 備考欄に自動退席の印を付ける（既存メモがあれば末尾に追記）
                note_cell = ws.cell(row=row, column=base + 2)
                existing_note = (note_cell.value or "").strip()
                if AUTO_CHECKOUT_NOTE not in existing_note:
                    new_note = (existing_note + " " + AUTO_CHECKOUT_NOTE).strip() if existing_note else AUTO_CHECKOUT_NOTE
                else:
                    new_note = existing_note
                note_cell.value      = new_note
                note_cell.fill       = PatternFill("solid", start_color="FFFDEB")
                note_cell.alignment  = Alignment(horizontal="left", vertical="center", wrap_text=True)
                note_cell.border     = bdr()

                # 日付別セクション・全員記録シートにも反映
                record_attendance_dated(wb, name, date_str, weekday, period_idx, "end", end_dt)
                record_all_sheet(wb, name, date_str, weekday, period_idx, "end", end_dt)
                save_note_dated(wb, name, date_str, weekday, period_idx, new_note)
                save_note_all_sheet(wb, name, date_str, weekday, period_idx, new_note)

                changed = True
                print(f"⏰ 自動退席: {name} / {weekday}曜 {PERIODS[period_idx]}")

        if changed:
            wb.save(EXCEL_FILE)


def auto_checkout_loop():
    """AUTO_CHECKOUT_INTERVAL_SEC 秒ごとに auto_checkout_all() を実行し続ける常駐スレッド"""
    while True:
        try:
            auto_checkout_all()
        except Exception as e:
            print(f"❌ 自動退席処理でエラー: {e}")
        time.sleep(AUTO_CHECKOUT_INTERVAL_SEC)


# ══════════════════════════════════════════
# NFC スレッド（常時待機・タグ検出で学生を特定）
# ══════════════════════════════════════════
def on_card_connect(tag):
    """タグ検出時のコールバック"""
    card_id = tag.identifier.hex().upper()
    student = find_student_by_tag(card_id)

    with state_lock:
        if student:
            state["detected_student"] = student
            state["just_detected"]    = True
            state["status"] = f"✅ {student['name']} を認識しました"
            state["error"]  = None
        else:
            # 未登録タグ → カードIDを通知してフロントで紐付け案内
            state["detected_student"] = None
            state["just_detected"]    = False
            state["status"] = f"⚠️ 未登録タグ: {card_id}"
            state["error"]  = f"unregistered:{card_id}"
    return False   # タグを即解放

def nfc_loop():
    with state_lock:
        state["nfc_running"] = True
        state["error"]       = None
        state["status"]      = "待機中 — タグをかざしてください"

    while state["nfc_running"]:
        try:
            with nfc.ContactlessFrontend(NFC_DEVICE) as clf:
                clf.connect(rdwr={"on-connect": on_card_connect})
            time.sleep(1.5)   # タグ解放後のクールタイム
        except Exception as e:
            with state_lock:
                state["status"] = f"❌ NFCエラー: {e}"
                state["error"]  = str(e)
            time.sleep(3.0)

# ══════════════════════════════════════════
# Flask ルート
# ══════════════════════════════════════════
@app.route("/")
def index():
    """NFCスキャン待機画面"""
    return render_template("index.html")

@app.route("/register")
def register():
    """出席登録画面（学生選択画面からも遷移可能）"""
    return render_template("register.html")

@app.route("/calendar")
def calendar():
    return render_template("calendar.html")

@app.route("/tag-register")
def tag_register():
    """タグ登録画面"""
    return render_template("tag_register.html")

@app.route("/scan")
def scan():

    student_id = request.args.get("id")

    if not student_id:
        return "学生IDがありません"

    students = get_students()

    student = next(
        (s for s in students if s["id"] == student_id),
        None
    )

    if not student:
        return "学生が見つかりません"

    return redirect(
        url_for(
            "register",
            name=student["name"]
        )
    )
# @app.route("/scan")
# def scan():
#     card_tag = request.args.get("tag")

#     if not card_tag:
#         return "タグ情報がありません"

#     student = find_student_by_tag(card_tag)

#     if not student:
#         return "未登録タグです"

#     return redirect(
#         url_for(
#             "register",
#             student_name=student["name"]
#         )
#     )
# ── NFC制御 ──
@app.route("/api/nfc/start", methods=["POST"])
def api_nfc_start():
    if not state["nfc_running"]:
        threading.Thread(target=nfc_loop, daemon=True).start()
        time.sleep(0.3)
    return jsonify({"ok": True})

@app.route("/api/nfc/stop", methods=["POST"])
def api_nfc_stop():
    with state_lock:
        state["nfc_running"] = False
        state["status"]      = "停止中"
    return jsonify({"ok": True})

@app.route("/api/status")
def api_status():
    """ポーリング用ステータス。タグ検出時は学生情報も返す"""
    with state_lock:
        data = {
            "nfc_running":      state["nfc_running"],
            "status":           state["status"],
            "error":            state["error"],
            "just_detected":    state["just_detected"],
            "detected_student": state["detected_student"],
        }
        # フラグをリセット（1回だけ通知）
        state["just_detected"] = False
    return jsonify(data)

# ── 学生データ ──
@app.route("/api/students")
def api_students():
    return jsonify(get_students())

@app.route("/api/records/<student_name>")
def api_records(student_name):
    return jsonify(get_student_records(student_name))

@app.route("/api/records_by_date/<student_name>")
def api_records_by_date(student_name):
    """日付別出席記録を返す: { "YYYY-MM-DD": [{period,time,period_idx,start,end,note}] }"""
    return jsonify(get_student_records_by_date(student_name))

# ── タグ登録（未登録タグを学生に紐付け、学生が未登録なら新規追加）──
@app.route("/api/tag/register", methods=["POST"])
def api_tag_register():
    """
    body: { "student_name": "佐藤 悠真", "card_tag": "AABBCCDD",
            "student_id": "20261101", "course": "情報システム科" }
    学生が既存 → タグIDを更新
    学生が未登録 → 学生一覧・個別シートを新規作成してタグIDも登録
    """
    data         = request.json
    student_name = data.get("student_name", "").strip()
    card_tag     = data.get("card_tag", "").upper().strip()
    student_id   = data.get("student_id", "").strip()
    course       = data.get("course", "").strip()

    if not student_name or not card_tag:
        return jsonify({"ok": False, "error": "student_nameとcard_tagが必要です"})

    # 他の学生がすでに使用しているタグIDなら拒否（本人の更新は許可）
    used_by = is_tag_already_used(card_tag, exclude_student_name=student_name)
    if used_by:
        return jsonify({
            "ok": False,
            "error": f"このタグIDはすでに「{used_by}」に登録されています"
        })

    is_existing = register_tag_to_student(student_name, card_tag, student_id, course)

    # メモリ上のSTUDENTSも更新
    for s in STUDENTS:
        if s["name"] == student_name:
            s["card_tag"] = card_tag
            break
    else:
        # 新規追加の場合はメモリにも追記
        STUDENTS.append({"id": student_id, "name": student_name,
                         "course": course, "card_tag": card_tag})

    return jsonify({"ok": True, "created": not is_existing})

# ── 出席・退席記録 ──
@app.route("/api/record", methods=["POST"])
def api_record():
    """
    body: {
        "student_name": "佐藤 悠真",
        "weekday":      "月",
        "period_idx":   0,
        "action":       "start" or "end"
    }
    """
    data         = request.json
    student_name = data.get("student_name")
    weekday      = data.get("weekday")
    period_idx   = data.get("period_idx")
    action       = data.get("action")   # "start" or "end"

    if not all([student_name, weekday, action is not None, period_idx is not None]):
        return jsonify({"ok": False, "error": "パラメータが不足しています"})

    ok, result = record_attendance(student_name, weekday, period_idx, action)
    if not ok:
        return jsonify({"ok": False, "error": result})

    label = "出席" if action == "start" else "退席"
    return jsonify({
        "ok":      True,
        "action":  action,
        "label":   label,
        "time":    result,
        "message": f"✅ {student_name} / {weekday}曜 {PERIODS[period_idx]} / {label}を記録（{result}）"
    })

# ── 備考保存 ──
@app.route("/api/note", methods=["POST"])
def api_save_note():
    """
    body: {
        "student_name": "佐藤 悠真",
        "weekday":      "月",
        "period_idx":   0,
        "note":         "メモ内容"
    }
    """
    data         = request.json
    student_name = data.get("student_name")
    weekday      = data.get("weekday")
    period_idx   = data.get("period_idx")
    note         = data.get("note", "")

    if not all([student_name, weekday, period_idx is not None]):
        return jsonify({"ok": False, "error": "パラメータが不足しています"})

    with excel_lock:
        ensure_excel()
        wb = openpyxl.load_workbook(EXCEL_FILE)
        if student_name not in wb.sheetnames:
            return jsonify({"ok": False, "error": "学生シートが見つかりません"})

        ws      = wb[student_name]
        day_idx = WEEKDAYS.index(weekday)
        base    = 3 + day_idx * 3   # 備考列 = base + 2
        row     = 4 + period_idx

        c = ws.cell(row=row, column=base + 2, value=note)
        c.fill      = PatternFill("solid", start_color="FFFDEB")
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c.border    = bdr()

        # 学生シート内の日付別セクション（行12以降）へも保存（今日の日付を使用）
        date_str = datetime.now().strftime("%Y-%m-%d")
        save_note_dated(wb, student_name, date_str, weekday, period_idx, note)

        # 全員記録シートへも保存
        save_note_all_sheet(wb, student_name, date_str, weekday, period_idx, note)

        wb.save(EXCEL_FILE)
    return jsonify({"ok": True})

# ── 設定値をフロントへ ──
@app.route("/api/config")
def api_config():
    return jsonify({
        "weekdays": WEEKDAYS,
        "periods":  PERIODS,
        "times":    TIMES,
    })

if __name__ == "__main__":
    # print("備考版")
    print("=" * 54)
    print("  授業出席管理システム — NTAGタグ個別認証版")
    print("  http://localhost:5000")
    print("=" * 54)
    ensure_excel()

    # 退席ボタン押し忘れによる自動退席スレッドを開始
    threading.Thread(target=auto_checkout_loop, daemon=True).start()
    print(f"  ⏰ 自動退席チェック: {AUTO_CHECKOUT_INTERVAL_SEC}秒ごとに実行")

    app.run(host="0.0.0.0", port=5000, debug=False)
