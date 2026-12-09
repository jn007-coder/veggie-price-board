from datetime import datetime, timedelta
import json
import os
import time
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

# ==========================================
# 1. 기본 설정 및 보안 설정
# ==========================================
st.set_page_config(
    page_title="야채 시세판",
    page_icon="🥬",
    layout="centered",
    initial_sidebar_state="collapsed",
)


def get_secret_safe(key, default=None):
    """secrets.toml 파일이 없어도 에러 없이 안전하게 값을 가져옵니다."""
    try:
        if key in st.secrets:
            return st.secrets[key]
    except Exception:
        pass
    return default


ADMIN_PASSWORD = get_secret_safe("ADMIN_PASSWORD", "admin1234!")
CSV_BACKUP_FILE = "veggie_prices_db.csv"
CONFIG_FILE = "veggie_config.json"

COLUMNS = [
    "id",
    "날짜",
    "품목",
    "입력중량",
    "단위",
    "환산중량_kg",
    "총금액_PHP",
    "kg당단가_PHP",
]


# ==========================================
# 2. 설정(Config) 및 데이터(Google Sheets / CSV) 연동
# ==========================================
def load_config():
    default_cfg = {
        "decimal_places": 1,  # 1: 소수점 첫째 자리 (₱120.0), 0: 정수 (₱120)
        "warn_ratio": 3.0,    # 급등/급락 경고 배율
        "hidden_items": [],   # 홈에서 숨긴 품목
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                default_cfg.update(saved)
        except Exception:
            pass
    return default_cfg


def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


@st.cache_resource(show_spinner=False)
def get_gsheet_spreadsheet():
    """Secrets에 gcp_service_account와 sheet_url(또는 sheet_id)이 있으면 Google Sheets 연결"""
    raw_gcp = get_secret_safe("gcp_service_account", None)
    if raw_gcp is None:
        return None, "secrets.toml에 [gcp_service_account] 항목이 없습니다."

    creds_dict = dict(raw_gcp)
    if "private_key" in creds_dict and isinstance(creds_dict["private_key"], str):
        creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)

    sheet_url = get_secret_safe("sheet_url", None)
    sheet_id = get_secret_safe("sheet_id", None)

    if sheet_url:
        sh = client.open_by_url(sheet_url)
    elif sheet_id:
        sh = client.open_by_key(sheet_id)
    else:
        return None, "secrets.toml에 sheet_url 또는 sheet_id가 없습니다."

    ws = sh.sheet1
    existing_headers = ws.row_values(1)
    if existing_headers != COLUMNS:
        ws.clear()
        ws.append_row(COLUMNS)
        format_main_worksheet(sh, ws, 1)
    return sh, None


def format_main_worksheet(sh, ws, total_rows):
    """원본 데이터 시트에 헤더 강조, 틀 고정, 통화/중량 서식, 테두리, 열 너비 자동 맞춤 적용"""
    try:
        sheet_id = ws.id
        end_row = max(total_rows, 2)
        requests = [
            # 1행 고정
            {
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": sheet_id,
                        "gridProperties": {"frozenRowCount": 1},
                    },
                    "fields": "gridProperties.frozenRowCount",
                }
            },
            # 헤더 스타일 (진한 녹색 배경 + 흰색 굵은 글씨 + 가운데 정렬)
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 0,
                        "endRowIndex": 1,
                        "startColumnIndex": 0,
                        "endColumnIndex": len(COLUMNS),
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": {"red": 0.11, "green": 0.37, "blue": 0.23},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE",
                            "textFormat": {
                                "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0},
                                "bold": True,
                                "fontSize": 10,
                            },
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)",
                }
            },
            # 데이터 영역 기본 정렬 및 글꼴
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 0,
                        "endColumnIndex": len(COLUMNS),
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "verticalAlignment": "MIDDLE",
                            "textFormat": {"fontSize": 10},
                        }
                    },
                    "fields": "userEnteredFormat(verticalAlignment,textFormat)",
                }
            },
            # 날짜(B열), 단위(E열) 가운데 정렬
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 1,
                        "endColumnIndex": 2,
                    },
                    "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                    "fields": "userEnteredFormat.horizontalAlignment",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 4,
                        "endColumnIndex": 5,
                    },
                    "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                    "fields": "userEnteredFormat.horizontalAlignment",
                }
            },
            # 금액 열(G, H열) 페소 통화 서식
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 6,
                        "endColumnIndex": 8,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "₱#,##0.0"},
                            "horizontalAlignment": "RIGHT",
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)",
                }
            },
            # 중량 열(D, F열) 숫자 서식
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 3,
                        "endColumnIndex": 4,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "#,##0.##"},
                            "horizontalAlignment": "RIGHT",
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 5,
                        "endColumnIndex": 6,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "#,##0.000"},
                            "horizontalAlignment": "RIGHT",
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)",
                }
            },
            # 전체 테두리
            {
                "updateBorders": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 0,
                        "endRowIndex": end_row,
                        "startColumnIndex": 0,
                        "endColumnIndex": len(COLUMNS),
                    },
                    "top": {"style": "SOLID", "color": {"red": 0.82, "green": 0.84, "blue": 0.86}},
                    "bottom": {"style": "SOLID", "color": {"red": 0.82, "green": 0.84, "blue": 0.86}},
                    "left": {"style": "SOLID", "color": {"red": 0.82, "green": 0.84, "blue": 0.86}},
                    "right": {"style": "SOLID", "color": {"red": 0.82, "green": 0.84, "blue": 0.86}},
                    "innerHorizontal": {"style": "SOLID", "color": {"red": 0.90, "green": 0.91, "blue": 0.93}},
                    "innerVertical": {"style": "SOLID", "color": {"red": 0.90, "green": 0.91, "blue": 0.93}},
                }
            },
            # 열 너비 자동 조정
            {
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": sheet_id,
                        "dimension": "COLUMNS",
                        "startIndex": 0,
                        "endIndex": len(COLUMNS),
                    }
                }
            },
        ]
        sh.batch_update({"requests": requests})
    except Exception:
        pass


def update_summary_worksheet(sh, df_clean):
    """품목별 최신 단가·등락률·평균·최고·최저를 정리한 '품목별_요약' 탭 자동 갱신"""
    try:
        summary_title = "품목별_요약"
        try:
            ws_sum = sh.worksheet(summary_title)
        except gspread.WorksheetNotFound:
            ws_sum = sh.add_worksheet(title=summary_title, rows=200, cols=10)

        sum_headers = [
            "품목",
            "최근구매일",
            "최근_1kg단가",
            "직전대비_등락률(%)",
            "평균_1kg단가",
            "최저_1kg단가",
            "최고_1kg단가",
            "구매횟수",
        ]

        summary_rows = [sum_headers]
        if not df_clean.empty:
            for item_name in sorted(df_clean["품목"].dropna().unique().tolist()):
                sub = df_clean[df_clean["품목"] == item_name].sort_values(["날짜", "id"]).reset_index(drop=True)
                latest = sub.iloc[-1]
                latest_p = float(latest["kg당단가_PHP"])
                latest_d = pd.to_datetime(latest["날짜"]).strftime("%Y-%m-%d")

                if len(sub) >= 2:
                    prev_p = float(sub.iloc[-2]["kg당단가_PHP"])
                    pct = round(((latest_p - prev_p) / prev_p * 100.0), 1) if prev_p > 0 else 0.0
                else:
                    pct = 0.0

                avg_p = round(float(sub["kg당단가_PHP"].mean()), 1)
                min_p = round(float(sub["kg당단가_PHP"].min()), 1)
                max_p = round(float(sub["kg당단가_PHP"].max()), 1)
                cnt = int(len(sub))

                summary_rows.append([
                    item_name,
                    latest_d,
                    round(latest_p, 1),
                    pct,
                    avg_p,
                    min_p,
                    max_p,
                    cnt,
                ])

        ws_sum.clear()
        ws_sum.update(summary_rows)

        s_id = ws_sum.id
        end_r = max(len(summary_rows), 2)
        requests = [
            {
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": s_id,
                        "gridProperties": {"frozenRowCount": 1},
                    },
                    "fields": "gridProperties.frozenRowCount",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": s_id,
                        "startRowIndex": 0,
                        "endRowIndex": 1,
                        "startColumnIndex": 0,
                        "endColumnIndex": len(sum_headers),
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": {"red": 0.15, "green": 0.25, "blue": 0.45},
                            "horizontalAlignment": "CENTER",
                            "verticalAlignment": "MIDDLE",
                            "textFormat": {
                                "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0},
                                "bold": True,
                                "fontSize": 10,
                            },
                        }
                    },
                    "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": s_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_r,
                        "startColumnIndex": 2,
                        "endColumnIndex": 3,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "₱#,##0.0"},
                            "horizontalAlignment": "RIGHT",
                            "textFormat": {"bold": True},
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment,textFormat)",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": s_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_r,
                        "startColumnIndex": 3,
                        "endColumnIndex": 4,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "+0.0\"%\";-0.0\"%\";0.0\"%\""},
                            "horizontalAlignment": "RIGHT",
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)",
                }
            },
            {
                "repeatCell": {
                    "range": {
                        "sheetId": s_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_r,
                        "startColumnIndex": 4,
                        "endColumnIndex": 7,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "₱#,##0.0"},
                            "horizontalAlignment": "RIGHT",
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)",
                }
            },
            {
                "updateBorders": {
                    "range": {
                        "sheetId": s_id,
                        "startRowIndex": 0,
                        "endRowIndex": end_r,
                        "startColumnIndex": 0,
                        "endColumnIndex": len(sum_headers),
                    },
                    "top": {"style": "SOLID", "color": {"red": 0.80, "green": 0.82, "blue": 0.85}},
                    "bottom": {"style": "SOLID", "color": {"red": 0.80, "green": 0.82, "blue": 0.85}},
                    "left": {"style": "SOLID", "color": {"red": 0.80, "green": 0.82, "blue": 0.85}},
                    "right": {"style": "SOLID", "color": {"red": 0.80, "green": 0.82, "blue": 0.85}},
                    "innerHorizontal": {"style": "SOLID", "color": {"red": 0.90, "green": 0.91, "blue": 0.93}},
                    "innerVertical": {"style": "SOLID", "color": {"red": 0.90, "green": 0.91, "blue": 0.93}},
                }
            },
            {
                "autoResizeDimensions": {
                    "dimensions": {
                        "sheetId": s_id,
                        "dimension": "COLUMNS",
                        "startIndex": 0,
                        "endIndex": len(sum_headers),
                    }
                }
            },
        ]
        sh.batch_update({"requests": requests})
    except Exception:
        pass


def load_data():
    gsheet_error = None
    try:
        sh, gsheet_error = get_gsheet_spreadsheet()
        if sh is not None:
            ws = sh.sheet1
            raw_values = ws.get_all_values(value_render_option="UNFORMATTED_VALUE")
            if len(raw_values) <= 1:
                return pd.DataFrame(columns=COLUMNS), True, None

            headers = raw_values[0]
            rows = raw_values[1:]
            df = pd.DataFrame(rows, columns=headers)

            for col in COLUMNS:
                if col not in df.columns:
                    df[col] = None
            df = df[COLUMNS]

            df = df[df["품목"].astype(str).str.strip() != ""].copy()
            if df.empty:
                return pd.DataFrame(columns=COLUMNS), True, None

            def parse_gsheet_date(val):
                if isinstance(val, (int, float)):
                    return pd.to_datetime("1899-12-30") + pd.to_timedelta(int(val), unit="D")
                return pd.to_datetime(str(val), errors="coerce")

            df["날짜"] = df["날짜"].apply(parse_gsheet_date)
            df["id"] = pd.to_numeric(df["id"], errors="coerce")

            for num_col in ["입력중량", "환산중량_kg", "총금액_PHP", "kg당단가_PHP"]:
                df[num_col] = (
                    df[num_col]
                    .astype(str)
                    .str.replace("₱", "", regex=False)
                    .str.replace(",", "", regex=False)
                    .str.strip()
                )
                df[num_col] = pd.to_numeric(df[num_col], errors="coerce")

            return df.dropna(subset=["날짜", "품목", "kg당단가_PHP"]).reset_index(drop=True), True, None
    except Exception as e:
        gsheet_error = str(e)

    # 로컬 CSV 폴백
    if os.path.exists(CSV_BACKUP_FILE):
        df = pd.read_csv(CSV_BACKUP_FILE)
        if not df.empty:
            df["날짜"] = pd.to_datetime(df["날짜"])
            return df, False, gsheet_error
    return pd.DataFrame(columns=COLUMNS), False, gsheet_error


def save_data(df):
    df_sorted = df.copy()
    if not df_sorted.empty:
        df_sorted["날짜"] = pd.to_datetime(df_sorted["날짜"])
        df_sorted = df_sorted.sort_values(["날짜", "id"], ascending=[False, False]).reset_index(drop=True)

    df_save = df_sorted.copy()
    if not df_save.empty:
        df_save["날짜"] = df_save["날짜"].dt.strftime("%Y-%m-%d")

    try:
        sh, err = get_gsheet_spreadsheet()
        if sh is not None:
            ws = sh.sheet1
            ws.clear()
            rows = [COLUMNS] + df_save[COLUMNS].fillna("").values.tolist()
            ws.update(rows, value_input_option="USER_ENTERED")
            format_main_worksheet(sh, ws, len(rows))
            update_summary_worksheet(sh, df_sorted)
        elif err:
            st.error(f"Google Sheets 저장 오류: {err}")
    except Exception as e:
        st.error(f"Google Sheets 저장 오류: {e}")

    # 로컬 백업도 동시 갱신
    df_save[COLUMNS].to_csv(CSV_BACKUP_FILE, index=False, encoding="utf-8-sig")


# ==========================================
# 3. 포맷팅 및 시세 계산 유틸리티
# ==========================================
def fmt_php(val, dec=1):
    if pd.isna(val):
        return "-"
    if dec == 0:
        return f"₱{val:,.0f}"
    return f"₱{val:,.1f}"


def fmt_weight(w, unit):
    if unit == "g":
        return f"{w:,.0f}g"
    return f"{w:g}kg"


def compute_item_metrics(df, item_name, recent_only=True):
    """품목별 현재 1kg 단가, 직전 대비 등락률, 상태 배지, 스파크라인 데이터 계산"""
    sub = df[df["품목"] == item_name].sort_values(["날짜", "id"]).reset_index(drop=True)
    if sub.empty:
        return None

    today = pd.to_datetime(datetime.now().date())
    cutoff_7d = today - timedelta(days=7)
    sub_7d = sub[sub["날짜"] >= cutoff_7d]

    target = sub_7d if (recent_only and not sub_7d.empty) else sub
    latest = target.iloc[-1]
    latest_price = float(latest["kg당단가_PHP"])

    if len(sub) >= 2:
        prev = sub.iloc[-2]
        prev_price = float(prev["kg당단가_PHP"])
        diff_amt = latest_price - prev_price
        pct = (diff_amt / prev_price * 100.0) if prev_price > 0 else 0.0
        if abs(pct) < 0.05:
            status_type = "flat"
            badge_text = "보합 (0.0%)"
        elif pct > 0:
            status_type = "up"
            badge_text = f"▲ +{pct:.1f}%"
        else:
            status_type = "down"
            badge_text = f"▼ {pct:.1f}%"
    else:
        prev_price = None
        diff_amt = 0.0
        pct = 0.0
        status_type = "new"
        badge_text = "신규 등록"

    daily_points = (
        target.groupby("날짜")["kg당단가_PHP"].mean().reset_index().sort_values("날짜")
    )

    return {
        "품목": item_name,
        "latest_price": latest_price,
        "prev_price": prev_price,
        "diff_amt": diff_amt,
        "pct": pct,
        "status_type": status_type,
        "badge_text": badge_text,
        "latest_date": latest["날짜"].strftime("%m/%d"),
        "latest_weight_str": fmt_weight(latest["입력중량"], latest["단위"]),
        "count_total": len(sub),
        "count_7d": len(sub_7d),
        "has_7d": not sub_7d.empty,
        "sparkline": daily_points["kg당단가_PHP"].tolist(),
        "sub_all": sub,
        "sub_7d": sub_7d,
    }


def render_badge_html(status_type, text):
    colors = {
        "up": ("#FEE2E2", "#DC2626"),
        "down": ("#DBEAFE", "#2563EB"),
        "flat": ("#F3F4F6", "#4B5563"),
        "new": ("#E0F2FE", "#0369A1"),
        "aux": ("#EDE9FE", "#5B21B6"),
    }
    bg, fg = colors.get(status_type, ("#F3F4F6", "#4B5563"))
    return (
        f'<span style="background:{bg}; color:{fg}; padding:3px 8px; '
        f'border-radius:6px; font-size:12px; font-weight:700; white-space:nowrap;">'
        f"{text}</span>"
    )


def build_sparkline_svg(values, status_type):
    if not values:
        return ""
    stroke_map = {
        "up": "#DC2626",
        "down": "#2563EB",
        "flat": "#9CA3AF",
        "new": "#0284C7",
        "aux": "#7C3AED",
    }
    color = stroke_map.get(status_type, "#6B7280")
    w, h = 76, 26
    if len(values) == 1:
        return (
            f'<svg width="{w}" height="{h}" viewBox="0 0 {w} {h}">'
            f'<line x1="8" y1="{h/2}" x2="{w-8}" y2="{h/2}" stroke="{color}" stroke-width="2" stroke-dasharray="3,2"/>'
            f'<circle cx="{w-8}" cy="{h/2}" r="3" fill="{color}"/></svg>'
        )
    vmin, vmax = min(values), max(values)
    span = (vmax - vmin) if vmax != vmin else 1.0
    pts = []
    for i, v in enumerate(values):
        x = 6 + (i / (len(values) - 1)) * (w - 12)
        y = (h - 5) - ((v - vmin) / span) * (h - 10)
        pts.append((x, y))
    poly = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
    lx, ly = pts[-1]
    return (
        f'<svg width="{w}" height="{h}" viewBox="0 0 {w} {h}">'
        f'<polyline fill="none" stroke="{color}" stroke-width="2" points="{poly}" stroke-linecap="round" stroke-linejoin="round"/>'
        f'<circle cx="{lx:.1f}" cy="{ly:.1f}" r="3" fill="{color}"/></svg>'
    )


# ==========================================
# 4. 세션 상태 초기화
# ==========================================
if "is_admin" not in st.session_state:
    st.session_state.is_admin = False
if "login_fails" not in st.session_state:
    st.session_state.login_fails = 0
if "lock_until" not in st.session_state:
    st.session_state.lock_until = 0.0
if "selected_item" not in st.session_state:
    st.session_state.selected_item = None
if "use_all_fallback" not in st.session_state:
    st.session_state.use_all_fallback = False
if "expand_top7" not in st.session_state:
    st.session_state.expand_top7 = False
if "expand_up3" not in st.session_state:
    st.session_state.expand_up3 = False
if "expand_down3" not in st.session_state:
    st.session_state.expand_down3 = False
if "edit_row_id" not in st.session_state:
    st.session_state.edit_row_id = None

cfg = load_config()
dec = cfg["decimal_places"]
df, is_gsheet_connected, gsheet_error = load_data()

# ==========================================
# 5. 상단 헤더 및 권한 상태 표시
# ==========================================
h_col1, h_col2 = st.columns([3, 1.3])
with h_col1:
    st.markdown("### 🥬 우리 가게 야채 시세판")
with h_col2:
    if st.session_state.is_admin:
        if st.button("🔓 관리자 로그아웃", use_container_width=True):
            st.session_state.is_admin = False
            st.session_state.edit_row_id = None
            st.rerun()
    else:
        st.markdown(
            '<div style="text-align:right; padding-top:8px;">'
            '<span style="background:#F3F4F6; color:#374151; padding:4px 10px; border-radius:999px; font-size:12px; font-weight:600;">👀 조회 전용 모드</span>'
            "</div>",
            unsafe_allow_html=True,
        )

if st.session_state.is_admin:
    nav_options = ["📊 시세 홈", "📝 입력 관리", "⚙️ 설정"]
else:
    nav_options = ["📊 시세 홈", "🔐 관리자 로그인"]

active_tab = st.radio(
    "메뉴 이동",
    nav_options,
    horizontal=True,
    label_visibility="collapsed",
)

st.divider()


# ==========================================
# 6. 화면 A: 품목 상세 차트 화면
# ==========================================
def render_detail_view(item_name):
    if st.button("← 시세 홈으로 돌아가기"):
        st.session_state.selected_item = None
        st.rerun()

    m = compute_item_metrics(df, item_name, recent_only=False)
    if m is None:
        st.warning("해당 품목의 데이터가 없습니다.")
        return

    st.subheader(f"📈 {item_name} 시세 상세")

    badge_html = render_badge_html(m["status_type"], m["badge_text"])
    diff_note = (
        f" ({'+' if m['diff_amt'] > 0 else ''}{fmt_php(m['diff_amt'], dec)})"
        if m["prev_price"] is not None
        else ""
    )
    st.markdown(
        f"""
        <div style="background:#F9FAFB; padding:16px; border-radius:12px; border:1px solid #E5E7EB; margin-bottom:12px;">
            <div style="font-size:28px; font-weight:800; color:#111827;">
                {fmt_php(m['latest_price'], dec)} <span style="font-size:16px; font-weight:500; color:#6B7280;">/ kg</span>
                &nbsp;{badge_html}
            </div>
            <div style="font-size:13px; color:#4B5563; margin-top:4px;">
                최근 구매 기준: {m['latest_date']} · {m['latest_weight_str']} 환산{diff_note}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    period_choice = st.radio(
        "조회 기간",
        ["최근 7일", "일별", "월별", "연별"],
        horizontal=True,
        label_visibility="collapsed",
    )

    sub_all = m["sub_all"].copy()
    sub_7d = m["sub_7d"].copy()

    if period_choice == "최근 7일":
        if sub_7d.empty:
            st.info("최근 7일 내 구매 기록이 없어 전체 일별 기록을 표시합니다.")
            chart_src = sub_all.groupby("날짜")["kg당단가_PHP"].mean().reset_index()
        else:
            chart_src = sub_7d.groupby("날짜")["kg당단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["날짜"].dt.strftime("%m/%d")
    elif period_choice == "일별":
        chart_src = sub_all.groupby("날짜")["kg당단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["날짜"].dt.strftime("%Y-%m-%d")
    elif period_choice == "월별":
        sub_all["월"] = sub_all["날짜"].dt.to_period("M").astype(str)
        chart_src = sub_all.groupby("월")["kg당단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["월"]
    else:
        sub_all["연도"] = sub_all["날짜"].dt.year.astype(str) + "년"
        chart_src = sub_all.groupby("연도")["kg당단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["연도"]

    high_v = chart_src["kg당단가_PHP"].max()
    low_v = chart_src["kg당단가_PHP"].min()
    c1, c2 = st.columns(2)
    c1.metric("선택 기간 최고 (1kg)", fmt_php(high_v, dec))
    c2.metric("선택 기간 최저 (1kg)", fmt_php(low_v, dec))

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=chart_src["구간"],
            y=chart_src["kg당단가_PHP"],
            mode="lines+markers+text",
            text=[fmt_php(v, dec) for v in chart_src["kg당단가_PHP"]],
            textposition="top center",
            line=dict(color="#DC2626" if m["status_type"] == "up" else "#2563EB", width=3),
            marker=dict(size=8),
        )
    )
    fig.update_layout(
        height=280,
        margin=dict(l=10, r=10, t=30, b=10),
        xaxis=dict(type="category", title=""),
        yaxis=dict(title="1kg 단가 (₱)"),
        showlegend=False,
    )
    st.plotly_chart(fig, use_container_width=True)

    st.markdown("#### 📋 실제 구매 이력 (원금 및 환산 단가)")
    hist_df = sub_all.sort_values(["날짜", "id"], ascending=False).copy()
    for _, row in hist_df.iterrows():
        d_str = row["날짜"].strftime("%Y-%m-%d")
        w_str = fmt_weight(row["입력중량"], row["단위"])
        tot_str = fmt_php(row["총금액_PHP"], dec)
        kg_str = fmt_php(row["kg당단가_PHP"], dec)
        st.markdown(
            f"""
            <div style="display:flex; justify-content:space-between; align-items:center;
                        padding:10px 12px; border-bottom:1px solid #F3F4F6; font-size:14px;">
                <div><strong>{d_str}</strong> · {w_str} · {tot_str}</div>
                <div style="font-weight:700; color:#111827;">→ {kg_str} / kg</div>
            </div>
            """,
            unsafe_allow_html=True,
        )


# ==========================================
# 7. 화면 B: 시세 홈
# ==========================================
def render_item_card(m, key_prefix, override_badge=None):
    badge_type, badge_text = (
        override_badge if override_badge else (m["status_type"], m["badge_text"])
    )
    badge_html = render_badge_html(badge_type, badge_text)
    svg_html = build_sparkline_svg(m["sparkline"], badge_type)
    price_str = fmt_php(m["latest_price"], dec)

    col_info, col_btn = st.columns([4.5, 1.1])
    with col_info:
        st.markdown(
            f"""
            <div style="display:flex; justify-content:space-between; align-items:center;
                        background:#FFFFFF; border:1px solid #E5E7EB; border-radius:10px;
                        padding:10px 12px; margin-bottom:6px;">
                <div style="min-width:95px;">
                    <div style="font-size:15px; font-weight:700; color:#111827;">{m['품목']}</div>
                    <div style="font-size:11px; color:#6B7280;">{m['latest_date']} · {m['latest_weight_str']} 기준</div>
                </div>
                <div style="text-align:center;">{svg_html}</div>
                <div style="text-align:right;">
                    <div style="font-size:15px; font-weight:800; color:#111827;">{price_str}<span style="font-size:11px; font-weight:500;">/kg</span></div>
                    <div style="margin-top:2px;">{badge_html}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_btn:
        st.write("")
        if st.button("차트", key=f"{key_prefix}_{m['품목']}", use_container_width=True):
            st.session_state.selected_item = m["품목"]
            st.rerun()


def render_home_view():
    if df.empty:
        st.info("아직 입력된 구매 기록이 없습니다. 관리자 로그인 후 첫 시세를 입력해 보세요!")
        return

    visible_df = df[~df["품목"].isin(cfg["hidden_items"])].copy()
    if visible_df.empty:
        st.info("표시할 품목이 없습니다. 설정에서 숨김 품목을 확인해 주세요.")
        return

    all_items = sorted(visible_df["품목"].unique().tolist())

    search_q = st.text_input(
        "품목 검색",
        placeholder="🔍 품목 검색 (예: 당근, 무, 라부요)",
        label_visibility="collapsed",
    ).strip()

    if search_q:
        matched = [it for it in all_items if search_q.lower() in it.lower()]
        st.caption(f"검색 결과 ({len(matched)}건)")
        if not matched:
            st.warning(f"'{search_q}'에 해당하는 품목이 없습니다.")
        else:
            for it in matched:
                m = compute_item_metrics(visible_df, it, recent_only=False)
                render_item_card(m, "search")
        return

    today = pd.to_datetime(datetime.now().date())
    cutoff_7d = today - timedelta(days=7)
    has_any_7d = not visible_df[visible_df["날짜"] >= cutoff_7d].empty

    if not has_any_7d and not st.session_state.use_all_fallback:
        st.warning("최근 7일 내 입력된 구매 기록이 없습니다.")
        if st.button("📂 전체 누적 기준으로 보기", use_container_width=True):
            st.session_state.use_all_fallback = True
            st.rerun()
        return

    recent_mode = has_any_7d and not st.session_state.use_all_fallback
    if not recent_mode and has_any_7d:
        if st.button("🔄 최근 7일 기준으로 돌아가기"):
            st.session_state.use_all_fallback = False
            st.rerun()

    metrics_list = [
        compute_item_metrics(visible_df, it, recent_only=recent_mode) for it in all_items
    ]
    metrics_list = [m for m in metrics_list if m is not None]

    st.markdown("#### ⭐ 자주 사는 품목 TOP 7")
    freq_sorted = sorted(
        metrics_list, key=lambda x: (x["count_total"], x["latest_date"]), reverse=True
    )
    show_freq = freq_sorted if st.session_state.expand_top7 else freq_sorted[:7]
    for m in show_freq:
        render_item_card(m, "top7")

    if len(freq_sorted) > 7:
        lbl = "접기 ▲" if st.session_state.expand_top7 else f"더보기 ({len(freq_sorted) - 7}개 더) ▼"
        if st.button(lbl, key="btn_more_top7", use_container_width=True):
            st.session_state.expand_top7 = not st.session_state.expand_top7
            st.rerun()

    st.divider()

    pool_7d = [m for m in metrics_list if m["has_7d"]] if recent_mode else metrics_list

    st.markdown("#### 📈 최근 7일 상승률 TOP 3")
    real_up = sorted(
        [m for m in pool_7d if m["status_type"] == "up"],
        key=lambda x: x["pct"],
        reverse=True,
    )
    up_display = [(m, None) for m in real_up]
    if len(up_display) < 3:
        used_names = {m["품목"] for m, _ in up_display}
        aux_candidates = [
            m for m in pool_7d if m["품목"] not in used_names and m["status_type"] != "down"
        ]
        if len(aux_candidates) < (3 - len(up_display)):
            aux_candidates += [
                m for m in metrics_list if m["품목"] not in used_names and m not in aux_candidates
            ]
        for aux_m in aux_candidates[: 3 - len(up_display)]:
            up_display.append((aux_m, ("aux", "최근 기록 (보조)")))

    show_up = up_display if st.session_state.expand_up3 else up_display[:3]
    for m, ov in show_up:
        render_item_card(m, "up3", override_badge=ov)

    if len(real_up) > 3:
        lbl = "접기 ▲" if st.session_state.expand_up3 else f"더보기 ({len(real_up) - 3}개 더) ▼"
        if st.button(lbl, key="btn_more_up3", use_container_width=True):
            st.session_state.expand_up3 = not st.session_state.expand_up3
            st.rerun()

    st.divider()

    st.markdown("#### 📉 최근 7일 하락률 TOP 3 (평소보다 싼 채소)")
    real_down = sorted(
        [m for m in pool_7d if m["status_type"] == "down"],
        key=lambda x: x["pct"],
    )
    down_display = [(m, None) for m in real_down]
    if len(down_display) < 3:
        used_names = {m["품목"] for m, _ in down_display}
        aux_candidates = [
            m for m in pool_7d if m["품목"] not in used_names and m["status_type"] != "up"
        ]
        if len(aux_candidates) < (3 - len(down_display)):
            aux_candidates += [
                m for m in metrics_list if m["품목"] not in used_names and m not in aux_candidates
            ]
        for aux_m in aux_candidates[: 3 - len(down_display)]:
            down_display.append((aux_m, ("aux", "최근 기록 (보조)")))

    show_down = down_display if st.session_state.expand_down3 else down_display[:3]
    for m, ov in show_down:
        render_item_card(m, "down3", override_badge=ov)

    if len(real_down) > 3:
        lbl = "접기 ▲" if st.session_state.expand_down3 else f"더보기 ({len(real_down) - 3}개 더) ▼"
        if st.button(lbl, key="btn_more_down3", use_container_width=True):
            st.session_state.expand_down3 = not st.session_state.expand_down3
            st.rerun()


# ==========================================
# 8. 화면 C: 관리자 로그인 / 입력 관리
# ==========================================
def render_admin_login():
    st.subheader("🔐 관리자 인증")
    st.caption("제3자는 조회만 가능하며, 시세 입력·수정·삭제 및 설정 변경은 관리자 인증이 필요합니다.")

    now = time.time()
    if now < st.session_state.lock_until:
        remain = int(st.session_state.lock_until - now)
        st.error(f"비밀번호 연속 오류로 일시 잠금되었습니다. {remain}초 후 다시 시도해 주세요.")
        return

    pw_input = st.text_input("관리자 비밀번호", type="password")
    if st.button("인증하기", use_container_width=True):
        if pw_input == ADMIN_PASSWORD:
            st.session_state.is_admin = True
            st.session_state.login_fails = 0
            st.success("관리자 인증 완료!")
            st.rerun()
        else:
            st.session_state.login_fails += 1
            if st.session_state.login_fails >= 5:
                st.session_state.lock_until = time.time() + 30
                st.error("5회 연속 오류로 30초간 입력이 제한됩니다.")
            else:
                st.error(f"비밀번호가 일치하지 않습니다. ({st.session_state.login_fails}/5)")


def render_entry_manage_view():
    global df
    st.subheader("📝 시세 입력 및 내역 관리")

    existing_items = sorted(df["품목"].dropna().unique().tolist()) if not df.empty else []

    edit_row = None
    if st.session_state.edit_row_id is not None and not df.empty:
        matched_rows = df[df["id"] == st.session_state.edit_row_id]
        if not matched_rows.empty:
            edit_row = matched_rows.iloc[0]
            st.info(f"✏️ 수정 모드: {edit_row['품목']} ({edit_row['날짜'].strftime('%Y-%m-%d')}) 기록 수정 중")

    default_date = edit_row["날짜"].date() if edit_row is not None else datetime.now().date()
    default_item = edit_row["품목"] if edit_row is not None else ""
    default_weight = float(edit_row["입력중량"]) if edit_row is not None else 1.0
    default_unit_idx = 1 if (edit_row is not None and edit_row["단위"] == "g") else 0
    default_price = float(edit_row["총금액_PHP"]) if edit_row is not None else 0.0

    input_date = st.date_input("날짜", value=default_date)

    col_p1, col_p2 = st.columns([1.2, 1.8])
    with col_p1:
        picked_existing = st.selectbox(
            "기존 품목 빠른 선택",
            ["(직접 입력)"] + existing_items,
            index=(existing_items.index(default_item) + 1) if default_item in existing_items else 0,
        )
    with col_p2:
        typed_item = st.text_input(
            "품목명 (새 품목 자동 저장)",
            value=default_item if picked_existing == "(직접 입력)" else picked_existing,
            placeholder="예: 당근, 무, 라부요",
        )

    final_item_name = " ".join(typed_item.strip().split())

    col_w1, col_w2, col_w3 = st.columns([1.2, 0.9, 1.3])
    with col_w1:
        weight_val = st.number_input("중량", min_value=0.0, value=default_weight, step=1.0)
    with col_w2:
        unit_val = st.selectbox("단위", ["kg", "g"], index=default_unit_idx)
    with col_w3:
        total_php = st.number_input("총 지불 금액 (₱)", min_value=0.0, value=default_price, step=10.0)

    weight_kg = weight_val if unit_val == "kg" else (weight_val / 1000.0)
    preview_1kg = (total_php / weight_kg) if weight_kg > 0 else 0.0

    warn_msg = ""
    if final_item_name in existing_items and preview_1kg > 0:
        avg_prev = df[df["품목"] == final_item_name]["kg당단가_PHP"].mean()
        ratio = cfg["warn_ratio"]
        if avg_prev > 0 and (preview_1kg >= avg_prev * ratio or preview_1kg <= avg_prev / ratio):
            warn_msg = f"⚠️ 평소 평균({fmt_php(avg_prev, dec)}/kg)과 차이가 큽니다. 단위(g/kg)를 확인해 주세요."

    st.markdown(
        f"""
        <div style="background:#FFFBEB; border:1px solid #FCD34D; border-radius:10px; padding:12px; margin:8px 0;">
            <div style="font-size:16px; font-weight:800; color:#92400E;">
                💡 예상 1kg 환산 단가: {fmt_php(preview_1kg, dec)} / kg
            </div>
            <div style="font-size:12px; color:#78350F;">
                (실제 입력: {fmt_weight(weight_val, unit_val)} · 총 {fmt_php(total_php, dec)} → {weight_kg:.3f}kg 기준 환산)
            </div>
            {f'<div style="font-size:12px; color:#B91C1C; font-weight:700; margin-top:4px;">{warn_msg}</div>' if warn_msg else ''}
        </div>
        """,
        unsafe_allow_html=True,
    )

    b_col1, b_col2 = st.columns([3, 1])
    with b_col1:
        save_label = "💾 수정 내용 저장하기" if edit_row is not None else "💾 저장하기 (1kg 단가 자동 환산)"
        if st.button(save_label, use_container_width=True):
            if not final_item_name:
                st.error("품목 이름을 입력해 주세요.")
            elif weight_kg <= 0 or total_php <= 0:
                st.error("중량과 총 지불 금액을 0보다 크게 입력해 주세요.")
            else:
                if edit_row is not None:
                    idx = df[df["id"] == st.session_state.edit_row_id].index[0]
                    df.loc[idx, ["날짜", "품목", "입력중량", "단위", "환산중량_kg", "총금액_PHP", "kg당단가_PHP"]] = [
                        pd.to_datetime(input_date),
                        final_item_name,
                        weight_val,
                        unit_val,
                        round(weight_kg, 4),
                        total_php,
                        round(preview_1kg, 2),
                    ]
                    st.session_state.edit_row_id = None
                    save_data(df)
                    st.success(f"수정 완료: {final_item_name} → {fmt_php(preview_1kg, dec)}/kg")
                else:
                    new_id = int(time.time() * 1000)
                    new_row = pd.DataFrame(
                        [
                            {
                                "id": new_id,
                                "날짜": pd.to_datetime(input_date),
                                "품목": final_item_name,
                                "입력중량": weight_val,
                                "단위": unit_val,
                                "환산중량_kg": round(weight_kg, 4),
                                "총금액_PHP": total_php,
                                "kg당단가_PHP": round(preview_1kg, 2),
                            }
                        ]
                    )
                    df = pd.concat([df, new_row], ignore_index=True)
                    save_data(df)
                    st.success(f"저장 완료: {final_item_name} → {fmt_php(preview_1kg, dec)}/kg")
                st.rerun()
    with b_col2:
        if edit_row is not None:
            if st.button("취소", use_container_width=True):
                st.session_state.edit_row_id = None
                st.rerun()

    st.divider()
    st.markdown("#### 🕒 최근 입력 내역 (수정 및 삭제)")
    if df.empty:
        st.caption("아직 저장된 입력 내역이 없습니다.")
    else:
        recent_rows = df.sort_values(["날짜", "id"], ascending=False).head(30)
        for _, r in recent_rows.iterrows():
            rid = r["id"]
            r_date = r["날짜"].strftime("%m/%d")
            r_w = fmt_weight(r["입력중량"], r["단위"])
            r_tot = fmt_php(r["총금액_PHP"], dec)
            r_kg = fmt_php(r["kg당단가_PHP"], dec)

            c_txt, c_ed, c_del = st.columns([3.6, 0.8, 0.8])
            with c_txt:
                st.markdown(
                    f"**{r['품목']}** · {r_date} · {r_w} · {r_tot}  \n"
                    f"→ **{r_kg} / kg**"
                )
            with c_ed:
                if st.button("수정", key=f"ed_{rid}", use_container_width=True):
                    st.session_state.edit_row_id = rid
                    st.rerun()
            with c_del:
                if st.button("삭제", key=f"del_{rid}", use_container_width=True):
                    df = df[df["id"] != rid].reset_index(drop=True)
                    save_data(df)
                    st.toast("삭제되었습니다.")
                    st.rerun()


# ==========================================
# 9. 화면 D: 설정 창 (관리자 전용)
# ==========================================
def render_settings_view():
    st.subheader("⚙️ 설정 (관리자 전용)")

    st.markdown("##### 1. 시세 및 표기 설정")
    dec_choice = st.radio(
        "1kg 단가 소수점 표기",
        ["소수점 첫째 자리 (₱120.0)", "정수 표기 (₱120)"],
        index=0 if cfg["decimal_places"] == 1 else 1,
        horizontal=True,
    )
    cfg["decimal_places"] = 1 if "첫째" in dec_choice else 0

    st.markdown("##### 2. 오입력 방지 경고 기준")
    ratio_choice = st.select_slider(
        "평소 평균 단가 대비 급변 경고 배율",
        options=[2.0, 3.0, 4.0, 5.0],
        value=float(cfg["warn_ratio"]),
        format_func=lambda x: f"{x:.0f}배 이상 / 1/{x:.0f} 이하",
    )
    cfg["warn_ratio"] = float(ratio_choice)

    if st.button("설정 저장", use_container_width=True):
        save_config(cfg)
        st.success("설정이 저장되었습니다.")
        st.rerun()

    st.divider()
    st.markdown("##### 3. 등록된 품목 관리 (숨기기 / 복원)")
    if not df.empty:
        all_registered = sorted(df["품목"].unique().tolist())
        hidden_selected = st.multiselect(
            "홈 시세판에서 숨길 품목 선택",
            options=all_registered,
            default=[x for x in cfg["hidden_items"] if x in all_registered],
        )
        if st.button("품목 숨김 설정 반영"):
            cfg["hidden_items"] = hidden_selected
            save_config(cfg)
            st.success("품목 표시 설정이 반영되었습니다.")
            st.rerun()

    st.divider()
    st.markdown("##### 4. 데이터 연동 및 백업")
    if is_gsheet_connected:
        st.success("🟢 Google Sheets 실시간 연동됨 (PC·모바일 동기화 활성)")
    else:
        st.warning("🟡 현재 로컬 CSV 저장 모드로 작동 중 (Secrets에 Google Sheets 정보 등록 시 클라우드 연동)")
        if gsheet_error:
            st.error(f"연결 진단 메시지: {gsheet_error}")

    col_sync1, col_sync2 = st.columns(2)
    with col_sync1:
        if st.button("🔄 Google Sheets 재연결 시도", use_container_width=True):
            get_gsheet_spreadsheet.clear()
            st.rerun()
    with col_sync2:
        if is_gsheet_connected and st.button("✨ 시트 서식·요약 지금 정리", use_container_width=True):
            save_data(df)
            st.success("구글 시트 서식과 '품목별_요약' 탭이 정리되었습니다!")

    if not df.empty:
        csv_bytes = df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
        st.download_button(
            label="📥 전체 시세 데이터 CSV 백업 다운로드",
            data=csv_bytes,
            file_name=f"veggie_prices_backup_{datetime.now().strftime('%Y%m%d')}.csv",
            mime="text/csv",
            use_container_width=True,
        )


# ==========================================
# 10. 라우팅 실행
# ==========================================
if st.session_state.selected_item is not None:
    render_detail_view(st.session_state.selected_item)
elif active_tab == "📊 시세 홈":
    render_home_view()
elif active_tab == "🔐 관리자 로그인":
    render_admin_login()
elif active_tab == "📝 입력 관리":
    render_entry_manage_view()
elif active_tab == "⚙️ 설정":
    render_settings_view()
