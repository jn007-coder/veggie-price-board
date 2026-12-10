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
    page_title="야채·과일 시세판",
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
CONFIG_FILE = "veggie_config.json"

STORE_KEYS = ["store1", "store2"]
STORE_SHEET_MAP = {
    "store1": {"data": "매장1_데이터", "summary": "매장1_요약", "csv": "veggie_prices_store1.csv"},
    "store2": {"data": "매장2_데이터", "summary": "매장2_요약", "csv": "veggie_prices_store2.csv"},
}

COLUMNS = [
    "id",
    "날짜",
    "품목",
    "기준단위",      # "kg" 또는 "박스"
    "입력수량",      # 입력한 숫자 (예: 10, 500, 3)
    "입력단위",      # "kg", "g", "박스"
    "환산수량",      # 기준단위 환산값 (kg 또는 박스 수)
    "총금액_PHP",
    "기준단가_PHP",  # 1kg당 단가 또는 1박스당 단가
    "비고",          # 규격 메모 (예: 10kg/박스, 24개입)
]


# ==========================================
# 2. 설정(Config) 및 데이터(Google Sheets / CSV) 연동
# ==========================================
def load_config():
    default_cfg = {
        "store_names": {
            "store1": "매장 A",
            "store2": "매장 B",
        },
        "decimal_places": 1,  # 1: 소수점 첫째 자리 (₱120.0), 0: 정수 (₱120)
        "warn_ratio": 3.0,    # 급등/급락 경고 배율
        "hidden_items": {
            "store1": [],
            "store2": [],
        },
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                if "store_names" in saved and isinstance(saved["store_names"], dict):
                    default_cfg["store_names"].update(saved["store_names"])
                if "decimal_places" in saved:
                    default_cfg["decimal_places"] = saved["decimal_places"]
                if "warn_ratio" in saved:
                    default_cfg["warn_ratio"] = saved["warn_ratio"]
                if "hidden_items" in saved:
                    if isinstance(saved["hidden_items"], dict):
                        default_cfg["hidden_items"].update(saved["hidden_items"])
                    elif isinstance(saved["hidden_items"], list):
                        default_cfg["hidden_items"]["store1"] = saved["hidden_items"]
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

    return sh, None


def get_or_create_store_worksheet(sh, store_key):
    """매장별 원본 데이터 워크시트를 가져오거나 생성합니다. (구버전 시트1 데이터 자동 호환)"""
    data_title = STORE_SHEET_MAP[store_key]["data"]
    try:
        ws = sh.worksheet(data_title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=data_title, rows=1000, cols=len(COLUMNS) + 2)
        # store1 최초 생성 시 기존 '시트1'에 구버전 데이터가 있으면 자동 이관
        if store_key == "store1":
            try:
                old_ws = sh.sheet1
                if old_ws.title != data_title:
                    old_vals = old_ws.get_all_values(value_render_option="UNFORMATTED_VALUE")
                    if len(old_vals) > 1 and "품목" in old_vals[0]:
                        old_df = pd.DataFrame(old_vals[1:], columns=old_vals[0])
                        migrated_rows = [COLUMNS]
                        for _, r in old_df.iterrows():
                            if str(r.get("품목", "")).strip() == "":
                                continue
                            raw_d = r.get("날짜", "")
                            if isinstance(raw_d, (int, float)):
                                d_str = (pd.to_datetime("1899-12-30") + pd.to_timedelta(int(raw_d), unit="D")).strftime("%Y-%m-%d")
                            else:
                                d_str = str(raw_d)
                            migrated_rows.append([
                                r.get("id", int(time.time() * 1000)),
                                d_str,
                                r.get("품목", ""),
                                "kg",
                                r.get("입력중량", 0),
                                r.get("단위", "kg"),
                                r.get("환산중량_kg", 0),
                                r.get("총금액_PHP", 0),
                                r.get("kg당단가_PHP", 0),
                                "",
                            ])
                        if len(migrated_rows) > 1:
                            ws.update(migrated_rows, value_input_option="USER_ENTERED")
                            format_main_worksheet(sh, ws, len(migrated_rows))
                            return ws
            except Exception:
                pass

    existing_headers = ws.row_values(1)
    if existing_headers != COLUMNS:
        ws.clear()
        ws.append_row(COLUMNS)
        format_main_worksheet(sh, ws, 1)
    return ws


def format_main_worksheet(sh, ws, total_rows):
    """원본 데이터 시트에 헤더 강조, 틀 고정, 통화/수량 서식, 테두리, 열 너비 자동 맞춤 적용"""
    try:
        sheet_id = ws.id
        end_row = max(total_rows, 2)
        requests = [
            {
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": sheet_id,
                        "gridProperties": {"frozenRowCount": 1},
                    },
                    "fields": "gridProperties.frozenRowCount",
                }
            },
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
            # 날짜(B열), 기준단위(D열), 입력단위(F열) 가운데 정렬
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
                        "startColumnIndex": 3,
                        "endColumnIndex": 4,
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
                        "startColumnIndex": 5,
                        "endColumnIndex": 6,
                    },
                    "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                    "fields": "userEnteredFormat.horizontalAlignment",
                }
            },
            # 입력수량(E열), 환산수량(G열) 숫자 서식
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 4,
                        "endColumnIndex": 5,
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
                        "startColumnIndex": 6,
                        "endColumnIndex": 7,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "numberFormat": {"type": "NUMBER", "pattern": "#,##0.###"},
                            "horizontalAlignment": "RIGHT",
                        }
                    },
                    "fields": "userEnteredFormat(numberFormat,horizontalAlignment)",
                }
            },
            # 금액 열(H, I열) 페소 통화 서식
            {
                "repeatCell": {
                    "range": {
                        "sheetId": sheet_id,
                        "startRowIndex": 1,
                        "endRowIndex": end_row,
                        "startColumnIndex": 7,
                        "endColumnIndex": 9,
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


def update_summary_worksheet(sh, store_key, df_clean):
    """매장별 품목 최신 단가·등락률·평균·최저·최고를 정리한 '매장N_요약' 탭 자동 갱신"""
    try:
        summary_title = STORE_SHEET_MAP[store_key]["summary"]
        try:
            ws_sum = sh.worksheet(summary_title)
        except gspread.WorksheetNotFound:
            ws_sum = sh.add_worksheet(title=summary_title, rows=200, cols=10)

        sum_headers = [
            "품목",
            "기준단위",
            "최근구매일",
            "최근_기준단가",
            "직전대비_등락률(%)",
            "평균_단가",
            "최저_단가",
            "최고_단가",
            "구매횟수",
        ]

        summary_rows = [sum_headers]
        if not df_clean.empty:
            for item_name in sorted(df_clean["품목"].dropna().unique().tolist()):
                sub_all = df_clean[df_clean["품목"] == item_name].sort_values(["날짜", "id"]).reset_index(drop=True)
                latest = sub_all.iloc[-1]
                base_u = str(latest["기준단위"])
                # 같은 기준단위 기록끼리 비교
                sub = sub_all[sub_all["기준단위"] == base_u].reset_index(drop=True)
                latest_p = float(latest["기준단가_PHP"])
                latest_d = pd.to_datetime(latest["날짜"]).strftime("%Y-%m-%d")

                if len(sub) >= 2:
                    prev_p = float(sub.iloc[-2]["기준단가_PHP"])
                    pct = round(((latest_p - prev_p) / prev_p * 100.0), 1) if prev_p > 0 else 0.0
                else:
                    pct = 0.0

                avg_p = round(float(sub["기준단가_PHP"].mean()), 1)
                min_p = round(float(sub["기준단가_PHP"].min()), 1)
                max_p = round(float(sub["기준단가_PHP"].max()), 1)
                cnt = int(len(sub))

                summary_rows.append([
                    item_name,
                    base_u,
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
                        "startColumnIndex": 1,
                        "endColumnIndex": 3,
                    },
                    "cell": {"userEnteredFormat": {"horizontalAlignment": "CENTER"}},
                    "fields": "userEnteredFormat.horizontalAlignment",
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
                        "startColumnIndex": 4,
                        "endColumnIndex": 5,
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
                        "startColumnIndex": 5,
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


def load_data(store_key):
    gsheet_error = None
    csv_file = STORE_SHEET_MAP[store_key]["csv"]
    try:
        sh, gsheet_error = get_gsheet_spreadsheet()
        if sh is not None:
            ws = get_or_create_store_worksheet(sh, store_key)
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

            for num_col in ["입력수량", "환산수량", "총금액_PHP", "기준단가_PHP"]:
                df[num_col] = (
                    df[num_col]
                    .astype(str)
                    .str.replace("₱", "", regex=False)
                    .str.replace(",", "", regex=False)
                    .str.strip()
                )
                df[num_col] = pd.to_numeric(df[num_col], errors="coerce")

            df["기준단위"] = df["기준단위"].fillna("kg").astype(str).str.strip()
            df.loc[df["기준단위"] == "", "기준단위"] = "kg"
            df["입력단위"] = df["입력단위"].fillna("kg").astype(str).str.strip()
            df["비고"] = df["비고"].fillna("").astype(str)

            return df.dropna(subset=["날짜", "품목", "기준단가_PHP"]).reset_index(drop=True), True, None
    except Exception as e:
        gsheet_error = str(e)

    # 로컬 CSV 폴백
    if os.path.exists(csv_file):
        df = pd.read_csv(csv_file)
        if not df.empty:
            df["날짜"] = pd.to_datetime(df["날짜"])
            for col in COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            return df[COLUMNS], False, gsheet_error
    return pd.DataFrame(columns=COLUMNS), False, gsheet_error


def save_data(store_key, df):
    csv_file = STORE_SHEET_MAP[store_key]["csv"]
    df_sorted = df.copy()
    if not df_sorted.empty:
        df_sorted["날짜"] = pd.to_datetime(df_sorted["날짜"])
        df_sorted = df_sorted.sort_values(["날짜", "id"], ascending=[False, False]).reset_index(drop=True)

    df_save = df_sorted.copy()
    if not df_save.empty:
        df_save["날짜"] = df_save["날짜"].dt.strftime("%Y-%m-%d")
        df_save["비고"] = df_save["비고"].fillna("")

    try:
        sh, err = get_gsheet_spreadsheet()
        if sh is not None:
            ws = get_or_create_store_worksheet(sh, store_key)
            ws.clear()
            rows = [COLUMNS] + df_save[COLUMNS].fillna("").values.tolist()
            ws.update(rows, value_input_option="USER_ENTERED")
            format_main_worksheet(sh, ws, len(rows))
            update_summary_worksheet(sh, store_key, df_sorted)
        elif err:
            st.error(f"Google Sheets 저장 오류: {err}")
    except Exception as e:
        st.error(f"Google Sheets 저장 오류: {e}")

    df_save[COLUMNS].to_csv(csv_file, index=False, encoding="utf-8-sig")


# ==========================================
# 3. 포맷팅 및 시세 계산 유틸리티
# ==========================================
def fmt_php(val, dec=1):
    if pd.isna(val):
        return "-"
    if dec == 0:
        return f"₱{val:,.0f}"
    return f"₱{val:,.1f}"


def fmt_qty(q, unit):
    if unit == "g":
        return f"{q:,.0f}g"
    return f"{q:g}{unit}"


def compute_item_metrics(df, item_name, recent_only=True):
    """품목별 현재 기준단가(/kg 또는 /박스), 직전 대비 등락률, 상태 배지, 스파크라인 계산"""
    sub_item = df[df["품목"] == item_name].sort_values(["날짜", "id"]).reset_index(drop=True)
    if sub_item.empty:
        return None

    # 가장 최근 거래의 기준단위(kg 또는 박스)를 해당 품목의 현재 기준으로 사용
    base_unit = str(sub_item.iloc[-1]["기준단위"])
    sub = sub_item[sub_item["기준단위"] == base_unit].reset_index(drop=True)

    today = pd.to_datetime(datetime.now().date())
    cutoff_7d = today - timedelta(days=7)
    sub_7d = sub[sub["날짜"] >= cutoff_7d]

    target = sub_7d if (recent_only and not sub_7d.empty) else sub
    latest = target.iloc[-1]
    latest_price = float(latest["기준단가_PHP"])

    if len(sub) >= 2:
        prev = sub.iloc[-2]
        prev_price = float(prev["기준단가_PHP"])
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
        target.groupby("날짜")["기준단가_PHP"].mean().reset_index().sort_values("날짜")
    )

    latest_note = str(latest.get("비고", "")).strip()

    return {
        "품목": item_name,
        "base_unit": base_unit,  # "kg" 또는 "박스"
        "latest_price": latest_price,
        "prev_price": prev_price,
        "diff_amt": diff_amt,
        "pct": pct,
        "status_type": status_type,
        "badge_text": badge_text,
        "latest_date": latest["날짜"].strftime("%m/%d"),
        "latest_qty_str": fmt_qty(latest["입력수량"], latest["입력단위"]),
        "latest_note": latest_note,
        "count_total": len(sub_item),
        "count_7d": len(sub_7d),
        "has_7d": not sub_7d.empty,
        "sparkline": daily_points["기준단가_PHP"].tolist(),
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
if "active_store" not in st.session_state:
    st.session_state.active_store = "store1"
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
store_names = cfg["store_names"]

# ==========================================
# 5. 상단 헤더, 매장 전환 탭 및 권한 상태 표시
# ==========================================
h_col1, h_col2 = st.columns([3, 1.3])
with h_col1:
    st.markdown("### 🥬 야채·과일 시세판")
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

# 상단 매장 선택 바 (매장 1 / 매장 2)
s_col1, s_col2 = st.columns(2)
with s_col1:
    btn1_type = "primary" if st.session_state.active_store == "store1" else "secondary"
    if st.button(f"🏪 {store_names['store1']}", type=btn1_type, use_container_width=True):
        if st.session_state.active_store != "store1":
            st.session_state.active_store = "store1"
            st.session_state.selected_item = None
            st.session_state.edit_row_id = None
            st.session_state.use_all_fallback = False
            st.rerun()
with s_col2:
    btn2_type = "primary" if st.session_state.active_store == "store2" else "secondary"
    if st.button(f"🏪 {store_names['store2']}", type=btn2_type, use_container_width=True):
        if st.session_state.active_store != "store2":
            st.session_state.active_store = "store2"
            st.session_state.selected_item = None
            st.session_state.edit_row_id = None
            st.session_state.use_all_fallback = False
            st.rerun()

current_store = st.session_state.active_store
current_store_name = store_names[current_store]
df, is_gsheet_connected, gsheet_error = load_data(current_store)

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

    unit_lbl = m["base_unit"]
    st.subheader(f"📈 [{current_store_name}] {item_name} 시세 상세")

    badge_html = render_badge_html(m["status_type"], m["badge_text"])
    diff_note = (
        f" ({'+' if m['diff_amt'] > 0 else ''}{fmt_php(m['diff_amt'], dec)})"
        if m["prev_price"] is not None
        else ""
    )
    note_badge = f" · 📝 {m['latest_note']}" if m["latest_note"] else ""
    st.markdown(
        f"""
        <div style="background:#F9FAFB; padding:16px; border-radius:12px; border:1px solid #E5E7EB; margin-bottom:12px;">
            <div style="font-size:28px; font-weight:800; color:#111827;">
                {fmt_php(m['latest_price'], dec)} <span style="font-size:16px; font-weight:500; color:#6B7280;">/ {unit_lbl}</span>
                &nbsp;{badge_html}
            </div>
            <div style="font-size:13px; color:#4B5563; margin-top:4px;">
                최근 구매 기준: {m['latest_date']} · {m['latest_qty_str']} 환산{diff_note}{note_badge}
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
            chart_src = sub_all.groupby("날짜")["기준단가_PHP"].mean().reset_index()
        else:
            chart_src = sub_7d.groupby("날짜")["기준단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["날짜"].dt.strftime("%m/%d")
    elif period_choice == "일별":
        chart_src = sub_all.groupby("날짜")["기준단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["날짜"].dt.strftime("%Y-%m-%d")
    elif period_choice == "월별":
        sub_all["월"] = sub_all["날짜"].dt.to_period("M").astype(str)
        chart_src = sub_all.groupby("월")["기준단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["월"]
    else:
        sub_all["연도"] = sub_all["날짜"].dt.year.astype(str) + "년"
        chart_src = sub_all.groupby("연도")["기준단가_PHP"].mean().reset_index()
        chart_src["구간"] = chart_src["연도"]

    high_v = chart_src["기준단가_PHP"].max()
    low_v = chart_src["기준단가_PHP"].min()
    c1, c2 = st.columns(2)
    c1.metric(f"선택 기간 최고 (1{unit_lbl})", fmt_php(high_v, dec))
    c2.metric(f"선택 기간 최저 (1{unit_lbl})", fmt_php(low_v, dec))

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=chart_src["구간"],
            y=chart_src["기준단가_PHP"],
            mode="lines+markers+text",
            text=[fmt_php(v, dec) for v in chart_src["기준단가_PHP"]],
            textposition="top center",
            line=dict(color="#DC2626" if m["status_type"] == "up" else "#2563EB", width=3),
            marker=dict(size=8),
        )
    )
    fig.update_layout(
        height=280,
        margin=dict(l=10, r=10, t=30, b=10),
        xaxis=dict(type="category", title=""),
        yaxis=dict(title=f"1{unit_lbl} 단가 (₱)"),
        showlegend=False,
    )
    st.plotly_chart(fig, use_container_width=True)

    st.markdown("#### 📋 실제 구매 이력 (원금 및 환산 단가)")
    hist_df = sub_all.sort_values(["날짜", "id"], ascending=False).copy()
    for _, row in hist_df.iterrows():
        d_str = row["날짜"].strftime("%Y-%m-%d")
        q_str = fmt_qty(row["입력수량"], row["입력단위"])
        tot_str = fmt_php(row["총금액_PHP"], dec)
        base_str = fmt_php(row["기준단가_PHP"], dec)
        u_str = row["기준단위"]
        memo_str = f" · <span style='color:#6B7280;'>({row['비고']})</span>" if str(row.get("비고", "")).strip() else ""
        st.markdown(
            f"""
            <div style="display:flex; justify-content:space-between; align-items:center;
                        padding:10px 12px; border-bottom:1px solid #F3F4F6; font-size:14px;">
                <div><strong>{d_str}</strong> · {q_str} · {tot_str}{memo_str}</div>
                <div style="font-weight:700; color:#111827;">→ {base_str} / {u_str}</div>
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
    unit_lbl = m["base_unit"]
    note_sub = f" · {m['latest_note']}" if m["latest_note"] else ""

    col_info, col_btn = st.columns([4.5, 1.1])
    with col_info:
        st.markdown(
            f"""
            <div style="display:flex; justify-content:space-between; align-items:center;
                        background:#FFFFFF; border:1px solid #E5E7EB; border-radius:10px;
                        padding:10px 12px; margin-bottom:6px;">
                <div style="min-width:105px;">
                    <div style="font-size:15px; font-weight:700; color:#111827;">{m['품목']}</div>
                    <div style="font-size:11px; color:#6B7280;">{m['latest_date']} · {m['latest_qty_str']}{note_sub}</div>
                </div>
                <div style="text-align:center;">{svg_html}</div>
                <div style="text-align:right;">
                    <div style="font-size:15px; font-weight:800; color:#111827;">{price_str}<span style="font-size:11px; font-weight:500;">/{unit_lbl}</span></div>
                    <div style="margin-top:2px;">{badge_html}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_btn:
        st.write("")
        if st.button("차트", key=f"{current_store}_{key_prefix}_{m['품목']}", use_container_width=True):
            st.session_state.selected_item = m["품목"]
            st.rerun()


def render_home_view():
    if df.empty:
        st.info(f"[{current_store_name}] 아직 입력된 구매 기록이 없습니다. 관리자 로그인 후 첫 시세를 입력해 보세요!")
        return

    hidden_list = cfg["hidden_items"].get(current_store, [])
    visible_df = df[~df["품목"].isin(hidden_list)].copy()
    if visible_df.empty:
        st.info("표시할 품목이 없습니다. 설정에서 숨김 품목을 확인해 주세요.")
        return

    all_items = sorted(visible_df["품목"].unique().tolist())

    search_q = st.text_input(
        "품목 검색",
        placeholder=f"🔍 [{current_store_name}] 품목 검색 (예: 당근, 무, 사과, 배)",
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
        st.warning(f"[{current_store_name}] 최근 7일 내 입력된 구매 기록이 없습니다.")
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

    st.markdown(f"#### ⭐ [{current_store_name}] 자주 사는 품목 TOP 7")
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

    st.markdown("#### 📉 최근 7일 하락률 TOP 3 (평소보다 싼 품목)")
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
    st.markdown(
        f'<div style="background:#ECFDF5; border:1px solid #6EE7B7; color:#065F46; '
        f'padding:8px 12px; border-radius:8px; font-weight:700; font-size:14px; margin-bottom:10px;">'
        f'🏪 현재 [{current_store_name}] 시세 입력 및 내역 관리 중'
        f"</div>",
        unsafe_allow_html=True,
    )

    existing_items = sorted(df["품목"].dropna().unique().tolist()) if not df.empty else []

    edit_row = None
    if st.session_state.edit_row_id is not None and not df.empty:
        matched_rows = df[df["id"] == st.session_state.edit_row_id]
        if not matched_rows.empty:
            edit_row = matched_rows.iloc[0]
            st.info(f"✏️ 수정 모드: {edit_row['품목']} ({edit_row['날짜'].strftime('%Y-%m-%d')}) 기록 수정 중")

    default_date = edit_row["날짜"].date() if edit_row is not None else datetime.now().date()
    default_item = edit_row["품목"] if edit_row is not None else ""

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
            placeholder="예: 당근, 무, 사과, 배",
        )

    final_item_name = " ".join(typed_item.strip().split())

    # 선택한 품목의 과거 기록이 있으면 기준 단위(kg 또는 박스) 자동 추천
    auto_unit = "kg"
    if edit_row is not None:
        auto_unit = str(edit_row["입력단위"])
    elif final_item_name in existing_items:
        item_hist = df[df["품목"] == final_item_name].sort_values(["날짜", "id"])
        last_base = str(item_hist.iloc[-1]["기준단위"])
        auto_unit = "박스" if last_base == "박스" else "kg"

    unit_options = ["kg", "g", "박스"]
    default_unit_idx = unit_options.index(auto_unit) if auto_unit in unit_options else 0
    default_qty = float(edit_row["입력수량"]) if edit_row is not None else 1.0
    default_price = float(edit_row["총금액_PHP"]) if edit_row is not None else 0.0
    default_note = str(edit_row.get("비고", "")) if edit_row is not None else ""

    col_w1, col_w2, col_w3 = st.columns([1.2, 0.9, 1.3])
    with col_w1:
        qty_label = "박스 수" if auto_unit == "박스" else "수량 / 중량"
        qty_val = st.number_input(qty_label, min_value=0.0, value=default_qty, step=1.0)
    with col_w2:
        unit_val = st.selectbox("단위", unit_options, index=default_unit_idx)
    with col_w3:
        total_php = st.number_input("총 지불 금액 (₱)", min_value=0.0, value=default_price, step=10.0)

    memo_val = st.text_input(
        "규격 / 비고 메모 (선택)",
        value=default_note,
        placeholder="예: 10kg/박스, 24개입, 상등급 등",
    ).strip()

    # 기준단위 및 환산 계산
    if unit_val == "박스":
        base_unit = "박스"
        converted_qty = qty_val
    elif unit_val == "g":
        base_unit = "kg"
        converted_qty = qty_val / 1000.0
    else:
        base_unit = "kg"
        converted_qty = qty_val

    preview_unit_price = (total_php / converted_qty) if converted_qty > 0 else 0.0

    # 오입력 방지 경고 (같은 품목 + 같은 기준단위끼리 평균 비교)
    warn_msg = ""
    if final_item_name in existing_items and preview_unit_price > 0:
        same_unit_hist = df[(df["품목"] == final_item_name) & (df["기준단위"] == base_unit)]
        if not same_unit_hist.empty:
            avg_prev = same_unit_hist["기준단가_PHP"].mean()
            ratio = cfg["warn_ratio"]
            if avg_prev > 0 and (preview_unit_price >= avg_prev * ratio or preview_unit_price <= avg_prev / ratio):
                warn_msg = f"⚠️ 평소 평균({fmt_php(avg_prev, dec)}/{base_unit})과 차이가 큽니다. 단위({unit_val})를 확인해 주세요."

    conv_detail = (
        f"실제 입력: {fmt_qty(qty_val, unit_val)} · 총 {fmt_php(total_php, dec)}"
        if unit_val == "박스"
        else f"실제 입력: {fmt_qty(qty_val, unit_val)} · 총 {fmt_php(total_php, dec)} → {converted_qty:.3f}kg 기준 환산"
    )

    st.markdown(
        f"""
        <div style="background:#FFFBEB; border:1px solid #FCD34D; border-radius:10px; padding:12px; margin:8px 0;">
            <div style="font-size:16px; font-weight:800; color:#92400E;">
                💡 예상 1{base_unit} 환산 단가: {fmt_php(preview_unit_price, dec)} / {base_unit}
            </div>
            <div style="font-size:12px; color:#78350F;">
                ({conv_detail})
            </div>
            {f'<div style="font-size:12px; color:#B91C1C; font-weight:700; margin-top:4px;">{warn_msg}</div>' if warn_msg else ''}
        </div>
        """,
        unsafe_allow_html=True,
    )

    b_col1, b_col2 = st.columns([3, 1])
    with b_col1:
        save_label = (
            f"💾 [{current_store_name}] 수정 내용 저장"
            if edit_row is not None
            else f"💾 [{current_store_name}] 저장하기 (1{base_unit} 단가 자동 계산)"
        )
        if st.button(save_label, use_container_width=True):
            if not final_item_name:
                st.error("품목 이름을 입력해 주세요.")
            elif converted_qty <= 0 or total_php <= 0:
                st.error("수량(중량/박스)과 총 지불 금액을 0보다 크게 입력해 주세요.")
            else:
                if edit_row is not None:
                    idx = df[df["id"] == st.session_state.edit_row_id].index[0]
                    df.loc[
                        idx,
                        ["날짜", "품목", "기준단위", "입력수량", "입력단위", "환산수량", "총금액_PHP", "기준단가_PHP", "비고"],
                    ] = [
                        pd.to_datetime(input_date),
                        final_item_name,
                        base_unit,
                        qty_val,
                        unit_val,
                        round(converted_qty, 4),
                        total_php,
                        round(preview_unit_price, 2),
                        memo_val,
                    ]
                    st.session_state.edit_row_id = None
                    save_data(current_store, df)
                    st.success(f"수정 완료: {final_item_name} → {fmt_php(preview_unit_price, dec)}/{base_unit}")
                else:
                    new_id = int(time.time() * 1000)
                    new_row = pd.DataFrame(
                        [
                            {
                                "id": new_id,
                                "날짜": pd.to_datetime(input_date),
                                "품목": final_item_name,
                                "기준단위": base_unit,
                                "입력수량": qty_val,
                                "입력단위": unit_val,
                                "환산수량": round(converted_qty, 4),
                                "총금액_PHP": total_php,
                                "기준단가_PHP": round(preview_unit_price, 2),
                                "비고": memo_val,
                            }
                        ]
                    )
                    df = pd.concat([df, new_row], ignore_index=True)
                    save_data(current_store, df)
                    st.success(f"저장 완료: {final_item_name} → {fmt_php(preview_unit_price, dec)}/{base_unit}")
                st.rerun()
    with b_col2:
        if edit_row is not None:
            if st.button("취소", use_container_width=True):
                st.session_state.edit_row_id = None
                st.rerun()

    st.divider()
    st.markdown(f"#### 🕒 [{current_store_name}] 최근 입력 내역 (수정 및 삭제)")
    if df.empty:
        st.caption("아직 저장된 입력 내역이 없습니다.")
    else:
        recent_rows = df.sort_values(["날짜", "id"], ascending=False).head(30)
        for _, r in recent_rows.iterrows():
            rid = r["id"]
            r_date = r["날짜"].strftime("%m/%d")
            r_q = fmt_qty(r["입력수량"], r["입력단위"])
            r_tot = fmt_php(r["총금액_PHP"], dec)
            r_base = fmt_php(r["기준단가_PHP"], dec)
            r_u = r["기준단위"]
            r_memo = f" · ({r['비고']})" if str(r.get("비고", "")).strip() else ""

            c_txt, c_ed, c_del = st.columns([3.6, 0.8, 0.8])
            with c_txt:
                st.markdown(
                    f"**{r['품목']}** · {r_date} · {r_q} · {r_tot}{r_memo}  \n"
                    f"→ **{r_base} / {r_u}**"
                )
            with c_ed:
                if st.button("수정", key=f"{current_store}_ed_{rid}", use_container_width=True):
                    st.session_state.edit_row_id = rid
                    st.rerun()
            with c_del:
                if st.button("삭제", key=f"{current_store}_del_{rid}", use_container_width=True):
                    df = df[df["id"] != rid].reset_index(drop=True)
                    save_data(current_store, df)
                    st.toast("삭제되었습니다.")
                    st.rerun()


# ==========================================
# 9. 화면 D: 설정 창 (관리자 전용)
# ==========================================
def render_settings_view():
    st.subheader("⚙️ 설정 (관리자 전용)")

    st.markdown("##### 1. 매장 이름 설정 (상단 전환 버튼 표시명)")
    col_s1, col_s2 = st.columns(2)
    with col_s1:
        new_name_1 = st.text_input("첫 번째 매장 이름", value=cfg["store_names"]["store1"])
    with col_s2:
        new_name_2 = st.text_input("두 번째 매장 이름", value=cfg["store_names"]["store2"])

    st.markdown("##### 2. 시세 및 표기 설정")
    dec_choice = st.radio(
        "기준 단가 소수점 표기",
        ["소수점 첫째 자리 (₱120.0)", "정수 표기 (₱120)"],
        index=0 if cfg["decimal_places"] == 1 else 1,
        horizontal=True,
    )
    cfg["decimal_places"] = 1 if "첫째" in dec_choice else 0

    st.markdown("##### 3. 오입력 방지 경고 기준")
    ratio_choice = st.select_slider(
        "평소 평균 단가 대비 급변 경고 배율",
        options=[2.0, 3.0, 4.0, 5.0],
        value=float(cfg["warn_ratio"]),
        format_func=lambda x: f"{x:.0f}배 이상 / 1/{x:.0f} 이하",
    )
    cfg["warn_ratio"] = float(ratio_choice)

    if st.button("설정 저장", use_container_width=True):
        if new_name_1.strip():
            cfg["store_names"]["store1"] = new_name_1.strip()
        if new_name_2.strip():
            cfg["store_names"]["store2"] = new_name_2.strip()
        save_config(cfg)
        st.success("설정이 저장되었습니다.")
        st.rerun()

    st.divider()
    st.markdown(f"##### 4. [{current_store_name}] 등록 품목 관리 (숨기기 / 복원)")
    if not df.empty:
        all_registered = sorted(df["품목"].unique().tolist())
        cur_hidden = cfg["hidden_items"].get(current_store, [])
        hidden_selected = st.multiselect(
            f"[{current_store_name}] 홈 시세판에서 숨길 품목 선택",
            options=all_registered,
            default=[x for x in cur_hidden if x in all_registered],
        )
        if st.button("품목 숨김 설정 반영"):
            cfg["hidden_items"][current_store] = hidden_selected
            save_config(cfg)
            st.success("품목 표시 설정이 반영되었습니다.")
            st.rerun()

    st.divider()
    st.markdown(f"##### 5. [{current_store_name}] 데이터 연동 및 백업")
    if is_gsheet_connected:
        st.success(
            f"🟢 Google Sheets 실시간 연동됨 (`{STORE_SHEET_MAP[current_store]['data']}` · `{STORE_SHEET_MAP[current_store]['summary']}`)"
        )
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
        if is_gsheet_connected and st.button("✨ 현재 매장 시트 서식·요약 정리", use_container_width=True):
            save_data(current_store, df)
            st.success(f"[{current_store_name}] 구글 시트 서식과 요약 탭이 정리되었습니다!")

    if not df.empty:
        csv_bytes = df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
        st.download_button(
            label=f"📥 [{current_store_name}] 시세 데이터 CSV 백업 다운로드",
            data=csv_bytes,
            file_name=f"{current_store_name}_prices_backup_{datetime.now().strftime('%Y%m%d')}.csv",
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
