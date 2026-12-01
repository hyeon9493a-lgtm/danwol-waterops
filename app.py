import sqlite3
from datetime import datetime
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="소규모 · 개인하수 종합운영일지",
    page_icon="💧",
    layout="wide",
)

DB_FILE = "danwol_waterops_log.db"


def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(
        """
        CREATE TABLE IF NOT EXISTS daily_ops_log (
            facility_name TEXT NOT NULL,
            log_date TEXT NOT NULL,
            flow_in REAL,
            flow_out REAL,
            in_bod REAL,
            in_toc REAL,
            in_ss REAL,
            in_tn REAL,
            in_tp REAL,
            out_bod REAL,
            out_toc REAL,
            out_ss REAL,
            out_tn REAL,
            out_tp REAL,
            equip_status TEXT,
            memo TEXT,
            updated_at TEXT,
            PRIMARY KEY (facility_name, log_date)
        )
        """
    )
    conn.commit()
    conn.close()


def upsert_log(record: dict):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(
        """
        INSERT INTO daily_ops_log (
            facility_name, log_date,
            flow_in, flow_out,
            in_bod, in_toc, in_ss, in_tn, in_tp,
            out_bod, out_toc, out_ss, out_tn, out_tp,
            equip_status, memo, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(facility_name, log_date) DO UPDATE SET
            flow_in=COALESCE(excluded.flow_in, daily_ops_log.flow_in),
            flow_out=COALESCE(excluded.flow_out, daily_ops_log.flow_out),
            in_bod=COALESCE(excluded.in_bod, daily_ops_log.in_bod),
            in_toc=COALESCE(excluded.in_toc, daily_ops_log.in_toc),
            in_ss=COALESCE(excluded.in_ss, daily_ops_log.in_ss),
            in_tn=COALESCE(excluded.in_tn, daily_ops_log.in_tn),
            in_tp=COALESCE(excluded.in_tp, daily_ops_log.in_tp),
            out_bod=COALESCE(excluded.out_bod, daily_ops_log.out_bod),
            out_toc=COALESCE(excluded.out_toc, daily_ops_log.out_toc),
            out_ss=COALESCE(excluded.out_ss, daily_ops_log.out_ss),
            out_tn=COALESCE(excluded.out_tn, daily_ops_log.out_tn),
            out_tp=COALESCE(excluded.out_tp, daily_ops_log.out_tp),
            equip_status=COALESCE(excluded.equip_status, daily_ops_log.equip_status),
            memo=COALESCE(excluded.memo, daily_ops_log.memo),
            updated_at=excluded.updated_at
        """,
        (
            record["facility_name"],
            str(record["log_date"]),
            record.get("flow_in"),
            record.get("flow_out"),
            record.get("in_bod"),
            record.get("in_toc"),
            record.get("in_ss"),
            record.get("in_tn"),
            record.get("in_tp"),
            record.get("out_bod"),
            record.get("out_toc"),
            record.get("out_ss"),
            record.get("out_tn"),
            record.get("out_tp"),
            record.get("equip_status"),
            record.get("memo"),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ),
    )
    conn.commit()
    conn.close()


def overwrite_log(record: dict):
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute(
        """
        INSERT INTO daily_ops_log (
            facility_name, log_date,
            flow_in, flow_out,
            in_bod, in_toc, in_ss, in_tn, in_tp,
            out_bod, out_toc, out_ss, out_tn, out_tp,
            equip_status, memo, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(facility_name, log_date) DO UPDATE SET
            flow_in=excluded.flow_in,
            flow_out=excluded.flow_out,
            in_bod=excluded.in_bod,
            in_toc=excluded.in_toc,
            in_ss=excluded.in_ss,
            in_tn=excluded.in_tn,
            in_tp=excluded.in_tp,
            out_bod=excluded.out_bod,
            out_toc=excluded.out_toc,
            out_ss=excluded.out_ss,
            out_tn=excluded.out_tn,
            out_tp=excluded.out_tp,
            equip_status=excluded.equip_status,
            memo=excluded.memo,
            updated_at=excluded.updated_at
        """,
        (
            record["facility_name"],
            str(record["log_date"]),
            record.get("flow_in"),
            record.get("flow_out"),
            record.get("in_bod"),
            record.get("in_toc"),
            record.get("in_ss"),
            record.get("in_tn"),
            record.get("in_tp"),
            record.get("out_bod"),
            record.get("out_toc"),
            record.get("out_ss"),
            record.get("out_tn"),
            record.get("out_tp"),
            record.get("equip_status"),
            record.get("memo"),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ),
    )
    conn.commit()
    conn.close()


def get_record(facility_name: str, log_date) -> dict:
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query(
        "SELECT * FROM daily_ops_log WHERE facility_name = ? AND log_date = ?",
        conn,
        params=(facility_name, str(log_date)),
    )
    conn.close()
    if df.empty:
        return {}
    return df.iloc[0].to_dict()


def get_all_records() -> pd.DataFrame:
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query(
        "SELECT * FROM daily_ops_log ORDER BY log_date DESC, facility_name ASC",
        conn,
    )
    conn.close()
    return df


def safe_float(val, default=None):
    if val is None or (isinstance(val, float) and pd.isna(val)) or str(val).strip() == "":
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


init_db()

st.title("소규모 · 개인하수 종합운영일지")
st.caption("시설 목록 선택 · 직접 수정 · 자동 적체 · 오류 검증")

FACILITIES = [
    "소규모 1호",
    "소규모 2호",
    "소규모 3호",
    "소규모 4호",
    "소규모 5호",
    "소규모 6호",
    "개인하수 1호",
    "개인하수 2호",
    "개인하수 3호",
    "개인하수 4호",
    "개인하수 5호",
    "개인하수 6호",
]

with st.sidebar:
    st.header("운영 조회 조건")
    selected_facility = st.selectbox("시설 목록 선택", FACILITIES)
    selected_date = st.date_input("운영 일자", datetime.today())

# 1. 실험실 엑셀 업로드 및 자동 적재
st.subheader("1. 실험실 수질 엑셀 업로드 (자동 적재)")
uploaded_excel = st.file_uploader(
    "1번 운영일지 실험실 엑셀 파일(.xlsx, .xls, .csv) 업로드",
    type=["xlsx", "xls", "csv"],
)

if uploaded_excel is not None:
    try:
        if uploaded_excel.name.lower().endswith(".csv"):
            lab_df = pd.read_csv(uploaded_excel)
        else:
            lab_df = pd.read_excel(uploaded_excel)

        st.dataframe(lab_df.head(10), use_container_width=True)

        if st.button("실험실 검사치 자동 적재 및 누적 저장", type="primary"):
            count = 0
            for _, row in lab_df.iterrows():
                fac = str(row.get("시설명") or row.get("시설") or selected_facility).strip()
                if not fac or fac.lower() == "nan":
                    fac = selected_facility

                dt_raw = row.get("일자") or row.get("날짜") or selected_date
                if pd.isna(dt_raw) if not isinstance(dt_raw, (datetime, pd.Timestamp)) else False:
                    dt_str = str(selected_date)
                else:
                    try:
                        dt_str = pd.to_datetime(dt_raw).strftime("%Y-%m-%d")
                    except Exception:
                        dt_str = str(dt_raw).strip()

                existing = get_record(fac, dt_str)
                merged = {
                    "facility_name": fac,
                    "log_date": dt_str,
                    "flow_in": safe_float(row.get("유입유량"), existing.get("flow_in")),
                    "flow_out": safe_float(row.get("방류유량"), existing.get("flow_out")),
                    "in_bod": safe_float(row.get("유입_BOD") if "유입_BOD" in row else row.get("유입BOD"), existing.get("in_bod")),
                    "in_toc": safe_float(row.get("유입_TOC") if "유입_TOC" in row else row.get("유입TOC"), existing.get("in_toc")),
                    "in_ss": safe_float(row.get("유입_SS") if "유입_SS" in row else row.get("유입SS"), existing.get("in_ss")),
                    "in_tn": safe_float(row.get("유입_TN") if "유입_TN" in row else row.get("유입TN"), existing.get("in_tn")),
                    "in_tp": safe_float(row.get("유입_TP") if "유입_TP" in row else row.get("유입TP"), existing.get("in_tp")),
                    "out_bod": safe_float(row.get("방류_BOD") if "방류_BOD" in row else row.get("방류BOD"), existing.get("out_bod")),
                    "out_toc": safe_float(row.get("방류_TOC") if "방류_TOC" in row else row.get("방류TOC"), existing.get("out_toc")),
                    "out_ss": safe_float(row.get("방류_SS") if "방류_SS" in row else row.get("방류SS"), existing.get("out_ss")),
                    "out_tn": safe_float(row.get("방류_TN") if "방류_TN" in row else row.get("방류TN"), existing.get("out_tn")),
                    "out_tp": safe_float(row.get("방류_TP") if "방류_TP" in row else row.get("방류TP"), existing.get("out_tp")),
                    "equip_status": existing.get("equip_status") or "정상",
                    "memo": existing.get("memo") or "",
                }
                upsert_log(merged)
                count += 1

            st.success(f"{count}건의 실험실 수질 데이터가 DB에 자동 적재되었습니다.")
            st.rerun()
    except Exception as e:
        st.error(f"엑셀 처리 오류: {e}")

st.divider()

# 2. 유입 및 방류 수질 검사치 직접입력/수정 및 설비 점검 상태
st.subheader(f"2. 수질 검사치 직접입력/수정 및 설비 점검 ({selected_facility} | {selected_date})")

rec = get_record(selected_facility, selected_date)

with st.form("ops_detail_form"):
    st.markdown("#### 유입 수질 검사치 (mg/L)")
    in_c1, in_c2, in_c3, in_c4, in_c5 = st.columns(5)
    in_bod = in_c1.number_input("유입 BOD", min_value=0.0, value=float(rec.get("in_bod") or 0.0), format="%.2f")
    in_toc = in_c2.number_input("유입 TOC", min_value=0.0, value=float(rec.get("in_toc") or 0.0), format="%.2f")
    in_ss = in_c3.number_input("유입 SS", min_value=0.0, value=float(rec.get("in_ss") or 0.0), format="%.2f")
    in_tn = in_c4.number_input("유입 T-N", min_value=0.0, value=float(rec.get("in_tn") or 0.0), format="%.2f")
    in_tp = in_c5.number_input("유입 T-P", min_value=0.0, value=float(rec.get("in_tp") or 0.0), format="%.2f")

    st.markdown("#### 방류 수질 검사치 (mg/L)")
    out_c1, out_c2, out_c3, out_c4, out_c5 = st.columns(5)
    out_bod = out_c1.number_input("방류 BOD", min_value=0.0, value=float(rec.get("out_bod") or 0.0), format="%.2f")
    out_toc = out_c2.number_input("방류 TOC", min_value=0.0, value=float(rec.get("out_toc") or 0.0), format="%.2f")
    out_ss = out_c3.number_input("방류 SS", min_value=0.0, value=float(rec.get("out_ss") or 0.0), format="%.2f")
    out_tn = out_c4.number_input("방류 T-N", min_value=0.0, value=float(rec.get("out_tn") or 0.0), format="%.2f")
    out_tp = out_c5.number_input("방류 T-P", min_value=0.0, value=float(rec.get("out_tp") or 0.0), format="%.2f")

    st.markdown("#### 유량 및 설비 점검 상태")
    f_c1, f_c2, f_c3 = st.columns(3)
    flow_in = f_c1.number_input("유입유량 (㎥/일)", min_value=0.0, value=float(rec.get("flow_in") or 0.0), format="%.1f")
    flow_out = f_c2.number_input("방류유량 (㎥/일)", min_value=0.0, value=float(rec.get("flow_out") or 0.0), format="%.1f")

    # 산음리 기준 A, B계열 항목 제거
    equip_options = ["정상", "점검필요", "고장/조치중"]
    current_equip = rec.get("equip_status") if rec.get("equip_status") in equip_options else "정상"
    equip_status = f_c3.selectbox("설비 점검 상태", equip_options, index=equip_options.index(current_equip))

    memo = st.text_input("운영 특이사항 / 비고", value=str(rec.get("memo") or ""))

    # 오류 검증
    errors = []
    warnings = []
    if out_bod > in_bod and in_bod > 0:
        errors.append("방류 BOD가 유입 BOD보다 높습니다.")
    if out_toc > in_toc and in_toc > 0:
        errors.append("방류 TOC가 유입 TOC보다 높습니다.")
    if out_ss > in_ss and in_ss > 0:
        errors.append("방류 SS가 유입 SS보다 높습니다.")
    if out_tn > in_tn and in_tn > 0:
        warnings.append("방류 T-N이 유입 T-N보다 높습니다. 공정 상태를 확인하세요.")
    if out_tp > in_tp and in_tp > 0:
        warnings.append("방류 T-P가 유입 T-P보다 높습니다. 공정 상태를 확인하세요.")
    if equip_status != "정상" and not memo.strip():
        warnings.append("설비 상태가 '정상'이 아닙니다. 특이사항/조치내용을 비고에 기록하는 것을 권장합니다.")

    for err in errors:
        st.error(f"❌ 오류 검증: {err}")
    for warn in warnings:
        st.warning(f"⚠️ 주의: {warn}")

    submitted = st.form_submit_button("저장 및 업데이트", type="primary")
    if submitted:
        overwrite_log(
            {
                "facility_name": selected_facility,
                "log_date": str(selected_date),
                "flow_in": flow_in,
                "flow_out": flow_out,
                "in_bod": in_bod,
                "in_toc": in_toc,
                "in_ss": in_ss,
                "in_tn": in_tn,
                "in_tp": in_tp,
                "out_bod": out_bod,
                "out_toc": out_toc,
                "out_ss": out_ss,
                "out_tn": out_tn,
                "out_tp": out_tp,
                "equip_status": equip_status,
                "memo": memo,
            }
        )
        st.success("저장 완료! 새로고침 및 재업로드 시에도 데이터가 유지됩니다.")
        st.rerun()

if rec.get("updated_at"):
    st.caption(f"최종 업데이트: {rec['updated_at']}")

st.divider()

# 3. 누적 운영 데이터 조회 및 백업 다운로드
st.subheader("3. 누적 운영일지 현황")
all_df = get_all_records()
if not all_df.empty:
    st.dataframe(all_df, use_container_width=True)
    csv_bytes = all_df.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="누적 운영일지 CSV 다운로드",
        data=csv_bytes,
        file_name=f"danwol_waterops_log_{datetime.now().strftime('%Y%m%d')}.csv",
        mime="text/csv",
    )
else:
    st.info("아직 누적된 운영 데이터가 없습니다. 엑셀을 업로드하거나 직접 입력 후 저장하세요.")
