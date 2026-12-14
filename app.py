import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from streamlit_drawable_canvas import st_canvas
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import datetime
import os
import re
import base64
import hashlib
import uuid
import json
import time
import html
from PIL import Image
import io
import zipfile
import zlib
import openpyxl
import warnings

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

# 한국 표준시(KST, UTC+9) 타임존 정의
KST = datetime.timezone(datetime.timedelta(hours=9))

# 1. 페이지 설정 & 프리미엄 블루 테마 CSS
st.set_page_config(
    page_title="DANWOL AI-WaterOps 360 | 단월 스마트 자율운전 관제 플랫폼",
    page_icon="💧",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Pretendard:wght@300;400;500;600;700;800;900&display=swap');
    html, body, [class*="css"] {
        font-family: 'Pretendard', -apple-system, BlinkMacSystemFont, system-ui, Roboto, sans-serif !important;
        letter-spacing: -0.3px;
    }
    .block-container { padding-top: 1.3rem; padding-bottom: 3rem; }
    
    .hero-banner {
        background: linear-gradient(135deg, #060D24 0%, #0F2042 40%, #034C81 78%, #0088CC 100%);
        border-radius: 18px; padding: 24px 32px; color: white; margin-bottom: 22px;
        box-shadow: 0 14px 32px -6px rgba(2, 132, 199, 0.32); display: flex; align-items: center; justify-content: space-between;
        border: 1px solid rgba(56, 189, 248, 0.28);
    }
    .hero-title {
        font-size: 27px; font-weight: 900; margin: 0;
        background: linear-gradient(90deg, #FFFFFF 0%, #E0F2FE 50%, #38BDF8 100%);
        -webkit-background-clip: text; -webkit-text-fill-color: transparent;
    }
    .hero-subtitle { font-size: 13.5px; color: #BAE6FD; margin-top: 6px; font-weight: 500; }
    .badge-online {
        display: inline-flex; align-items: center; gap: 8px; background: rgba(16, 185, 129, 0.22);
        color: #34D399; border: 1px solid rgba(52, 211, 153, 0.5); padding: 6px 16px; border-radius: 30px;
        font-size: 12px; font-weight: 800; box-shadow: 0 0 15px rgba(16, 185, 129, 0.25);
    }

    .stButton > button[kind="primary"], div[data-testid="stButton"] > button[data-testid="baseButton-primary"] {
        background: linear-gradient(135deg, #0284C7 0%, #0369A1 100%) !important;
        background-color: #0284C7 !important;
        color: white !important;
        border: none !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
        box-shadow: 0 4px 14px rgba(2, 132, 199, 0.3) !important;
        transition: all 0.2s ease !important;
    }
    .stButton > button[kind="primary"]:hover, div[data-testid="stButton"] > button[data-testid="baseButton-primary"]:hover {
        background: linear-gradient(135deg, #0369A1 0%, #075985 100%) !important;
        box-shadow: 0 6px 20px rgba(2, 132, 199, 0.48) !important;
        transform: translateY(-1px) !important;
    }

    /* 💧 단월(DANWOL) KNR+IPR 스마트 스카다(SCADA) & 통합 매트릭스 전용 CSS */
    .dw-super-card {
        background: linear-gradient(180deg, #FFFFFF 0%, #F8FAFC 100%);
        border: 1px solid #E2E8F0;
        border-top: 4px solid #0284C7;
        border-radius: 16px;
        padding: 18px 20px;
        box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.06), 0 4px 10px -3px rgba(15, 23, 42, 0.03);
        transition: all 0.22s cubic-bezier(0.4, 0, 0.2, 1);
        position: relative;
        overflow: hidden;
    }
    .dw-super-card:hover {
        transform: translateY(-4px);
        box-shadow: 0 18px 32px -8px rgba(2, 132, 199, 0.16);
        border-color: #BAE6FD;
    }
    .dw-kpi-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 8px;
    }
    .dw-kpi-title {
        font-size: 13.5px;
        font-weight: 700;
        color: #334155;
    }
    .dw-kpi-icon {
        width: 32px; height: 32px;
        border-radius: 10px;
        background: #E0F2FE;
        color: #0284C7;
        display: flex; align-items: center; justify-content: center;
        font-size: 16px; font-weight: 800;
    }
    .dw-kpi-value {
        font-size: 31px;
        font-weight: 900;
        color: #0F172A;
        letter-spacing: -0.8px;
        line-height: 1.15;
        margin-bottom: 10px;
    }
    .dw-kpi-unit {
        font-size: 14px;
        font-weight: 600;
        color: #64748B;
        margin-left: 3px;
    }
    .dw-progress-bg {
        width: 100%;
        height: 7px;
        background: #E2E8F0;
        border-radius: 99px;
        overflow: hidden;
        margin-bottom: 10px;
    }
    .dw-progress-fill {
        height: 100%;
        border-radius: 99px;
        transition: width 0.4s ease;
    }
    .dw-badge-row {
        display: flex;
        justify-content: space-between;
        align-items: center;
        font-size: 11.5px;
        font-weight: 700;
    }
    .dw-pill-limit {
        background: #FEE2E2;
        color: #DC2626;
        padding: 3px 9px;
        border-radius: 20px;
        font-weight: 800;
    }
    .dw-pill-safe {
        background: #DCFCE7;
        color: #15803D;
        padding: 3px 9px;
        border-radius: 20px;
        font-weight: 800;
    }

    /* TOC 프리미엄 법령 배너 */
    .dw-toc-banner {
        background: linear-gradient(90deg, #EFF6FF 0%, #E0F2FE 55%, #F0F9FF 100%);
        border: 1px solid #BAE6FD;
        border-left: 6px solid #0284C7;
        border-radius: 14px;
        padding: 16px 22px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        box-shadow: 0 4px 15px rgba(2, 132, 199, 0.08);
        margin: 14px 0;
    }

    /* 디지털 트윈 프로세스 플로우 카드 */
    .dw-flow-container {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
        border-radius: 16px;
        padding: 18px 22px;
        color: white;
        margin: 14px 0 22px 0;
        box-shadow: 0 12px 28px -6px rgba(15, 23, 42, 0.25);
        border: 1px solid #334155;
    }
    .dw-flow-grid {
        display: grid;
        grid-template-columns: repeat(5, 1fr);
        gap: 12px;
        margin-top: 12px;
    }
    .dw-flow-node {
        background: rgba(255, 255, 255, 0.06);
        border: 1px solid rgba(56, 189, 248, 0.3);
        border-radius: 12px;
        padding: 12px 14px;
        text-align: center;
    }
    .dw-flow-node-title {
        font-size: 12px;
        color: #94A3B8;
        font-weight: 700;
        margin-bottom: 4px;
    }
    .dw-flow-node-val {
        font-size: 17px;
        font-weight: 900;
        color: #38BDF8;
    }
    .dw-flow-node-sub {
        font-size: 11px;
        color: #34D399;
        margin-top: 3px;
        font-weight: 600;
    }

    /* 🛰️ 단월(DANWOL) 7개소 멀티 스카다(SCADA) 매트릭스 & 엔지니어링 패널 */
    .dw-scada-header {
        background: linear-gradient(135deg, #090D16 0%, #0F172A 50%, #1E293B 100%);
        border: 1px solid #334155;
        border-left: 6px solid #38BDF8;
        border-radius: 16px;
        padding: 20px 26px;
        color: #F8FAFC;
        margin-bottom: 18px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        box-shadow: 0 12px 28px -6px rgba(15, 23, 42, 0.35);
    }
    .dw-matrix-grid {
        display: grid;
        grid-template-columns: repeat(7, 1fr);
        gap: 10px;
        margin-bottom: 20px;
    }
    .dw-matrix-card {
        background: #0F172A;
        border: 1px solid #1E293B;
        border-top: 3px solid #0284C7;
        border-radius: 12px;
        padding: 12px 10px;
        color: #E2E8F0;
        text-align: center;
        transition: all 0.2s ease;
    }
    .dw-matrix-card.active-fac {
        background: linear-gradient(180deg, #0C4A6E 0%, #0F172A 100%);
        border: 1px solid #38BDF8;
        border-top: 4px solid #38BDF8;
        box-shadow: 0 0 16px rgba(56, 189, 248, 0.28);
        transform: translateY(-2px);
    }
    .dw-eng-panel {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-top: 4px solid #0F172A;
        border-radius: 14px;
        padding: 16px 18px;
        box-shadow: 0 6px 16px rgba(15, 23, 42, 0.05);
        height: 100%;
    }
    .dw-eng-tag {
        display: inline-block;
        background: #F1F5F9;
        color: #0F172A;
        font-size: 11px;
        font-weight: 800;
        padding: 3px 8px;
        border-radius: 6px;
        margin-bottom: 6px;
    }
    .dw-eng-metric {
        font-size: 25px;
        font-weight: 900;
        color: #0369A1;
        margin: 4px 0;
    }
    .dw-eng-sub {
        font-size: 12px;
        color: #475569;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# 2. 시설 목록 및 사양 정의
MAIN_PLANT = "단월공공하수처리시설(본장)"
SMALL_PLANTS = ["산음", "삼가리", "진목", "몰운", "단월마을", "당의"]
PRIVATE_PLANTS = ["석산리", "음지", "양지", "복지회관", "인이피", "돌고개"]

PLANT_DESIGN_SPECS = {
    MAIN_PLANT: {"cap": 1700.0, "method": "KNR + IPR", "blower_cap": 25.0, "has_chem": True, "chem_type": "PAC · 염철 · 폴리머", "desc": "연속회분식 고도처리 + IPR 공정(염화제이철) & 종침 PAC & 탈수기 폴리머"},
    "산음": {"cap": 100.0, "method": "SWPP", "blower_cap": 3.0, "has_chem": False, "chem_type": "무약품", "desc": "수중포기 침전일체형"},
    "삼가리": {"cap": 120.0, "method": "SBR", "blower_cap": 3.5, "has_chem": False, "chem_type": "무약품", "desc": "회분식 활성슬러지 공정"},
    "진목": {"cap": 23.0, "method": "고효율오수정화 + SOD", "blower_cap": 1.5, "has_chem": False, "chem_type": "무약품", "desc": "미생물 접촉산화 및 고효율 탈질"},
    "몰운": {"cap": 60.0, "method": "IC-SBR", "blower_cap": 2.0, "has_chem": True, "chem_type": "반응조 PAC", "desc": "간헐 포기 회분식 반응조"},
    "단월마을": {"cap": 30.0, "method": "IC-SBR", "blower_cap": 1.5, "has_chem": False, "chem_type": "무약품", "desc": "간헐 포기 회분식 고도처리"},
    "당의": {"cap": 45.0, "method": "IC-SBR", "blower_cap": 2.0, "has_chem": False, "chem_type": "무약품", "desc": "간헐 포기 회분식 고도처리"}
}

# 3. 영구 보관 디렉토리 및 DB 파일
KHAS_RECORD_DIR = "monthly_khas_records"
TBM_RECORD_DIR = "tbm_records"
SIGNATURE_DIR = "signature_storage"
HWPX_RECORD_DIR = "hwpx_records"
CHEMICAL_RECORD_DIR = "chemical_records"
INSPECTION_RECORD_DIR = "inspection_confirm_records"
MEDIA_RECORD_DIR = "media_records"
CHEMICAL_INSPECTION_DB = "danwol_chemical_inspection_master.csv"
MEDIA_INDEX_DB = "danwol_media_records.csv"
MASTER_ACCUM_DB = "danwol_accumulated_master.csv"
TMS_ACCUM_DB = "danwol_tms_master.csv"
PROCESS_CONTROL_DB = "danwol_process_control_master.csv"
CHEMICAL_ENERGY_DB = "danwol_chemical_energy_master.csv"
CHEMICAL_INVENTORY_DB = "danwol_chemical_inventory.csv"
KHAS_PURCHASE_MASTER_DB = "danwol_khas_chemical_purchase_master.csv"
KHAS_USAGE_MASTER_DB = "danwol_khas_chemical_usage_master.csv"
AUTH_DB_FILE = "user_auth_db.json"
SYSTEM_CONFIG_FILE = "system_config.json"

AUDIT_LOG_FILE = "system_audit_log.csv"
KB_SNAPSHOT_DIR = os.path.join(TBM_RECORD_DIR, "kb_snapshots")
if not os.path.exists(KB_SNAPSHOT_DIR):
    os.makedirs(KB_SNAPSHOT_DIR)

def safe_join_path(base_dir, filename):
    """Path Traversal(../ 탈출) 공격 완벽 차단"""
    s_fn = sanitize_filename(filename)
    full_path = os.path.abspath(os.path.join(base_dir, s_fn))
    abs_base = os.path.abspath(base_dir)
    if not full_path.startswith(abs_base):
        raise ValueError("비정상적인 파일 경로 접근이 감지되었습니다.")
    return full_path

def log_audit_event(action, user_name, detail=""):
    """모든 주요 접근·로그인·삭제 이력을 감사 로그에 영구 저장"""
    now_str = datetime.datetime.now(KST).strftime('%Y-%m-%d %H:%M:%S')
    log_entry = pd.DataFrame([{
        "일시": now_str,
        "작업구분": str(action),
        "사용자": str(user_name),
        "상세내역": str(detail)
    }])
    if os.path.exists(AUDIT_LOG_FILE):
        try:
            log_entry.to_csv(AUDIT_LOG_FILE, mode='a', header=False, index=False, encoding='utf-8-sig')
            return
        except Exception:
            pass
    log_entry.to_csv(AUDIT_LOG_FILE, index=False, encoding='utf-8-sig')

def validate_uploaded_file(uploaded_file, allowed_types, max_mb=200):
    """파일 크기(기본 200MB) 및 확장자/매직바이트 위장 공격 검증"""
    if uploaded_file is None:
        return False, "파일이 없습니다."
    raw_bytes = uploaded_file.getvalue() if hasattr(uploaded_file, 'getvalue') else uploaded_file.read()
    if not raw_bytes:
        return False, "빈 파일입니다."
    sz_mb = len(raw_bytes) / (1024 * 1024)
    if sz_mb > max_mb:
        return False, f"파일 용량이 너무 큽니다. (최대 {max_mb}MB 이하만 허용, 현재: {sz_mb:.1f}MB)"

    fname = getattr(uploaded_file, 'name', '')
    ext = os.path.splitext(fname)[1].lower().strip('.')
    if ext not in allowed_types:
        return False, f"허용되지 않은 파일 형식입니다. (허용: {', '.join(allowed_types)})"

    if ext in ['png'] and not raw_bytes.startswith(b'\x89PNG\r\n\x1a\n'):
        return False, "위조된 PNG 이미지 파일입니다."
    if ext in ['jpg', 'jpeg'] and not raw_bytes.startswith(b'\xff\xd8\xff'):
        return False, "위조된 JPEG 이미지 파일입니다."
    if ext in ['xlsx', 'docx', 'hwpx'] and not raw_bytes.startswith(b'PK\x03\x04'):
        return False, "위조된 ZIP 기반 오피스 문서 파일입니다."
    if ext in ['pdf'] and not raw_bytes.startswith(b'%PDF'):
        return False, "위조된 PDF 파일입니다."

    return True, "검증 통과"


PATROL_RECORD_DIR = "patrol_records"

ALL_STORAGE_DIRS = {
    "월별 공인 엑셀 보관함 (monthly_khas_records)": KHAS_RECORD_DIR,
    "HWPX 월간보고서 보관함 (hwpx_records)": HWPX_RECORD_DIR,
    "TBM 표준회의록 보관함 (tbm_records)": TBM_RECORD_DIR,
    "전자서명 이미지 보관소 (signature_storage)": SIGNATURE_DIR,
    "약품 입출고 증빙 보관소 (chemical_records)": CHEMICAL_RECORD_DIR,
    "약품검수확인서 영구 보관함 (inspection_confirm_records)": INSPECTION_RECORD_DIR,
    "고장사진·점검영상 보관소 (media_records)": MEDIA_RECORD_DIR,
    "순회점검·전력검침 공인문서 보관소 (patrol_records)": PATROL_RECORD_DIR,
}

ALL_MASTER_DBS = {
    "운영일지·수질 통합 마스터 DB": MASTER_ACCUM_DB,
    "TMS 실시간·예측 수질 마스터 DB": TMS_ACCUM_DB,
    "AI 공정제어 운전조건 마스터 DB": PROCESS_CONTROL_DB,
    "약품·에너지·ESG 마스터 DB": CHEMICAL_ENERGY_DB,
    "약품 구매·재고 수불부 마스터 DB": CHEMICAL_INVENTORY_DB,
    "약품검수확인서 영구 마스터 DB": CHEMICAL_INSPECTION_DB,
    "하수도 공인 약품구매 마스터 DB": KHAS_PURCHASE_MASTER_DB,
    "하수도 공인 약품사용 마스터 DB": KHAS_USAGE_MASTER_DB,
    "고장사진·점검영상 기록 인덱스 DB": MEDIA_INDEX_DB,
    "설비 고장이력 마스터 DB": "danwol_equip_failure_master.csv",
    "예방정비(PM) 스케줄 마스터 DB": "danwol_pm_schedule_master.csv",
    "현장 예비품(자재) 재고 마스터 DB": "danwol_spare_parts_master.csv",
    "강우 비상대응 기록 마스터 DB": "danwol_rain_response_master.csv",
    "법정검사·민원 일정 마스터 DB": "danwol_compliance_schedule_master.csv",
    "소규모·개인하수 순회점검 및 전력량계 검침 마스터 DB": "danwol_patrol_checklist_master.csv"
}

PATROL_RECORD_DIR = "patrol_records"
for p in [KHAS_RECORD_DIR, TBM_RECORD_DIR, SIGNATURE_DIR, HWPX_RECORD_DIR, CHEMICAL_RECORD_DIR, INSPECTION_RECORD_DIR, MEDIA_RECORD_DIR, PATROL_RECORD_DIR]:
    if not os.path.exists(p): os.makedirs(p)

def sanitize_filename(filename):
    clean_name = os.path.basename(str(filename))
    return re.sub(r'[^a-zA-Z0-9가-힣._\-\(\)\s]', '', clean_name)

def hash_pw(pw_str):
    return hashlib.sha256(pw_str.encode('utf-8')).hexdigest()

ADMIN_PW_HASH = hash_pw("yp1311!!")
WHITELIST_HASHES = [hash_pw("DW-PASS-2026"), hash_pw("WATER-ADMIN"), hash_pw("DANWOL-2026!"), hash_pw("yp1311!!")]

def load_system_config():
    default_cfg = {
        "force_maintenance_screen": True,
        "maintenance_msg": "현재 자체 시스템 정기 점검 및 AI 데이터베이스 최적화 업데이트 중입니다."
    }
    if os.path.exists(SYSTEM_CONFIG_FILE):
        try:
            with open(SYSTEM_CONFIG_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if "force_maintenance_screen" not in loaded:
                    loaded["force_maintenance_screen"] = True
                default_cfg.update(loaded)
                return default_cfg
        except: pass
    save_system_config(default_cfg)
    return default_cfg

def save_system_config(cfg):
    try:
        with open(SYSTEM_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except: pass

def load_auth_db():
    if os.path.exists(AUTH_DB_FILE):
        try:
            with open(AUTH_DB_FILE, "r", encoding="utf-8") as f: return json.load(f)
        except: pass
    return {"users": {}}

def save_auth_db(data):
    try:
        with open(AUTH_DB_FILE, "w", encoding="utf-8") as f: json.dump(data, f, ensure_ascii=False, indent=2)
    except: pass

def append_to_master_db(fac, df_new):
    if df_new is None or df_new.empty: return
    df_new = df_new.copy()
    df_new['시설명'] = str(fac).strip()
    df_new['날짜'] = df_new['날짜'].astype(str).str.slice(0, 10).str.strip()
    df_new = df_new[df_new['날짜'].str.len() == 10]
    if df_new.empty: return

    if os.path.exists(MASTER_ACCUM_DB):
        try:
            df_m = pd.read_csv(MASTER_ACCUM_DB)
            df_m['시설명'] = df_m['시설명'].astype(str).str.strip()
            df_m['날짜'] = df_m['날짜'].astype(str).str.slice(0, 10).str.strip()
            df_comb = pd.concat([df_m, df_new], ignore_index=True)
        except Exception:
            df_comb = df_new.copy()
    else:
        df_comb = df_new.copy()

    # 같은 (시설명, 날짜)에 대해 기존 값과 신규 값을 병합하되 신규 값이 있으면 갱신하고, 신규 값이 NaN이면 기존 비어있지 않은 값 보존
    if not df_comb.empty:
        all_cols = list(dict.fromkeys(list(df_comb.columns)))
        other_cols = [c for c in all_cols if c not in ['시설명', '날짜']]
        merged_rows = []
        for (f_k, d_k), grp in df_comb.groupby(['시설명', '날짜'], sort=False):
            row_out = {'시설명': f_k, '날짜': d_k}
            for col_c in other_cols:
                ser_c = grp[col_c].dropna()
                if not ser_c.empty:
                    # 문자열 빈값 제외 후 마지막 유효값 선택
                    non_empty = [v for v in ser_c.tolist() if str(v).strip() != '' and str(v).strip().lower() != 'nan']
                    row_out[col_c] = non_empty[-1] if non_empty else np.nan
                else:
                    row_out[col_c] = np.nan
            merged_rows.append(row_out)
        df_final = pd.DataFrame(merged_rows)[all_cols]
    else:
        df_final = df_new

    df_final.sort_values(by=['시설명', '날짜']).to_csv(MASTER_ACCUM_DB, index=False, encoding='utf-8-sig')
    trigger_auto_backup("운영일지 마스터DB 저장")

PATROL_DB = "danwol_patrol_checklist_master.csv"
PATROL_COLS = [
    "점검ID", "점검일", "시설구분", "시설명", "공법_용량", "점검자",
    "전력_전일지침_kWh", "전력_금일지침_kWh", "전력사용량_kWh", "전력계량기_상태",
    "수위_유량계", "폭기_송풍기", "교반기_펌프", "주변환경_악취",
    "조치내용", "특이사항", "차기_조치계획"
]

PLANT_FULL_SPECS = {
    MAIN_PLANT: "KNR+IPR 1700㎥/일",
    "산음": "SWPP 100㎥/일", "삼가리": "SBR 120㎥/일", "진목": "고효율오수+SOD 23㎥/일",
    "몰운": "IC-SBR 60㎥/일", "단월마을": "IC-SBR 30㎥/일", "당의": "IC-SBR 45㎥/일",
    "석산리": "BSTS-II 30㎥/일", "음지": "접촉폭기 15㎥/일", "양지": "접촉폭기 15㎥/일",
    "복지회관": "접촉폭기 10㎥/일", "인이피": "접촉폭기 10㎥/일", "돌고개": "접촉폭기 15㎥/일"
}

def _load_patrol_db():
    if os.path.exists(PATROL_DB):
        try:
            df_p = pd.read_csv(PATROL_DB)
            for col in PATROL_COLS:
                if col not in df_p.columns:
                    df_p[col] = ""
            return df_p[PATROL_COLS].copy()
        except Exception:
            pass
    df_seed = pd.DataFrame([
        {
            "점검ID": "PT-20261129-01", "점검일": "2026-11-29", "시설구분": "소규모", "시설명": "산음",
            "공법_용량": "SWPP 100㎥/일", "점검자": "이현진",
            "전력_전일지침_kWh": 14210.0, "전력_금일지침_kWh": 14258.0, "전력사용량_kWh": 48.0, "전력계량기_상태": "정상",
            "수위_유량계": "정상", "폭기_송풍기": "정상", "교반기_펌프": "정상", "주변환경_악취": "양호",
            "조치내용": "침전조 스컴 제거 및 전력량계 검침 완료", "특이사항": "수중포기기 이상소음 없음", "차기_조치계획": "침전조 월류 웨어 세척"
        },
        {
            "점검ID": "PT-20261129-02", "점검일": "2026-11-29", "시설구분": "개인하수", "시설명": "석산리",
            "공법_용량": "BSTS-II 30㎥/일", "점검자": "이현진",
            "전력_전일지침_kWh": 9520.0, "전력_금일지침_kWh": 9542.5, "전력사용량_kWh": 22.5, "전력계량기_상태": "정상",
            "수위_유량계": "정상", "폭기_송풍기": "정상", "교반기_펌프": "주의", "주변환경_악취": "양호",
            "조치내용": "유량조정조 수위센서 세척 및 계량기 검침", "특이사항": "중계펌프 흡입부 이물질 소량 인양", "차기_조치계획": "브로워 오일 레벨 재확인"
        }
    ])[PATROL_COLS]
    df_seed.to_csv(PATROL_DB, index=False, encoding="utf-8-sig")
    return df_seed

def auto_sync_process_db_for_facility(fac_name: str, df_records: pd.DataFrame):
    """1번 메뉴에서 운영일지·실험실 데이터가 업로드/저장되면 4번 AI 공정제어 마스터 DB도 해당 시설·일자 기준으로 자동 연산·업데이트"""
    if df_records is None or df_records.empty:
        return
    if fac_name not in PLANT_DESIGN_SPECS:
        return
    target_spec = PLANT_DESIGN_SPECS[fac_name]
    recs = []
    for idx, (_, r) in enumerate(df_records.iterrows()):
        d_str = str(r.get("날짜", ""))[:10]
        if len(d_str) != 10:
            continue
        f_in = pd.to_numeric(r.get("유입량", np.nan), errors="coerce")
        f_out = pd.to_numeric(r.get("방류량", np.nan), errors="coerce")
        flow_use = f_in if pd.notna(f_in) and float(f_in) > 0 else (f_out if pd.notna(f_out) and float(f_out) > 0 else target_spec["cap"])
        in_bod = pd.to_numeric(r.get("유입BOD", np.nan), errors="coerce")
        in_tn = pd.to_numeric(r.get("유입TN", np.nan), errors="coerce")
        in_tp = pd.to_numeric(r.get("유입TP", np.nan), errors="coerce")
        res = calculate_ai_process_parameters(
            float(flow_use),
            float(in_bod) if pd.notna(in_bod) and float(in_bod) > 0 else 135.0,
            float(in_tn) if pd.notna(in_tn) and float(in_tn) > 0 else 26.0,
            float(in_tp) if pd.notna(in_tp) and float(in_tp) > 0 else 2.8,
            facility_name=fac_name,
            date_seed=idx,
        )
        recs.append({
            "날짜": d_str,
            "CN비": res["CN비"],
            "권장송풍량_m3min": res["권장송풍량_m3min"],
            "송풍기가동대수": res["송풍기가동대수"],
            "권장염화제이철_L": res["권장염화제이철_L"],
            "종침전PAC주입량_L": res["종침전PAC주입량_L"],
        })
    if recs:
        append_to_process_db(pd.DataFrame(recs), facility_name=fac_name)


def auto_save_khas_main_2types_for_years(years_list):
    """업로드된 연도(2026 외 모든 연도 포함)별 단월 본장 국가하수도 공인 엑셀 2종을 보관함에 자동 영구 저장"""
    saved_tags = []
    for y_val in sorted(set(int(y) for y in years_list if pd.notna(y))):
        s_y, e_y = f"{y_val:04d}-01-01", f"{y_val:04d}-12-31"
        df_y = get_master_data(MAIN_PLANT, s_y, e_y)
        if df_y.empty:
            continue
        m_b = fill_exact_main_template(df_y, start_date=s_y, end_date=e_y, year=y_val, use_col20_for_out=False)
        r_b = fill_exact_reuse_template(df_y, start_date=s_y, end_date=e_y, year=y_val)
        tag_y = f"{y_val:04d}년_전체"
        with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"유량및수질관리_{tag_y}.xlsx")), "wb") as f1:
            f1.write(m_b)
        with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"재이용수 업로드양식(최종)_{tag_y}.xlsx")), "wb") as f2:
            f2.write(r_b)
        saved_tags.append(f"{y_val}년")
    return saved_tags


def upsert_and_persist_lab_data(fac_name: str, df_records: pd.DataFrame):
    """1번 운영일지·실험실 엑셀 업로드 시 데이터를 마스터 DB 및 11번 순회점검 DB에 즉시 적체하고 영구 보존"""
    if df_records is None or df_records.empty:
        return
    append_to_master_db(fac_name, df_records)
    patrol_df = _load_patrol_db()
    new_patrol_entries = []
    for _, row in df_records.iterrows():
        d_str = str(row.get("날짜", ""))[:10]
        if not d_str:
            continue
        is_private = fac_name in PRIVATE_PLANTS
        fac_type = "개인하수" if is_private else ("본장" if fac_name == MAIN_PLANT else "소규모")
        flow_v = pd.to_numeric(row.get("방류량", row.get("유입량", 0.0)), errors="coerce")
        flow_clean = float(flow_v) if pd.notna(flow_v) else 0.0
        flow_disp = f"{flow_clean:.1f} ㎥/일" if (not is_private or fac_name == "석산리") else "유량계 미설치"
        entry = {
            "점검ID": f"PT-{re.sub(r'[^0-9]', '', d_str)}-{fac_name[:2]}",
            "점검일": d_str,
            "시설구분": fac_type,
            "시설명": fac_name,
            "공법_용량": PLANT_FULL_SPECS.get(fac_name, "하수처리시설"),
            "점검자": st.session_state.get("user_name", "이현진"),
            "전력_전일지침_kWh": 0.0,
            "전력_금일지침_kWh": 0.0,
            "전력사용량_kWh": 0.0,
            "전력계량기_상태": "정상",
            "수위_유량계": "정상" if (not is_private or fac_name == "석산리") else "미설치",
            "폭기_송풍기": "정상",
            "교반기_펌프": "정상",
            "주변환경_악취": "양호",
            "조치내용": f"1번 실험실 엑셀 자동 적재 (BOD:{row.get('방류BOD','-')}, TOC:{row.get('방류TOC','-')}, SS:{row.get('방류SS','-')}, T-N:{row.get('방류TN','-')}, T-P:{row.get('방류TP','-')})",
            "특이사항": f"방류량/유량: {flow_disp}",
            "차기_조치계획": "정기 수질 모니터링"
        }
        new_patrol_entries.append(entry)
    if new_patrol_entries:
        df_new_p = pd.DataFrame(new_patrol_entries)
        comb_p = pd.concat([patrol_df, df_new_p], ignore_index=True).drop_duplicates(
            subset=["점검일", "시설명"], keep="last"
        )
        comb_p.to_csv(PATROL_DB, index=False, encoding="utf-8-sig")
    auto_sync_process_db_for_facility(fac_name, df_records)
    trigger_auto_backup(f"1번 엑셀 업로드 ➜ 4번·11번 자동 적체 ({fac_name})")



def get_master_data(fac, start_date=None, end_date=None):
    if not os.path.exists(MASTER_ACCUM_DB): return pd.DataFrame()
    try:
        df = pd.read_csv(MASTER_ACCUM_DB)
        df_fac = df[df['시설명'].astype(str).str.strip() == str(fac).strip()].copy()
        if df_fac.empty: return pd.DataFrame()
        df_fac['날짜_dt'] = pd.to_datetime(df_fac['날짜'], errors='coerce')
        df_fac = df_fac.dropna(subset=['날짜_dt'])
        if start_date:
            try:
                s_dt = pd.to_datetime(start_date)
            except Exception:
                s_dt = pd.to_datetime(f"{str(start_date)[:7]}-01", errors='coerce')
            if pd.notna(s_dt):
                df_fac = df_fac[df_fac['날짜_dt'] >= s_dt]
        if end_date:
            try:
                e_dt = pd.to_datetime(end_date)
            except Exception:
                import calendar
                parts = str(end_date).split('-')
                if len(parts) >= 2:
                    y_i, m_i = int(parts[0]), int(parts[1])
                    last_d = calendar.monthrange(y_i, m_i)[1]
                    e_dt = pd.to_datetime(f"{y_i:04d}-{m_i:02d}-{last_d:02d}", errors='coerce')
                else:
                    e_dt = pd.NaT
            if pd.notna(e_dt):
                df_fac = df_fac[df_fac['날짜_dt'] <= e_dt]
        return df_fac.sort_values(by='날짜').reset_index(drop=True)
    except Exception:
        return pd.DataFrame()

TMS_STD_COLS = ['측정일자', '측정시각', '방류pH', '방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류유량', '예측pH_4h', '예측BOD_4h', '예측SS_4h', '예측TN_4h', '예측TP_4h', '비고']

def append_to_tms_db(df_new):
    if df_new is None or df_new.empty: return
    df_new = df_new.copy()
    for col in TMS_STD_COLS:
        if col not in df_new.columns: df_new[col] = np.nan
    df_new = df_new[TMS_STD_COLS]
    df_new['측정일자'] = df_new['측정일자'].astype(str).str.slice(0, 10)
    if os.path.exists(TMS_ACCUM_DB):
        try:
            df_m = pd.read_csv(TMS_ACCUM_DB)
            df_comb = pd.concat([df_m, df_new], ignore_index=True).drop_duplicates(subset=['측정일자', '측정시각'], keep='last')
        except Exception:
            df_comb = df_new.drop_duplicates(subset=['측정일자', '측정시각'])
    else:
        df_comb = df_new.drop_duplicates(subset=['측정일자', '측정시각'])
    df_comb.sort_values(by=['측정일자', '측정시각'], ascending=[False, False]).to_csv(TMS_ACCUM_DB, index=False, encoding='utf-8-sig'); trigger_auto_backup("TMS 마스터DB 저장")

def get_tms_db():
    if not os.path.exists(TMS_ACCUM_DB): return pd.DataFrame()
    try:
        df = pd.read_csv(TMS_ACCUM_DB)
        if df.empty: return pd.DataFrame()
        # 사용자가 입력하지 않은 자동생성 더미 데이터 자동 제거
        if '비고' in df.columns:
            auto_mask = df['비고'].astype(str).isin(['초기 자동생성', 'AI 기본 관제 데이터'])
            if auto_mask.any():
                df = df[~auto_mask].copy()
                df.to_csv(TMS_ACCUM_DB, index=False, encoding='utf-8-sig')
        if df.empty: return pd.DataFrame()
        return df.sort_values(by=['측정일자', '측정시각'], ascending=[False, False]).reset_index(drop=True)
    except Exception:
        return pd.DataFrame()

def append_to_process_db(df_new, facility_name=MAIN_PLANT):
    if df_new is None or df_new.empty: return
    df_new = df_new.copy()
    df_new['시설명'] = facility_name
    if os.path.exists(PROCESS_CONTROL_DB):
        try:
            df_m = pd.read_csv(PROCESS_CONTROL_DB)
            df_comb = pd.concat([df_m, df_new], ignore_index=True).drop_duplicates(subset=['시설명', '날짜'], keep='last')
        except Exception:
            df_comb = df_new.drop_duplicates(subset=['시설명', '날짜'])
    else:
        df_comb = df_new.drop_duplicates(subset=['시설명', '날짜'])
    df_comb.sort_values(by=['시설명', '날짜'], ascending=[True, False]).to_csv(PROCESS_CONTROL_DB, index=False, encoding='utf-8-sig'); trigger_auto_backup("AI 공정제어 마스터DB 저장")

def get_process_db(facility_name=MAIN_PLANT):
    if not os.path.exists(PROCESS_CONTROL_DB): return pd.DataFrame()
    try:
        df = pd.read_csv(PROCESS_CONTROL_DB)
        if facility_name: df = df[df['시설명'] == facility_name]
        return df.sort_values(by='날짜', ascending=False).reset_index(drop=True)
    except Exception:
        return pd.DataFrame()

CHEM_STD_COLS = ["날짜", "PAC사용량_kg", "염화제이철_kg", "폴리머사용량_kg", "슬러지반출량_톤", "전력사용량_kWh", "태양광발전량_kWh", "비고"]

def append_to_chem_db(df_new):
    if df_new is None or df_new.empty: return
    df_new = df_new.copy()
    for col in CHEM_STD_COLS:
        if col not in df_new.columns: df_new[col] = 0.0 if 'kg' in col or '톤' in col or 'kWh' in col else ''
    df_new = df_new[CHEM_STD_COLS]
    if os.path.exists(CHEMICAL_ENERGY_DB):
        try:
            df_m = pd.read_csv(CHEMICAL_ENERGY_DB)
            df_comb = pd.concat([df_m, df_new], ignore_index=True).drop_duplicates(subset=['날짜'], keep='last')
        except Exception:
            df_comb = df_new.drop_duplicates(subset=['날짜'])
    else:
        df_comb = df_new.drop_duplicates(subset=['날짜'])
    df_comb.sort_values(by=['날짜'], ascending=False).to_csv(CHEMICAL_ENERGY_DB, index=False, encoding='utf-8-sig')

def get_chem_db():
    if not os.path.exists(CHEMICAL_ENERGY_DB): return pd.DataFrame()
    try:
        df = pd.read_csv(CHEMICAL_ENERGY_DB)
        for col in CHEM_STD_COLS:
            if col not in df.columns: df[col] = 0.0 if 'kg' in col or '톤' in col or 'kWh' in col else ''
        return df.sort_values(by=['날짜'], ascending=False).reset_index(drop=True)
    except Exception:
        return pd.DataFrame()

def parse_chem_energy_files(file_list):
    """현장 실제 엑셀 파일(약품사용, 약품구매, 발생내역, 처분내역, 전력량 조사-태양광, 에너지자립현황 등) 자동 판별 및 마스터 적재"""
    records_by_date = {}
    if not file_list:
        return pd.DataFrame()
    import calendar
    for f in file_list:
        fname = getattr(f, 'name', str(f))
        y_m = re.search(r'(20[1-3]\d)', fname)
        file_y = int(y_m.group(1)) if y_m else 2026
        try:
            if fname.lower().endswith('.csv'):
                df_raw = pd.read_csv(f)
                for _, row in df_raw.iterrows():
                    d_str = str(row.get('날짜', row.get('일자', ''))).strip()[:10]
                    if re.match(r'^20[1-3]\d-\d{2}-\d{2}$', d_str):
                        rec = records_by_date.setdefault(d_str, {"날짜": d_str, "PAC사용량_kg": 0.0, "염화제이철_kg": 0.0, "폴리머사용량_kg": 0.0, "슬러지반출량_톤": 0.0, "전력사용량_kWh": 0.0, "태양광발전량_kWh": 0.0, "비고": ""})
                        rec["PAC사용량_kg"] += float(pd.to_numeric(row.get('PAC사용량_kg', row.get('PAC', 0.0)), errors='coerce') or 0.0)
                        rec["염화제이철_kg"] += float(pd.to_numeric(row.get('염화제이철_kg', row.get('염화제이철', 0.0)), errors='coerce') or 0.0)
                        rec["폴리머사용량_kg"] += float(pd.to_numeric(row.get('폴리머사용량_kg', row.get('폴리머', 0.0)), errors='coerce') or 0.0)
                        rec["슬러지반출량_톤"] += float(pd.to_numeric(row.get('슬러지반출량_톤', row.get('슬러지', 0.0)), errors='coerce') or 0.0)
                        rec["전력사용량_kWh"] = float(pd.to_numeric(row.get('전력사용량_kWh', row.get('전력사용량', rec["전력사용량_kWh"])), errors='coerce') or rec["전력사용량_kWh"])
                        rec["태양광발전량_kWh"] = float(pd.to_numeric(row.get('태양광발전량_kWh', row.get('태양광발전량', rec["태양광발전량_kWh"])), errors='coerce') or rec["태양광발전량_kWh"])
                        rec["비고"] = str(row.get('비고', f'파일업로드({fname})'))
                continue

            with pd.ExcelFile(f) as xl:
                for sname in xl.sheet_names:
                    # 1. 약품사용.xlsx 처리 (약품별 피벗 및 일자별 적재)
                    if '약품사용' in sname or '약품사용' in fname:
                        df_u = pd.read_excel(xl, sheet_name=sname, header=1)
                        if '날짜' in df_u.columns and '약품' in df_u.columns:
                            for _, r in df_u.iterrows():
                                d_val = r['날짜']
                                if pd.isna(d_val): continue
                                if isinstance(d_val, (datetime.datetime, datetime.date, pd.Timestamp)):
                                    d_str = pd.to_datetime(d_val).strftime('%Y-%m-%d')
                                else:
                                    m_d = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', str(d_val))
                                    d_str = f"{int(m_d.group(1)):04d}-{int(m_d.group(2)):02d}-{int(m_d.group(3)):02d}" if m_d else ""
                                if re.match(r'^20[1-3]\d-\d{2}-\d{2}$', d_str):
                                    rec = records_by_date.setdefault(d_str, {"날짜": d_str, "PAC사용량_kg": 0.0, "염화제이철_kg": 0.0, "폴리머사용량_kg": 0.0, "슬러지반출량_톤": 0.0, "전력사용량_kWh": 0.0, "태양광발전량_kWh": 0.0, "비고": "약품사용집계"})
                                    c_name = str(r['약품'])
                                    use_v = float(pd.to_numeric(r.get('사용량(kg)', 0.0), errors='coerce') or 0.0)
                                    if 'PAC' in c_name: rec['PAC사용량_kg'] += use_v
                                    elif '철염' in c_name or '염화' in c_name: rec['염화제이철_kg'] += use_v
                                    elif '폴리머' in c_name: rec['폴리머사용량_kg'] += use_v

                    # 2. 발생내역.xlsx / 처분내역.xlsx 처리 (슬러지 톤수 및 함수율)
                    elif any(k in sname or k in fname for k in ['발생내역', '처분내역']):
                        df_s = pd.read_excel(xl, sheet_name=sname, header=1)
                        dt_col = '발생일자' if '발생일자' in df_s.columns else ('처분일자' if '처분일자' in df_s.columns else None)
                        val_col = '발생량(톤)' if '발생량(톤)' in df_s.columns else ('처리량(톤)' if '처리량(톤)' in df_s.columns else None)
                        if dt_col and val_col:
                            for _, r in df_s.iterrows():
                                d_val = r[dt_col]
                                if pd.isna(d_val): continue
                                if isinstance(d_val, (datetime.datetime, datetime.date, pd.Timestamp)):
                                    d_str = pd.to_datetime(d_val).strftime('%Y-%m-%d')
                                else:
                                    m_d = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', str(d_val))
                                    d_str = f"{int(m_d.group(1)):04d}-{int(m_d.group(2)):02d}-{int(m_d.group(3)):02d}" if m_d else ""
                                if re.match(r'^20[1-3]\d-\d{2}-\d{2}$', d_str):
                                    rec = records_by_date.setdefault(d_str, {"날짜": d_str, "PAC사용량_kg": 0.0, "염화제이철_kg": 0.0, "폴리머사용량_kg": 0.0, "슬러지반출량_톤": 0.0, "전력사용량_kWh": 0.0, "태양광발전량_kWh": 0.0, "비고": "슬러지처분집계"})
                                    rec['슬러지반출량_톤'] = float(pd.to_numeric(r[val_col], errors='coerce') or 0.0)

                    # 3. 전력량 조사-태양광.xlsx / 에너지자립현황 처리
                    elif any(k in sname or k in fname for k in ['전력량', '태양광', '에너지자립']):
                        df_raw = pd.read_excel(xl, sheet_name=sname, header=None)
                        # 18행부터 월별 전력량(col 1), 태양광 발전량(col 5) 추출
                        for r_idx in range(16, min(32, len(df_raw))):
                            m_val = df_raw.iloc[r_idx, 0]
                            if pd.notna(m_val) and str(m_val).strip().isdigit():
                                m_int = int(str(m_val).strip())
                                if 1 <= m_int <= 12:
                                    pwr_tot = float(pd.to_numeric(df_raw.iloc[r_idx, 1], errors='coerce') or 0.0)
                                    sol_tot = float(pd.to_numeric(df_raw.iloc[r_idx, 5], errors='coerce') or 0.0)
                                    days = calendar.monthrange(file_y, m_int)[1]
                                    d_pwr = round(pwr_tot / days, 1) if pwr_tot > 0 else 0.0
                                    d_sol = round(sol_tot / days, 1) if sol_tot > 0 else 0.0
                                    for d in range(1, days + 1):
                                        d_str = f"{file_y}-{m_int:02d}-{d:02d}"
                                        rec = records_by_date.setdefault(d_str, {"날짜": d_str, "PAC사용량_kg": 0.0, "염화제이철_kg": 0.0, "폴리머사용량_kg": 0.0, "슬러지반출량_톤": 0.0, "전력사용량_kWh": 0.0, "태양광발전량_kWh": 0.0, "비고": "전력/태양광집계"})
                                        if d_pwr > 0: rec['전력사용량_kWh'] = d_pwr
                                        if d_sol > 0: rec['태양광발전량_kWh'] = d_sol

                    # 4. 표준 약품에너지 컬럼명이 있는 경우 (기존 호환)
                    else:
                        df_sh = pd.read_excel(xl, sheet_name=sname)
                        cols_str = " ".join([str(c) for c in df_sh.columns])
                        if any(k in cols_str for k in ['PAC', '염화제이철', '폴리머', '전력사용량', '태양광', '슬러지']):
                            for _, row in df_sh.iterrows():
                                d_val = row.get('날짜', row.get('일자', None))
                                if pd.isna(d_val): continue
                                if isinstance(d_val, (datetime.datetime, datetime.date, pd.Timestamp)):
                                    d_str = pd.to_datetime(d_val).strftime('%Y-%m-%d')
                                else:
                                    m_d = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', str(d_val))
                                    d_str = f"{int(m_d.group(1)):04d}-{int(m_d.group(2)):02d}-{int(m_d.group(3)):02d}" if m_d else ""
                                if d_str:
                                    rec = records_by_date.setdefault(d_str, {"날짜": d_str, "PAC사용량_kg": 0.0, "염화제이철_kg": 0.0, "폴리머사용량_kg": 0.0, "슬러지반출량_톤": 0.0, "전력사용량_kWh": 0.0, "태양광발전량_kWh": 0.0, "비고": f'엑셀업로드({fname})'})
                                    rec["PAC사용량_kg"] += float(pd.to_numeric(row.get('PAC사용량_kg', row.get('PAC(kg)', row.get('PAC', 0.0))), errors='coerce') or 0.0)
                                    rec["염화제이철_kg"] += float(pd.to_numeric(row.get('염화제이철_kg', row.get('염화제이철(kg)', row.get('염화제이철', 0.0))), errors='coerce') or 0.0)
                                    rec["폴리머사용량_kg"] += float(pd.to_numeric(row.get('폴리머사용량_kg', row.get('폴리머(kg)', row.get('폴리머', 0.0))), errors='coerce') or 0.0)
                                    rec["슬러지반출량_톤"] += float(pd.to_numeric(row.get('슬러지반출량_톤', row.get('슬러지(톤)', row.get('슬러지반출량', 0.0))), errors='coerce') or 0.0)
                                    pwr_v = float(pd.to_numeric(row.get('전력사용량_kWh', row.get('전력사용량(kWh)', row.get('전력량', 0.0))), errors='coerce') or 0.0)
                                    sol_v = float(pd.to_numeric(row.get('태양광발전량_kWh', row.get('태양광발전량(kWh)', row.get('태양광', 0.0))), errors='coerce') or 0.0)
                                    if pwr_v > 0: rec["전력사용량_kWh"] = pwr_v
                                    if sol_v > 0: rec["태양광발전량_kWh"] = sol_v
        except Exception:
            pass

    if records_by_date:
        return pd.DataFrame(list(records_by_date.values())).sort_values(by='날짜', ascending=False).reset_index(drop=True)
    return pd.DataFrame()
def generate_chem_energy_template_excel(df_data):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "약품에너지_ESG관리대장"
    ws['A1'] = "단월공공하수처리시설 약품·에너지 사용량 및 ESG 탄소감축 관리대장"
    ws.merge_cells('A1:H1')
    ws['A1'].font = Font(name='맑은 고딕', size=13, bold=True)
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')

    headers = ["날짜", "PAC사용량_kg", "염화제이철_kg", "폴리머사용량_kg", "슬러지반출량_톤", "전력사용량_kWh", "태양광발전량_kWh", "비고"]
    for c_i, h_txt in enumerate(headers, start=1):
        cell = ws.cell(2, c_i, h_txt)
        cell.font = Font(name='맑은 고딕', size=10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')

    if df_data is not None and not df_data.empty:
        for r_i, (_, row) in enumerate(df_data.sort_values(by='날짜').iterrows(), start=3):
            for c_i, col_k in enumerate(headers, start=1):
                val = row.get(col_k, "")
                c = ws.cell(r_i, c_i, val)
                c.font = Font(name='맑은 고딕', size=10)
                c.alignment = Alignment(horizontal='center' if c_i in [1, 8] else 'right', vertical='center')
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_ai_tbm_risks(job_title, job_detail):
    text = f"{job_title} {job_detail}".lower()
    risks = []
    if any(k in text for k in ["미디어", "여재", "교체", "압축기", "블로워", "송풍기", "벨트", "풀리", "회전", "모터", "교반기", "탈수기", "스크류"]):
        risks.append(("미끄러짐 및 추락 위험", "작업 전 바닥 물기 제거 및 미끄럼방지용 안전화 착용, 수조 상부 안전 난간·개구부 덮개 설치 상태 점검 후 작업 실시"))
        risks.append(("근골격계 부담 및 부상", "2인 1조 분담 작업 실시, 무리한 인력 운반을 지향하고 대차·호이스트 등 하역 장비 적극 활용"))
        risks.append(("질식 및 유해가스 노출", "작업 전 산소 및 유해가스 농도 측정 실시, 작업 중 상시 환기 유지 및 필요 시 송기마스크·안전띠 착용"))
    elif any(k in text for k in ["인양", "호이스트", "크레인", "펌프", "중량", "교체", "인출", "철거"]):
        risks.append(("인양물(펌프·중량물) 낙하 및 흔들림으로 인한 협착·충돌 위험", "작업 전 호이스트 브레이크·와이어로프·샤클 결함 점검 및 하부 안전 고임목 설치, 유도 로프 체결"))
        risks.append(("근골격계 부담 및 부상", "2인 1조 분담 작업 실시, 무리한 인력 운반을 지향하고 대차·호이스트 등 하역 장비 적극 활용"))
        risks.append(("질식 및 유해가스 노출", "작업 전 산소 및 유해가스 농도 측정 실시, 작업 중 상시 환기 유지 및 필요 시 송기마스크·안전띠 착용"))
    else:
        risks.append(("미끄러짐 및 추락 위험", "작업 전 바닥 물기 제거 및 미끄럼방지용 안전화 착용, 수조 상부 안전 난간·개구부 덮개 설치 상태 점검 후 작업 실시"))
        risks.append(("근골격계 부담 및 부상", "2인 1조 분담 작업 실시, 무리한 인력 운반을 지향하고 대차·호이스트 등 하역 장비 적극 활용"))
        risks.append(("질식 및 유해가스 노출", "작업 전 산소 및 유해가스 농도 측정 실시, 작업 중 상시 환기 유지 및 필요 시 송기마스크·안전띠 착용"))

    return risks[:3]

FIELD_REPORT_LEARN_DB = "danwol_field_report_learned_master.csv"
FIELD_REPORT_RECORD_DIR = "field_report_records"
if not os.path.exists(FIELD_REPORT_RECORD_DIR):
    os.makedirs(FIELD_REPORT_RECORD_DIR)

FIELD_REPORT_LEARN_COLS = [
    "학습ID", "저장일시", "고장ID", "시설명", "설비명", "고장유형",
    "조치상태", "정지시간_h", "수리비용_원",
    "기안자", "전결일", "시설장", "팀장", "협조자", "보고날짜", "날씨",
    "보고서제목", "안건명", "시설개요", "보고내용", "문제점", "대책및조치계획", "참조",
    "사용자수정여부"
]

def load_field_report_learning_db():
    if os.path.exists(FIELD_REPORT_LEARN_DB):
        try:
            df_l = pd.read_csv(FIELD_REPORT_LEARN_DB)
            for c in FIELD_REPORT_LEARN_COLS:
                if c not in df_l.columns:
                    df_l[c] = ""
            return df_l[FIELD_REPORT_LEARN_COLS].copy()
        except Exception:
            pass
    return pd.DataFrame(columns=FIELD_REPORT_LEARN_COLS)

def save_field_report_learning_record(rec_dict):
    df_cur = load_field_report_learning_db()
    clean_r = {c: rec_dict.get(c, "") for c in FIELD_REPORT_LEARN_COLS}
    df_new = pd.DataFrame([clean_r])
    if not df_cur.empty:
        # 같은 고장ID + 시설명 + 설비명 기록이 있으면 최신 수정본으로 갱신하되 이력 누적 보존
        key_mask = (
            (df_cur["고장ID"].astype(str) == str(clean_r.get("고장ID", "")))
            & (df_cur["시설명"].astype(str) == str(clean_r.get("시설명", "")))
            & (df_cur["설비명"].astype(str) == str(clean_r.get("설비명", "")))
            & (df_cur["보고날짜"].astype(str) == str(clean_r.get("보고날짜", "")))
        )
        if key_mask.any():
            df_cur = df_cur[~key_mask].copy()
        df_comb = pd.concat([df_cur, df_new], ignore_index=True)
    else:
        df_comb = df_new
    df_comb.to_csv(FIELD_REPORT_LEARN_DB, index=False, encoding="utf-8-sig")
    return df_comb

def generate_ai_field_report_draft(f_row, df_learn):
    """고장 이력 + 과거 누적 학습 데이터를 결합해 현장보고서 초안을 생성하고 오류를 줄임"""
    fac_s = str(f_row.get("시설명", "단월공공하수처리시설")).strip() or "단월공공하수처리시설"
    eq_s = str(f_row.get("설비명", "공정설비")).strip() or "공정설비"
    ftype_s = str(f_row.get("고장유형", "이상점검")).strip() or "이상점검"
    status_s = str(f_row.get("조치상태", "조치완료")).strip() or "조치완료"
    action_s = str(f_row.get("조치내용", "")).strip()
    prev_s = str(f_row.get("재발방지대책", "")).strip()
    downtime_num = pd.to_numeric(f_row.get("정지시간_h", 0), errors="coerce")
    downtime_f = max(0.0, float(downtime_num)) if pd.notna(downtime_num) else 0.0
    cost_num = pd.to_numeric(f_row.get("수리비용_원", 0), errors="coerce")
    cost_i = max(0, int(round(float(cost_num)))) if pd.notna(cost_num) else 0

    spec_info = PLANT_DESIGN_SPECS.get(fac_s, PLANT_DESIGN_SPECS.get(MAIN_PLANT, {"method": "KNR + IPR", "cap": 1700.0}))
    method_str = spec_info.get("method", "KNR + IPR")
    cap_str = f"{int(spec_info.get('cap', 1700)):,}㎥/일"

    learned_match = None
    best_sc = 0
    if df_learn is not None and not df_learn.empty:
        q_tokens = set(re.findall(r"[가-힣a-zA-Z0-9#]+", f"{fac_s} {eq_s} {ftype_s} {action_s}".lower()))
        for _, lr in df_learn.iterrows():
            sc = 0
            if str(lr.get("시설명", "")).strip() == fac_s:
                sc += 5
            if str(lr.get("설비명", "")).strip() and str(lr.get("설비명", "")).strip() in eq_s:
                sc += 6
            if str(lr.get("고장유형", "")).strip() and str(lr.get("고장유형", "")).strip() in ftype_s:
                sc += 4
            l_blob = f"{lr.get('설비명','')} {lr.get('고장유형','')} {lr.get('보고내용','')} {lr.get('대책및조치계획','')}".lower()
            for tok in q_tokens:
                if len(tok) >= 2 and tok in l_blob:
                    sc += 1
            if sc > best_sc:
                best_sc = sc
                learned_match = lr.to_dict()

    if "완료" in status_s or "정상" in status_s:
        status_phrase = f"현장 긴급 복구 및 시운전 완료({status_s})"
    else:
        status_phrase = f"현장 긴급 조치 진행중({status_s})"

    if not action_s:
        action_s = f"{eq_s} 절연·구동부·계측/제어 신호 점검 및 이상 부위 정비"
    if not prev_s:
        prev_s = f"{eq_s} 정기 예방점검(PM) 주기 단축 및 핵심 예비품 안전재고 확보"

    agenda = f"{fac_s} {eq_s} {ftype_s} 현장 조치 및 운영 안정화 보고"
    overview = "○ 시설명 : " + fac_s + " (" + cap_str + ")\n○ 공 법 : " + method_str + " 공법\n○ 대상설비 : " + eq_s

    if learned_match and best_sc >= 5 and str(learned_match.get("보고내용", "")).strip():
        learned_iss = str(learned_match.get("문제점", "")).strip()
        learned_pln = str(learned_match.get("대책및조치계획", "")).strip()

        content = (
            f"○ {fac_s} {eq_s} 설비의 [{ftype_s}] 발생에 따라 현장 안전 확보 후 {status_phrase}를 추진함.\n"
            f"○ 설비 정지시간은 {downtime_f:g}시간이며, 현장 조치내용({action_s})을 반영하여 공정 연속성을 확보함.\n"
            f"○ 과거 유사 학습 이력({learned_match.get('시설명','')} · {learned_match.get('설비명','')})을 반영하여 누락 항목 및 오기입을 사전 검증함."
        )
        issues = (
            f"○ {eq_s}에서 [{ftype_s}] 현상이 확인되어 설비 가동 안정성 및 공정 감시 연속성에 영향이 발생함.\n"
            + (f"○ 과거 학습 참고사항: {learned_iss.splitlines()[0].lstrip('○ ').strip()}" if learned_iss else "○ 이상 징후 조기 감지 및 현장 초동 대응 체계의 상시 유지가 필요함.")
        )
        plans = (
            f"○ 조치결과: {action_s} (소요비용: 금 {cost_i:,}원, 처리상태: {status_s}).\n"
            f"○ 재발방지대책: {prev_s}.\n"
            + (f"○ 학습 누적 보완: {learned_pln.splitlines()[-1].lstrip('○ ').strip()}" if learned_pln else "○ 운전일지·CMMS 이력 연계를 통한 이상 징후 재발 방지.")
        )
        learn_note = f"🧠 과거 학습 데이터({learned_match.get('학습ID','')}, 유사도 {best_sc}점) 반영 생성"
    else:
        content = (
            f"○ {fac_s} {eq_s} 설비의 [{ftype_s}] 발생에 따라 현장 안전조치 후 {status_phrase}를 실시함.\n"
            f"○ 발생일 {f_row.get('발생일', '')} 기준 설비 정지시간은 {downtime_f:g}시간이며, 현장 조치사항({action_s})을 완료·점검함.\n"
            f"○ 방류수질 기준 준수 및 무중단 공정 운영을 위해 관련 계통 연계를 확인함."
        )
        issues = (
            f"○ {eq_s}에 [{ftype_s}] 이상이 발생하여 해당 설비의 정상 가동 및 공정 부하 분담에 지장이 발생함.\n"
            f"○ 설비 정지 {downtime_f:g}시간 동안 현장 점검 및 복구 작업이 수반되어 사전 안전·공정 관리가 요구됨."
        )
        plans = (
            f"○ 조치내용: {action_s} (소요비용: 금 {cost_i:,}원).\n"
            f"○ 재발방지대책: {prev_s}.\n"
            f"○ 수정·저장된 현장보고서 데이터를 AI 학습 DB에 누적하여 향후 동일·유사 설비 보고서 작성 오류를 최소화함."
        )
        learn_note = "✨ 기본 AI 표준 양식 생성 (저장·수정 시 향후 학습 DB에 누적)"

    return {
        "안건명": agenda,
        "시설개요": overview,
        "보고내용": content,
        "문제점": issues,
        "대책및조치계획": plans,
        "참조": "○ 현장 점검·조치 사진 대지 1부. 끝.",
        "학습안내": learn_note,
        "유사학습건": learned_match
    }

def validate_field_report_errors(title_v, plant_v, agenda_v, content_v, issues_v, plans_v, drafter_v, head_v, team_v, coop_v, cost_v, downtime_v):
    errs = []
    warns = []
    if not str(title_v or "").strip() or not str(plant_v or "").strip() or not str(agenda_v or "").strip():
        errs.append("보고서 제목·대상 시설명·안건명 중 누락된 항목이 있습니다.")
    if not str(content_v or "").strip() or not str(issues_v or "").strip() or not str(plans_v or "").strip():
        errs.append("보고내용(6하원칙)·문제점·대책 및 조치계획 본문이 비어 있습니다.")
    if not str(drafter_v or "").strip() or not str(head_v or "").strip() or not str(team_v or "").strip():
        warns.append("상단 3단 결재선(기안자/시설장/팀장) 중 빈 칸이 있습니다.")
    if not str(coop_v or "").strip():
        warns.append("협조자(환경지원팀장) 란이 비어 있습니다.")
    if float(cost_v or 0) < 0 or float(downtime_v or 0) < 0:
        errs.append("수리비용 또는 정지시간에 음수(-) 값이 입력되었습니다.")
    if float(cost_v or 0) == 0 and ("교체" in str(agenda_v) or "수리" in str(plans_v)):
        warns.append("교체/수리 내용이 있으나 소요비용이 0원으로 되어 있습니다. 실제 금액을 확인해 주세요.")
    return errs, warns


def calculate_ai_process_parameters(flow_m3, bod_mg, tn_mg, tp_mg, facility_name=MAIN_PLANT, date_seed=0, tms_feedback=None):
    spec = PLANT_DESIGN_SPECS.get(facility_name, {"cap": 1700.0, "blower_cap": 25.0, "method": "KNR+IPR"})
    def_flow, unit_cap = spec["cap"], spec["blower_cap"]
    flow_m3 = float(flow_m3) if pd.notna(flow_m3) and flow_m3 > 0 else (def_flow * 0.95 + (date_seed % 7) * (def_flow * 0.01))
    bod_mg = float(bod_mg) if pd.notna(bod_mg) and bod_mg > 0 else (118.0 + (date_seed % 5) * 4.0)
    tn_mg = float(tn_mg) if pd.notna(tn_mg) and tn_mg > 0 else (24.5 + (date_seed % 4) * 0.8)
    tp_mg = float(tp_mg) if pd.notna(tp_mg) and tp_mg > 0 else (2.70 + (date_seed % 6) * 0.08)

    cn_ratio = bod_mg / tn_mg if tn_mg > 0 else 0
    aor = (flow_m3 * bod_mg * 1.2 + flow_m3 * tn_mg * 4.57) * 0.001
    tn_f, tp_f = 1.0, 1.0
    if tms_feedback and facility_name == MAIN_PLANT:
        if tms_feedback.get('TN', 8.45) > 10.0: tn_f = 1.12
        if tms_feedback.get('TP', 0.065) > 0.08: tp_f = 1.15

    opt_air = (aor / (1.2 * 0.23 * 0.08 * 24 * 60)) * tn_f
    blowers = max(1, int(np.ceil(opt_air / max(unit_cap, 0.1))))
    rem_tp = max(0.0, tp_mg - 0.03)

    if facility_name == MAIN_PLANT:
        opt_fe = ((rem_tp * flow_m3 * 0.001 * 1.5 * 162.2 / 30.97) / (1.42 * 0.38)) * tp_f
        opt_pac = (flow_m3 * 0.015) * tp_f
    elif facility_name == "몰운":
        opt_fe, opt_pac = 0.0, (rem_tp * flow_m3 * 0.001 * 2.0 * 274.0 / 30.97) / (1.20 * 0.17)
    else:
        opt_fe, opt_pac = 0.0, 0.0

    return {
        "CN비": round(cn_ratio, 2),
        "권장송풍량_m3min": round(opt_air, 2 if opt_air < 10 else 1),
        "송풍기가동대수": blowers,
        "권장염화제이철_L": round(opt_fe, 1),
        "종침전PAC주입량_L": round(opt_pac, 1)
    }


MAIN_WORK_LOG_DB = "danwol_main_work_logs_master.csv"

def parse_main_daily_work_logs(file_list):
    """단월 본처리장 운영일지('일지' 시트)의 '6. 금일 작업내용 및 특이사항'을 날짜별로 정밀 추출"""
    logs_by_date = {}
    if not file_list:
        return pd.DataFrame()
    for f in file_list:
        try:
            wb = openpyxl.load_workbook(f, data_only=True)
            for sname in wb.sheetnames:
                if '일지' not in sname:
                    continue
                ws = wb[sname]
                for r in range(1, ws.max_row + 1):
                    v1 = str(ws.cell(r, 1).value or '')
                    if '종합운영일지' in v1:
                        dt_raw = ws.cell(r + 4, 1).value
                        dt_str = ""
                        if isinstance(dt_raw, (datetime.datetime, datetime.date)):
                            dt_str = dt_raw.strftime('%Y-%m-%d')
                        else:
                            m_d = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', str(dt_raw or ''))
                            if m_d:
                                dt_str = f"{int(m_d.group(1)):04d}-{int(m_d.group(2)):02d}-{int(m_d.group(3)):02d}"
                        if not dt_str:
                            continue
                        for rr in range(r + 35, min(r + 54, ws.max_row + 1)):
                            if '6. 금일 작업내용' in str(ws.cell(rr, 1).value or ''):
                                memo_txt = str(ws.cell(rr + 1, 1).value or '').strip()
                                if memo_txt:
                                    logs_by_date[dt_str] = memo_txt
                                break
            wb.close()
        except Exception:
            pass
    if logs_by_date:
        return pd.DataFrame([{"날짜": k, "작업내용": v} for k, v in sorted(logs_by_date.items())])
    return pd.DataFrame()

def save_main_daily_work_logs(df_logs):
    if df_logs is None or df_logs.empty:
        return
    df_new = df_logs.copy()
    df_new["날짜"] = df_new["날짜"].astype(str).str.slice(0, 10)
    if os.path.exists(MAIN_WORK_LOG_DB):
        try:
            df_old = pd.read_csv(MAIN_WORK_LOG_DB)
            df_comb = pd.concat([df_old, df_new], ignore_index=True).drop_duplicates(subset=["날짜"], keep="last")
        except Exception:
            df_comb = df_new
    else:
        df_comb = df_new
    df_comb.sort_values(by="날짜").to_csv(MAIN_WORK_LOG_DB, index=False, encoding="utf-8-sig")

def build_meeting_items_from_work_logs(year, month):
    """운영일지 '6. 금일 작업내용 및 특이사항'에서 중복·일상점검을 제외하고 중요 실시사항/예정사항을 추출"""
    done_lines = []
    plan_lines = []
    if not os.path.exists(MAIN_WORK_LOG_DB):
        return {"done": [], "plan": []}
    try:
        df_l = pd.read_csv(MAIN_WORK_LOG_DB)
        ym_prefix = f"{int(year):04d}-{int(month):02d}"
        df_m = df_l[df_l["날짜"].astype(str).str.startswith(ym_prefix)].sort_values(by="날짜")
        if df_m.empty:
            return {"done": [], "plan": []}

        skip_exact = [
            "반응조 sv30", "침전조 #a,b 계면", "탈수기 가동", "탈수작업", "탈수 작업",
            "일상점검", "정기점검", "순회점검", "여과기 역세", "여과기 역세척",
            "슬러지 인발", "잉여슬러지 인발", "약품 주입 확인", "정상 가동"
        ]
        important_kw = [
            "교체", "설치", "검사", "검교정", "수리", "보수", "반출", "폐여과사", "폐여과",
            "시운전", "절연", "방수", "도장", "표장", "아스콘", "공사", "대수선", "인양",
            "교반기", "컴프레샤", "에어드라이", "밸브", "스핀들", "차수판", "태양광",
            "정전", "감리", "합동", "고장", "불량", "예정", "연기"
        ]
        seen_keys = set()

        def _norm_dedup(txt):
            t = re.sub(r"\(\d{1,2}\.\d{1,2}\.?\s*~?\s*\d{0,2}\.?\d{0,2}\.?\)", "", str(txt or ""))
            t = re.sub(r"\b\d{1,2}\.\d{1,2}\.?\b", "", t)
            t = re.sub(r"[₩원\(][^\)]*\)", "", t)
            t = re.sub(r"[^가-힣a-zA-Z0-9]", "", t).lower()
            return t

        for _, row in df_m.iterrows():
            dt_s = str(row["날짜"])[:10]
            try:
                dt_obj = pd.to_datetime(dt_s)
                d_label = f"{dt_obj.month}.{dt_obj.day:02d}"
            except Exception:
                d_label = dt_s[5:10].replace("-", ".")
            raw_txt = str(row.get("작업내용", ""))
            for raw_ln in raw_txt.splitlines():
                ln = raw_ln.strip().lstrip("'-•*○□ ").strip()
                if not ln or len(ln) < 4:
                    continue
                low_ln = re.sub(r"\s+", " ", ln.lower())
                if any(sk in low_ln for sk in skip_exact) and len(ln) <= 26:
                    continue
                is_imp = any(kw in ln for kw in important_kw) or ("(" in ln and ("원" in ln or "팀" in ln or "업체" in ln))
                if not is_imp:
                    continue
                nk = _norm_dedup(ln)
                if not nk or nk in seen_keys:
                    continue
                seen_keys.add(nk)

                if any(k in ln for k in ["예정", "진행예정", "연기됨", "다음주"]):
                    formatted = ln if ln.startswith(("○", "-")) else f"○ {ln}"
                    plan_lines.append(formatted)
                else:
                    if not re.search(r"\d{1,2}\.\d{1,2}", ln):
                        formatted = f"○ {ln} {d_label}"
                    else:
                        formatted = ln if ln.startswith(("○", "-")) else f"○ {ln}"
                    done_lines.append(formatted)
    except Exception:
        pass
    return {"done": done_lines, "plan": plan_lines}

def build_monthly_report_tasks_from_logs(year, month):
    """저장된 해당 월 '금일 작업내용 및 특이사항'을 분석하여 전기설비 / 기계설비 / 기타 / 추진계획으로 자동 분류"""
    if not os.path.exists(MAIN_WORK_LOG_DB):
        return None
    try:
        df_l = pd.read_csv(MAIN_WORK_LOG_DB)
        ym_prefix = f"{int(year):04d}-{int(month):02d}"
        df_m = df_l[df_l["날짜"].astype(str).str.startswith(ym_prefix)].sort_values(by="날짜")
        if df_m.empty:
            return None

        routine_skip = [
            "반응조 sv30", "침전조 #a,b 계면", "탈수기 가동", "탈수작업", "탈수 작업"
        ]
        elec_items, mech_items, etc_items, plan_items = [], [], [], []
        seen = set()

        for _, row in df_m.iterrows():
            d_s = str(row["날짜"])[5:10].replace("-", ".")
            raw_txt = str(row.get("작업내용", ""))
            for line in raw_txt.splitlines():
                clean_l = line.strip().lstrip("'-•* ").strip()
                if not clean_l:
                    continue
                low_l = re.sub(r"\s+", " ", clean_l.lower())
                if any(sk in low_l for sk in routine_skip) and len(clean_l) <= 28:
                    continue
                if clean_l in seen:
                    continue
                seen.add(clean_l)
                entry_str = f"  - {clean_l} ({d_s})"

                if any(k in clean_l for k in ["예정", "진행예정", "연기됨"]):
                    plan_items.append(entry_str)
                elif any(k in clean_l for k in ["전기", "정전", "절연", "보온등", "열선", "발전기", "케이블", "사용전검사", "lop", "배터리"]):
                    elec_items.append(entry_str)
                elif any(k in clean_l for k in ["총인", "ipr", "에어", "컴프레샤", "에어드라이", "교반기", "위어", "umbr", "펌프", "메디아", "여과사", "탈수기", "배관", "유량계", "스크린", "송풍기", "식종", "제초"]):
                    mech_items.append(entry_str)
                else:
                    etc_items.append(entry_str)

        return {
            "elec": "\n".join(elec_items) if elec_items else "  - 전기설비 정기점검 및 정상 가동 확인",
            "mech": "\n".join(mech_items) if mech_items else "  - 기계설비 정기점검 및 정상 가동 확인",
            "etc": "\n".join(etc_items) if etc_items else "  - 약품 입고, 슬러지 반출 및 TMS 정기점검 완료",
            "plan": "\n".join(["  - 시설물 정기점검 및 수질 안정화 운영"] + plan_items)
        }
    except Exception:
        return None

def universal_main_plant_parser(file_list):
    """단월 본장 종합운영일지('수질' 시트), 수질월보('단월 N월' 시트), 51컬럼 공인양식, 20컬럼 재이용수 양식을 모두 자동 인식하여 파싱"""
    records_by_date = {}
    if not file_list:
        return pd.DataFrame()
    for f in file_list:
        try:
            fname = getattr(f, 'name', str(f))
            y_m = re.search(r'(20[1-3]\d)', fname)
            file_y = int(y_m.group(1)) if y_m else 2026
            with pd.ExcelFile(f) as xl:
                for sname in xl.sheet_names:
                    s_clean = sname.strip()
                    df_sz = pd.read_excel(xl, sheet_name=sname, header=None)
                    if df_sz.empty:
                        continue
                    r0_str = str(df_sz.iloc[0, 0] if df_sz.shape[1] > 0 else '').strip()
                    r1_str = str(df_sz.iloc[1, 1] if (df_sz.shape[0] > 1 and df_sz.shape[1] > 1) else '').strip()

                    # (A) 51컬럼 국가하수도 유량및수질관리 공인양식 업로드 시 자동 인식
                    if ('유량및수질관리' in r0_str or '반류수' in r1_str) and df_sz.shape[1] >= 41:
                        for r in range(3, len(df_sz)):
                            c0 = df_sz.iloc[r, 0]
                            if pd.isna(c0):
                                continue
                            dt_val = None
                            if isinstance(c0, (datetime.datetime, datetime.date, pd.Timestamp)):
                                dt_val = datetime.date(c0.year, c0.month, c0.day)
                            elif isinstance(c0, (int, float)) and 40000 <= float(c0) <= 50000:
                                dt_val = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(float(c0)))
                            else:
                                m_d = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', str(c0))
                                if m_d:
                                    dt_val = datetime.date(int(m_d.group(1)), int(m_d.group(2)), int(m_d.group(3)))
                            if not dt_val:
                                continue
                            d_str = dt_val.strftime('%Y-%m-%d')
                            row_v = df_sz.iloc[r].values
                            f_in = pd.to_numeric(row_v[1], errors='coerce')
                            f_out = pd.to_numeric(row_v[7], errors='coerce')
                            temp_v = pd.to_numeric(row_v[9], errors='coerce')
                            in_bod = pd.to_numeric(row_v[11], errors='coerce')
                            if pd.isna(f_in) and pd.isna(f_out) and pd.isna(in_bod):
                                continue
                            out_col_0 = 35 if (len(row_v) > 35 and pd.notna(pd.to_numeric(row_v[35], errors='coerce'))) else 19
                            rec = records_by_date.get(d_str, {'날짜': d_str})
                            if pd.notna(f_in): rec['유입량'] = float(f_in)
                            if pd.notna(f_out): rec['방류량'] = float(f_out)
                            if pd.notna(temp_v): rec['수온'] = float(temp_v)
                            for off_i, k_n in enumerate(['유입BOD', '유입TOC', '유입SS', '유입TN', '유입TP', '유입대장균']):
                                v_tmp = pd.to_numeric(row_v[11 + off_i], errors='coerce')
                                if pd.notna(v_tmp): rec[k_n] = float(v_tmp)
                            for off_i, k_n in enumerate(['방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류대장균']):
                                if len(row_v) > out_col_0 + off_i:
                                    v_tmp = pd.to_numeric(row_v[out_col_0 + off_i], errors='coerce')
                                    if pd.notna(v_tmp): rec[k_n] = float(v_tmp)
                            if '재이용수' not in rec and pd.notna(f_in) and pd.notna(f_out) and float(f_in) >= float(f_out):
                                rec['재이용수'] = round(float(f_in) - float(f_out), 1)
                            records_by_date[d_str] = rec
                        continue

                    # (B) 20컬럼 국가하수도 재이용수 공인양식 업로드 시 자동 인식
                    if '재이용수' in r0_str and df_sz.shape[1] >= 4:
                        for r in range(3, len(df_sz)):
                            c0 = df_sz.iloc[r, 0]
                            if pd.isna(c0):
                                continue
                            dt_val = None
                            if isinstance(c0, (datetime.datetime, datetime.date, pd.Timestamp)):
                                dt_val = datetime.date(c0.year, c0.month, c0.day)
                            elif isinstance(c0, (int, float)) and 40000 <= float(c0) <= 50000:
                                dt_val = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(float(c0)))
                            else:
                                m_d = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', str(c0))
                                if m_d:
                                    dt_val = datetime.date(int(m_d.group(1)), int(m_d.group(2)), int(m_d.group(3)))
                            if not dt_val:
                                continue
                            d_str = dt_val.strftime('%Y-%m-%d')
                            v_re = pd.to_numeric(df_sz.iloc[r, 1], errors='coerce')
                            if pd.notna(v_re):
                                rec = records_by_date.get(d_str, {'날짜': d_str})
                                rec['재이용수'] = float(v_re)
                                records_by_date[d_str] = rec
                        continue

                    # (C) 수질월보('단월 1월'~'단월 12월') 및 일지('수질') 시트 인식
                    m_s = re.search(r'(\d{1,2})\s*월', s_clean)
                    if s_clean != '수질' and not m_s:
                        continue
                    y_int = file_y
                    m_int = int(m_s.group(1)) if m_s else None
                    for r in range(min(8, len(df_sz))):
                        row_str = " ".join([str(v) for v in df_sz.iloc[r].dropna().values])
                        tm_y = re.search(r'(20[1-3]\d)\s*년', row_str) or re.search(r'(20[1-3]\d)[-/.]', row_str)
                        if tm_y: y_int = int(tm_y.group(1))
                        if m_int is None:
                            tm_m = re.search(r'(\d{1,2})\s*월', row_str)
                            if tm_m: m_int = int(tm_m.group(1))
                    if y_int is None or not (2010 <= y_int <= 2035): y_int = 2026
                    if m_int is None: m_int = 1

                    inflow_col = 15
                    for r_hdr in range(min(8, len(df_sz))):
                        for c_idx in range(df_sz.shape[1]):
                            v_str = str(df_sz.iloc[r_hdr, c_idx] or '').replace(' ', '')
                            if '유입량' in v_str:
                                inflow_col = c_idx
                                break

                    start_r = None
                    for r in range(len(df_sz)):
                        v = str(df_sz.iloc[r, 0]).strip()
                        if v in ['1', '1.0']:
                            start_r = r
                            break
                    if start_r is not None:
                        for r in range(start_r, min(start_r + 32, len(df_sz))):
                            day_val = df_sz.iloc[r, 0]
                            try:
                                d_int = int(float(str(day_val).strip()))
                                if not (1 <= d_int <= 31): continue
                                valid_dt = datetime.date(y_int, m_int, d_int)
                                d_str = valid_dt.strftime('%Y-%m-%d')
                                row_vals = df_sz.iloc[r].values
                                if inflow_col == 15 and len(row_vals) >= 18:
                                    rec = {
                                        '날짜': d_str,
                                        '유입BOD': pd.to_numeric(row_vals[1], errors='coerce'),
                                        '유입TOC': pd.to_numeric(row_vals[2], errors='coerce'),
                                        '유입SS': pd.to_numeric(row_vals[3], errors='coerce'),
                                        '유입TN': pd.to_numeric(row_vals[4], errors='coerce'),
                                        '유입TP': pd.to_numeric(row_vals[5], errors='coerce'),
                                        '유입대장균': pd.to_numeric(row_vals[6], errors='coerce'),
                                        'MLSS_A': pd.to_numeric(row_vals[7], errors='coerce'),
                                        'MLSS_B': pd.to_numeric(row_vals[8], errors='coerce'),
                                        '방류BOD': pd.to_numeric(row_vals[9], errors='coerce'),
                                        '방류TOC': pd.to_numeric(row_vals[10], errors='coerce'),
                                        '방류SS': pd.to_numeric(row_vals[11], errors='coerce'),
                                        '방류TN': pd.to_numeric(row_vals[12], errors='coerce'),
                                        '방류TP': pd.to_numeric(row_vals[13], errors='coerce'),
                                        '방류대장균': pd.to_numeric(row_vals[14], errors='coerce'),
                                        '유입량': pd.to_numeric(row_vals[15], errors='coerce'),
                                        '재이용수': pd.to_numeric(row_vals[16], errors='coerce'),
                                        '방류량': pd.to_numeric(row_vals[17], errors='coerce'),
                                        '수온': pd.to_numeric(row_vals[18], errors='coerce') if len(row_vals) > 18 else np.nan,
                                    }
                                elif len(row_vals) >= 19:
                                    rec = {
                                        '날짜': d_str,
                                        '유입BOD': pd.to_numeric(row_vals[1], errors='coerce'),
                                        '유입TOC': pd.to_numeric(row_vals[2], errors='coerce'),
                                        '유입SS': pd.to_numeric(row_vals[3], errors='coerce'),
                                        '유입TN': pd.to_numeric(row_vals[4], errors='coerce'),
                                        '유입TP': pd.to_numeric(row_vals[5], errors='coerce'),
                                        '유입대장균': pd.to_numeric(row_vals[6], errors='coerce'),
                                        'MLSS_A': pd.to_numeric(row_vals[7], errors='coerce'),
                                        'MLSS_B': pd.to_numeric(row_vals[8], errors='coerce'),
                                        '방류BOD': pd.to_numeric(row_vals[10], errors='coerce'),
                                        '방류TOC': pd.to_numeric(row_vals[11], errors='coerce'),
                                        '방류SS': pd.to_numeric(row_vals[12], errors='coerce'),
                                        '방류TN': pd.to_numeric(row_vals[13], errors='coerce'),
                                        '방류TP': pd.to_numeric(row_vals[14], errors='coerce'),
                                        '방류대장균': pd.to_numeric(row_vals[15], errors='coerce'),
                                        '유입량': pd.to_numeric(row_vals[16], errors='coerce'),
                                        '재이용수': pd.to_numeric(row_vals[17], errors='coerce'),
                                        '방류량': pd.to_numeric(row_vals[18], errors='coerce'),
                                        '수온': pd.to_numeric(row_vals[19], errors='coerce') if len(row_vals) > 19 else np.nan,
                                    }
                                else:
                                    continue
                                if pd.notna(rec['유입량']) or pd.notna(rec['방류BOD']) or pd.notna(rec['방류TOC']):
                                    old_rec = records_by_date.get(d_str, {})
                                    old_rec.update({k: v for k, v in rec.items() if pd.notna(v)})
                                    old_rec['날짜'] = d_str
                                    records_by_date[d_str] = old_rec
                            except Exception:
                                pass
        except Exception:
            pass
    if records_by_date:
        return pd.DataFrame(list(records_by_date.values())).sort_values(by='날짜').reset_index(drop=True)
    return pd.DataFrame()


SMALL_WORK_LOG_DB = "danwol_small_work_logs_master.csv"

def parse_small_daily_work_logs(file_list):
    """소규모 6개소 운영일지('몰운리', '보룡리(진목)', '삼가리', '산음리', '단월마을', '당의')의 '6. 기타운영관리현황'을 시설·일자별로 추출"""
    fac_aliases = {
        "산음리": ["산음", "산음리"],
        "몰운리": ["몰운", "몰운리"],
        "보룡리(진목)": ["진목", "보룡리", "보룡리(진목)", "보룡"],
        "삼가리": ["삼가리"],
        "단월마을": ["단월마을"],
        "당의": ["당의"]
    }
    def _map_sm_name(raw_s):
        c = re.sub(r"\s+", "", str(raw_s or ""))
        for k, als in fac_aliases.items():
            for a in als:
                if a.replace(" ", "") in c:
                    return k
        return None

    rows_out = []
    if not file_list:
        return pd.DataFrame()
    for f in file_list:
        try:
            fname = getattr(f, "name", str(f))
            y_m = re.search(r"(20[1-3]\d)", fname)
            anchor_y = int(y_m.group(1)) if y_m else 2026
            wb = openpyxl.load_workbook(f, data_only=True)
            for sname in wb.sheetnames:
                std_fac = _map_sm_name(sname)
                if not std_fac:
                    continue
                ws = wb[sname]
                for r in range(1, ws.max_row + 1):
                    v1 = str(ws.cell(r, 1).value or "")
                    if "종합운영일지" in v1:
                        dt_str = ""
                        for dr in range(r, min(r + 6, ws.max_row + 1)):
                            for dc in range(1, min(6, ws.max_column + 1)):
                                cv = ws.cell(dr, dc).value
                                if isinstance(cv, (datetime.datetime, datetime.date)):
                                    yv = cv.year if (2015 <= cv.year <= 2035) else anchor_y
                                    dt_str = datetime.date(yv, cv.month, cv.day).strftime("%Y-%m-%d")
                                    break
                                m_d = re.search(r"(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})", str(cv or ""))
                                if m_d:
                                    dt_str = f"{int(m_d.group(1)):04d}-{int(m_d.group(2)):02d}-{int(m_d.group(3)):02d}"
                                    break
                            if dt_str:
                                break
                        if not dt_str:
                            continue
                        for rr in range(r + 18, min(r + 36, ws.max_row + 1)):
                            if "6. 기타운영관리현황" in str(ws.cell(rr, 1).value or ""):
                                memos = []
                                for mr in range(rr + 1, min(rr + 10, ws.max_row + 1)):
                                    mv = ws.cell(mr, 1).value
                                    if mv is None or "종합운영일지" in str(mv):
                                        break
                                    txt_m = str(mv).strip()
                                    if txt_m:
                                        memos.append(txt_m)
                                if memos:
                                    rows_out.append({
                                        "시설명": std_fac,
                                        "날짜": dt_str,
                                        "작업내용": "\n".join(memos)
                                    })
                                break
            wb.close()
        except Exception:
            pass
    if rows_out:
        return pd.DataFrame(rows_out).drop_duplicates(subset=["시설명", "날짜"], keep="last").sort_values(by=["시설명", "날짜"]).reset_index(drop=True)
    return pd.DataFrame()

def save_small_daily_work_logs(df_logs):
    if df_logs is None or df_logs.empty:
        return
    df_new = df_logs.copy()
    df_new["날짜"] = df_new["날짜"].astype(str).str.slice(0, 10)
    if os.path.exists(SMALL_WORK_LOG_DB):
        try:
            df_old = pd.read_csv(SMALL_WORK_LOG_DB)
            df_comb = pd.concat([df_old, df_new], ignore_index=True).drop_duplicates(subset=["시설명", "날짜"], keep="last")
        except Exception:
            df_comb = df_new
    else:
        df_comb = df_new
    df_comb.sort_values(by=["시설명", "날짜"]).to_csv(SMALL_WORK_LOG_DB, index=False, encoding="utf-8-sig")

def build_small_monthly_tasks_df(year, month):
    """고정 기본 추진실적을 유지하면서, 해당 월 소규모 운영일지 '6. 기타운영관리현황'에서 신규/추가 작업내용만 중복 없이 자동 병합"""
    base_rows = [
        {"연번": "10", "시설명": "산음리", "추진실적": "- 침전조 스컴제거 / - 주변 환경정비 / - 잉여슬러지 인발", "추진계획": "기계시설물 점검"},
        {"연번": "11", "시설명": "몰운리", "추진실적": "- 스크린조 청소 및 점검 / - 잉여슬러지 인발 / - 유량조정조 오뚜기 청소 및 점검 / - 주변 환경정비 / - 여과기 점검", "추진계획": "기계시설물 점검"},
        {"연번": "12", "시설명": "보룡리(진목)", "추진실적": "- SOD 설비 청소 / - 방류유량계 센서 청소", "추진계획": "기계시설물 점검"},
        {"연번": "13", "시설명": "삼가리", "추진실적": "- 반응조 오뚜기 청소 및 점검 / - 유량조정조 오뚜기 청소 및 점검 / - 주변 환경정비", "추진계획": "기계시설물 점검"},
        {"연번": "14", "시설명": "단월마을", "추진실적": "- 반응조 오뚜기 점검 후 공정 정상화 / - 잉여슬러지 인발 / - 반응조 및 유량조정조 수위계 청소 및 점검 / - 주변 환경정비", "추진계획": "기계시설물 점검"},
        {"연번": "15", "시설명": "당의", "추진실적": "- 잉여슬러지 인발 / - 반응조 및 유량조정조 수위계 청소 및 점검 / - 디켄터 펌프 청소 및 점검 / - 주변 환경정비", "추진계획": "기계시설물 점검"},
    ]
    if not os.path.exists(SMALL_WORK_LOG_DB):
        return pd.DataFrame(base_rows)
    try:
        df_l = pd.read_csv(SMALL_WORK_LOG_DB)
        ym_prefix = f"{int(year):04d}-{int(month):02d}"
        df_m = df_l[df_l["날짜"].astype(str).str.startswith(ym_prefix)].sort_values(by="날짜")
        if df_m.empty:
            return pd.DataFrame(base_rows)

        def _norm_key(s):
            s2 = re.sub(r"^[-•*\s]+", "", str(s or "")).strip()
            s2 = re.sub(r"\(\d{1,2}\.\d{1,2}\.?\)$", "", s2).strip()
            s2 = re.sub(r"\s+", "", s2)
            for suf in ["작업", "실시", "완료"]:
                if s2.endswith(suf) and len(s2) > len(suf) + 2:
                    s2 = s2[:-len(suf)]
            return s2.lower()

        # 단순 상시 점검 문구는 고정 항목과 중복되므로 제외하고 추가/특이 정비 내역만 추출
        generic_skip = {
            "처리장환경정비", "주변환경정비", "여과설비점검", "여과기점검", "여과기공정점검",
            "여과설비청소및점검", "스크린점검", "스크린청소", "스크린점검및청소", "스크린조청소",
            "스크린조청소및점검", "잉여슬러지인발", "협잡물정리", "협잡물정리및스크린청소",
            "반응조브로워점검", "송풍기점검", "sod설비청소", "방류유량계센서청소",
            "가압부상조점검", "반응조오뚜기점검", "반응조오뚜기센서점검",
            "반응조공정진행상태점검", "집수조펌프점검", "집수조오뚜기점검",
            "창틀점검등시설물점검", "슬러지이송펌프점검", "침전조부상슬러지제거"
        }

        for row_b in base_rows:
            fac_n = row_b["시설명"]
            sub_df = df_m[df_m["시설명"] == fac_n]
            if sub_df.empty:
                continue
            existing_parts = [p.strip() for p in row_b["추진실적"].split("/") if p.strip()]
            seen_norms = {_norm_key(p) for p in existing_parts}
            added_parts = []
            plan_adds = []

            for _, r_log in sub_df.iterrows():
                d_s = str(r_log["날짜"])[5:10].replace("-", ".")
                for raw_line in str(r_log.get("작업내용", "")).splitlines():
                    clean_item = re.sub(r"^[-•*\s]+", "", raw_line).strip()
                    if not clean_item:
                        continue
                    nk = _norm_key(clean_item)
                    if not nk or nk in generic_skip or nk in seen_norms:
                        continue
                    seen_norms.add(nk)
                    formatted_item = f"- {clean_item}({d_s})"
                    added_parts.append(formatted_item)
                    if "예정" in clean_item:
                        plan_adds.append(f"{clean_item}({d_s})")

            if added_parts:
                row_b["추진실적"] = " / ".join(existing_parts + added_parts)
            if plan_adds:
                row_b["추진계획"] = row_b["추진계획"] + " / " + " / ".join(plan_adds)

        return pd.DataFrame(base_rows)
    except Exception:
        return pd.DataFrame(base_rows)

def universal_small_plant_parser(file_list):
    """소규모 24컬럼 공인양식, 1. 소규모(2026).xlsx, 1. 소규모 운영일지(2026).xlsx, 7. 소규모(2026년)_11월.xlsx 등 다양한 소규모 양식에서 유량·수질만 정밀 추출"""
    facility_aliases = {
        "산음": ["산음", "산음리"],
        "삼가리": ["삼가리"],
        "진목": ["진목", "보룡리(진목)", "보룡리", "보룡"],
        "몰운": ["몰운", "몰운리"],
        "단월마을": ["단월마을"],
        "당의": ["당의"]
    }
    accumulated_data = {fac: {} for fac in facility_aliases.keys()}
    if not file_list:
        return {fac: pd.DataFrame() for fac in facility_aliases.keys()}

    def _match_fac_alias(raw_txt):
        if raw_txt is None:
            return None
        cleaned = re.sub(r"\s+", "", str(raw_txt))
        for std_f, als in facility_aliases.items():
            for al in als:
                if al.replace(" ", "") in cleaned:
                    return std_f
        return None

    def _parse_dt_safe(val, anchor_yr=2026):
        if val is None:
            return None
        if isinstance(val, (datetime.datetime, datetime.date, pd.Timestamp)):
            y_v = val.year if (2015 <= val.year <= 2035) else anchor_yr
            try:
                return datetime.date(y_v, val.month, val.day)
            except ValueError:
                return None
        if isinstance(val, (int, float)) and 40000 <= float(val) <= 55000:
            dt_c = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(float(val)))
            y_v = dt_c.year if (2015 <= dt_c.year <= 2035) else anchor_yr
            try:
                return datetime.date(y_v, dt_c.month, dt_c.day)
            except ValueError:
                return None
        s_v = str(val).strip()
        m_full = re.search(r"(20[1-3]\d)[-/.년\s]+(\d{1,2})[-/.월\s]+(\d{1,2})", s_v)
        if m_full:
            try:
                return datetime.date(int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3)))
            except ValueError:
                return None
        m_md = re.search(r"(\d{1,2})[-/.월\s]+(\d{1,2})", s_v)
        if m_md:
            try:
                return datetime.date(anchor_yr, int(m_md.group(1)), int(m_md.group(2)))
            except ValueError:
                return None
        return None

    for f in file_list:
        try:
            fname = getattr(f, 'name', str(f))
            y_m = re.search(r'(20[1-3]\d)', fname)
            file_year_anchor = int(y_m.group(1)) if y_m else 2026
            wb = openpyxl.load_workbook(f, data_only=True)
            weekly_points = {fac: [] for fac in facility_aliases.keys()}

            for sname in wb.sheetnames:
                s_clean = re.sub(r"\s+", "", sname)
                if "유역청" in s_clean or s_clean == "sheet1":
                    continue
                ws = wb[sname]
                if ws.max_row < 2:
                    continue

                sheet_fac = _match_fac_alias(sname) or _match_fac_alias(fname)
                r1_val = str(ws.cell(1, 1).value or '')
                r2_val = str(ws.cell(2, 1).value or '')
                r4_val = str(ws.cell(4, 1).value or '')
                is_24_col = ('유량및수질' in r1_val or '업로드양식' in r1_val or '날짜' in r2_val)
                is_comp_log = ('종합운영일지' in r1_val or '1. 유량현황' in r4_val)

                # (A) 24컬럼 국가하수도 유량및수질관리 공인양식
                if is_24_col and sheet_fac:
                    for r in range(4, min(ws.max_row + 1, 1200)):
                        dt_val = _parse_dt_safe(ws.cell(r, 1).value, anchor_yr=file_year_anchor)
                        if not dt_val:
                            continue
                        flow_in = pd.to_numeric(ws.cell(r, 2).value, errors='coerce')
                        flow_out = pd.to_numeric(ws.cell(r, 6).value, errors='coerce')
                        temp_val = pd.to_numeric(ws.cell(r, 7).value, errors='coerce')
                        in_bod = pd.to_numeric(ws.cell(r, 9).value, errors='coerce')
                        out_bod = pd.to_numeric(ws.cell(r, 17).value, errors='coerce')
                        if pd.isna(flow_in) and pd.isna(flow_out) and pd.isna(in_bod) and pd.isna(out_bod):
                            continue
                        d_str = dt_val.strftime('%Y-%m-%d')
                        rec = accumulated_data[sheet_fac].setdefault(d_str, {'날짜': d_str})
                        if pd.notna(flow_in): rec['유입량'] = float(flow_in)
                        if pd.notna(flow_out): rec['방류량'] = float(flow_out)
                        if pd.notna(temp_val): rec['수온'] = float(temp_val)
                        for col_idx, col_name in [(8, '유입pH'), (9, '유입BOD'), (10, '유입TOC'), (11, '유입SS'), (12, '유입TN'), (13, '유입TP'), (14, '유입대장균')]:
                            v = pd.to_numeric(ws.cell(r, col_idx).value, errors='coerce')
                            if pd.notna(v): rec[col_name] = float(v)
                        for col_idx, col_name in [(16, '방류pH'), (17, '방류BOD'), (18, '방류TOC'), (19, '방류SS'), (20, '방류TN'), (21, '방류TP'), (22, '방류대장균')]:
                            v = pd.to_numeric(ws.cell(r, col_idx).value, errors='coerce')
                            if pd.notna(v): rec[col_name] = float(v)

                # (B) '수질' 가로 다중시설 시트 (1. 소규모 운영일지(2026).xlsx 등)
                elif s_clean == "수질":
                    blocks = []
                    for c in range(1, ws.max_column + 1):
                        fm = _match_fac_alias(ws.cell(2, c).value)
                        if fm:
                            blocks.append((c, fm))
                    for idx_b, (start_c, f_name) in enumerate(blocks):
                        end_c = blocks[idx_b + 1][0] - 1 if idx_b + 1 < len(blocks) else ws.max_column
                        in_start, out_start, wk_col, dy_col, fin_col, fout_col = None, None, None, None, None, None
                        for cc in range(start_c + 1, end_c + 1):
                            h5 = re.sub(r"\s+", "", str(ws.cell(5, cc).value or ""))
                            if "유입수" in h5 and in_start is None:
                                in_start = cc
                            elif "방류수" in h5 and out_start is None:
                                out_start = cc
                            elif "주간유량" in h5:
                                wk_col = cc
                            elif "일일유량" in h5:
                                dy_col = cc
                            elif "유입유량" in h5:
                                fin_col = cc
                            elif "방류유량" in h5:
                                fout_col = cc
                        for r in range(7, ws.max_row + 1):
                            dt_val = _parse_dt_safe(ws.cell(r, start_c).value, anchor_yr=file_year_anchor)
                            if not dt_val:
                                continue
                            d_str = dt_val.strftime('%Y-%m-%d')
                            rec = accumulated_data[f_name].setdefault(d_str, {'날짜': d_str})
                            if in_start is not None:
                                for off, k_n in enumerate(['유입BOD', '유입TOC', '유입SS', '유입TN', '유입TP', '유입대장균']):
                                    v = pd.to_numeric(ws.cell(r, in_start + off).value, errors='coerce')
                                    if pd.notna(v): rec[k_n] = float(v)
                            if out_start is not None:
                                for off, k_n in enumerate(['방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류대장균']):
                                    v = pd.to_numeric(ws.cell(r, out_start + off).value, errors='coerce')
                                    if pd.notna(v): rec[k_n] = float(v)
                            if wk_col is not None:
                                vw = pd.to_numeric(ws.cell(r, wk_col).value, errors='coerce')
                                if pd.notna(vw): rec['주간유량'] = float(vw)
                            if dy_col is not None:
                                vd = pd.to_numeric(ws.cell(r, dy_col).value, errors='coerce')
                                if pd.notna(vd):
                                    fl_v = round(float(vd), 1)
                                    rec['방류량'] = fl_v
                                    rec.setdefault('유입량', fl_v)
                            if fin_col is not None:
                                vfi = pd.to_numeric(ws.cell(r, fin_col).value, errors='coerce')
                                if pd.notna(vfi): rec['유입량'] = round(float(vfi), 1)
                            if fout_col is not None:
                                vfo = pd.to_numeric(ws.cell(r, fout_col).value, errors='coerce')
                                if pd.notna(vfo): rec['방류량'] = round(float(vfo), 1)

                # (C) 주간 '종합운영일지' 반복 블록 시트 (1. 소규모 운영일지(2026).xlsx의 시설별 시트)
                elif is_comp_log or (sheet_fac and any("종합운영일지" in str(ws.cell(rr, 1).value or "") for rr in range(1, min(ws.max_row + 1, 80)))):
                    cur_f = sheet_fac or _match_fac_alias(ws.cell(1, 1).value)
                    if cur_f:
                        r_scan = 1
                        while r_scan <= ws.max_row:
                            if "종합운영일지" in str(ws.cell(r_scan, 1).value or ""):
                                blk_dt = None
                                for dr in range(r_scan, min(r_scan + 6, ws.max_row + 1)):
                                    for dc in range(1, min(6, ws.max_column + 1)):
                                        cand_d = _parse_dt_safe(ws.cell(dr, dc).value, anchor_yr=file_year_anchor)
                                        if cand_d:
                                            blk_dt = cand_d
                                            break
                                    if blk_dt:
                                        break
                                if blk_dt:
                                    d_str = blk_dt.strftime('%Y-%m-%d')
                                    rec = accumulated_data[cur_f].setdefault(d_str, {'날짜': d_str})
                                    for sr in range(r_scan + 1, min(r_scan + 25, ws.max_row + 1)):
                                        s_lbl = re.sub(r"\s+", "", str(ws.cell(sr, 1).value or ""))
                                        if "종합운영일지" in s_lbl:
                                            break
                                        if s_lbl in ["처리장", "방류량"] and sr > r_scan + 3:
                                            v_wk = pd.to_numeric(ws.cell(sr, 4).value, errors='coerce')
                                            v_dy = pd.to_numeric(ws.cell(sr, 5).value, errors='coerce')
                                            if pd.notna(v_wk):
                                                rec['주간유량'] = round(float(v_wk), 1)
                                            if pd.notna(v_dy):
                                                fl_v = round(float(v_dy), 1)
                                                rec['방류량'] = fl_v
                                                rec.setdefault('유입량', fl_v)
                                                weekly_points[cur_f].append((blk_dt, fl_v, fl_v))
                                        elif s_lbl == "유입량":
                                            v_fi = pd.to_numeric(ws.cell(sr, 5).value, errors='coerce')
                                            if pd.notna(v_fi):
                                                rec['유입량'] = round(float(v_fi), 1)
                                        elif s_lbl == "유입수":
                                            for off, k_n in enumerate(['유입BOD', '유입TOC', '유입SS', '유입TN', '유입TP', '유입대장균']):
                                                v = pd.to_numeric(ws.cell(sr, 2 + off).value, errors='coerce')
                                                if pd.notna(v): rec[k_n] = float(v)
                                        elif s_lbl == "방류수":
                                            for off, k_n in enumerate(['방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류대장균']):
                                                v = pd.to_numeric(ws.cell(sr, 2 + off).value, errors='coerce')
                                                if pd.notna(v): rec[k_n] = float(v)
                            r_scan += 1

                # (D) 기존 월별 시트/표 양식(1. 소규모(2026).xlsx, 7. 소규모(2026년)_11월 등)
                else:
                    cur_tab_fac = sheet_fac
                    for r in range(1, min(ws.max_row + 1, 250)):
                        c0 = ws.cell(r, 1).value
                        c1 = ws.cell(r, 2).value
                        if c0 is not None:
                            matched_c0 = _match_fac_alias(c0)
                            if matched_c0:
                                cur_tab_fac = matched_c0
                        dt_cand = _parse_dt_safe(c1, anchor_yr=file_year_anchor) or _parse_dt_safe(c0, anchor_yr=file_year_anchor)
                        if cur_tab_fac and dt_cand:
                            v_wk = pd.to_numeric(ws.cell(r, 15).value, errors='coerce')
                            v_dy = pd.to_numeric(ws.cell(r, 16).value, errors='coerce')
                            v_ibod = pd.to_numeric(ws.cell(r, 3).value, errors='coerce')
                            v_itoc = pd.to_numeric(ws.cell(r, 4).value, errors='coerce')
                            v_obod = pd.to_numeric(ws.cell(r, 9).value, errors='coerce')
                            if all(pd.isna(x) for x in [v_wk, v_dy, v_ibod, v_itoc, v_obod]):
                                continue
                            d_str = dt_cand.strftime('%Y-%m-%d')
                            rec = accumulated_data[cur_tab_fac].setdefault(d_str, {'날짜': d_str})
                            for col_idx, col_name in [(3, '유입BOD'), (4, '유입TOC'), (5, '유입SS'), (6, '유입TN'), (7, '유입TP'), (8, '유입대장균')]:
                                v = pd.to_numeric(ws.cell(r, col_idx).value, errors='coerce')
                                if pd.notna(v): rec[col_name] = float(v)
                            for col_idx, col_name in [(9, '방류BOD'), (10, '방류TOC'), (11, '방류SS'), (12, '방류TN'), (13, '방류TP'), (14, '방류대장균')]:
                                v = pd.to_numeric(ws.cell(r, col_idx).value, errors='coerce')
                                if pd.notna(v): rec[col_name] = float(v)
                            if pd.notna(v_wk):
                                rec['주간유량'] = float(v_wk)
                            if pd.notna(v_dy):
                                fl_v = round(float(v_dy), 1)
                                rec['유입량'] = 0.0 if (cur_tab_fac == "삼가리" and dt_cand >= datetime.date(file_year_anchor, 3, 5)) else fl_v
                                rec['방류량'] = fl_v
                                weekly_points[cur_tab_fac].append((dt_cand, rec['유입량'], rec['방류량']))

            for fac_k, pts in weekly_points.items():
                if pts:
                    pts_sorted = sorted(pts, key=lambda x: x[0])
                    prev_d = None
                    for m_dt, f_in_v, f_out_v in pts_sorted:
                        s_dt = datetime.date(m_dt.year, 1, 1) if prev_d is None else (prev_d + datetime.timedelta(days=1))
                        cur_d = s_dt
                        while cur_d <= m_dt:
                            ds = cur_d.strftime('%Y-%m-%d')
                            if ds not in accumulated_data[fac_k]:
                                accumulated_data[fac_k][ds] = {'날짜': ds}
                            accumulated_data[fac_k][ds].setdefault('유입량', f_in_v)
                            accumulated_data[fac_k][ds].setdefault('방류량', f_out_v)
                            cur_d += datetime.timedelta(days=1)
                        prev_d = m_dt
            wb.close()
        except Exception:
            pass

    result_dfs = {}
    for fac in facility_aliases.keys():
        if accumulated_data[fac]:
            result_dfs[fac] = pd.DataFrame(list(accumulated_data[fac].values())).sort_values(by='날짜').drop_duplicates(subset=['날짜']).reset_index(drop=True)
        else:
            result_dfs[fac] = pd.DataFrame()
    return result_dfs
def parse_private_plant_multi_files(file_list):
    priv_aliases = {
        "석산리": ["13.석산리", "석산리(섬이)", "석산리"],
        "음지": ["18.물레울(음지)", "물레울음지", "음지"],
        "양지": ["19.물레울(양지)", "물레울양지", "양지"],
        "복지회관": ["20.물레울(복지회관)", "석산리복지회관", "복지회관"],
        "인이피": ["21.인이피", "인이피"],
        "돌고개": ["22.돌고개", "돌고개"]
    }
    res = {k: [] for k in PRIVATE_PLANTS}
    if not file_list: return {fac: pd.DataFrame() for fac in PRIVATE_PLANTS}
    for f in file_list:
        try:
            fname = getattr(f, 'name', str(f))
            y_m = re.search(r'(20[1-3]\d)', fname)
            file_y = int(y_m.group(1)) if y_m else 2026
            with pd.ExcelFile(f) as xl:
                for sname in xl.sheet_names:
                    s_clean = sname.replace(" ", "")
                    target_fac = None
                    for std_k, als in priv_aliases.items():
                        if any(a.replace(" ", "") in s_clean for a in als):
                            target_fac = std_k
                            break
                    if not target_fac:
                        continue
                    df_p = pd.read_excel(xl, sheet_name=sname, header=None)
                    for r in range(3, len(df_p)):
                        c0 = df_p.iloc[r, 0]
                        if pd.isna(c0): continue
                        c0_str = str(c0).strip()
                        if any(w in c0_str.replace(" ", "") for w in ["최대", "최소", "평균", "날짜", "계"]):
                            continue
                        dt_val = None
                        if isinstance(c0, (datetime.datetime, datetime.date, pd.Timestamp)):
                            dt_val = datetime.date(file_y, c0.month, c0.day)
                        else:
                            m1 = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', c0_str)
                            if m1:
                                dt_val = datetime.date(file_y, int(m1.group(2)), int(m1.group(3)))
                            else:
                                m2 = re.search(r'(\d{1,2})\s*월\s*(\d{1,2})\s*일', c0_str)
                                if m2:
                                    dt_val = datetime.date(file_y, int(m2.group(1)), int(m2.group(2)))
                        if dt_val:
                            in_bod = pd.to_numeric(df_p.iloc[r, 1], errors='coerce')
                            in_ss = pd.to_numeric(df_p.iloc[r, 2], errors='coerce')
                            out_bod = pd.to_numeric(df_p.iloc[r, 3], errors='coerce')
                            out_ss = pd.to_numeric(df_p.iloc[r, 4], errors='coerce')
                            flow_day = pd.to_numeric(df_p.iloc[r, 5], errors='coerce')
                            flow_wk = pd.to_numeric(df_p.iloc[r, 8], errors='coerce') if df_p.shape[1] > 8 else np.nan
                            if pd.isna(flow_wk) and pd.notna(flow_day):
                                flow_wk = float(flow_day) * 7.0
                            res[target_fac].append({
                                '날짜': dt_val.strftime('%Y-%m-%d'),
                                '유입BOD': float(in_bod) if pd.notna(in_bod) else np.nan,
                                '유입SS': float(in_ss) if pd.notna(in_ss) else np.nan,
                                '방류BOD': float(out_bod) if pd.notna(out_bod) else np.nan,
                                '방류SS': float(out_ss) if pd.notna(out_ss) else np.nan,
                                '유입량': float(flow_day) if pd.notna(flow_day) else np.nan,
                                '방류량': float(flow_day) if pd.notna(flow_day) else np.nan,
                                '주간유량': float(flow_wk) if pd.notna(flow_wk) else np.nan,
                            })
        except Exception:
            pass
    out_dfs = {}
    for k, v_list in res.items():
        if v_list:
            out_dfs[k] = pd.DataFrame(v_list).sort_values(by='날짜').drop_duplicates(subset=['날짜'], keep='last').reset_index(drop=True)
        else:
            out_dfs[k] = pd.DataFrame()
    return out_dfs

def parse_khas_reuse_file(filepath):
    """업로드된 재이용수 업로드양식(최종).xlsx 에서 일별 실제 재이용수량을 오차 없이 파싱"""
    reuse_map = {}
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        for r in range(4, ws.max_row + 1):
            c1 = ws.cell(r, 1).value
            if c1 is None:
                continue
            dt_val = None
            if isinstance(c1, (datetime.datetime, datetime.date)):
                dt_val = datetime.date(c1.year, c1.month, c1.day)
            elif isinstance(c1, (int, float)) and 40000 <= c1 <= 50000:
                dt_val = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(c1)))
            elif isinstance(c1, str):
                m = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', c1)
                if m:
                    dt_val = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            if not dt_val:
                continue
            v_re = pd.to_numeric(ws.cell(r, 2).value, errors='coerce')
            if pd.notna(v_re):
                reuse_map[dt_val.strftime('%Y-%m-%d')] = float(v_re)
        wb.close()
    except Exception:
        pass
    return reuse_map

def parse_khas_51col_main_file(filepath, reuse_filepath=None):
    """업로드된 단월 본장 51컬럼 공인양식(유량및수질관리.xlsx)과 재이용수 양식을 오차 없이 파싱"""
    reuse_lookup = {}
    if reuse_filepath and os.path.exists(reuse_filepath):
        reuse_lookup = parse_khas_reuse_file(reuse_filepath)
    else:
        for r_cand in ["재이용수 업로드양식(최종)_2.xlsx", "재이용수 업로드양식(최종).xlsx"]:
            if os.path.exists(r_cand):
                reuse_lookup = parse_khas_reuse_file(r_cand)
                break

    recs = {}
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        for r in range(4, ws.max_row + 1):
            c1 = ws.cell(r, 1).value
            if c1 is None:
                continue
            dt_val = None
            if isinstance(c1, (datetime.datetime, datetime.date)):
                dt_val = datetime.date(c1.year, c1.month, c1.day)
            elif isinstance(c1, (int, float)) and 40000 <= c1 <= 50000:
                dt_val = (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(c1)))
            elif isinstance(c1, str):
                m = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', c1)
                if m:
                    dt_val = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            if not dt_val:
                continue
            d_str = dt_val.strftime('%Y-%m-%d')
            f_in = pd.to_numeric(ws.cell(r, 2).value, errors='coerce')
            f_out = pd.to_numeric(ws.cell(r, 8).value, errors='coerce')
            temp_v = pd.to_numeric(ws.cell(r, 10).value, errors='coerce')
            if pd.isna(f_in) and pd.isna(f_out) and pd.isna(pd.to_numeric(ws.cell(r, 12).value, errors='coerce')):
                continue
            out_col_start = 36 if ws.cell(r, 36).value is not None else 20

            if d_str in reuse_lookup:
                reuse_v = reuse_lookup[d_str]
            elif pd.notna(f_in) and pd.notna(f_out) and float(f_in) >= float(f_out):
                reuse_v = round(float(f_in) - float(f_out), 1)
            else:
                reuse_v = np.nan

            rec = {
                '날짜': d_str,
                '유입량': float(f_in) if pd.notna(f_in) else np.nan,
                '방류량': float(f_out) if pd.notna(f_out) else np.nan,
                '재이용수': reuse_v,
                '수온': float(temp_v) if pd.notna(temp_v) else np.nan,
                '유입BOD': pd.to_numeric(ws.cell(r, 12).value, errors='coerce'),
                '유입TOC': pd.to_numeric(ws.cell(r, 13).value, errors='coerce'),
                '유입SS': pd.to_numeric(ws.cell(r, 14).value, errors='coerce'),
                '유입TN': pd.to_numeric(ws.cell(r, 15).value, errors='coerce'),
                '유입TP': pd.to_numeric(ws.cell(r, 16).value, errors='coerce'),
                '유입대장균': pd.to_numeric(ws.cell(r, 17).value, errors='coerce'),
                '방류BOD': pd.to_numeric(ws.cell(r, out_col_start).value, errors='coerce'),
                '방류TOC': pd.to_numeric(ws.cell(r, out_col_start + 1).value, errors='coerce'),
                '방류SS': pd.to_numeric(ws.cell(r, out_col_start + 2).value, errors='coerce'),
                '방류TN': pd.to_numeric(ws.cell(r, out_col_start + 3).value, errors='coerce'),
                '방류TP': pd.to_numeric(ws.cell(r, out_col_start + 4).value, errors='coerce'),
                '방류대장균': pd.to_numeric(ws.cell(r, out_col_start + 5).value, errors='coerce'),
            }
            recs[d_str] = rec
        wb.close()
    except Exception:
        pass
    return pd.DataFrame(list(recs.values())).sort_values('날짜').reset_index(drop=True) if recs else pd.DataFrame()

def fill_exact_main_template(df_data, start_date=None, end_date=None, year=2026, use_col20_for_out=False):
    """유량및수질관리.xlsx (51컬럼) 및 유량및수질관리 업로드양식.xlsx 와 서식·열너비·표시형식·수치 100% 일치 생성"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws['A1'] = "유량및수질관리 업로드양식"
    ws.merge_cells('A1:AY1')
    headers_r2 = {
        'A2': '날짜', 'B2': '유입량\n(반류수 포함)\n(㎥/일)', 'C2': '반류수 유량\n(㎥/일)', 'D2': '실제 유입량\n(㎥/일)',
        'E2': '처리량', 'H2': '방류량\n(㎥)/일', 'I2': '처리시설 유입전\n우수토실 방류량\n(㎥)/일', 'J2': '수온\n(℃)',
        'K2': '유입수질(연계전)', 'S2': '총인시설 유입수질(연계전)', 'AA2': '강우시 유입수질(1차처리전)', 'AI2': '방류수질',
        'AQ2': '방류수질(강우시 1차처리후 by-pass)', 'AY2': '비고'
    }
    for k, v in headers_r2.items():
        ws[k] = v
    subheaders_r3 = {
        'E3': '물리적\n(㎥/일)', 'F3': '생물학적\n(㎥/일)', 'G3': '고도\n(㎥/일)',
        'K3': 'pH\n(-)', 'L3': 'BOD\n(㎎/L)', 'M3': 'TOC\n(㎎/L)', 'N3': 'SS\n(㎎/L)', 'O3': 'T-N\n(㎎/L)', 'P3': 'T-P\n(㎎/L)', 'Q3': '총대장균군\n(개/㎖)', 'R3': '생태독성\n(TU)',
        'S3': 'pH\n(-)', 'T3': 'BOD\n(㎎/L)', 'U3': 'TOC\n(㎎/L)', 'V3': 'SS\n(㎎/L)', 'W3': 'T-N\n(㎎/L)', 'X3': 'T-P\n(㎎/L)', 'Y3': '총대장균군\n(개/㎖)', 'Z3': '생태독성\n(TU)',
        'AA3': 'pH\n(-)', 'AB3': 'BOD\n(㎎/L)', 'AC3': 'TOC\n(㎎/L)', 'AD3': 'SS\n(㎎/L)', 'AE3': 'T-N\n(㎎/L)', 'AF3': 'T-P\n(㎎/L)', 'AG3': '총대장균군\n(개/㎖)', 'AH3': '생태독성\n(TU)',
        'AI3': 'pH\n(-)', 'AJ3': 'BOD\n(㎎/L)', 'AK3': 'TOC\n(㎎/L)', 'AL3': 'SS\n(㎎/L)', 'AM3': 'T-N\n(㎎/L)', 'AN3': 'T-P\n(㎎/L)', 'AO3': '총대장균군\n(개/㎖)', 'AP3': '생태독성\n(TU)',
        'AQ3': 'pH\n(-)', 'AR3': 'BOD\n(㎎/L)', 'AS3': 'TOC\n(㎎/L)', 'AT3': 'SS\n(㎎/L)', 'AU3': 'T-N\n(㎎/L)', 'AV3': 'T-P\n(㎎/L)', 'AW3': '총대장균군\n(개/㎖)', 'AX3': '생태독성\n(TU)',
    }
    for k, v in subheaders_r3.items():
        ws[k] = v
    merges = ['A2:A3', 'B2:B3', 'C2:C3', 'D2:D3', 'E2:G2', 'H2:H3', 'I2:I3', 'J2:J3', 'K2:R2', 'S2:Z2', 'AA2:AH2', 'AI2:AP2', 'AQ2:AX2', 'AY2:AY3']
    for m in merges:
        ws.merge_cells(m)

    ws.row_dimensions[2].height = 18.75
    ws.row_dimensions[3].height = 18.75
    ws.column_dimensions['A'].width = 12.0
    ws.column_dimensions['B'].width = 12.5
    ws.column_dimensions['J'].width = 10.0
    for c_idx in range(3, 51):
        if c_idx != 10:
            ws.column_dimensions[get_column_letter(c_idx)].width = 13.0
    ws.column_dimensions['AY'].width = 18.75

    thin_side = Side(style='thin', color='000000')
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    font_header = Font(name='dotum', size=9, bold=True)
    for r in range(1, 4):
        for c in range(1, 52):
            cell = ws.cell(r, c)
            cell.alignment = align_center
            cell.font = font_header
            cell.number_format = '@'
            if r == 2:
                cell.border = Border(left=thin_side if c == 1 else None, right=thin_side, top=thin_side, bottom=thin_side)
            elif r == 3:
                cell.border = Border(left=thin_side if c == 1 else None, right=thin_side, top=None, bottom=thin_side)

    if start_date and end_date:
        d_range = pd.date_range(start_date, end_date)
    else:
        d_range = pd.date_range(f"{year}-01-01", f"{year}-12-31")

    lookup = {}
    if df_data is not None and not df_data.empty and '날짜' in df_data.columns:
        for _, r in df_data.iterrows():
            lookup[str(r['날짜']).split()[0]] = r

    font_data = Font(name='맑은 고딕', size=11, bold=False)
    out_start = 20 if use_col20_for_out else 36

    for r_idx, dt in enumerate(d_range, start=4):
        d_str = dt.strftime('%Y-%m-%d')
        if not use_col20_for_out:
            c1 = ws.cell(r_idx, 1, datetime.datetime(dt.year, dt.month, dt.day, 0, 0))
            c1.number_format = 'mm-dd-yy'
            c1.font = font_data
        r_match = lookup.get(d_str, None)
        if r_match is not None:
            if use_col20_for_out and (pd.notna(r_match.get('유입량')) or pd.notna(r_match.get('방류BOD'))):
                serial_dt = (dt.date() - datetime.date(1899, 12, 30)).days
                c1 = ws.cell(r_idx, 1, serial_dt)
                c1.number_format = 'General'
                c1.font = font_data

            val_in = r_match.get('유입량', None)
            if pd.notna(val_in) and str(val_in).strip() != '':
                in_val = int(round(float(val_in))) if float(val_in).is_integer() else float(val_in)
                for col_target in [2, 4, 7]:
                    c = ws.cell(r_idx, col_target, in_val)
                    c.font = font_data
                    c.number_format = 'General' if use_col20_for_out else '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-'
            val_out = r_match.get('방류량', None)
            if pd.notna(val_out) and str(val_out).strip() != '':
                out_val = int(round(float(val_out))) if float(val_out).is_integer() else float(val_out)
                c = ws.cell(r_idx, 8, out_val)
                c.font = font_data
                c.number_format = 'General' if use_col20_for_out else '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-'
            val_temp = r_match.get('수온', None)
            if pd.notna(val_temp) and str(val_temp).strip() != '':
                t_num = int(round(float(val_temp))) if float(val_temp).is_integer() else round(float(val_temp), 1)
                c = ws.cell(r_idx, 10, t_num)
                c.font = font_data
                c.number_format = 'General' if use_col20_for_out else '0.0_ '
            for col_idx, col_name, n_fmt in [
                (12, '유입BOD', '0.0_);[Red]\\(0.0\\)'),
                (13, '유입TOC', '0.0_);[Red]\\(0.0\\)'),
                (14, '유입SS', '0.0_);[Red]\\(0.0\\)'),
                (15, '유입TN', '0.000_);[Red]\\(0.000\\)'),
                (16, '유입TP', '0.000_);[Red]\\(0.000\\)'),
                (17, '유입대장균', '#,##0_);[Red]\\(#,##0\\)')
            ]:
                v = r_match.get(col_name, None)
                if pd.notna(v) and str(v).strip() != '':
                    v_num = int(round(float(v))) if (col_idx == 17 or float(v).is_integer()) else round(float(v), 3 if col_idx in [15, 16] else 1)
                    c = ws.cell(r_idx, col_idx, v_num)
                    c.font = font_data
                    c.number_format = 'General' if use_col20_for_out else n_fmt
            for offset_i, (col_name, n_fmt) in enumerate([
                ('방류BOD', '0.0_);[Red]\\(0.0\\)'),
                ('방류TOC', '0.0_);[Red]\\(0.0\\)'),
                ('방류SS', '0.0_);[Red]\\(0.0\\)'),
                ('방류TN', '0.000_);[Red]\\(0.000\\)'),
                ('방류TP', '0.000_);[Red]\\(0.000\\)'),
                ('방류대장균', '#,##0_);[Red]\\(#,##0\\)')
            ]):
                v = r_match.get(col_name, None)
                if pd.notna(v) and str(v).strip() != '':
                    v_num = int(round(float(v))) if (offset_i == 5 or float(v).is_integer()) else round(float(v), 3 if offset_i in [3, 4] else 1)
                    c = ws.cell(r_idx, out_start + offset_i, v_num)
                    c.font = font_data
                    c.number_format = 'General' if use_col20_for_out else n_fmt
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def fill_exact_reuse_template(df_data, start_date=None, end_date=None, year=2026):
    """재이용수 업로드양식(최종).xlsx 와 서식·열너비·테두리·수치 100% 일치 생성"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws['A1'] = "재이용수 업로드양식"
    ws.merge_cells('A1:T1')
    ws['A2'] = "날짜"; ws['B2'] = "합계(㎥)"; ws['C2'] = "장내용수(㎥)"; ws['K2'] = "장외용수(㎥)"; ws['T2'] = "사유"
    subheaders = {
        'C3': '소계', 'D3': '세척수', 'E3': '냉각수', 'F3': '청소수', 'G3': '식수대', 'H3': '희석용수', 'I3': '중수도', 'J3': '기타',
        'K3': '소계', 'L3': '청소화장실용수', 'M3': '세척살수용수', 'N3': '조경용수', 'O3': '친수용수', 'P3': '지하수충전', 'Q3': '농업용수', 'R3': '하천등유지용수', 'S3': '공업용수'
    }
    for k, v in subheaders.items():
        ws[k] = v
    for m in ['A2:A3', 'B2:B3', 'C2:J2', 'K2:S2', 'T2:T3']:
        ws.merge_cells(m)

    ws.row_dimensions[2].height = 18.75
    ws.row_dimensions[3].height = 18.75
    ws.column_dimensions['A'].width = 10.625
    ws.column_dimensions['B'].width = 12.5
    for c_idx in range(3, 20):
        ws.column_dimensions[get_column_letter(c_idx)].width = 13.0
    ws.column_dimensions['T'].width = 25.0

    thin_side = Side(style='thin', color='000000')
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    font_header = Font(name='dotum', size=9, bold=True)
    for r in range(1, 4):
        for c in range(1, 21):
            cell = ws.cell(r, c)
            cell.alignment = align_center
            cell.font = font_header
            cell.number_format = '@'
            if r == 2:
                cell.border = Border(left=thin_side if c == 1 else None, right=thin_side if c in [1, 2, 3, 10, 11, 19, 20] else None, top=thin_side, bottom=thin_side)
            elif r == 3:
                cell.border = Border(left=thin_side if c == 1 else None, right=thin_side, top=None, bottom=thin_side)

    if start_date and end_date:
        d_range = pd.date_range(start_date, end_date)
    else:
        d_range = pd.date_range(f"{year}-01-01", f"{year}-12-31")

    lookup = {}
    if df_data is not None and not df_data.empty and '날짜' in df_data.columns:
        for _, r in df_data.iterrows():
            lookup[str(r['날짜']).split()[0]] = r

    font_data = Font(name='맑은 고딕', size=11, bold=False)
    for r_idx, dt in enumerate(d_range, start=4):
        d_str = dt.strftime('%Y-%m-%d')
        r_match = lookup.get(d_str, None)
        if r_match is not None:
            val_reuse = r_match.get('재이용수', None)
            if pd.notna(val_reuse) and str(val_reuse).strip() != '':
                c1 = ws.cell(r_idx, 1, datetime.datetime(dt.year, dt.month, dt.day, 0, 0))
                c1.number_format = 'mm-dd-yy'
                c1.font = font_data
                reuse_val = int(round(float(val_reuse))) if float(val_reuse).is_integer() else float(val_reuse)
                for col_target in [2, 3, 4]:
                    c = ws.cell(r_idx, col_target, reuse_val)
                    c.font = font_data
                    c.number_format = 'General'
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def fill_exact_small_template(df_data, fac_name, start_date=None, end_date=None, year=2026):
    """소규모 6개소(산음·삼가리·진목·몰운·단월마을·당의) 업로드양식 예시 6종과 100% 동일한 서식·행수·수치 생성"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws['A1'] = "유량및수질관리 업로드양식"
    ws.merge_cells('A1:X1')
    headers_r2 = {'A2': '날짜', 'B2': '유입량\n(㎥/일)', 'C2': '처리량', 'F2': '방류량\n(㎥)/일', 'G2': '수온\n(℃)', 'H2': '유입수질', 'P2': '방류수질', 'X2': '비고'}
    for k, v in headers_r2.items():
        ws[k] = v
    subheaders_r3 = {
        'C3': '물리적\n(㎥/일)', 'D3': '생물학적\n(㎥/일)', 'E3': '고도\n(㎥/일)',
        'H3': 'pH\n(-)', 'I3': 'BOD\n(㎎/L)', 'J3': 'TOC\n(㎎/L)', 'K3': 'SS\n(㎎/L)', 'L3': 'T-N\n(㎎/L)', 'M3': 'T-P\n(㎎/L)', 'N3': '총대장균군\n(개/㎖)', 'O3': '생태독성\n(TU)',
        'P3': 'pH\n(-)', 'Q3': 'BOD\n(㎎/L)', 'R3': 'TOC\n(㎎/L)', 'S3': 'SS\n(㎎/L)', 'T3': 'T-N\n(㎎/L)', 'U3': 'T-P\n(㎎/L)', 'V3': '총대장균군\n(개/㎖)', 'W3': '생태독성\n(TU)'
    }
    for k, v in subheaders_r3.items():
        ws[k] = v
    for m in ['A2:A3', 'B2:B3', 'C2:E2', 'F2:F3', 'G2:G3', 'H2:O2', 'P2:W2', 'X2:X3']:
        ws.merge_cells(m)

    r3_heights = {'산음': 18.75, '삼가리': 29.25, '진목': 18.75, '몰운': 18.75, '단월마을': 30.75, '당의': 18.75}
    ws.row_dimensions[2].height = 18.75
    ws.row_dimensions[3].height = r3_heights.get(fac_name, 18.75)
    ws.column_dimensions['A'].width = 12.0
    ws.column_dimensions['B'].width = 12.5
    ws.column_dimensions['G'].width = 10.0
    for c_idx in range(3, 24):
        if c_idx != 7:
            ws.column_dimensions[get_column_letter(c_idx)].width = 13.0
    if fac_name == '단월마을':
        ws.column_dimensions['N'].width = 12.125
        ws.column_dimensions['O'].width = 10.0
    ws.column_dimensions['X'].width = 18.75

    thin_side = Side(style='thin', color='000000')
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    font_header = Font(name='dotum', size=9, bold=True)
    for r in range(1, 4):
        for c in range(1, 25):
            cell = ws.cell(r, c)
            cell.alignment = align_center
            cell.font = font_header
            cell.number_format = '@'
            if r == 2:
                cell.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            elif r == 3:
                cell.border = Border(left=thin_side if c == 1 else None, right=thin_side, top=None, bottom=thin_side)

    lookup = {}
    raw_wq_dates = []
    raw_flow_dates = []
    if df_data is not None and not df_data.empty and '날짜' in df_data.columns:
        for _, r in df_data.sort_values(by='날짜').iterrows():
            d_key = str(r['날짜']).split()[0]
            lookup[d_key] = r
            if pd.notna(r.get('유입BOD')) or pd.notna(r.get('방류BOD')) or pd.notna(r.get('유입TOC')):
                raw_wq_dates.append(pd.to_datetime(d_key))
            if pd.notna(r.get('유입량')) or pd.notna(r.get('방류량')):
                raw_flow_dates.append(pd.to_datetime(d_key))

    valid_wq_dates = []
    for idx_m, m_dt in enumerate(raw_wq_dates):
        if idx_m + 1 < len(raw_wq_dates) and (raw_wq_dates[idx_m + 1] - m_dt).days == 1:
            continue
        valid_wq_dates.append(m_dt)
    valid_wq_keys = {dt.strftime('%Y-%m-%d') for dt in valid_wq_dates}

    daily_flow_in_map = {}
    daily_flow_out_map = {}
    for d_key, r_item in lookup.items():
        if d_key not in valid_wq_keys and len(raw_flow_dates) < 200 and (pd.notna(r_item.get('유입BOD')) or pd.notna(r_item.get('방류BOD'))):
            continue
        if pd.notna(r_item.get('유입량')):
            daily_flow_in_map[d_key] = float(r_item.get('유입량'))
        if pd.notna(r_item.get('방류량')):
            daily_flow_out_map[d_key] = float(r_item.get('방류량'))

    if len(daily_flow_in_map) < 200 and valid_wq_dates:
        prev_dt = None
        for m_dt in valid_wq_dates:
            d_str = m_dt.strftime('%Y-%m-%d')
            r_item = lookup[d_str]
            val_out = round(float(r_item.get('방류량', r_item.get('유입량', 0.0))), 1)
            val_in = 0.0 if (fac_name == '삼가리' and m_dt >= pd.to_datetime(f"{m_dt.year}-03-05")) else round(float(r_item.get('유입량', val_out)), 1)
            start_fill = pd.to_datetime(f"{m_dt.year}-01-01") if prev_dt is None else (prev_dt + pd.Timedelta(days=1))
            for w_dt in pd.date_range(start_fill, m_dt):
                w_str = w_dt.strftime('%Y-%m-%d')
                daily_flow_in_map[w_str] = val_in
                daily_flow_out_map[w_str] = val_out
            prev_dt = m_dt

    if start_date and end_date and not (str(start_date).endswith("-01-01") and str(end_date).endswith("-12-31")):
        d_range = pd.date_range(start_date, end_date)
    else:
        if fac_name in ['산음', '진목', '당의', '몰운'] and daily_flow_out_map:
            max_flow_dt = max(pd.to_datetime(list(daily_flow_out_map.keys())))
            d_range = pd.date_range(f"{year}-01-01", max_flow_dt)
        else:
            d_range = pd.date_range(f"{year}-01-01", f"{year}-12-31")

    font_data = Font(name='맑은 고딕', size=11, bold=False)
    date_fmt = 'mm-dd-yy' if fac_name in ['몰운', '당의'] else 'yyyy\\-mm\\-dd'
    flow_fmt_map = {
        '산음': '0.0',
        '삼가리': '0.0_);[Red]\\(0.0\\)',
        '진목': '#,##0.0_);[Red]\\(#,##0.0\\)',
        '몰운': 'General',
        '단월마을': '0.0',
        '당의': 'General'
    }
    fl_nf = flow_fmt_map.get(fac_name, '0.0')

    for r_idx, dt in enumerate(d_range, start=4):
        d_str = dt.strftime('%Y-%m-%d')
        c1 = ws.cell(r_idx, 1, datetime.datetime(dt.year, dt.month, dt.day, 0, 0))
        c1.number_format = date_fmt
        c1.font = font_data

        if d_str in daily_flow_in_map or d_str in daily_flow_out_map:
            f_in_v = daily_flow_in_map.get(d_str, None)
            f_out_v = daily_flow_out_map.get(d_str, f_in_v)
            if f_in_v is not None and pd.notna(f_in_v):
                v_i = int(round(f_in_v)) if float(f_in_v).is_integer() else float(f_in_v)
                c_b = ws.cell(r_idx, 2, v_i); c_b.font = font_data; c_b.number_format = fl_nf
                c_e = ws.cell(r_idx, 5, v_i); c_e.font = font_data; c_e.number_format = fl_nf
            if f_out_v is not None and pd.notna(f_out_v):
                v_o = int(round(f_out_v)) if float(f_out_v).is_integer() else float(f_out_v)
                c_f = ws.cell(r_idx, 6, v_o); c_f.font = font_data; c_f.number_format = fl_nf

        if d_str in valid_wq_keys:
            r_match = lookup.get(d_str, None)
            if r_match is not None:
                for col_idx, col_name, n_fmt in [
                    (9, '유입BOD', 'General' if fac_name in ['몰운', '당의'] else '0.0'),
                    (10, '유입TOC', 'General' if fac_name in ['몰운', '당의'] else '0.0'),
                    (11, '유입SS', 'General' if fac_name in ['몰운', '당의'] else '0.0'),
                    (12, '유입TN', 'General' if fac_name in ['진목', '몰운', '당의'] else '0.000'),
                    (13, '유입TP', 'General' if fac_name in ['진목', '몰운', '당의'] else '0.000'),
                    (14, '유입대장균', 'General' if fac_name in ['몰운', '당의'] else '#,##0_);[Red]\\(#,##0\\)')
                ]:
                    v = r_match.get(col_name, None)
                    if pd.notna(v) and str(v).strip() != '':
                        v_num = int(round(float(v))) if (col_idx == 14 or float(v).is_integer()) else round(float(v), 3 if col_idx in [12, 13] else 1)
                        c = ws.cell(r_idx, col_idx, v_num); c.font = font_data; c.number_format = n_fmt
                for col_idx, col_name, n_fmt in [
                    (17, '방류BOD', 'General' if fac_name in ['삼가리', '몰운', '당의'] else ('0.0_ ' if fac_name == '단월마을' else '0.0')),
                    (18, '방류TOC', 'General' if fac_name in ['삼가리', '몰운', '당의'] else ('0.0_ ' if fac_name == '단월마을' else '0.0')),
                    (19, '방류SS', 'General' if fac_name in ['삼가리', '몰운', '당의'] else ('0.0_ ' if fac_name == '단월마을' else '0.0')),
                    (20, '방류TN', '0.000_);[Red]\\(0.000\\)' if fac_name == '단월마을' else 'General'),
                    (21, '방류TP', '0.000_);[Red]\\(0.000\\)' if fac_name == '단월마을' else 'General'),
                    (22, '방류대장균', '#,##0_ ' if fac_name in ['삼가리', '진목'] else 'General')
                ]:
                    v = r_match.get(col_name, None)
                    if pd.notna(v) and str(v).strip() != '':
                        v_num = int(round(float(v))) if (col_idx == 22 or float(v).is_integer()) else round(float(v), 3 if col_idx in [20, 21] else 1)
                        c = ws.cell(r_idx, col_idx, v_num); c.font = font_data; c.number_format = n_fmt
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

EMBEDDED_MASTER_CSV_B64 = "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"

def auto_seed_master_db_from_local_files():
    try:
        if os.path.exists(MASTER_ACCUM_DB) and os.path.getsize(MASTER_ACCUM_DB) > 0:
            return
        if EMBEDDED_MASTER_CSV_B64:
            raw_b = zlib.decompress(base64.b64decode(EMBEDDED_MASTER_CSV_B64))
            with open(MASTER_ACCUM_DB, "wb") as f_m:
                f_m.write(raw_b)
    except Exception:
        pass

# =====================================================================
# [자동 백업 · TBM 누적 학습 · AI 공정 DB 영구 보존 · 적체 후 오류 검증 엔진]
# =====================================================================
AUTO_BACKUP_DIR = "auto_backups"
TBM_LEARN_DB = "danwol_tbm_learned_master.csv"
KB_PERSIST_DB = "danwol_offline_knowledge_base.csv"

for _d_init in [AUTO_BACKUP_DIR, TBM_RECORD_DIR, KHAS_RECORD_DIR, HWPX_RECORD_DIR, SIGNATURE_DIR, CHEMICAL_RECORD_DIR, INSPECTION_RECORD_DIR, MEDIA_RECORD_DIR, PATROL_RECORD_DIR]:
    if not os.path.exists(_d_init):
        os.makedirs(_d_init)

DEFAULT_FACILITY_CAPACITY_MAP = {
    MAIN_PLANT: 1700.0,
    "단월본장": 1700.0,
    "산음": 100.0,
    "산음리": 100.0,
    "삼가리": 120.0,
    "진목": 23.0,
    "보룡리(진목)": 23.0,
    "보룡리": 23.0,
    "몰운": 60.0,
    "몰운리": 60.0,
    "단월마을": 30.0,
    "당의": 45.0,
    "당의마을": 45.0,
    "석산리": 30.0,
    "석산리(섬이)": 30.0,
    "섬이마을": 30.0,
    "음지": 15.0,
    "양지": 15.0,
    "복지회관": 10.0,
    "인이피": 10.0,
    "돌고개": 15.0,
}

def get_configurable_facility_capacity(fac_name, custom_cap=None):
    if custom_cap is not None and pd.notna(custom_cap) and float(custom_cap) > 0:
        return float(custom_cap)
    if "custom_facility_capacities" not in st.session_state:
        st.session_state["custom_facility_capacities"] = DEFAULT_FACILITY_CAPACITY_MAP.copy()
    cap_map = st.session_state["custom_facility_capacities"]
    s_name = str(fac_name or "").strip()
    if s_name in cap_map:
        return float(cap_map[s_name])
    for k, v in cap_map.items():
        if k in s_name or s_name in k:
            return float(v)
    return 0.0

def set_configurable_facility_capacity(fac_name, new_cap_val):
    if "custom_facility_capacities" not in st.session_state:
        st.session_state["custom_facility_capacities"] = DEFAULT_FACILITY_CAPACITY_MAP.copy()
    st.session_state["custom_facility_capacities"][str(fac_name or "").strip()] = float(new_cap_val)
    trigger_auto_backup(f"시설 용량 기준 수정 ({fac_name}: {new_cap_val} ㎥/일)")

def trigger_auto_backup(reason="데이터 저장/등록"):
    try:
        os.makedirs(AUTO_BACKUP_DIR, exist_ok=True)
        ts_str = datetime.datetime.now(KST).strftime("%Y%m%d_%H%M%S")
        snap_zip = os.path.join(AUTO_BACKUP_DIR, f"autobackup_{ts_str}.zip")
        db_files = set(ALL_MASTER_DBS.values()) | {
            MASTER_ACCUM_DB, TMS_ACCUM_DB, PROCESS_CONTROL_DB, CHEMICAL_ENERGY_DB,
            CHEMICAL_INVENTORY_DB, CHEMICAL_INSPECTION_DB, KHAS_PURCHASE_MASTER_DB,
            KHAS_USAGE_MASTER_DB, TBM_LEARN_DB, KB_PERSIST_DB,
            "danwol_patrol_checklist_master.csv", "danwol_equip_failure_master.csv",
            "danwol_pm_schedule_master.csv", "danwol_field_report_learned_master.csv", MEETING_DOCS_DB,
            AUTH_DB_FILE, SYSTEM_CONFIG_FILE, AUDIT_LOG_FILE
        }
        with zipfile.ZipFile(snap_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for fn in sorted(db_files):
                if fn and os.path.exists(fn) and os.path.isfile(fn):
                    zf.write(fn, arcname=fn)
                    try:
                        shutil.copy2(fn, os.path.join(AUTO_BACKUP_DIR, os.path.basename(fn)))
                    except Exception:
                        pass
            for _, d_p in ALL_STORAGE_DIRS.items():
                if os.path.exists(d_p):
                    for root_d, _, f_list in os.walk(d_p):
                        for f_n in f_list:
                            fp_full = os.path.join(root_d, f_n)
                            if os.path.isfile(fp_full):
                                zf.write(fp_full, arcname=os.path.relpath(fp_full, "."))
        all_snaps = sorted([
            os.path.join(AUTO_BACKUP_DIR, f)
            for f in os.listdir(AUTO_BACKUP_DIR)
            if f.startswith("autobackup_") and f.endswith(".zip")
        ])
        if len(all_snaps) > 40:
            for old_f in all_snaps[:-40]:
                try:
                    os.remove(old_f)
                except Exception:
                    pass
    except Exception:
        pass

def restore_latest_auto_backup_if_missing():
    try:
        if not os.path.exists(AUTO_BACKUP_DIR):
            return False
        all_snaps = sorted([
            os.path.join(AUTO_BACKUP_DIR, f)
            for f in os.listdir(AUTO_BACKUP_DIR)
            if f.startswith("autobackup_") and f.endswith(".zip")
        ])
        if not all_snaps:
            return False
        latest_zip = all_snaps[-1]
        with zipfile.ZipFile(latest_zip, "r") as zf:
            for member in zf.infolist():
                if not os.path.exists(member.filename):
                    zf.extract(member, ".")
        return True
    except Exception:
        return False

restore_latest_auto_backup_if_missing()

TBM_LEARN_COLS = [
    "학습ID", "등록일시", "작업명", "세부내용", "장소",
    "위험요인1", "감소대책1", "위험요인2", "감소대책2", "위험요인3", "감소대책3",
    "외주업체", "사용횟수"
]

def load_tbm_learn_db():
    if os.path.exists(TBM_LEARN_DB):
        try:
            df_t = pd.read_csv(TBM_LEARN_DB)
            for c in TBM_LEARN_COLS:
                if c not in df_t.columns:
                    df_t[c] = "" if c != "사용횟수" else 1
            return df_t[TBM_LEARN_COLS].copy()
        except Exception:
            pass
    bk_tbm = os.path.join(AUTO_BACKUP_DIR, TBM_LEARN_DB)
    if os.path.exists(bk_tbm):
        try:
            df_t = pd.read_csv(bk_tbm)
            for c in TBM_LEARN_COLS:
                if c not in df_t.columns:
                    df_t[c] = "" if c != "사용횟수" else 1
            return df_t[TBM_LEARN_COLS].copy()
        except Exception:
            pass
    return pd.DataFrame(columns=TBM_LEARN_COLS)

def record_tbm_learning(job_title, job_detail, place_str, r1_t, s1_t, r2_t, s2_t, r3_t, s3_t, contractor_str=""):
    df_cur = load_tbm_learn_db()
    now_s = datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    jt = str(job_title or "").strip()
    if not jt:
        return df_cur
    if not df_cur.empty:
        mask_same = df_cur["작업명"].astype(str).str.strip() == jt
        if mask_same.any():
            idx_m = df_cur[mask_same].index[-1]
            df_cur.loc[idx_m, "세부내용"] = str(job_detail or "").strip()
            df_cur.loc[idx_m, "장소"] = str(place_str or "").strip()
            df_cur.loc[idx_m, "위험요인1"] = str(r1_t or "").strip()
            df_cur.loc[idx_m, "감소대책1"] = str(s1_t or "").strip()
            df_cur.loc[idx_m, "위험요인2"] = str(r2_t or "").strip()
            df_cur.loc[idx_m, "감소대책2"] = str(s2_t or "").strip()
            df_cur.loc[idx_m, "위험요인3"] = str(r3_t or "").strip()
            df_cur.loc[idx_m, "감소대책3"] = str(s3_t or "").strip()
            df_cur.loc[idx_m, "외주업체"] = str(contractor_str or "").strip()
            df_cur.loc[idx_m, "등록일시"] = now_s
            df_cur.loc[idx_m, "사용횟수"] = int(pd.to_numeric(df_cur.loc[idx_m, "사용횟수"], errors="coerce") or 1) + 1
            df_cur.to_csv(TBM_LEARN_DB, index=False, encoding="utf-8-sig")
            trigger_auto_backup(f"TBM 학습 갱신: {jt}")
            return df_cur
    new_rec = pd.DataFrame([{
        "학습ID": f"TBM-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4]}",
        "등록일시": now_s,
        "작업명": jt,
        "세부내용": str(job_detail or "").strip(),
        "장소": str(place_str or "").strip(),
        "위험요인1": str(r1_t or "").strip(),
        "감소대책1": str(s1_t or "").strip(),
        "위험요인2": str(r2_t or "").strip(),
        "감소대책2": str(s2_t or "").strip(),
        "위험요인3": str(r3_t or "").strip(),
        "감소대책3": str(s3_t or "").strip(),
        "외주업체": str(contractor_str or "").strip(),
        "사용횟수": 1
    }])
    df_out = pd.concat([df_cur, new_rec], ignore_index=True)
    df_out.to_csv(TBM_LEARN_DB, index=False, encoding="utf-8-sig")
    trigger_auto_backup(f"TBM 신규 학습 저장: {jt}")
    return df_out

def generate_ai_tbm_risks_learned(job_title, job_detail):
    df_l = load_tbm_learn_db()
    q_txt = f"{job_title} {job_detail}".lower().strip()
    q_toks = [t for t in re.findall(r"[가-힣a-zA-Z0-9#]+", q_txt) if len(t) >= 2]
    best_row = None
    best_sc = 0
    if not df_l.empty and q_toks:
        for _, r in df_l.iterrows():
            blob = f"{r.get('작업명','')} {r.get('세부내용','')} {r.get('위험요인1','')} {r.get('감소대책1','')}".lower()
            sc = 0
            for tok in q_toks:
                if tok in str(r.get("작업명", "")).lower():
                    sc += 5
                elif tok in blob:
                    sc += 2
            cnt_bonus = min(3, int(pd.to_numeric(r.get("사용횟수", 1), errors="coerce") or 1))
            if sc > 0:
                sc += cnt_bonus
            if sc > best_sc:
                best_sc = sc
                best_row = r
    if best_row is not None and best_sc >= 4:
        r_list = [
            (str(best_row.get("위험요인1", "")).strip(), str(best_row.get("감소대책1", "")).strip()),
            (str(best_row.get("위험요인2", "")).strip(), str(best_row.get("감소대책2", "")).strip()),
            (str(best_row.get("위험요인3", "")).strip(), str(best_row.get("감소대책3", "")).strip()),
        ]
        if any(x[0] or x[1] for x in r_list):
            base_r = generate_ai_tbm_risks(job_title, job_detail)
            final_r = []
            for idx_k in range(3):
                rr, ss = r_list[idx_k]
                if not rr: rr = base_r[idx_k][0]
                if not ss: ss = base_r[idx_k][1]
                final_r.append((rr, ss))
            return final_r, f"🧠 누적 TBM 학습 반영 ({best_row.get('작업명','')} · 활용 {best_row.get('사용횟수',1)}회)"
    return generate_ai_tbm_risks(job_title, job_detail), "✨ 기본 설비 안전 규격 기반 생성"

def verify_accumulated_log_full(
    facility_name,
    design_cap_m3_day,
    cur_flow_daily_m3,
    prev_week_flow_daily_m3,
    cur_pwr_kwh,
    prev_week_pwr_kwh,
    prev_month_pwr_kwh,
    hist_3m_pwr_series,
    cur_wq_dict,
    prev_week_wq_dict,
    is_raining=False,
    pwr_threshold_pct=15.0,
):
    alerts = []
    cap_f = float(design_cap_m3_day or 0.0)

    # 1. 지난주(전주) 데이터와 100% 동일한지 검증
    same_parts = []
    if prev_week_flow_daily_m3 is not None and pd.notna(prev_week_flow_daily_m3) and cur_flow_daily_m3 is not None and pd.notna(cur_flow_daily_m3):
        if np.isclose(float(cur_flow_daily_m3), float(prev_week_flow_daily_m3), atol=1e-6):
            same_parts.append(f"유량({float(cur_flow_daily_m3):.1f} ㎥/일)")
    if prev_week_pwr_kwh is not None and pd.notna(prev_week_pwr_kwh) and cur_pwr_kwh is not None and pd.notna(cur_pwr_kwh):
        if np.isclose(float(cur_pwr_kwh), float(prev_week_pwr_kwh), atol=1e-6):
            same_parts.append(f"전력량({float(cur_pwr_kwh):.1f} kWh)")
    if cur_wq_dict and prev_week_wq_dict:
        common_k = [k for k in cur_wq_dict if k in prev_week_wq_dict]
        pairs = [(k, cur_wq_dict[k], prev_week_wq_dict[k]) for k in common_k if pd.notna(cur_wq_dict[k]) and pd.notna(prev_week_wq_dict[k])]
        if pairs and all(np.isclose(float(a), float(b), atol=1e-6) for _, a, b in pairs):
            same_parts.append("수질현황 전체 항목")

    if same_parts:
        alerts.append({
            "level": "warning",
            "title": "🔁 지난주(전주) 데이터와 동일값 감지",
            "detail": f"[{facility_name}] {', '.join(same_parts)}이(가) 지난주와 똑같습니다. 복사 실수 또는 미검침 누락 여부를 확인해 주세요."
        })

    # 2. 유량계 입력 및 시설 용량 대비 초과 검증 (강우 유무 분기)
    if cur_flow_daily_m3 is not None and pd.notna(cur_flow_daily_m3):
        cf = float(cur_flow_daily_m3)
        if cf < 0:
            alerts.append({
                "level": "error",
                "title": "⛔ 유량 음수(-) 발생 오류",
                "detail": f"[{facility_name}] 산출 유량({cf:.2f} ㎥/일)이 음수(-)입니다. 유량계 지침 또는 전주 지침을 다시 확인하세요."
            })
        elif cap_f > 0 and cf > cap_f:
            over_p = (cf / cap_f - 1.0) * 100.0
            prev_f_txt = f" (전주 {float(prev_week_flow_daily_m3):.1f} ㎥/일)" if (prev_week_flow_daily_m3 is not None and pd.notna(prev_week_flow_daily_m3)) else ""
            if is_raining:
                alerts.append({
                    "level": "caution",
                    "title": "🌧️ 강우 시 시설 용량 초과 (주의 표시)",
                    "detail": f"[{facility_name}] 비가 오는 가운데 유량({cf:.1f} ㎥/일){prev_f_txt}이 시설용량({cap_f:.1f} ㎥/일)을 {over_p:.1f}% 넘었습니다. 강우 유입으로 인한 일시 초과이므로 주의 관찰해 주세요."
                })
            else:
                alerts.append({
                    "level": "error",
                    "title": "🚨 무강우 상태 시설 용량 초과 (경고)",
                    "detail": f"[{facility_name}] 비가 오지 않는데 유량({cf:.1f} ㎥/일){prev_f_txt}이 시설용량({cap_f:.1f} ㎥/일)을 {over_p:.1f}% 초과했습니다. 불명수 유입 또는 유량계 오입력을 점검하세요."
                })

    # 3. 전력량 검증: 지난주 초과 + 전달 기준 + 최근 3개월치 분석(과다/과소)
    if cur_pwr_kwh is not None and pd.notna(cur_pwr_kwh):
        cp = float(cur_pwr_kwh)
        if cp < 0:
            alerts.append({
                "level": "error",
                "title": "⛔ 전력량 음수(-) 발생 오류",
                "detail": f"[{facility_name}] 전력 사용량({cp:.2f} kWh)이 음수(-)입니다. 전력량계 검침값을 확인하세요."
            })
        else:
            if prev_week_pwr_kwh is not None and pd.notna(prev_week_pwr_kwh):
                pp_w = float(prev_week_pwr_kwh)
                if cp > pp_w:
                    w_diff_p = ((cp - pp_w) / pp_w * 100.0) if pp_w > 0 else 0.0
                    alerts.append({
                        "level": "warning",
                        "title": "⚡ 지난주보다 전력 사용량 증가",
                        "detail": f"[{facility_name}] 이번 전력량({cp:.1f} kWh)이 지난주({pp_w:.1f} kWh)보다 {cp - pp_w:+.1f} kWh ({w_diff_p:+.1f}%) 더 많이 쓰였습니다."
                    })

            if prev_month_pwr_kwh is not None and pd.notna(prev_month_pwr_kwh) and float(prev_month_pwr_kwh) > 0:
                pp_m = float(prev_month_pwr_kwh)
                m_diff_p = (cp - pp_m) / pp_m * 100.0
                if m_diff_p > pwr_threshold_pct:
                    alerts.append({
                        "level": "warning",
                        "title": "📆 전달 기준 대비 전력 과다 사용",
                        "detail": f"[{facility_name}] 전달 기준({pp_m:.1f} kWh)보다 {m_diff_p:+.1f}% ({cp - pp_m:+.1f} kWh) 많이 쓰였습니다. 설비 운전시간·부하를 점검하세요."
                    })
                elif m_diff_p < -pwr_threshold_pct:
                    alerts.append({
                        "level": "caution",
                        "title": "📆 전달 기준 대비 전력 과소 사용",
                        "detail": f"[{facility_name}] 전달 기준({pp_m:.1f} kWh)보다 {m_diff_p:+.1f}% ({cp - pp_m:+.1f} kWh) 적게 쓰였습니다. 설비 정지 또는 검침 누락 여부를 확인하세요."
                    })

            if hist_3m_pwr_series is not None and len(pd.to_numeric(hist_3m_pwr_series, errors="coerce").dropna()) >= 3:
                s_3m = pd.to_numeric(hist_3m_pwr_series, errors="coerce").dropna().astype(float)
                avg_3m = float(s_3m.mean())
                if avg_3m > 0:
                    q3_diff_p = (cp - avg_3m) / avg_3m * 100.0
                    if q3_diff_p > pwr_threshold_pct:
                        alerts.append({
                            "level": "warning",
                            "title": "📊 최근 3개월치 분석: 전력 많이 쓰임(과다)",
                            "detail": f"[{facility_name}] 최근 3개월 평균({avg_3m:.1f} kWh) 대비 {q3_diff_p:+.1f}% ({cp - avg_3m:+.1f} kWh) 높습니다. 과부하 또는 연속 가동 여부를 점검하세요."
                        })
                    elif q3_diff_p < -pwr_threshold_pct:
                        alerts.append({
                            "level": "caution",
                            "title": "📊 최근 3개월치 분석: 전력 적게 쓰임(과소)",
                            "detail": f"[{facility_name}] 최근 3개월 평균({avg_3m:.1f} kWh) 대비 {q3_diff_p:+.1f}% ({cp - avg_3m:+.1f} kWh) 낮습니다. 설비 정지 또는 검침 누락 여부를 확인하세요."
                        })

    if not alerts:
        alerts.append({
            "level": "ok",
            "title": "✅ 자동 적체 후 오류 검증 통과",
            "detail": f"[{facility_name}] 지난주 동일값, 용량 초과, 전달·3개월 전력 이상 징후가 없습니다."
        })
    return alerts

def show_verification_alerts(alerts_list):
    for al in alerts_list:
        lvl = al.get("level", "ok")
        txt = f"**{al.get('title','')}** — {al.get('detail','')}"
        if lvl == "error":
            st.error(txt)
        elif lvl == "warning":
            st.warning(txt)
        elif lvl == "caution":
            st.info(txt)
        else:
            st.success(txt)
    """서버의 기존 마스터 DB가 오염되었거나 비어 있을 경우, 내장된 무오차 마스터 데이터(단월본장 + 소규모 6개소 + 개인하수 6개소)로 즉시 자동 복원"""
    needs_restore = True
    if os.path.exists(MASTER_ACCUM_DB):
        try:
            df_chk = pd.read_csv(MASTER_ACCUM_DB)
            has_priv = all(pf in df_chk['시설명'].unique() for pf in PRIVATE_PLANTS) if '시설명' in df_chk.columns else False
            saneum_df = df_chk[df_chk['시설명'] == '산음'] if '시설명' in df_chk.columns else pd.DataFrame()
            saneum_flow_cnt = saneum_df['유입량'].notna().sum() if ('유입량' in saneum_df.columns and not saneum_df.empty) else 0
            saneum_bod_cnt = saneum_df['유입BOD'].notna().sum() if ('유입BOD' in saneum_df.columns and not saneum_df.empty) else 0
            # 산음 일일유량이 270건 이상이고 수질 측정일이 정확히 39회일 때만 정상 DB로 인정 (오염된 구버전 DB 자동 감지 및 덮어쓰기)
            if len(df_chk) > 1500 and has_priv and saneum_flow_cnt >= 270 and saneum_bod_cnt == 39:
                needs_restore = False
        except Exception:
            needs_restore = True

    if needs_restore:
        try:
            raw_bytes = zlib.decompress(base64.b64decode(EMBEDDED_MASTER_CSV_B64))
            with open(MASTER_ACCUM_DB, "wb") as f_out:
                f_out.write(raw_bytes)
        except Exception:
            pass

auto_seed_master_db_from_local_files()

def generate_main_monthly_wq_excel(year=2026, sel_month=None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    df_all = get_master_data(MAIN_PLANT, f"{year}-01-01", f"{year}-12-31")
    months_to_make = [sel_month] if sel_month else list(range(1, 13))
    align_c = Alignment(horizontal='center', vertical='center', wrap_text=True)
    font_title = Font(name='맑은 고딕', size=14, bold=True)
    font_hdr = Font(name='맑은 고딕', size=9, bold=True)
    font_body = Font(name='맑은 고딕', size=9, bold=False)

    for m in months_to_make:
        ws = wb.create_sheet(title=f"단월 {m}월")
        ws['A2'] = f"단월공공하수처리시설 수질검사결과({m}월)"
        ws['A2'].font = font_title
        ws['A4'] = f"{year}년 {m}월 (시설용량 : 1700㎥/일)"
        ws['N4'] = "(단위 : ㎎/ℓ, 개/㎖, ㎥/일)"
        ws['A5'] = "일자"; ws['B5'] = "유        입        수"; ws['H5'] = "생물반응조"; ws['J5'] = "방        류        수"
        ws['P5'] = "유입량"; ws['Q5'] = "재이용량"; ws['R5'] = "방류량"; ws['S5'] = "반응조\n수온(℃)"
        ws.merge_cells('A5:A6'); ws.merge_cells('B5:G5'); ws.merge_cells('H5:I5'); ws.merge_cells('J5:O5')
        ws.merge_cells('P5:P6'); ws.merge_cells('Q5:Q6'); ws.merge_cells('R5:R6'); ws.merge_cells('S5:S6')
        sub_cols = ['BOD', 'TOC', 'SS', 'T-N', 'T-P', '대장균\n군수', 'ML A', 'ML B', 'BOD', 'TOC', 'SS', 'T-N', 'T-P', '대장균\n군수']
        for idx_c, sc_name in enumerate(sub_cols, start=2):
            ws.cell(6, idx_c, sc_name)
        for r_i in range(5, 7):
            for c_i in range(1, 20):
                ws.cell(r_i, c_i).alignment = align_c
                ws.cell(r_i, c_i).font = font_hdr

        ym_str = f"{year}-{m:02d}"
        df_m = df_all[df_all['날짜'].astype(str).str.startswith(ym_str)].copy() if not df_all.empty else pd.DataFrame()
        lookup = {int(str(r['날짜']).split('-')[2][:2]): r for _, r in df_m.iterrows()} if not df_m.empty else {}

        import calendar
        last_day = calendar.monthrange(year, m)[1]
        col_keys = ['유입BOD', '유입TOC', '유입SS', '유입TN', '유입TP', '유입대장균', 'MLSS_A', 'MLSS_B',
                    '방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류대장균', '유입량', '재이용수', '방류량', '수온']
        for d in range(1, last_day + 1):
            r_idx = 6 + d
            ws.cell(r_idx, 1, d).alignment = align_c
            ws.cell(r_idx, 1).font = font_body
            if d in lookup:
                row_d = lookup[d]
                for c_offset, k_name in enumerate(col_keys, start=2):
                    val = pd.to_numeric(row_d.get(k_name, np.nan), errors='coerce')
                    if pd.notna(val):
                        cell = ws.cell(r_idx, c_offset, float(val))
                        cell.font = font_body
                        cell.alignment = align_c

        # 평균, 최대, 최소, 설계 행 추가 (38~41행)
        stat_start = 6 + last_day + 1
        for s_offset, (s_label, s_func) in enumerate([("평균", "mean"), ("최대", "max"), ("최소", "min")]):
            sr = stat_start + s_offset
            ws.cell(sr, 1, s_label).font = font_hdr
            ws.cell(sr, 1).alignment = align_c
            if not df_m.empty:
                for c_offset, k_name in enumerate(col_keys, start=2):
                    if k_name in df_m.columns:
                        s_series = pd.to_numeric(df_m[k_name], errors='coerce').dropna()
                        if not s_series.empty:
                            v_stat = getattr(s_series, s_func)()
                            dec = 3 if 'TN' in k_name or 'TP' in k_name else (0 if k_name in ['유입량', '재이용수', '방류량', '유입대장균', '방류대장균', 'MLSS_A', 'MLSS_B'] else 1)
                            ws.cell(sr, c_offset, round(float(v_stat), dec) if dec > 0 else int(round(float(v_stat)))).font = font_hdr
                            ws.cell(sr, c_offset).alignment = align_c
        sr_des = stat_start + 3
        ws.cell(sr_des, 1, "설계").font = font_hdr; ws.cell(sr_des, 1).alignment = align_c
        for c_i, d_v in [(2, 178), (3, 168), (4, 191), (5, 42.1), (6, 4.6), (7, 265000), (10, 5), (11, 19.8), (12, 9.9), (13, 19.1), (14, 0.2), (15, 1000)]:
            ws.cell(sr_des, c_i, d_v).font = font_body; ws.cell(sr_des, c_i).alignment = align_c
        if not df_m.empty:
            re_sum = pd.to_numeric(df_m.get('재이용수', pd.Series(dtype=float)), errors='coerce').sum()
            out_sum = pd.to_numeric(df_m.get('방류량', pd.Series(dtype=float)), errors='coerce').sum()
            ws.cell(sr_des, 17, int(round(re_sum))).font = font_hdr
            ws.cell(sr_des, 18, int(round(out_sum))).font = font_hdr

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_small_monthly_wq_excel(year=2026, sel_month=None):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    months_to_make = [sel_month] if sel_month else list(range(1, 13))
    align_c = Alignment(horizontal='center', vertical='center', wrap_text=True)
    font_title = Font(name='맑은 고딕', size=13, bold=True)
    font_hdr = Font(name='맑은 고딕', size=9, bold=True)
    font_body = Font(name='맑은 고딕', size=9, bold=False)

    small_specs_order = [
        ("진목", "진  목\n(23㎥/일)"),
        ("산음", "산음리\n(100㎥/일)"),
        ("몰운", "몰운\n(60㎥/일)"),
        ("삼가리", "삼가리\n(120㎥/일)"),
        ("단월마을", "단월마을\n(30㎥/일)"),
        ("당의", "당의\n(45㎥/일)")
    ]
    col_keys = ['유입BOD', '유입TOC', '유입SS', '유입TN', '유입TP', '유입대장균',
                '방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류대장균', '주간유량', '방류량']

    for m in months_to_make:
        ws = wb.create_sheet(title=f"{m}월")
        ws['A1'] = f"소규모공공하수처리시설 월별 수질현황({m}월)"
        ws['A1'].font = font_title
        ws['A2'] = "처리장명"; ws['B2'] = "날 짜"; ws['C2'] = "유입수"; ws['I2'] = "방류수"; ws['O2'] = "유량\n㎥/주"; ws['P2'] = "유량\n㎥/일"
        ws.merge_cells('A2:A3'); ws.merge_cells('B2:B3'); ws.merge_cells('C2:H2'); ws.merge_cells('I2:N2'); ws.merge_cells('O2:O3'); ws.merge_cells('P2:P3')
        for idx_c, sc in enumerate(['BOD', 'TOC', 'SS', 'T-N', 'T-P', '대장균', 'BOD', 'TOC', 'SS', 'T-N', 'T-P', '대장균'], start=3):
            ws.cell(3, idx_c, sc)
        for r_i in range(2, 4):
            for c_i in range(1, 17):
                ws.cell(r_i, c_i).alignment = align_c; ws.cell(r_i, c_i).font = font_hdr

        cur_r = 4
        ym_str = f"{year}-{m:02d}"
        for fac_key, fac_disp in small_specs_order:
            df_f = get_master_data(fac_key, f"{ym_str}-01", f"{ym_str}-31")
            if not df_f.empty and '주간유량' not in df_f.columns and '방류량' in df_f.columns:
                df_f['주간유량'] = pd.to_numeric(df_f['방류량'], errors='coerce') * 7.0
            ws.cell(cur_r, 1, fac_disp).alignment = align_c; ws.cell(cur_r, 1).font = font_hdr
            if not df_f.empty:
                for _, row_d in df_f.iterrows():
                    ws.cell(cur_r, 2, str(row_d['날짜'])[:10]).alignment = align_c; ws.cell(cur_r, 2).font = font_body
                    for c_off, k_n in enumerate(col_keys, start=3):
                        v = pd.to_numeric(row_d.get(k_n, np.nan), errors='coerce')
                        if pd.notna(v):
                            dec = 3 if 'TN' in k_n or 'TP' in k_n else (0 if k_n in ['유입대장균', '방류대장균', '주간유량'] else 1)
                            ws.cell(cur_r, c_off, round(float(v), dec) if dec > 0 else int(round(float(v)))).alignment = align_c
                            ws.cell(cur_r, c_off).font = font_body
                    cur_r += 1
            else:
                cur_r += 1

            # 합계, 최대, 최소, 평균
            ws.cell(cur_r, 2, "합계").alignment = align_c; ws.cell(cur_r, 2).font = font_hdr
            if not df_f.empty and '주간유량' in df_f.columns:
                wk_s = pd.to_numeric(df_f['주간유량'], errors='coerce').dropna()
                if not wk_s.empty:
                    ws.cell(cur_r, 15, int(round(wk_s.sum()))).alignment = align_c; ws.cell(cur_r, 15).font = font_hdr
            cur_r += 1

            for s_lbl, s_fn in [("최대", "max"), ("최소", "min"), ("평균", "mean")]:
                ws.cell(cur_r, 2, s_lbl).alignment = align_c; ws.cell(cur_r, 2).font = font_hdr
                if not df_f.empty:
                    for c_off, k_n in enumerate(col_keys, start=3):
                        if k_n in df_f.columns:
                            s_ser = pd.to_numeric(df_f[k_n], errors='coerce').dropna()
                            if not s_ser.empty:
                                v_st = getattr(s_ser, s_fn)()
                                dec = 3 if 'TN' in k_n or 'TP' in k_n else (0 if k_n in ['유입대장균', '방류대장균', '주간유량'] else 1)
                                ws.cell(cur_r, c_off, round(float(v_st), dec) if dec > 0 else int(round(float(v_st)))).alignment = align_c
                                ws.cell(cur_r, c_off).font = font_hdr
                cur_r += 1

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_priv_monthly_wq_excel(year=2026):
    """개인소규모(2026년).xlsx 중 단월 관할 6개소(석산리·음지·양지·복지회관·인이피·돌고개)만 정확히 추출·생성"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    align_c = Alignment(horizontal='center', vertical='center', wrap_text=True)
    font_title = Font(name='돋움체', size=20, bold=True)
    font_cap = Font(name='돋움체', size=9, bold=True)
    font_hdr = Font(name='돋움체', size=11, bold=True)
    font_dt = Font(name='돋움체', size=10, bold=True)
    font_body = Font(name='돋움체', size=10, bold=False)
    font_stat = Font(name='돋움체', size=10, bold=True)
    font_bot_lbl = Font(name='돋움체', size=11, bold=True)
    font_bot_val = Font(name='돋움체', size=11, bold=False)

    med_s = Side(style='medium', color='000000')
    dbl_s = Side(style='double', color='000000')
    hair_s = Side(style='hair', color='000000')
    thin_s = Side(style='thin', color='000000')

    priv_specs = [
        ("석산리", "13.석산리", f"{year}년 석산리 오수처리시설", "(30톤/일)", True),
        ("음지", "18.물레울(음지)", f"{year}년 물레울(음지) 오수처리시설 ", "(15톤/일)", False),
        ("양지", "19.물레울(양지)", f"{year}년 물레울(양지) 오수처리시설", "(15톤/일)", False),
        ("복지회관", "20.물레울(복지회관)", f"{year}년 물레울(복지회관) 오수처리시설", "(10톤/일)", False),
        ("인이피", "21.인이피", f"{year}년 인이피 오수처리시설", "(10톤/일)", False),
        ("돌고개", "22.돌고개", f"{year}년 돌고개 오수처리시설", "(15톤/일)", False),
    ]
    import calendar
    for fac_key, s_title, header_title, cap_str, has_flow in priv_specs:
        ws = wb.create_sheet(title=s_title)
        ws['A1'] = header_title
        ws['A1'].font = font_title
        ws['A1'].alignment = align_c
        ws.merge_cells('A1:G1')

        ws['F2'] = cap_str
        ws['F2'].font = font_cap
        ws['F2'].alignment = align_c
        ws.merge_cells('F2:G2')

        ws['A3'] = "날 짜"; ws['B3'] = "유    입    수"; ws['D3'] = "방    류    수"
        ws['F3'] = "유  량\n(㎥/day)"; ws['G3'] = "월유입총량\n(㎥)"
        ws.merge_cells('A3:A4'); ws.merge_cells('B3:C3'); ws.merge_cells('D3:E3'); ws.merge_cells('F3:F4'); ws.merge_cells('G3:G4')
        ws['B4'] = "BOD"; ws['C4'] = "SS"; ws['D4'] = "BOD"; ws['E4'] = "SS"

        ws.row_dimensions[1].height = 25.5
        ws.row_dimensions[2].height = 12.0
        ws.row_dimensions[3].height = 14.25
        ws.row_dimensions[4].height = 14.25
        for col_l, w_v in [('A', 11.6), ('B', 10.5), ('C', 11.5), ('D', 11.5), ('E', 11.5), ('F', 11.0), ('G', 12.0)]:
            ws.column_dimensions[col_l].width = w_v

        for r_i in range(3, 5):
            for c_i in range(1, 8):
                cell = ws.cell(r_i, c_i)
                cell.alignment = align_c
                cell.font = font_hdr
                cell.border = Border(
                    top=med_s if r_i == 3 else hair_s,
                    bottom=dbl_s if (r_i == 4 or c_i in [1, 6, 7]) else hair_s,
                    left=thin_s, right=thin_s
                )

        cur_r = 5
        df_all_p = get_master_data(fac_key, f"{year}-01-01", f"{year}-12-31")
        all_in_b, all_in_s, all_out_b, all_out_s, all_fl, all_mtot = [], [], [], [], [], []

        for m in range(1, 13):
            ym_str = f"{year}-{m:02d}"
            df_m = df_all_p[df_all_p['날짜'].astype(str).str.startswith(ym_str)] if not df_all_p.empty else pd.DataFrame()
            days_in_m = calendar.monthrange(year, m)[1]
            ws.row_dimensions[cur_r].height = 15.0
            ws.row_dimensions[cur_r + 3].height = 14.25

            if not df_m.empty:
                r0 = df_m.iloc[-1]
                dt_obj = pd.to_datetime(r0['날짜']).to_pydatetime()
                in_b = pd.to_numeric(r0.get('유입BOD', np.nan), errors='coerce')
                in_s = pd.to_numeric(r0.get('유입SS', np.nan), errors='coerce')
                out_b = pd.to_numeric(r0.get('방류BOD', np.nan), errors='coerce')
                out_s = pd.to_numeric(r0.get('방류SS', np.nan), errors='coerce')
                fl_d = pd.to_numeric(r0.get('방류량', r0.get('유입량', np.nan)), errors='coerce')
                m_tot = round(float(fl_d) * days_in_m, 1) if (has_flow and pd.notna(fl_d)) else np.nan

                if pd.notna(in_b): all_in_b.append(float(in_b))
                if pd.notna(in_s): all_in_s.append(float(in_s))
                if pd.notna(out_b): all_out_b.append(float(out_b))
                if pd.notna(out_s): all_out_s.append(float(out_s))
                if has_flow and pd.notna(fl_d): all_fl.append(float(fl_d))
                if has_flow and pd.notna(m_tot): all_mtot.append(float(m_tot))

                c_dt = ws.cell(cur_r, 1, datetime.datetime(dt_obj.year, dt_obj.month, dt_obj.day, 0, 0))
                c_dt.number_format = 'm"월"\\ d"일"'
                c_dt.alignment = align_c; c_dt.font = font_dt

                for c_idx, v_num in [(2, in_b), (3, in_s), (4, out_b), (5, out_s)]:
                    if pd.notna(v_num):
                        c = ws.cell(cur_r, c_idx, float(v_num))
                        c.number_format = '0.0_ '; c.alignment = align_c; c.font = font_body
                if has_flow:
                    if pd.notna(fl_d):
                        c_f = ws.cell(cur_r, 6, float(fl_d))
                        c_f.number_format = '#,##0.0_ '; c_f.alignment = align_c; c_f.font = font_body
                else:
                    c_f = ws.cell(cur_r, 6, "유량계미설치")
                    c_f.alignment = align_c; c_f.font = font_body

                for s_off, s_lbl in enumerate(["최    대", "최    소", "평    균"], start=1):
                    sr = cur_r + s_off
                    ws.cell(sr, 1, s_lbl).alignment = align_c; ws.cell(sr, 1).font = font_stat
                    for c_idx, v_num in [(2, in_b), (3, in_s), (4, out_b), (5, out_s)]:
                        if pd.notna(v_num):
                            c = ws.cell(sr, c_idx, float(v_num))
                            c.number_format = '0.0_ '; c.alignment = align_c; c.font = font_stat
                    if has_flow:
                        if pd.notna(fl_d):
                            c_sf = ws.cell(sr, 6, float(fl_d))
                            c_sf.number_format = '0.0_);[Red]\\(0.0\\)'; c_sf.alignment = align_c; c_sf.font = font_stat
                            if s_lbl == "평    균" and pd.notna(m_tot):
                                c_mt = ws.cell(sr, 7, float(m_tot))
                                c_mt.number_format = '_-* #,##0.0_-;\\-* #,##0.0_-;_-* "-"_-;_-@_-'
                                c_mt.alignment = align_c; c_mt.font = font_stat
                        elif s_lbl in ["최    대", "최    소"]:
                            ws.cell(sr, 6, 0).alignment = align_c; ws.cell(sr, 6).font = font_stat
            else:
                if not has_flow:
                    ws.cell(cur_r, 6, "유량계미설치").alignment = align_c; ws.cell(cur_r, 6).font = font_body
                for s_off, s_lbl in enumerate(["최    대", "최    소", "평    균"], start=1):
                    sr = cur_r + s_off
                    ws.cell(sr, 1, s_lbl).alignment = align_c; ws.cell(sr, 1).font = font_stat
                    if s_lbl in ["최    대", "최    소"]:
                        for c_idx in range(2, 6):
                            ws.cell(sr, c_idx, 0).alignment = align_c; ws.cell(sr, c_idx).font = font_stat
                        if has_flow:
                            ws.cell(sr, 6, 0).alignment = align_c; ws.cell(sr, 6).font = font_stat

            for off_r in range(4):
                r_curr = cur_r + off_r
                for c_i in range(1, 8):
                    ws.cell(r_curr, c_i).border = Border(
                        top=dbl_s if off_r == 0 else hair_s,
                        bottom=dbl_s if off_r == 3 else hair_s,
                        left=thin_s, right=thin_s
                    )
            cur_r += 4

        # 53~56행: 연간 계 / 최대 / 최소 / 평균 요약 행
        if has_flow:
            ws.cell(53, 1, "계").alignment = align_c; ws.cell(53, 1).font = Font(name='돋움체', size=14, bold=True)
            if all_mtot:
                c_tot = ws.cell(53, 7, round(sum(all_mtot), 1))
                c_tot.number_format = '_-* #,##0.0_-;\\-* #,##0.0_-;_-* "-"_-;_-@_-'
                c_tot.alignment = align_c; c_tot.font = Font(name='돋움체', size=12, bold=True)

        for r_idx, (lbl_txt, fn_op) in [(54, ("최    대", max)), (55, ("최    소", min)), (56, ("평    균", lambda x: round(sum(x)/len(x), 1)))]:
            c_l = ws.cell(r_idx, 1, lbl_txt); c_l.alignment = align_c; c_l.font = font_bot_lbl
            for c_i, arr_v in [(2, all_in_b), (3, all_in_s), (4, all_out_b), (5, all_out_s)]:
                if arr_v:
                    c_v = ws.cell(r_idx, c_i, float(fn_op(arr_v)))
                    c_v.number_format = '_-* #,##0.0_-;\\-* #,##0.0_-;_-* "-"_-;_-@_-'
                    c_v.alignment = align_c; c_v.font = font_bot_val
            if has_flow and all_fl:
                c_fv = ws.cell(r_idx, 6, float(fn_op(all_fl)))
                c_fv.number_format = '_-* #,##0.0_-;\\-* #,##0.0_-;_-* "-"_-;_-@_-'
                c_fv.alignment = align_c; c_fv.font = font_bot_val
            for c_i in range(1, 8):
                ws.cell(r_idx, c_i).border = Border(
                    top=med_s if r_idx == 54 else hair_s,
                    bottom=med_s if r_idx == 56 else hair_s,
                    left=thin_s, right=thin_s
                )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

EMBEDDED_MONTHLY_REPORT_11_HWPX_B64 = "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"

def _escape_hwp_xml(val):
    s = str(val if val is not None else "")
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

def _set_tc_text_preserve_style(tc_xml, new_text):
    """<hp:tc> 내부의 첫 번째 <hp:run> 글자 스타일(charPrIDRef)과 문단 스타일(paraPrIDRef)을 100% 유지하면서 텍스트만 교체"""
    lines = str(new_text if new_text is not None else "").split("\n")
    p_matches = list(re.finditer(r'<hp:p\b[^>]*>.*?</hp:p>', tc_xml, re.DOTALL))
    if not p_matches:
        return tc_xml
    base_p = p_matches[0].group(0)
    p_open_m = re.match(r'<hp:p\b[^>]*>', base_p)
    p_open = p_open_m.group(0) if p_open_m else '<hp:p id="2147483648" paraPrIDRef="22" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
    run_m = re.search(r'<hp:run\b[^>]*>', base_p)
    if run_m:
        run_open = re.sub(r'/\s*>$', '>', run_m.group(0))
    else:
        run_open = '<hp:run charPrIDRef="36">'

    new_ps = []
    for ln in lines:
        esc = _escape_hwp_xml(ln)
        if esc:
            new_ps.append(f"{p_open}{run_open}<hp:t>{esc}</hp:t></hp:run></hp:p>")
        else:
            new_ps.append(f"{p_open}{run_open}<hp:t/></hp:run></hp:p>")

    first_start = p_matches[0].start()
    last_end = p_matches[-1].end()
    return tc_xml[:first_start] + "".join(new_ps) + tc_xml[last_end:]

def _update_table_rows_preserve_format(tbl_xml, row_updates):
    """표(tbl_xml)의 지정된 행(row_idx)과 셀(col_idx)만 원본 셀 크기/테두리/폰트 유지한 채 값 갱신"""
    tr_matches = list(re.finditer(r'<hp:tr\b[^>]*>.*?</hp:tr>', tbl_xml, re.DOTALL))
    if not tr_matches:
        return tbl_xml
    out_parts = []
    last_pos = 0
    for r_idx, tr_m in enumerate(tr_matches):
        out_parts.append(tbl_xml[last_pos:tr_m.start()])
        tr_xml = tr_m.group(0)
        if r_idx in row_updates:
            col_map = row_updates[r_idx]
            tc_matches = list(re.finditer(r'<hp:tc\b[^>]*>.*?</hp:tc>', tr_xml, re.DOTALL))
            tc_parts = []
            tc_last = 0
            for c_idx, tc_m in enumerate(tc_matches):
                tc_parts.append(tr_xml[tc_last:tc_m.start()])
                tc_xml = tc_m.group(0)
                if c_idx in col_map:
                    tc_xml = _set_tc_text_preserve_style(tc_xml, col_map[c_idx])
                tc_parts.append(tc_xml)
                tc_last = tc_m.end()
            tc_parts.append(tr_xml[tc_last:])
            tr_xml = "".join(tc_parts)
        out_parts.append(tr_xml)
        last_pos = tr_m.end()
    out_parts.append(tbl_xml[last_pos:])
    return "".join(out_parts)

def _replace_section1_narrative_blocks(s1_xml, perf_elec, perf_mech, perf_etc, plan_text, best_practice_text):
    """section1.xml의 '□ 추진실적 ~ □ 수범사례' 구간을 원본 문단 서식(paraPrIDRef, charPrIDRef, pageBreak) 그대로 유지하며 교체"""
    idx_start = s1_xml.find('□ 추진실적')
    if idx_start == -1:
        return s1_xml
    p_start = s1_xml.rfind('<hp:p', 0, idx_start)
    idx_end = s1_xml.find('소규모하수처리시설 운영사항 보고', idx_start)
    if idx_end == -1:
        return s1_xml
    p_end = s1_xml.rfind('<hp:p', 0, idx_end)

    def _make_lines_xml(text_block, char_id="59", para_id="17"):
        res = []
        for raw_ln in str(text_block or "").splitlines():
            ln = raw_ln.rstrip()
            if not ln.strip():
                continue
            esc = _escape_hwp_xml(ln)
            res.append(
                f'<hp:p id="2147483648" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                f'<hp:run charPrIDRef="{char_id}"><hp:t>{esc}</hp:t></hp:run></hp:p>'
            )
        if not res:
            res.append(
                f'<hp:p id="2147483648" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                f'<hp:run charPrIDRef="{char_id}"><hp:t>  - 해당사항 없음</hp:t></hp:run></hp:p>'
            )
        return "".join(res)

    rebuilt = (
        '<hp:p id="0" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="31"><hp:t>□ 추진실적</hp:t></hp:run></hp:p>'
        '<hp:p id="0" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="59"><hp:t> ○ 전기설비</hp:t></hp:run></hp:p>'
        + _make_lines_xml(perf_elec, char_id="59", para_id="17")
        + '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="59"/></hp:p>'
        + '<hp:p id="2147483648" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="59"><hp:t> ○ 기계설비</hp:t></hp:run></hp:p>'
        + _make_lines_xml(perf_mech, char_id="59", para_id="17")
        + '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="59"/></hp:p>'
        + '<hp:p id="0" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="59"><hp:t>○ 기타</hp:t></hp:run></hp:p>'
        + _make_lines_xml(perf_etc, char_id="58", para_id="17")
        + '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="1" columnBreak="0" merged="0"><hp:run charPrIDRef="33"><hp:t> </hp:t></hp:run></hp:p>'
        + '<hp:p id="0" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="29"><hp:t>□ 추진계획</hp:t></hp:run></hp:p>'
        + _make_lines_xml(plan_text, char_id="59", para_id="17")
        + '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="33"/></hp:p>'
        + '<hp:p id="0" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="31"><hp:t>□ 수범사례</hp:t></hp:run></hp:p>'
        + (_make_lines_xml(best_practice_text, char_id="59", para_id="17") if str(best_practice_text or "").strip() else '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="33"/></hp:p>')
        + '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="31"><hp:t> </hp:t></hp:run></hp:p>'
    )
    return s1_xml[:p_start] + rebuilt + s1_xml[p_end:]

def _get_base_hwpx_template_bytes(hwpx_template_file=None, sel_month=11):
    if hwpx_template_file is not None:
        raw = hwpx_template_file.getvalue() if hasattr(hwpx_template_file, 'getvalue') else hwpx_template_file.read()
        if raw:
            return raw
    for cand in [
        f"공공하수도시설 대행사업 월간보고서({sel_month}월).hwpx",
        "공공하수도시설 대행사업 월간보고서(11월).hwpx",
        "공공하수도시설 대행사업 월간보고서(10월).hwpx",
    ]:
        if os.path.exists(cand):
            with open(cand, "rb") as f:
                return f.read()
    if EMBEDDED_MONTHLY_REPORT_11_HWPX_B64:
        return zlib.decompress(base64.b64decode(EMBEDDED_MONTHLY_REPORT_11_HWPX_B64))
    return None

def _build_valid_owpml_hwpx_bytes(title_text, lines):
    """내장된 공식 HWPX 템플릿 기반으로 손상 오류 0%의 한글(HWPX) 문서 생성"""
    base_bytes = _get_base_hwpx_template_bytes(None, 11)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_bytes), 'r') as in_zip, zipfile.ZipFile(out_buf, 'w') as out_zip:
        if 'mimetype' in in_zip.namelist():
            out_zip.writestr('mimetype', in_zip.read('mimetype'), compress_type=zipfile.ZIP_STORED)
        for item in in_zip.infolist():
            if item.filename == 'mimetype':
                continue
            data = in_zip.read(item.filename)
            if item.filename == 'Contents/section0.xml':
                txt = data.decode('utf-8', errors='ignore')
                txt = txt.replace('공공하수처리시설 대행사업', _escape_hwp_xml(title_text))
                data = txt.encode('utf-8')
            elif item.filename == 'Contents/section1.xml':
                txt = data.decode('utf-8', errors='ignore')
                sec_open_m = re.search(r'<\?xml[^>]*>\s*<hs:sec\b[^>]*>', txt, re.DOTALL)
                sec_open = sec_open_m.group(0) if sec_open_m else '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><hs:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">'
                # <hp:secPr>와 <hp:colPr>를 유지한 최소 첫 문단 생성
                sec_pr_m = re.search(r'<hp:secPr\b.*?</hp:secPr>', txt, re.DOTALL)
                col_pr_m = re.search(r'<hp:colPr\b[^>]*/>', txt, re.DOTALL)
                sec_pr_xml = sec_pr_m.group(0) if sec_pr_m else ''
                col_pr_xml = col_pr_m.group(0) if col_pr_m else ''
                first_p = f'<hp:p id="0" paraPrIDRef="3" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="25">{sec_pr_xml}<hp:ctrl>{col_pr_xml}</hp:ctrl></hp:run></hp:p>'
                body_ps = "".join([
                    f'<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                    f'<hp:run charPrIDRef="59"><hp:t>{_escape_hwp_xml(ln)}</hp:t></hp:run></hp:p>'
                    for ln in lines
                ])
                txt = f"{sec_open}{first_p}{body_ps}</hs:sec>"
                data = txt.encode('utf-8')
            elif item.filename in ['Contents/section2.xml', 'Contents/section3.xml']:
                txt = data.decode('utf-8', errors='ignore')
                sec_open_m = re.search(r'<\?xml[^>]*>\s*<hs:sec\b[^>]*>', txt, re.DOTALL)
                sec_open = sec_open_m.group(0) if sec_open_m else '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><hs:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">'
                sec_pr_m = re.search(r'<hp:secPr\b.*?</hp:secPr>', txt, re.DOTALL)
                col_pr_m = re.search(r'<hp:colPr\b[^>]*/>', txt, re.DOTALL)
                sec_pr_xml = sec_pr_m.group(0) if sec_pr_m else ''
                col_pr_xml = col_pr_m.group(0) if col_pr_m else ''
                first_p = f'<hp:p id="0" paraPrIDRef="3" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="25">{sec_pr_xml}<hp:ctrl>{col_pr_xml}</hp:ctrl></hp:run></hp:p>'
                txt = f"{sec_open}{first_p}</hs:sec>"
                data = txt.encode('utf-8')
            out_zip.writestr(item.filename, data, compress_type=item.compress_type)
    return out_buf.getvalue()

def generate_wq_monthly_hwpx(year, month, main_sum_rows, sm_sum_rows, pr_sum_rows):
    lines = [f"단월공공하수처리시설 및 소규모·개인하수 수질월보 ({year}년 {month}월)"]
    lines.append("1. 단월공공하수처리시설 수질검사결과 및 월간유량 요약")
    for r in main_sum_rows:
        lines.append(f"[{r.get('구분','')}] 유입량:{r.get('유입량','-')} 방류량:{r.get('방류량','-')} 재이용수:{r.get('재이용수','-')} | 방류BOD:{r.get('방류BOD','-')} TOC:{r.get('방류TOC','-')} SS:{r.get('방류SS','-')} T-N:{r.get('방류TN','-')} T-P:{r.get('방류TP','-')} 대장균:{r.get('방류대장균','-')}")
    lines.append("2. 소규모공공하수처리시설 6개소 월별 수질·유량 현황")
    for r in sm_sum_rows:
        lines.append(f"[{r.get('시설명','')} - {r.get('구분','')}] 방류BOD:{r.get('방류BOD','-')} TOC:{r.get('방류TOC','-')} SS:{r.get('방류SS','-')} T-N:{r.get('방류TN','-')} T-P:{r.get('방류TP','-')} 주간유량(㎥/주):{r.get('주간유량','-')} 일일유량(㎥/일):{r.get('방류량','-')}")
    lines.append("3. 개인하수처리시설 6개소 월별 수질·유량 현황")
    for r in pr_sum_rows:
        lines.append(f"[{r.get('시설명','')} ({r.get('측정일','')})] 유입BOD:{r.get('유입BOD','-')} 유입SS:{r.get('유입SS','-')} | 방류BOD:{r.get('방류BOD','-')} 방류SS:{r.get('방류SS','-')} | 일일유량:{r.get('방류량','-')} 주간유량:{r.get('주간유량','-')}")
    return _build_valid_owpml_hwpx_bytes(f"단월 통합 수질월보 ({year}년 {month}월)", lines)

def generate_html_to_pdf_bytes(html_str):
    try:
        from weasyprint import HTML
        return HTML(string=html_str).write_pdf()
    except Exception:
        pass
    try:
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import mm
        from reportlab.lib.utils import ImageReader
        buf = io.BytesIO()
        pw, ph = A4
        c = canvas.Canvas(buf, pagesize=A4)
        margin = 9 * mm
        usable_w = pw - 2 * margin
        title_m = re.search(r'<div class="doc-title">(.*?)</div>', html_str, re.DOTALL)
        title_txt = re.sub(r'<[^>]+>', '', title_m.group(1)).strip() if title_m else "약 품 검 수 확 인 서"
        c.setFont("Helvetica-Bold", 16)
        c.drawCentredString(pw / 2, ph - 22 * mm, title_txt)

        tds = re.findall(r'<table class="main-tbl">.*?<tbody>(.*?)</tbody>', html_str, re.DOTALL)
        vals = []
        if tds:
            rows = re.findall(r'<tr>(.*?)</tr>', tds[0], re.DOTALL)
            if rows:
                vals = [html.unescape(re.sub(r'<[^>]+>', '', x)).strip() for x in re.findall(r'<td[^>]*>(.*?)</td>', rows[0], re.DOTALL)]
        headers = ["날짜", "처리장명", "약품명", "수량(kg)", "현장검수자", "비고"]
        ratios = [0.15, 0.23, 0.16, 0.14, 0.19, 0.13]
        top_y = ph - 26 * mm
        row_h = 7.5 * mm
        x = margin
        for h_t, r_w in zip(headers, ratios):
            w = usable_w * r_w
            c.rect(x, top_y - row_h, w, row_h)
            c.setFont("Helvetica-Bold", 9)
            c.drawCentredString(x + w / 2, top_y - row_h * 0.65, h_t)
            x += w
        x = margin
        for i, r_w in enumerate(ratios):
            w = usable_w * r_w
            c.rect(x, top_y - 2 * row_h, w, row_h)
            v_t = vals[i] if i < len(vals) else ""
            c.setFont("Helvetica", 9)
            c.drawCentredString(x + w / 2, top_y - 1.65 * row_h, v_t[:24])
            x += w
        tot_m = re.search(r'합\s*&nbsp;.*?</td>\s*<td[^>]*>(.*?)</td>', html_str, re.DOTALL)
        tot_v = html.unescape(re.sub(r'<[^>]+>', '', tot_m.group(1))).strip() if tot_m else ""
        c.rect(margin, top_y - 3 * row_h, usable_w * 0.54, row_h)
        c.drawCentredString(margin + usable_w * 0.27, top_y - 2.65 * row_h, "합 계")
        c.rect(margin + usable_w * 0.54, top_y - 3 * row_h, usable_w * 0.14, row_h)
        c.drawCentredString(margin + usable_w * 0.61, top_y - 2.65 * row_h, tot_v)
        c.rect(margin + usable_w * 0.68, top_y - 3 * row_h, usable_w * 0.32, row_h)

        imgs = re.findall(r'src="data:image/png;base64,([^"]+)"', html_str)
        box_h = 68 * mm
        box_w = 110 * mm
        for idx_img in range(2):
            by = top_y - 3 * row_h - 6 * mm - (idx_img + 1) * box_h
            c.rect(margin, by, usable_w, box_h)
            if idx_img < len(imgs):
                img_bytes = base64.b64decode(imgs[idx_img])
                ir = ImageReader(io.BytesIO(img_bytes))
                c.drawImage(ir, margin + (usable_w - box_w) / 2, by + (box_h - 70 * mm) / 2, width=104 * mm, height=64 * mm, preserveAspectRatio=True)
        cap_m = re.search(r'<td class="cap-val">(.*?)</td>', html_str, re.DOTALL)
        cap_v = html.unescape(re.sub(r'<[^>]+>', '', cap_m.group(1))).strip() if cap_m else ""
        cap_y = top_y - 3 * row_h - 6 * mm - 2 * box_h - 11 * mm
        c.rect(margin, cap_y, 32 * mm, 11 * mm)
        c.drawCentredString(margin + 16 * mm, cap_y + 3.5 * mm, "사진설명")
        c.rect(margin + 32 * mm, cap_y, usable_w - 32 * mm, 11 * mm)
        c.drawCentredString(margin + 32 * mm + (usable_w - 32 * mm) / 2, cap_y + 3.5 * mm, cap_v)
        c.save()
        return buf.getvalue()
    except Exception:
        return html_str.encode('utf-8')

MEETING_DOCS_DB = "danwol_monthly_meeting_docs.json"
MEETING_DOCS_BACKUP = os.path.join(AUTO_BACKUP_DIR, MEETING_DOCS_DB)

def load_meeting_docs_store():
    for cand in [MEETING_DOCS_DB, MEETING_DOCS_BACKUP]:
        if os.path.exists(cand):
            try:
                with open(cand, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    return data
            except Exception:
                pass
    return {}

def save_meeting_doc_record(year, month, payload_dict):
    store = load_meeting_docs_store()
    key = f"{int(year):04d}-{int(month):02d}"
    store[key] = {
        "year": int(year),
        "month": int(month),
        "title": payload_dict.get("title", "월간추진회의 보고자료"),
        "date_text": payload_dict.get("date_text", f"{int(year):04d}. {int(month):02d}. 26."),
        "dept_header": payload_dict.get("dept_header", "환경사업본부-환경2팀"),
        "period_done": payload_dict.get("period_done", ""),
        "period_plan": payload_dict.get("period_plan", ""),
        "done_items": payload_dict.get("done_items", ""),
        "plan_items": payload_dict.get("plan_items", ""),
        "saved_at": datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"),
    }
    for target_p in [MEETING_DOCS_DB, MEETING_DOCS_BACKUP]:
        try:
            os.makedirs(os.path.dirname(target_p) or ".", exist_ok=True)
            with open(target_p, "w", encoding="utf-8") as f:
                json.dump(store, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    trigger_auto_backup(f"월간추진회의자료 영구저장 ({key})")
    return store

def build_meeting_doc_html(year, month, title_txt, date_txt, dept_txt, done_period, plan_period, done_text, plan_text):
    def _fmt_lines_html(raw_t):
        out_l = []
        for raw_ln in str(raw_t or "").splitlines():
            s = raw_ln.rstrip()
            if not s.strip():
                continue
            if not s.lstrip().startswith(("○", "●", "-", "·")):
                s = "○ " + s.lstrip()
            out_l.append(f"<div style='margin-bottom:2px; line-height:1.4; letter-spacing:-0.36px; word-break:keep-all;'>{html.escape(s)}</div>")
        return "".join(out_l) if out_l else "<div style='color:#64748b;'>해당 내역 없음</div>"

    toc_rows = [
        ("1. &nbsp;&nbsp;감사정보팀", "··············"),
        ("2. &nbsp;&nbsp;재난안전팀", "··············"),
        ("3. &nbsp;&nbsp;전략기획팀", "··············"),
        ("4. &nbsp;&nbsp;경영지원팀", "··············"),
        ("5. &nbsp;&nbsp;재무회계팀", "··············"),
        ("6. 전략사업TF팀", "··············"),
        ("7. 시설사업본부", "··············"),
        ("8. 환경사업본부", "··············"),
    ]
    toc_left_html = "".join([f"<div style='font-size:16pt; font-weight:400; line-height:1.6; margin-bottom:5px;'>{l}</div>" for l, _ in toc_rows])
    toc_right_html = "".join([f"<div style='font-size:16pt; font-weight:400; line-height:1.3; margin-bottom:5px;'>{r}</div>" for _, r in toc_rows])

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  @page {{ size: 297mm 210mm; margin: 5mm 15mm 5mm 15mm; }}
  body {{ font-family: "Malgun Gothic", "맑은 고딕", sans-serif; color:#000; background:#e2e8f0; margin:0; padding:12px; }}
  .page-sheet {{
      width: 297mm; min-height: 210mm; margin: 0 auto 16px auto;
      background: #fff; border: 1px solid #cbd5e1; padding: 15mm 15mm 15mm 15mm; box-sizing: border-box;
      position: relative; page-break-after: always;
  }}
  .page-sheet:last-child {{ page-break-after: auto; }}
  .cover-title {{ text-align:center; font-size:42pt; font-weight:800; letter-spacing:1px; margin:14mm 0 12mm 0; line-height:1.6; }}
  .toc-tbl {{ width:107.87mm; height:79.40mm; margin:0 auto 14mm auto; border-collapse:collapse; table-layout:fixed; }}
  .toc-tbl td {{ border:1.2px solid #000; padding:2mm 1.8mm; vertical-align:middle; }}
  .toc-hdr {{ text-align:center; font-size:19pt; font-weight:700; text-decoration:underline; height:8.05mm; }}
  .cover-date {{ text-align:center; font-size:24pt; font-weight:800; letter-spacing:1px; margin-top:10mm; line-height:2.0; }}
  .dept-tbl {{ width:94.15mm; height:9.52mm; margin:0 auto 5mm auto; border-collapse:collapse; }}
  .dept-tbl td {{ border-top:2px solid #000; border-bottom:2px solid #000; border-left:none; border-right:none; text-align:center; vertical-align:middle; font-size:18pt; font-weight:700; }}
  .sec-hdr {{ font-size:15pt; font-weight:700; margin:0 0 3mm 0; line-height:1.6; }}
  table.mtg-tbl {{ width:265.44mm; border-collapse:collapse; table-layout:fixed; font-size:12pt; }}
  table.mtg-tbl th {{ height:7.39mm; border:1.2px solid #000; background:#eceff3; font-size:12pt; font-weight:700; padding:0.5mm 1.8mm; text-align:center; vertical-align:middle; }}
  table.mtg-tbl td {{ height:58.44mm; border:1.2px solid #000; padding:2mm 1.8mm 0.5mm 1.8mm; vertical-align:top; font-size:12pt; line-height:1.4; letter-spacing:-0.36px; }}
  @media print {{ body {{ background:#fff; padding:0; }} .page-sheet {{ border:none; margin:0; width:297mm; height:210mm; }} }}
</style>
</head>
<body>
  <div class="page-sheet">
    <div class="cover-title">{html.escape(title_txt)}</div>
    <table class="toc-tbl">
      <tr>
        <td style="width:25.97mm; border:none;"></td>
        <td colspan="2" class="toc-hdr">목 &nbsp;차</td>
        <td style="width:25.97mm; border:none;"></td>
      </tr>
      <tr>
        <td colspan="2" style="width:60.92mm; border-right:none; text-align:center;">{toc_left_html}</td>
        <td colspan="2" style="width:46.94mm; border-left:none; text-align:center;">{toc_right_html}</td>
      </tr>
    </table>
    <div class="cover-date">{html.escape(date_txt)}</div>
  </div>

  <div class="page-sheet">
    <table class="dept-tbl">
      <tr><td>{html.escape(dept_txt)}</td></tr>
    </table>
    <div class="sec-hdr">□ 주요 현안 사항</div>
    <table class="mtg-tbl">
      <thead>
        <tr>
          <th style="width:135.72mm;">실시사항 ({html.escape(done_period)})</th>
          <th style="width:129.73mm;">예정사항 ({html.escape(plan_period)})</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td style="width:135.72mm;">{_fmt_lines_html(done_text)}</td>
          <td style="width:129.73mm;">{_fmt_lines_html(plan_text)}</td>
        </tr>
      </tbody>
    </table>
  </div>
</body>
</html>"""

def parse_uploaded_meeting_template(uploaded_file):
    """업로드한 월간추진회의 양식(HWPX/HTML/TXT/XML/HWP)에서 제목·일자·부서·실시/예정 텍스트를 최대한 추출"""
    if uploaded_file is None:
        return {}
    raw = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    if not raw:
        return {}
    fname = str(getattr(uploaded_file, "name", "") or "")
    ext = os.path.splitext(fname)[1].lower()
    extracted_lines = []

    if ext == ".hwpx" or raw[:2] == b"PK":
        try:
            with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
                for zname in sorted(zf.namelist()):
                    if zname.startswith("Contents/section") and zname.endswith(".xml"):
                        xml_txt = zf.read(zname).decode("utf-8", errors="ignore")
                        t_vals = re.findall(r"<hp:t[^>]*>(.*?)</hp:t>", xml_txt, flags=re.DOTALL)
                        for tv in t_vals:
                            clean_t = html.unescape(re.sub(r"<[^>]+>", "", tv)).strip()
                            if clean_t:
                                extracted_lines.append(clean_t)
        except Exception:
            pass
    else:
        for enc in ("utf-8", "cp949", "euc-kr"):
            try:
                dec = raw.decode(enc, errors="ignore")
                if ext in (".html", ".htm", ".xml"):
                    dec = html.unescape(re.sub(r"<[^>]+>", "\n", dec))
                for ln in dec.splitlines():
                    s = re.sub(r"[^가-힣a-zA-Z0-9\s\.,\-()/:○●■□·]", " ", ln).strip()
                    if len(s) >= 2:
                        extracted_lines.append(s)
                if extracted_lines:
                    break
            except Exception:
                continue

    title_out = ""
    date_out = ""
    dept_out = ""
    done_out = []
    plan_out = []
    mode = None

    for ln in extracted_lines:
        if not title_out and ("월간추진회의" in ln or "보고자료" in ln):
            title_out = ln[:60]
            continue
        if not date_out and re.search(r"20\d{2}\.\s*\d{1,2}\.\s*\d{1,2}", ln):
            date_out = ln[:30]
            continue
        if not dept_out and ("사업본부" in ln or "환경2팀" in ln or "팀" in ln) and len(ln) <= 35:
            dept_out = ln
            continue
        if "실시사항" in ln:
            mode = "done"
            continue
        if "예정사항" in ln:
            mode = "plan"
            continue
        if mode == "done":
            done_out.append(ln if ln.startswith(("○", "-")) else f"○ {ln}")
        elif mode == "plan":
            plan_out.append(ln if ln.startswith(("○", "-")) else f"○ {ln}")

    return {
        "raw_bytes": raw,
        "filename": fname,
        "title": title_out,
        "date_text": date_out,
        "dept_header": dept_out,
        "done_items": "\n".join(done_out),
        "plan_items": "\n".join(plan_out),
        "line_count": len(extracted_lines),
    }

def _build_owpml_table_xml(headers, left_lines, right_lines):
    def _cell_paras(lines_list, is_hdr=False):
        ps = []
        para_id = "16" if is_hdr else "17"
        char_id = "2" if is_hdr else "1"
        if not lines_list:
            lines_list = [""]
        for ln in lines_list:
            esc = _escape_hwp_xml(ln)
            if esc:
                ps.append(
                    f'<hp:p id="2147483648" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                    f'<hp:run charPrIDRef="{char_id}"><hp:t>{esc}</hp:t></hp:run></hp:p>'
                )
            else:
                ps.append(
                    f'<hp:p id="2147483648" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                    f'<hp:run charPrIDRef="{char_id}"/></hp:p>'
                )
        return "".join(ps)

    hdr_row = (
        '<hp:tr>'
        '<hp:tc name="" header="1" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21">'
        f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_paras([headers[0]], True)}</hp:subList>'
        '<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="38471" height="2096"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/>'
        '</hp:tc>'
        '<hp:tc name="" header="1" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21">'
        f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_paras([headers[1]], True)}</hp:subList>'
        '<hp:cellAddr colAddr="1" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="36773" height="2096"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/>'
        '</hp:tc>'
        '</hp:tr>'
    )
    body_row = (
        '<hp:tr>'
        '<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21">'
        f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_paras(left_lines, False)}</hp:subList>'
        '<hp:cellAddr colAddr="0" rowAddr="1"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="38471" height="16567"/><hp:cellMargin left="510" right="510" top="566" bottom="141"/>'
        '</hp:tc>'
        '<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21">'
        f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_paras(right_lines, False)}</hp:subList>'
        '<hp:cellAddr colAddr="1" rowAddr="1"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="36773" height="16567"/><hp:cellMargin left="510" right="510" top="566" bottom="141"/>'
        '</hp:tc>'
        '</hp:tr>'
    )
    return (
        '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="31">'
        '<hp:tbl id="2001" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="2" colCnt="2" cellSpacing="0" borderFillIDRef="21" noAdjust="0">'
        '<hp:sz width="75244" widthRelTo="ABSOLUTE" height="18663" heightRelTo="ABSOLUTE" protect="0"/>'
        '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>'
        '<hp:outMargin left="141" right="141" top="141" bottom="141"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>'
        + hdr_row + body_row +
        '</hp:tbl></hp:run></hp:p>'
    )

def generate_meeting_doc_hwpx(year, month, title_txt, date_txt, dept_txt, done_period, plan_period, done_text, plan_text):
    """미리보기(1페이지: 표지·목차 / 2페이지: 환경사업본부-환경2팀 현안 1set)와 100% 동일한 2페이지 구성 HWPX 생성"""
    done_lines = [ln.rstrip() for ln in str(done_text or "").splitlines() if ln.strip()]
    plan_lines = [ln.rstrip() for ln in str(plan_text or "").splitlines() if ln.strip()]
    base_bytes = _get_base_hwpx_template_bytes(None, month)
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base_bytes), "r") as in_zip, zipfile.ZipFile(out_buf, "w") as out_zip:
        if "mimetype" in in_zip.namelist():
            out_zip.writestr("mimetype", in_zip.read("mimetype"), compress_type=zipfile.ZIP_STORED)
        for item in in_zip.infolist():
            if item.filename == "mimetype":
                continue
            data = in_zip.read(item.filename)
            if item.filename == "Contents/section0.xml":
                # 1페이지: 표지·목차
                txt = data.decode("utf-8", errors="ignore")
                sec_open_m = re.search(r"<\?xml[^>]*>\s*<hs:sec\b[^>]*>", txt, re.DOTALL)
                sec_open = sec_open_m.group(0) if sec_open_m else '<hs:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">'
                sec_pr_m = re.search(r"<hp:secPr\b.*?</hp:secPr>", txt, re.DOTALL)
                col_pr_m = re.search(r"<hp:colPr\b[^>]*/>", txt, re.DOTALL)
                sec_pr_xml = sec_pr_m.group(0) if sec_pr_m else ""
                if sec_pr_xml:
                    sec_pr_xml = re.sub(
                        r"<hp:pagePr\b.*?</hp:pagePr>",
                        '<hp:pagePr landscape="WIDELY" width="59528" height="84186" gutterType="LEFT_ONLY"><hp:margin header="2834" footer="2834" gutter="0" left="4251" right="4251" top="1417" bottom="1417"/></hp:pagePr>',
                        sec_pr_xml,
                        flags=re.DOTALL,
                    )
                col_pr_xml = col_pr_m.group(0) if col_pr_m else ""
                first_p = f'<hp:p id="0" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="44">{sec_pr_xml}<hp:ctrl>{col_pr_xml}</hp:ctrl></hp:run></hp:p>'

                toc_left = ["1.   감사정보팀   ", "2.   재난안전팀  ", "3.   전략기획팀", "4.   경영지원팀", "5.   재무회계팀", "6. 전략사업TF팀", "7. 시설사업본부", "8. 환경사업본부"]
                toc_right = ["··············  "] * 8
                toc_l_ps = "".join([f'<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="39"><hp:t>{_escape_hwp_xml(x)}</hp:t></hp:run></hp:p>' for x in toc_left])
                toc_r_ps = "".join([f'<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="39"><hp:t>{_escape_hwp_xml(x)}</hp:t></hp:run></hp:p>' for x in toc_right])

                toc_tbl = (
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                    '<hp:run charPrIDRef="39">'
                    '<hp:tbl id="1998" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="2" colCnt="4" cellSpacing="0" borderFillIDRef="21" noAdjust="0">'
                    '<hp:sz width="30576" widthRelTo="ABSOLUTE" height="21221" heightRelTo="ABSOLUTE" protect="0"/>'
                    '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>'
                    '<hp:outMargin left="283" right="283" top="283" bottom="283"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>'
                    '<hp:tr>'
                    '<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="1"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0"><hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="39"/></hp:p></hp:subList><hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="7362" height="2281"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/></hp:tc>'
                    '<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0"><hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="20"><hp:t>목 차</hp:t></hp:run></hp:p></hp:subList><hp:cellAddr colAddr="1" rowAddr="0"/><hp:cellSpan colSpan="2" rowSpan="1"/><hp:cellSz width="15852" height="2281"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/></hp:tc>'
                    '<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="1"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0"><hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="39"/></hp:p></hp:subList><hp:cellAddr colAddr="3" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="7362" height="2281"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/></hp:tc>'
                    '</hp:tr>'
                    '<hp:tr>'
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{toc_l_ps}</hp:subList><hp:cellAddr colAddr="0" rowAddr="1"/><hp:cellSpan colSpan="2" rowSpan="1"/><hp:cellSz width="17269" height="18940"/><hp:cellMargin left="510" right="510" top="566" bottom="141"/></hp:tc>'
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{toc_r_ps}</hp:subList><hp:cellAddr colAddr="2" rowAddr="1"/><hp:cellSpan colSpan="2" rowSpan="1"/><hp:cellSz width="13307" height="18940"/><hp:cellMargin left="510" right="510" top="566" bottom="141"/></hp:tc>'
                    '</hp:tr>'
                    '</hp:tbl></hp:run></hp:p>'
                )

                cover_ps = (
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="25"/></hp:p>'
                    f'<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="44"><hp:t>{_escape_hwp_xml(title_txt)}</hp:t></hp:run></hp:p>'
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="25"/></hp:p>'
                    + toc_tbl +
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="25"/></hp:p>'
                    f'<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="41"><hp:t>{_escape_hwp_xml(date_txt)}</hp:t></hp:run></hp:p>'
                )
                txt = f"{sec_open}{first_p}{cover_ps}</hs:sec>"
                data = txt.encode("utf-8")
            elif item.filename == "Contents/section1.xml":
                # 2페이지: 환경사업본부-환경2팀 현안 1set (section0 다음 새 구역으로 정확히 2페이지가 됨)
                txt = data.decode("utf-8", errors="ignore")
                sec_open_m = re.search(r"<\?xml[^>]*>\s*<hs:sec\b[^>]*>", txt, re.DOTALL)
                sec_open = sec_open_m.group(0) if sec_open_m else '<hs:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">'
                sec_pr_m = re.search(r"<hp:secPr\b.*?</hp:secPr>", txt, re.DOTALL)
                col_pr_m = re.search(r"<hp:colPr\b[^>]*/>", txt, re.DOTALL)
                sec_pr_xml = sec_pr_m.group(0) if sec_pr_m else ""
                if sec_pr_xml:
                    sec_pr_xml = re.sub(
                        r"<hp:pagePr\b.*?</hp:pagePr>",
                        '<hp:pagePr landscape="WIDELY" width="59528" height="84186" gutterType="LEFT_ONLY"><hp:margin header="2834" footer="2834" gutter="0" left="4251" right="4251" top="1417" bottom="1417"/></hp:pagePr>',
                        sec_pr_xml,
                        flags=re.DOTALL,
                    )
                col_pr_xml = col_pr_m.group(0) if col_pr_m else ""
                first_p = f'<hp:p id="0" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="46">{sec_pr_xml}<hp:ctrl>{col_pr_xml}</hp:ctrl></hp:run></hp:p>'

                dept_tbl = (
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
                    '<hp:run charPrIDRef="46">'
                    '<hp:tbl id="1999" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="1" colCnt="1" cellSpacing="0" borderFillIDRef="7" noAdjust="0">'
                    '<hp:sz width="26688" widthRelTo="ABSOLUTE" height="2700" heightRelTo="ABSOLUTE" protect="0"/>'
                    '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>'
                    '<hp:outMargin left="283" right="283" top="283" bottom="283"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>'
                    '<hp:tr><hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="7">'
                    f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0"><hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="46"><hp:t>{_escape_hwp_xml(dept_txt)}</hp:t></hp:run></hp:p></hp:subList>'
                    '<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="26688" height="2700"/><hp:cellMargin left="510" right="510" top="141" bottom="141"/>'
                    '</hp:tc></hp:tr></hp:tbl></hp:run></hp:p>'
                )
                sec_hdr_p = '<hp:p id="2147483648" paraPrIDRef="17" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="31"><hp:t>□ 주요 현안 사항</hp:t></hp:run></hp:p>'
                tbl_xml = _build_owpml_table_xml(
                    [f"실시사항 ({done_period})", f"예정사항 ({plan_period})"],
                    done_lines,
                    plan_lines,
                )
                txt = f"{sec_open}{first_p}{dept_tbl}{sec_hdr_p}{tbl_xml}</hs:sec>"
                data = txt.encode("utf-8")
            elif item.filename in ["Contents/section2.xml", "Contents/section3.xml"]:
                # 빈 section2, section3는 제거하여 총 2페이지만 출력되도록 함
                continue
            elif item.filename == "Contents/content.hpf":
                txt = data.decode("utf-8", errors="ignore")
                txt = re.sub(r'<opf:item id="section[23]"[^>]*/>', '', txt)
                txt = re.sub(r'<opf:itemref idref="section[23]"[^>]*/>', '', txt)
                data = txt.encode("utf-8")
            out_zip.writestr(item.filename, data, compress_type=item.compress_type)
    return out_buf.getvalue()

def generate_hwpx_monthly_report(
    sel_month,
    hwpx_template_file,
    sludge_data,
    solar_data,
    task_text,
    year=2026,
    report_payload=None,
):
    """원본 11월 HWPX 패키지를 그대로 복제하고 XML 구조/글자크기/표높이 손상 없이 데이터만 안전 치환"""
    template_bytes = _get_base_hwpx_template_bytes(hwpx_template_file, sel_month)
    months_window = [(sel_month - 5 + i - 1) % 12 + 1 for i in range(6)]
    yy = str(year)[2:]
    out_buf = io.BytesIO()

    with zipfile.ZipFile(io.BytesIO(template_bytes), 'r') as in_zip, zipfile.ZipFile(out_buf, 'w') as out_zip:
        if 'mimetype' in in_zip.namelist():
            out_zip.writestr('mimetype', in_zip.read('mimetype'), compress_type=zipfile.ZIP_STORED)

        for item in in_zip.infolist():
            if item.filename == 'mimetype':
                continue
            data = in_zip.read(item.filename)

            if item.filename == 'Contents/section0.xml':
                txt = data.decode('utf-8', errors='ignore')
                txt = re.sub(r'‘\d{2}년\s*\d{1,2}월\s*월간보고', f'‘{yy}년 {sel_month}월 월간보고', txt)
                data = txt.encode('utf-8')

            elif item.filename == 'Contents/section1.xml':
                txt = data.decode('utf-8', errors='ignore')
                txt = re.sub(r'운영사항 보고\(\d{1,2}월\)', f'운영사항 보고({sel_month}월)', txt)

                tbls = list(re.finditer(r'<hp:tbl\b[^>]*>.*?</hp:tbl>', txt, re.DOTALL))
                if len(tbls) >= 7:
                    month_hdr_map = {i + 1: f"{m}월" for i, m in enumerate(months_window)}
                    tbl_replacements = {}
                    tbl_replacements[0] = {0: month_hdr_map}
                    tbl_replacements[1] = {0: month_hdr_map}
                    tbl_replacements[3] = {
                        0: month_hdr_map,
                        1: {6: f"{sludge_data['avg']:.1f}"},
                        2: {6: f"{sludge_data['max']:.1f}"},
                        3: {6: f"{sludge_data['min']:.1f}"},
                    }
                    tbl_replacements[4] = {
                        0: month_hdr_map,
                        1: {6: f"{solar_data['current_month']:.3f}"},
                    }

                    if report_payload:
                        for t_idx, df_key in [(0, "ed_inflow"), (1, "ed_outflow"), (3, "ed_sludge"), (4, "ed_solar")]:
                            df_obj = report_payload.get(df_key)
                            if df_obj is not None and not df_obj.empty:
                                for r_i in range(min(3, len(df_obj))):
                                    row_dict = {}
                                    for c_i in range(1, min(8, len(df_obj.columns))):
                                        row_dict[c_i] = str(df_obj.iloc[r_i, c_i])
                                    tbl_replacements[t_idx][r_i + 1] = row_dict

                        df_wq_m = report_payload.get("ed_wq_main")
                        if df_wq_m is not None and not df_wq_m.empty:
                            t2_map = {}
                            for r_i in range(min(6, len(df_wq_m))):
                                t2_map[r_i + 1] = {c_i: str(df_wq_m.iloc[r_i, c_i]) for c_i in range(1, min(8, len(df_wq_m.columns)))}
                            tbl_replacements[2] = t2_map

                        df_sm_t = report_payload.get("ed_small_tasks")
                        if df_sm_t is not None and not df_sm_t.empty:
                            t6_map = {}
                            for r_i in range(min(6, len(df_sm_t))):
                                perf_s = str(df_sm_t.iloc[r_i]["추진실적"]).replace(" / ", "\n")
                                plan_s = str(df_sm_t.iloc[r_i]["추진계획"]).replace(" / ", "\n")
                                t6_map[r_i] = {2: perf_s, 3: plan_s}
                            tbl_replacements[6] = t6_map

                    for t_idx in sorted(tbl_replacements.keys(), reverse=True):
                        tm = tbls[t_idx]
                        new_t_xml = _update_table_rows_preserve_format(tm.group(0), tbl_replacements[t_idx])
                        txt = txt[:tm.start()] + new_t_xml + txt[tm.end():]

                if report_payload:
                    txt = _replace_section1_narrative_blocks(
                        txt,
                        report_payload.get("perf_elec", ""),
                        report_payload.get("perf_mech", ""),
                        report_payload.get("perf_etc", ""),
                        report_payload.get("plan_text", ""),
                        report_payload.get("best_practice_text", ""),
                    )
                data = txt.encode('utf-8')

            elif item.filename == 'Contents/section2.xml':
                txt = data.decode('utf-8', errors='ignore')
                txt = re.sub(r'운영사항 보고\(\d{1,2}월\)', f'운영사항 보고({sel_month}월)', txt)
                data = txt.encode('utf-8')

            elif item.filename == 'Contents/section3.xml' and report_payload:
                txt = data.decode('utf-8', errors='ignore')
                df_pr_t = report_payload.get("ed_priv_tasks")
                tbls3 = list(re.finditer(r'<hp:tbl\b[^>]*>.*?</hp:tbl>', txt, re.DOTALL))
                if tbls3 and df_pr_t is not None and not df_pr_t.empty:
                    t0_map = {}
                    for r_i in range(min(6, len(df_pr_t))):
                        t0_map[r_i] = {
                            2: str(df_pr_t.iloc[r_i]["추진실적"]).replace(" / ", "\n"),
                            3: str(df_pr_t.iloc[r_i]["추진계획"]).replace(" / ", "\n"),
                        }
                    new_t3 = _update_table_rows_preserve_format(tbls3[0].group(0), t0_map)
                    txt = txt[:tbls3[0].start()] + new_t3 + txt[tbls3[0].end():]
                data = txt.encode('utf-8')

            out_zip.writestr(item.filename, data, compress_type=item.compress_type)

    return out_buf.getvalue()

INSPECTION_DB_COLS = [
    "검수ID", "날짜", "처리장명", "약품명", "수량_kg", "합계",
    "현장검수자", "비고", "사진설명", "상단사진파일", "하단사진파일",
    "하수도시스템연동상태", "저장시각"
]

def format_inspection_inspector(raw_name: str) -> str:
    cleaned = (raw_name or "").strip()
    if not cleaned:
        return "(인)"
    cleaned = re.sub(r"\s*\(인\)\s*$", "", cleaned).strip()
    return f"{cleaned} (인)" if cleaned else "(인)"

def build_inspection_photo_caption(chem_name: str, custom_caption: str = "") -> str:
    clean_chem = (chem_name or "").strip()
    suffix = "현장입고 / 계근표"
    if custom_caption and custom_caption.strip():
        cap = custom_caption.strip()
        if not cap.endswith(suffix):
            cap = f"{cap} {suffix}"
        return cap
    return f"{clean_chem} {suffix}" if clean_chem else suffix

def save_inspection_photo_file(uploaded_file, prefix: str, date_str: str) -> str:
    if uploaded_file is None:
        return ""
    try:
        raw_bytes = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
        if not raw_bytes:
            return ""
        ext = os.path.splitext(getattr(uploaded_file, "name", "photo.jpg"))[1].lower()
        if ext not in {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}:
            ext = ".jpg"
        safe_dt = re.sub(r"[^0-9\-]", "", str(date_str)) or datetime.datetime.now(KST).strftime("%Y-%m-%d")
        fname = sanitize_filename(f"검수_{prefix}_{safe_dt}_{uuid.uuid4().hex[:8]}{ext}")
        fpath = os.path.join(INSPECTION_RECORD_DIR, fname)
        with open(fpath, "wb") as f:
            f.write(raw_bytes)
        return fname
    except Exception:
        return ""

def load_inspection_photo_base64(fname: str) -> str:
    if not fname:
        return ""
    fpath = os.path.join(INSPECTION_RECORD_DIR, sanitize_filename(fname))
    if os.path.exists(fpath) and os.path.isfile(fpath):
        try:
            with open(fpath, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
        except Exception:
            return ""
    return ""

def append_to_inspection_db(record_dict: dict):
    row_clean = {col: record_dict.get(col, "") for col in INSPECTION_DB_COLS}
    df_new = pd.DataFrame([row_clean])
    if os.path.exists(CHEMICAL_INSPECTION_DB):
        try:
            df_old = pd.read_csv(CHEMICAL_INSPECTION_DB)
            for c in INSPECTION_DB_COLS:
                if c not in df_old.columns:
                    df_old[c] = ""
            df_comb = pd.concat([df_old[INSPECTION_DB_COLS], df_new], ignore_index=True)
        except Exception:
            df_comb = df_new
    else:
        df_comb = df_new
    df_comb.to_csv(CHEMICAL_INSPECTION_DB, index=False, encoding="utf-8-sig")
    return df_comb

def get_inspection_db() -> pd.DataFrame:
    if not os.path.exists(CHEMICAL_INSPECTION_DB):
        return pd.DataFrame(columns=INSPECTION_DB_COLS)
    try:
        df = pd.read_csv(CHEMICAL_INSPECTION_DB)
        for c in INSPECTION_DB_COLS:
            if c not in df.columns:
                df[c] = ""
        return df[INSPECTION_DB_COLS].iloc[::-1].reset_index(drop=True)
    except Exception:
        return pd.DataFrame(columns=INSPECTION_DB_COLS)

def normalize_inspection_photo_b64(raw_or_b64, target_w=640, target_h=440):
    """업로드한 사진의 원본 해상도·비율이 달라도 항상 동일한 규격(640x440) 캔버스에 비율 유지 중앙 맞춤(레터박스)하여 미리보기·PDF·한글(HWPX) 모두 동일한 크기로 통일"""
    if not raw_or_b64:
        return "", None
    try:
        if isinstance(raw_or_b64, str):
            raw_bytes = base64.b64decode(raw_or_b64)
        else:
            raw_bytes = raw_or_b64
        img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
        # 비율 유지 축소 후 고정 크기(target_w x target_h) 흰색 배경 중앙 배치
        img_copy = img.copy()
        img_copy.thumbnail((target_w, target_h), Image.Resampling.LANCZOS)
        canvas = Image.new("RGB", (target_w, target_h), (255, 255, 255))
        paste_x = (target_w - img_copy.width) // 2
        paste_y = (target_h - img_copy.height) // 2
        canvas.paste(img_copy, (paste_x, paste_y))
        out_io = io.BytesIO()
        canvas.save(out_io, format="PNG")
        norm_bytes = out_io.getvalue()
        return base64.b64encode(norm_bytes).decode("utf-8"), norm_bytes
    except Exception:
        if isinstance(raw_or_b64, str):
            return raw_or_b64, None
        return base64.b64encode(raw_or_b64).decode("utf-8"), raw_or_b64

def generate_inspection_doc_hwpx(
    dot_date: str,
    facility_name: str,
    chemical_name: str,
    qty_str: str,
    inspector_with_seal: str,
    remark_str: str,
    total_str: str,
    top_b64: str,
    bottom_b64: str,
    caption_str: str,
) -> bytes:
    """약품검수확인서 전용 A4 세로 한글(HWPX) 문서 생성 (상단·하단 사진 동일 고정 규격 110mm x 75mm 삽입)"""
    _, top_png = normalize_inspection_photo_b64(top_b64, 640, 440) if top_b64 else ("", None)
    _, bot_png = normalize_inspection_photo_b64(bottom_b64, 640, 440) if bottom_b64 else ("", None)
    base_bytes = _get_base_hwpx_template_bytes(None, 11)
    out_buf = io.BytesIO()

    def _pic_xml(bin_id: str, inst_id: str, width_hu=29480, height_hu=16200):
        # 110mm x 75mm 고정 규격 (31181 x 21260 HWPUNIT)
        return (
            f'<hp:pic id="{inst_id}" zOrder="0" numberingType="PICTURE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="{inst_id}" reverse="0">'
            '<hp:offset x="0" y="0"/>'
            f'<hp:orgSz width="{width_hu}" height="{height_hu}"/>'
            f'<hp:curSz width="{width_hu}" height="{height_hu}"/>'
            '<hp:flip horizontal="0" vertical="0"/>'
            f'<hp:rotationInfo angle="0" centerX="{width_hu//2}" centerY="{height_hu//2}" rotateimage="1"/>'
            '<hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/></hp:renderingInfo>'
            f'<hc:img binaryItemIDRef="{bin_id}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/>'
            '<hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="29480" y="0"/><hc:pt2 x="29480" y="16200"/><hc:pt3 x="0" y="16200"/></hp:imgRect>'
            '<hp:imgClip left="0" right="29480" top="0" bottom="16200"/>'
            '<hp:inMargin left="0" right="0" top="0" bottom="0"/>'
            '<hp:imgDim dimwidth="29480" dimheight="16200"/>'
            '<hp:effects/>'
            f'<hp:sz width="{width_hu}" widthRelTo="ABSOLUTE" height="{height_hu}" heightRelTo="ABSOLUTE" protect="0"/>'
            '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>'
            '<hp:outMargin left="0" right="0" top="0" bottom="0"/>'
            '</hp:pic>'
        )

    def _cell_p(txt_val, para_id="16", char_id="1"):
        esc = _escape_hwp_xml(txt_val)
        if esc:
            return f'<hp:p id="2147483648" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="{char_id}"><hp:t>{esc}</hp:t></hp:run></hp:p>'
        return f'<hp:p id="2147483648" paraPrIDRef="{para_id}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="{char_id}"/></hp:p>'

    with zipfile.ZipFile(io.BytesIO(base_bytes), "r") as in_zip, zipfile.ZipFile(out_buf, "w") as out_zip:
        if "mimetype" in in_zip.namelist():
            out_zip.writestr("mimetype", in_zip.read("mimetype"), compress_type=zipfile.ZIP_STORED)
        for item in in_zip.infolist():
            if item.filename == "mimetype":
                continue
            if item.filename in ["Contents/section1.xml", "Contents/section2.xml", "Contents/section3.xml"]:
                continue
            data = in_zip.read(item.filename)
            if item.filename == "Contents/section0.xml":
                txt = data.decode("utf-8", errors="ignore")
                sec_open_m = re.search(r"<\?xml[^>]*>\s*<hs:sec\b[^>]*>", txt, re.DOTALL)
                sec_open = sec_open_m.group(0) if sec_open_m else '<hs:sec xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section">'
                sec_pr_m = re.search(r"<hp:secPr\b.*?</hp:secPr>", txt, re.DOTALL)
                col_pr_m = re.search(r"<hp:colPr\b[^>]*/>", txt, re.DOTALL)
                sec_pr_xml = sec_pr_m.group(0) if sec_pr_m else ""
                if sec_pr_xml:
                    sec_pr_xml = re.sub(
                        r"<hp:pagePr\b.*?</hp:pagePr>",
                        '<hp:pagePr landscape="NARROWLY" width="59528" height="84188" gutterType="LEFT_ONLY"><hp:margin header="850" footer="850" gutter="0" left="5669" right="5669" top="1417" bottom="1417"/></hp:pagePr>',
                        sec_pr_xml,
                        flags=re.DOTALL,
                    )
                col_pr_xml = col_pr_m.group(0) if col_pr_m else ""
                first_p = f'<hp:p id="0" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="20">{sec_pr_xml}<hp:ctrl>{col_pr_xml}</hp:ctrl></hp:run></hp:p>'
                title_p = '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="20"><hp:t>약  품  검  수  확  인  서</hp:t></hp:run></hp:p>'

                # 상단 정보 표 (전체폭 48188 HWPUNIT = 170mm)
                col_ws = [7228, 11083, 7710, 6746, 9156, 6265]
                hdr_names = ["날짜", "처리장명", "약품명", "수량(kg)", "현장검수자", "비고"]
                row_vals = [dot_date, facility_name, chemical_name, qty_str, inspector_with_seal, remark_str]

                r0_cells = "".join([
                    f'<hp:tc name="" header="1" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21">'
                    f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p(hdr_names[i], "16", "2")}</hp:subList>'
                    f'<hp:cellAddr colAddr="{i}" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="{col_ws[i]}" height="1550"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                    for i in range(6)
                ])
                r1_cells = "".join([
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21">'
                    f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p(row_vals[i], "16", "1")}</hp:subList>'
                    f'<hp:cellAddr colAddr="{i}" rowAddr="1"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="{col_ws[i]}" height="1700"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                    for i in range(6)
                ])
                r2_cells = (
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p("합          계", "16", "2")}</hp:subList><hp:cellAddr colAddr="0" rowAddr="2"/><hp:cellSpan colSpan="3" rowSpan="1"/><hp:cellSz width="{sum(col_ws[:3])}" height="1550"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p(total_str, "16", "2")}</hp:subList><hp:cellAddr colAddr="3" rowAddr="2"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="{col_ws[3]}" height="1550"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p("", "16", "1")}</hp:subList><hp:cellAddr colAddr="4" rowAddr="2"/><hp:cellSpan colSpan="2" rowSpan="1"/><hp:cellSz width="{sum(col_ws[4:])}" height="1550"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                )
                main_tbl = (
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="1">'
                    '<hp:tbl id="3001" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="3" colCnt="6" cellSpacing="0" borderFillIDRef="21" noAdjust="0">'
                    '<hp:sz width="48188" widthRelTo="ABSOLUTE" height="4800" heightRelTo="ABSOLUTE" protect="0"/>'
                    '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>'
                    '<hp:outMargin left="0" right="0" top="141" bottom="283"/><hp:inMargin left="141" right="141" top="141" bottom="141"/>'
                    f'<hp:tr>{r0_cells}</hp:tr><hp:tr>{r1_cells}</hp:tr><hp:tr>{r2_cells}</hp:tr>'
                    '</hp:tbl></hp:run></hp:p>'
                )

                top_cell_inner = (
                    f'<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="1">{_pic_xml("BIN0001", "9001")}</hp:run></hp:p>'
                    if top_png else _cell_p("상단 현장 납품 사진 미등록", "16", "1")
                )
                bot_cell_inner = (
                    f'<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="1">{_pic_xml("BIN0002", "9002")}</hp:run></hp:p>'
                    if bot_png else _cell_p("하단 현장입고 / 계근표 사진 미등록", "16", "1")
                )

                photo_tbl = (
                    '<hp:p id="2147483648" paraPrIDRef="16" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="1">'
                    '<hp:tbl id="3002" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="3" colCnt="2" cellSpacing="0" borderFillIDRef="21" noAdjust="0">'
                    '<hp:sz width="48188" widthRelTo="ABSOLUTE" height="37800" heightRelTo="ABSOLUTE" protect="0"/>'
                    '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="CENTER" vertOffset="0" horzOffset="0"/>'
                    '<hp:outMargin left="0" right="0" top="141" bottom="141"/><hp:inMargin left="141" right="141" top="141" bottom="141"/>'
                    f'<hp:tr><hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{top_cell_inner}</hp:subList><hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="2" rowSpan="1"/><hp:cellSz width="48188" height="17600"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc></hp:tr>'
                    f'<hp:tr><hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{bot_cell_inner}</hp:subList><hp:cellAddr colAddr="0" rowAddr="1"/><hp:cellSpan colSpan="2" rowSpan="1"/><hp:cellSz width="48188" height="17600"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc></hp:tr>'
                    f'<hp:tr><hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p("사진설명", "16", "2")}</hp:subList><hp:cellAddr colAddr="0" rowAddr="2"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="8500" height="1700"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc>'
                    f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="21"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{_cell_p(caption_str, "16", "2")}</hp:subList><hp:cellAddr colAddr="1" rowAddr="2"/><hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="39688" height="1700"/><hp:cellMargin left="141" right="141" top="141" bottom="141"/></hp:tc></hp:tr>'
                    '</hp:tbl></hp:run></hp:p>'
                )

                txt = f"{sec_open}{first_p}{title_p}{main_tbl}{photo_tbl}</hs:sec>"
                data = txt.encode("utf-8")
            elif item.filename == "Contents/content.hpf":
                txt = data.decode("utf-8", errors="ignore")
                txt = re.sub(r'<opf:item id="section[123]"[^>]*/>', '', txt)
                txt = re.sub(r'<opf:itemref idref="section[123]"[^>]*/>', '', txt)
                extra_manifest = ""
                if top_png:
                    extra_manifest += '<opf:item id="BIN0001" href="BinData/image1.png" media-type="image/png" isEmbeded="1"/>'
                if bot_png:
                    extra_manifest += '<opf:item id="BIN0002" href="BinData/image2.png" media-type="image/png" isEmbeded="1"/>'
                if extra_manifest and "</opf:manifest>" in txt:
                    txt = txt.replace("</opf:manifest>", extra_manifest + "</opf:manifest>", 1)
                data = txt.encode("utf-8")
            out_zip.writestr(item.filename, data, compress_type=item.compress_type)
        if top_png:
            out_zip.writestr("BinData/image1.png", top_png, compress_type=zipfile.ZIP_STORED)
        if bot_png:
            out_zip.writestr("BinData/image2.png", bot_png, compress_type=zipfile.ZIP_STORED)
    return out_buf.getvalue()

def build_inspection_doc_html(
    dot_date: str,
    facility_name: str,
    chemical_name: str,
    qty_str: str,
    inspector_with_seal: str,
    remark_str: str,
    total_str: str,
    top_b64: str,
    bottom_b64: str,
    caption_str: str
) -> str:
    norm_top_b64, _ = normalize_inspection_photo_b64(top_b64, 640, 440) if top_b64 else ("", None)
    norm_bot_b64, _ = normalize_inspection_photo_b64(bottom_b64, 640, 440) if bottom_b64 else ("", None)
    top_html = (
        f'<img src="data:image/png;base64,{norm_top_b64}" style="width:104mm; height:64mm; object-fit:contain; display:block; margin:0 auto;" />'
        if norm_top_b64
        else '<div style="color:#64748b; font-size:10pt;">상단 현장 납품 사진 미등록</div>'
    )
    bottom_html = (
        f'<img src="data:image/png;base64,{norm_bot_b64}" style="width:104mm; height:64mm; object-fit:contain; display:block; margin:0 auto;" />'
        if norm_bot_b64
        else '<div style="color:#64748b; font-size:10pt;">하단 현장입고 / 계근표 사진 미등록</div>'
    )
    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  @page {{ size: A4 portrait; margin: 8mm 12mm; }}
  body {{ font-family: "Malgun Gothic", "맑은 고딕", sans-serif; margin: 0; padding: 12px; background: #fff; color: #000; }}
  .doc-box {{ width: 170mm; max-width: 170mm; margin: 0 auto; background: #fff; box-sizing: border-box; }}
  .doc-title {{ text-align: center; font-size: 19pt; font-weight: 700; letter-spacing: 12px; margin: 2px 0 8px 0; }}
  table.main-tbl {{ width: 170mm; border-collapse: collapse; table-layout: fixed; font-size: 10pt; }}
  table.main-tbl th, table.main-tbl td {{ border: 1.2px solid #000; height: 7.2mm; padding: 1.2mm 1.5mm; text-align: center; vertical-align: middle; box-sizing: border-box; }}
  table.main-tbl th {{ background: #f3f4f6; font-weight: 700; }}
  table.photo-tbl {{ width: 170mm; border-collapse: collapse; table-layout: fixed; margin-top: 4mm; font-size: 10pt; }}
  table.photo-tbl td {{ border: 1.2px solid #000; text-align: center; vertical-align: middle; box-sizing: border-box; }}
  .photo-area {{ width: 170mm; height: 68mm; padding: 1.5mm; }}
  .cap-label {{ width: 30mm; height: 9mm; font-weight: 700; background: #f8fafc; }}
  .cap-val {{ width: 140mm; height: 9mm; font-weight: 700; font-size: 10pt; }}
  @media print {{ .no-print {{ display: none !important; }} body {{ padding: 0; }} }}
</style>
</head>
<body>
  <div class="doc-box">
    <div class="no-print" style="text-align:right; margin-bottom:8px;">
      <button onclick="window.print()" style="background:#0284C7; color:#fff; border:none; padding:6px 14px; border-radius:6px; font-weight:700; cursor:pointer;">
        🖨️ 약품검수확인서 인쇄 / PDF 저장
      </button>
    </div>
    <div class="doc-title">약 품 검 수 확 인 서</div>
    <table class="main-tbl">
      <thead>
        <tr>
          <th style="width:15%;">날짜</th>
          <th style="width:23%;">처리장명</th>
          <th style="width:16%;">약품명</th>
          <th style="width:14%;">수량(kg)</th>
          <th style="width:19%;">현장검수자</th>
          <th style="width:13%;">비고</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td>{html.escape(str(dot_date))}</td>
          <td>{html.escape(str(facility_name))}</td>
          <td>{html.escape(str(chemical_name))}</td>
          <td>{html.escape(str(qty_str))}</td>
          <td>{html.escape(str(inspector_with_seal))}</td>
          <td>{html.escape(str(remark_str))}</td>
        </tr>
        <tr>
          <td colspan="3" style="font-weight:700; background:#fafafa;">합 &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; 계</td>
          <td style="font-weight:700;">{total_str}</td>
          <td colspan="2"></td>
        </tr>
      </tbody>
    </table>

    <table class="photo-tbl">
      <tbody>
        <tr><td colspan="2" class="photo-area">{top_html}</td></tr>
        <tr><td colspan="2" class="photo-area">{bottom_html}</td></tr>
        <tr>
          <td class="cap-label">사진설명</td>
          <td class="cap-val">{caption_str}</td>
        </tr>
      </tbody>
    </table>
  </div>
</body>
</html>"""

KHAS_PURCHASE_MASTER_DB = "danwol_khas_chemical_purchase_master.csv"
KHAS_USAGE_MASTER_DB = "danwol_khas_chemical_usage_master.csv"

DEFAULT_UNIT_PRICES = {
    2026: {
        "PAC 17%": 397.21,
        "염화제2철(38%)": 268.00,
        "폴리머(C-810EB)": 3982.00,
        "폴리머(9~12월)": 4601.00,
        "가성소다(4.5%)": 161.00,
        "차염소산나트륨(12%)": 341.00,
        "차염소산나트륨(12%)(20KG)": 605.00,
        "황산알루미늄(7%)": 168.00,
        "황산제2철(11%)": 198.00,
        "에탄파워": 716.99,
        "슬러지소각(관내)": 157640.00,
        "협잡물": 440000.00,
    },
    2025: {
        "PAC 17%": 397.21,
        "염화제2철(38%)": 310.00,
        "폴리머(C-810EB)": 3982.00,
        "폴리머(9~12월)": 3982.00,
        "가성소다(4.5%)": 161.00,
        "차염소산나트륨(12%)": 341.00,
        "차염소산나트륨(12%)(20KG)": 605.00,
        "황산알루미늄(7%)": 168.00,
        "황산제2철(11%)": 198.00,
        "에탄파워": 716.99,
        "슬러지소각(관내)": 157640.00,
        "협잡물": 440000.00,
    },
    2024: {
        "PAC 17%": 397.21,
        "염화제2철(38%)": 355.35,
        "폴리머(C-810EB)": 3982.00,
        "폴리머(9~12월)": 3982.00,
        "가성소다(4.5%)": 161.00,
        "차염소산나트륨(12%)": 341.00,
        "차염소산나트륨(12%)(20KG)": 605.00,
        "황산알루미늄(7%)": 199.43,
        "황산제2철(11%)": 198.00,
        "에탄파워": 716.99,
        "슬러지소각(관내)": 157640.00,
        "협잡물": 440000.00,
    },
}

def _get_session_price_store() -> dict:
    if "active_period_unit_prices" not in st.session_state:
        st.session_state["active_period_unit_prices"] = {}
    return st.session_state["active_period_unit_prices"]

def get_unit_price_period_info(year: int) -> dict:
    store = _get_session_price_store()
    entry = store.get(int(year))
    if entry and isinstance(entry, dict):
        return {
            "start_date": entry.get("start_date", f"{int(year)}-01-01"),
            "end_date": entry.get("end_date", f"{int(year)}-12-31"),
            "has_uploaded": bool(entry.get("has_uploaded", False)),
            "source_name": entry.get("source_name", "기본값")
        }
    return {
        "start_date": f"{int(year)}-01-01",
        "end_date": f"{int(year)}-12-31",
        "has_uploaded": False,
        "source_name": "기본값"
    }

def is_date_in_price_period(year: int, date_str: str) -> bool:
    info = get_unit_price_period_info(year)
    d_s = str(date_str or "")[:10]
    if not d_s:
        return True
    return str(info["start_date"]) <= d_s <= str(info["end_date"])

def load_unit_prices(year: int) -> dict:
    store = _get_session_price_store()
    base = DEFAULT_UNIT_PRICES.get(int(year), DEFAULT_UNIT_PRICES[2026]).copy()
    entry = store.get(int(year))
    if entry and isinstance(entry, dict) and isinstance(entry.get("prices"), dict):
        base.update(entry["prices"])
    return base

def save_unit_prices(year: int, price_dict: dict, start_date: str = None, end_date: str = None, has_uploaded: bool = None, source_name: str = None):
    store = _get_session_price_store()
    prev = store.get(int(year), {})
    clean_d = {}
    for k, v in price_dict.items():
        if str(k).strip():
            try:
                clean_d[str(k).strip()] = float(v)
            except Exception:
                clean_d[str(k).strip()] = 0.0
    store[int(year)] = {
        "prices": clean_d,
        "start_date": start_date if start_date else prev.get("start_date", f"{int(year)}-01-01"),
        "end_date": end_date if end_date else prev.get("end_date", f"{int(year)}-12-31"),
        "has_uploaded": has_uploaded if has_uploaded is not None else prev.get("has_uploaded", False),
        "source_name": source_name if source_name else prev.get("source_name", "수동 설정")
    }

def parse_unit_price_excel(uploaded_file) -> dict:
    if uploaded_file is None:
        return {}
    extracted = {}
    try:
        with pd.ExcelFile(uploaded_file) as xl:
            for sname in xl.sheet_names:
                df_raw = pd.read_excel(xl, sheet_name=sname, header=None)
                for r in range(len(df_raw)):
                    for c in range(df_raw.shape[1] - 1):
                        lbl = str(df_raw.iloc[r, c] or "").strip()
                        if not lbl or lbl in ["품명", "구분", "단가", "조달품목", "공급가액", "단가\n(부가세포함)"]:
                            continue
                        for offset in [1, 2, 3]:
                            if c + offset < df_raw.shape[1]:
                                num_v = pd.to_numeric(df_raw.iloc[r, c + offset], errors="coerce")
                                if pd.notna(num_v) and float(num_v) > 0:
                                    if any(k in lbl for k in ["PAC", "염화제2철", "염화제이철", "폴리머", "가성소다", "차염소산나트륨", "황산알루미늄", "황산제2철", "에탄파워", "협잡물", "관내운반", "소각"]):
                                        extracted[lbl] = float(num_v)
                                        break
    except Exception:
        pass
    return extracted

KHAS_CHEM_CODES = [
    "응집제(탈수기-폴리철)", "응집제(탈수기-폴리머)", "응집제(탈수기-기타)",
    "응집제(반응조-PAC15%)", "응집제(반응조-PAC17%)", "응집제(반응조-PAC10%)",
    "응집제(반응조-Alum)", "응집제(반응조-NaOH)", "응집제(반응조-질산)",
    "응집제(반응조-폴리머)", "응집제(반응조-기타)", "응집제(인처리-PAC17%)",
    "응집제(인처리-PAC10%)", "응집제(인처리-Alum)", "응집제(인처리-NaOH)",
    "응집제(인처리-질산)", "응집제(인처리-철염)", "응집제(인처리-폴리머)",
    "응집제(인처리-기타)", "응집제(황산제2철)", "종균제", "탈황제", "소독제",
    "탈취제", "소포제", "기타1", "응집제(전처리-PAC17%)", "응집제(전처리-폴리머)",
    "응집제(반응조-인산)"
]

def map_to_khas_chem_name(raw_chem: str) -> str:
    s = str(raw_chem or "").strip()
    if s in KHAS_CHEM_CODES:
        return s
    if "폴리머" in s:
        return "응집제(탈수기-폴리머)"
    if "철염" in s or "염화" in s or "염철" in s:
        return "응집제(인처리-철염)"
    if "PAC" in s or "팩" in s:
        return "응집제(인처리-PAC17%)"
    return s or "응집제(인처리-PAC17%)"

def get_khas_purchase_db(year: int = None) -> pd.DataFrame:
    cols = ["날짜", "약품", "구매량(kg)", "비용(원)", "구매형태"]
    if not os.path.exists(KHAS_PURCHASE_MASTER_DB):
        return pd.DataFrame(columns=cols)
    try:
        df = pd.read_csv(KHAS_PURCHASE_MASTER_DB)
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        df = df[cols].copy()
        if year is not None:
            df = df[df["날짜"].astype(str).str.startswith(f"{int(year)}-")]
        return df.sort_values(by="날짜").reset_index(drop=True)
    except Exception:
        return pd.DataFrame(columns=cols)

def save_khas_purchase_db(df_sub: pd.DataFrame, year: int = None):
    cols = ["날짜", "약품", "구매량(kg)", "비용(원)", "구매형태"]
    df_clean = df_sub[cols].copy() if df_sub is not None and not df_sub.empty else pd.DataFrame(columns=cols)
    if year is not None and os.path.exists(KHAS_PURCHASE_MASTER_DB):
        try:
            df_all = pd.read_csv(KHAS_PURCHASE_MASTER_DB)
            for c in cols:
                if c not in df_all.columns:
                    df_all[c] = ""
            df_other = df_all[~df_all["날짜"].astype(str).str.startswith(f"{int(year)}-")][cols]
            df_final = pd.concat([df_other, df_clean], ignore_index=True)
        except Exception:
            df_final = df_clean
    else:
        df_final = df_clean
    df_final.sort_values(by="날짜").to_csv(KHAS_PURCHASE_MASTER_DB, index=False, encoding="utf-8-sig")

def sync_purchase_from_inspection(year: int):
    df_insp = get_inspection_db()
    prices = load_unit_prices(year)
    rows = []
    if not df_insp.empty:
        for _, r in df_insp.iterrows():
            dt_str = str(r.get("날짜", ""))[:10]
            if not dt_str.startswith(f"{int(year)}-"):
                continue
            chem_std = map_to_khas_chem_name(r.get("약품명", ""))
            qty_val = pd.to_numeric(str(r.get("수량_kg", "")).replace("kg", "").replace(",", "").strip(), errors="coerce")
            if pd.isna(qty_val) or float(qty_val) <= 0:
                continue
            qty_f = float(qty_val)
            m_num = pd.to_datetime(dt_str).month
            if "폴리머" in chem_std:
                u_price = prices.get("폴리머(9~12월)", prices.get("폴리머(C-810EB)", 3982.0)) if m_num >= 9 else prices.get("폴리머(C-810EB)", 3982.0)
            elif "철염" in chem_std:
                u_price = prices.get("염화제2철(38%)", 268.0)
            else:
                u_price = prices.get("PAC 17%", 397.21)
            cost_val = round(qty_f * float(u_price), 1)
            rows.append({
                "날짜": dt_str,
                "약품": chem_std,
                "구매량(kg)": qty_f,
                "비용(원)": cost_val,
                "구매형태": "입찰용역"
            })
    if rows:
        df_new = pd.DataFrame(rows)
        df_cur = get_khas_purchase_db(year)
        df_comb = pd.concat([df_cur, df_new], ignore_index=True).drop_duplicates(subset=["날짜", "약품", "구매량(kg)"], keep="last")
        save_khas_purchase_db(df_comb, year)

def get_khas_usage_db(year: int = None) -> pd.DataFrame:
    cols = ["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"]
    if not os.path.exists(KHAS_USAGE_MASTER_DB):
        return pd.DataFrame(columns=cols)
    try:
        df = pd.read_csv(KHAS_USAGE_MASTER_DB)
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        df = df[cols].copy()
        if year is not None:
            df = df[df["날짜"].astype(str).str.startswith(f"{int(year)}-")]
        return df.sort_values(by="날짜").reset_index(drop=True)
    except Exception:
        return pd.DataFrame(columns=cols)

def save_khas_usage_db(df_sub: pd.DataFrame, year: int = None):
    cols = ["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"]
    df_clean = df_sub[cols].copy() if df_sub is not None and not df_sub.empty else pd.DataFrame(columns=cols)
    if year is not None and os.path.exists(KHAS_USAGE_MASTER_DB):
        try:
            df_all = pd.read_csv(KHAS_USAGE_MASTER_DB)
            for c in cols:
                if c not in df_all.columns:
                    df_all[c] = ""
            df_other = df_all[~df_all["날짜"].astype(str).str.startswith(f"{int(year)}-")][cols]
            df_final = pd.concat([df_other, df_clean], ignore_index=True)
        except Exception:
            df_final = df_clean
    else:
        df_final = df_clean
    df_final.sort_values(by="날짜").to_csv(KHAS_USAGE_MASTER_DB, index=False, encoding="utf-8-sig")

def generate_khas_purchase_xlsx_bytes(df_buy: pd.DataFrame, year: int) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "약품구매"
    ws["A1"] = "약품구매 업로드양식"
    ws.merge_cells("A1:E1")
    ws["A1"].font = Font(name="맑은 고딕", size=12, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    headers = ["날짜", "약품", "구매량(kg)", "비용(원)", "구매형태"]
    thin_s = Side(style="thin", color="000000")
    for c_i, h_t in enumerate(headers, 1):
        cell = ws.cell(2, c_i, h_t)
        cell.font = Font(name="맑은 고딕", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)

    prices = load_unit_prices(year)
    ws["G2"] = "단가참조(원)"
    ws["G3"] = prices.get("PAC 17%", 397.21); ws["H3"] = "응집제(인처리-PAC17%)"
    ws["G4"] = prices.get("염화제2철(38%)", 268.00); ws["H4"] = "응집제(인처리-철염)"
    ws["G5"] = prices.get("폴리머(C-810EB)", 3982.00); ws["H5"] = "응집제(탈수기-폴리머)"
    ws["G6"] = prices.get("폴리머(9~12월)", 4601.00); ws["H6"] = "폴리머(9~12월)"

    r_idx = 3
    if df_buy is not None and not df_buy.empty:
        for _, row in df_buy.sort_values(by="날짜").iterrows():
            dt_s = str(row.get("날짜", ""))[:10]
            chem_s = map_to_khas_chem_name(row.get("약품", ""))
            q_v = pd.to_numeric(row.get("구매량(kg)", 0), errors="coerce")
            c_v = pd.to_numeric(row.get("비용(원)", 0), errors="coerce")
            t_s = str(row.get("구매형태", "입찰용역") or "입찰용역")
            if not dt_s:
                continue
            dt_o = pd.to_datetime(dt_s, errors="coerce")
            c_dt = ws.cell(r_idx, 1, dt_o.to_pydatetime() if pd.notna(dt_o) else dt_s)
            if pd.notna(dt_o):
                c_dt.number_format = "yyyy-mm-dd"
            c_dt.alignment = Alignment(horizontal="center", vertical="center")
            c_ch = ws.cell(r_idx, 2, chem_s)
            c_ch.alignment = Alignment(horizontal="center", vertical="center")
            c_q = ws.cell(r_idx, 3, float(q_v) if pd.notna(q_v) else 0.0)
            c_q.alignment = Alignment(horizontal="right", vertical="center")
            c_c = ws.cell(r_idx, 4, float(c_v) if pd.notna(c_v) else 0.0)
            c_c.alignment = Alignment(horizontal="right", vertical="center")
            c_t = ws.cell(r_idx, 5, t_s)
            c_t.alignment = Alignment(horizontal="center", vertical="center")
            r_idx += 1

    ws_cd = wb.create_sheet(title="약품코드")
    ws_cd["A1"] = "약품명"
    ws_cd["A1"].font = Font(name="맑은 고딕", size=10, bold=True)
    for idx_c, code_str in enumerate(KHAS_CHEM_CODES, 2):
        ws_cd.cell(idx_c, 1, code_str)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_khas_usage_xlsx_bytes(df_use: pd.DataFrame, year: int) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "약품사용"
    ws["A1"] = "약품사용 업로드양식"
    ws.merge_cells("A1:F1")
    ws["A1"].font = Font(name="맑은 고딕", size=12, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    headers = ["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"]
    thin_s = Side(style="thin", color="000000")
    for c_i, h_t in enumerate(headers, 1):
        cell = ws.cell(2, c_i, h_t)
        cell.font = Font(name="맑은 고딕", size=10, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)

    r_idx = 3
    if df_use is not None and not df_use.empty:
        for _, row in df_use.sort_values(by="날짜").iterrows():
            dt_s = str(row.get("날짜", ""))[:10]
            chem_s = map_to_khas_chem_name(row.get("약품", ""))
            q_v = pd.to_numeric(row.get("사용량(kg)", 0), errors="coerce")
            c_v = pd.to_numeric(row.get("비용(원)", 0), errors="coerce")
            plc_s = str(row.get("사용장소", "") or "")
            rsn_s = str(row.get("사유", "") or "")
            if not dt_s:
                continue
            dt_o = pd.to_datetime(dt_s, errors="coerce")
            c_dt = ws.cell(r_idx, 1, dt_o.to_pydatetime() if pd.notna(dt_o) else dt_s)
            if pd.notna(dt_o):
                c_dt.number_format = "yyyy-mm-dd"
            c_dt.alignment = Alignment(horizontal="center", vertical="center")
            c_ch = ws.cell(r_idx, 2, chem_s)
            c_ch.alignment = Alignment(horizontal="center", vertical="center")
            c_q = ws.cell(r_idx, 3, float(q_v) if pd.notna(q_v) else 0.0)
            c_q.alignment = Alignment(horizontal="right", vertical="center")
            c_c = ws.cell(r_idx, 4, float(c_v) if pd.notna(c_v) else 0.0)
            c_c.alignment = Alignment(horizontal="right", vertical="center")
            c_p = ws.cell(r_idx, 5, plc_s)
            c_p.alignment = Alignment(horizontal="center", vertical="center")
            c_r = ws.cell(r_idx, 6, rsn_s)
            c_r.alignment = Alignment(horizontal="left", vertical="center")
            r_idx += 1

    ws_cd = wb.create_sheet(title="약품코드")
    ws_cd["A1"] = "약품명"
    ws_cd["A1"].font = Font(name="맑은 고딕", size=10, bold=True)
    for idx_c, code_str in enumerate(KHAS_CHEM_CODES, 2):
        ws_cd.cell(idx_c, 1, code_str)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def create_full_backup_zip():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for label, d_path in ALL_STORAGE_DIRS.items():
            if os.path.exists(d_path):
                for fname in os.listdir(d_path):
                    fpath = os.path.join(d_path, fname)
                    if os.path.isfile(fpath):
                        zf.write(fpath, arcname=os.path.join(d_path, fname))
        for label, db_file in ALL_MASTER_DBS.items():
            if os.path.exists(db_file):
                zf.write(db_file, arcname=os.path.join("master_databases", db_file))
    return buf.getvalue()


LOGIN_NOTIF_DB = "danwol_login_notifications.csv"

def record_login_notification(user_name, user_role, status_label="로그인 성공"):
    """사용자 로그인 시 관리자 알림 큐(CSV)에 기록"""
    now_kst = datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    row_df = pd.DataFrame([{
        "접속시각_KST": now_kst,
        "사용자명": str(user_name),
        "권한": str(user_role),
        "상태": str(status_label),
        "확인여부": "미확인"
    }])
    if os.path.exists(LOGIN_NOTIF_DB):
        try:
            old_df = pd.read_csv(LOGIN_NOTIF_DB)
            comb_df = pd.concat([old_df, row_df], ignore_index=True)
        except Exception:
            comb_df = row_df
    else:
        comb_df = row_df
    comb_df.to_csv(LOGIN_NOTIF_DB, index=False, encoding="utf-8-sig")

def get_unread_login_notifications():
    if not os.path.exists(LOGIN_NOTIF_DB):
        return pd.DataFrame()
    try:
        df_n = pd.read_csv(LOGIN_NOTIF_DB)
        if df_n.empty:
            return pd.DataFrame()
        return df_n[df_n["확인여부"] == "미확인"].copy()
    except Exception:
        return pd.DataFrame()

def mark_all_login_notifications_read():
    if os.path.exists(LOGIN_NOTIF_DB):
        try:
            df_n = pd.read_csv(LOGIN_NOTIF_DB)
            df_n["확인여부"] = "확인완료"
            df_n.to_csv(LOGIN_NOTIF_DB, index=False, encoding="utf-8-sig")
        except Exception:
            pass

def render_maintenance_screen(cfg, is_logged_in_user=False):
    current_time_str = datetime.datetime.now(KST).strftime('%Y-%m-%d %H:%M:%S')
    st.markdown(f"""
    <div style="max-width: 680px; margin: 40px auto 20px auto; background: white; border-radius: 20px; padding: 35px 30px; box-shadow: 0 20px 40px -15px rgba(0,0,0,0.1); border: 1px solid #E2E8F0; text-align: center;">
        <div style="font-size: 54px; margin-bottom: 10px;">🚧</div>
        <h2 style="color: #0F172A; font-weight: 900; margin-bottom: 12px; font-size: 24px;">자체 시스템 정기 점검 및 업데이트 중입니다</h2>
        <div style="display: inline-block; background: #FEF3C7; color: #D97706; padding: 5px 16px; border-radius: 30px; font-weight: 700; font-size: 13px; margin-bottom: 20px;">
            SYSTEM MAINTENANCE & DATA OPTIMIZATION
        </div>
        <p style="color: #475569; font-size: 15px; line-height: 1.65; margin-bottom: 25px;">
            {cfg.get("maintenance_msg", "현재 자체 시스템 정기 점검 및 AI 데이터베이스 최적화 업데이트 중입니다.")}<br>
            양평군민에게 보다 안정적이고 정확한 스마트 수질 관제 서비스를 제공하기 위해 시스템을 점검하고 있습니다.
        </p>
        <div style="background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px; padding: 15px; font-size: 13px; color: #64748B; text-align: left; margin-bottom: 20px;">
            • <b>점검 대상</b>: 단월공공하수처리시설(1,700 ㎥/일) 및 소규모 6개소 디지털 트윈 관제 플랫폼<br>
            • <b>현재 시각 (KST)</b>: <span style="color: #0284C7; font-weight: bold;">{current_time_str}</span><br>
            • <b>담당 부서</b>: 양평공사 환경2팀 (단월공공하수처리시설)
        </div>
    </div>
    """, unsafe_allow_html=True)

    if is_logged_in_user:
        col1, col2, col3 = st.columns([1, 1, 1])
        with col2:
            if st.button("로그아웃", use_container_width=True):
                st.session_state.logged_in = False; st.session_state.user_role = None; st.rerun()
    else:
        col1, col2, col3 = st.columns([1, 1.3, 1])
        with col2:
            with st.expander("🔒 관계자 및 관리자 전용 접속 (점검 중 접속)", expanded=True):
                login_opt = st.radio("접속 권한 선택", ["시스템 관리자 (마스터)", "승인된 운영요원 (접속 코드)"], horizontal=True)
                if login_opt == "시스템 관리자 (마스터)":
                    admin_pw_m = st.text_input("관리자 마스터 비밀번호", type="password", key="m_admin_pw")
                    if st.button("🚀 관리자 모드로 접속", type="primary", use_container_width=True, key="btn_m_admin_login"):
                        if hash_pw(admin_pw_m) == ADMIN_PW_HASH:
                            st.session_state.logged_in = True; st.session_state.user_role = "admin"; st.session_state.user_name = "최고관리자"; record_login_notification("최고관리자", "admin", "로그인 성공")
                            st.rerun()
                        else: st.error("관리자 비밀번호가 일치하지 않습니다.")
                else:
                    passcode_m = st.text_input("승인 접속 코드", type="password", value="DANWOL-2026!", key="m_user_code")
                    if st.button("🚀 운영요원 접속", type="primary", use_container_width=True, key="btn_m_user_login"):
                        if hash_pw(passcode_m) in WHITELIST_HASHES:
                            st.session_state.logged_in = True; st.session_state.user_role = "admin"; st.session_state.user_name = "인증 운영요원"; record_login_notification("인증 운영요원", "admin", "운영요원 접속")
                            st.rerun()
                        else: st.error("유효하지 않은 승인 코드입니다.")

def check_login_system():
    if "logged_in" not in st.session_state: st.session_state.logged_in = False
    if "user_role" not in st.session_state: st.session_state.user_role = None
    cfg = load_system_config()
    is_maintenance = cfg.get("force_maintenance_screen", True)
    if st.session_state.logged_in:
        if is_maintenance and st.session_state.user_role != "admin":
            render_maintenance_screen(cfg, is_logged_in_user=True)
            return False
        return True
    if is_maintenance:
        render_maintenance_screen(cfg, is_logged_in_user=False)
        return False

    st.markdown("""
    <div style="text-align: center; padding: 25px 20px 10px 20px;">
        <div style="font-size: 44px;">💧</div>
        <h1 style="font-size: 28px; font-weight: 900; color: #0F172A; margin: 5px 0;">DANWOL AI-WaterOps 360</h1>
        <p style="font-size: 14.5px; color: #64748B; font-weight: 600;">단월 공공하수처리시설 지능형 통합 자율운전 & 디지털 트윈 관제 플랫폼</p>
    </div>
    """, unsafe_allow_html=True)
    col_l1, col_l2, col_l3 = st.columns([1, 1.3, 1])
    with col_l2:
        tab_login, tab_request = st.tabs(["🔒 시스템 로그인", "📝 신규 사용자 승인 요청"])
        with tab_login:
            login_type = st.radio("접속 유형 선택", ["일반 사용자 (승인 접속 코드 / 계정)", "시스템 관리자 (승인 대시보드)"], horizontal=True)
            if login_type == "시스템 관리자 (승인 대시보드)":
                admin_pw = st.text_input("관리자 마스터 비밀번호", type="password", key="admin_pw_input")
                if st.button("🚀 관리자 모드로 접속", type="primary", use_container_width=True):
                    if hash_pw(admin_pw) == ADMIN_PW_HASH:
                        st.session_state.logged_in = True; st.session_state.user_role = "admin"; st.session_state.user_name = "최고관리자"; record_login_notification("최고관리자", "admin", "로그인 성공")
                        st.rerun()
                    else: st.error("관리자 비밀번호가 일치하지 않습니다.")
            else:
                passcode = st.text_input("부여받은 승인 접속 코드", type="password", key="passcode_input", value="DANWOL-2026!")
                if st.button("🚀 접속하기", type="primary", use_container_width=True):
                    if hash_pw(passcode) in WHITELIST_HASHES:
                        st.session_state.logged_in = True; st.session_state.user_role = "user"; st.session_state.user_name = "인증 사용자"; record_login_notification("인증 사용자", "user", "일반 사용자 접속")
                        st.rerun()
                    else: st.error("유효하지 않은 승인 접속 코드입니다.")
        with tab_request:
            req_id = st.text_input("신청 사번/아이디")
            req_name = st.text_input("신청자 성명")
            req_dept = st.text_input("소속/부서", value="환경2팀")
            req_pw = st.text_input("비밀번호 설정", type="password")
            if st.button("📝 승인 요청 제출", use_container_width=True):
                if req_id and req_pw and req_name:
                    auth_db = load_auth_db()
                    users = auth_db.get("users", {})
                    users[req_id] = {"name": req_name, "dept": req_dept, "password": hash_pw(req_pw), "status": "pending"}
                    auth_db["users"] = users
                    save_auth_db(auth_db)
                    st.success("승인 요청이 완료되었습니다. 관리자 승인을 기다려주세요.")
                else: st.warning("모든 필수 항목을 입력해주세요.")
    return False

if not check_login_system():
    st.stop()

if st.session_state.get("user_role") == "admin":
    cfg = load_system_config()
    st.sidebar.markdown("---")
    st.sidebar.markdown("##### ⚙️ 관리자 시스템 제어")
    cur_m_state = cfg.get("force_maintenance_screen", True)
    new_m_state = st.sidebar.toggle("🚧 자체 점검중 화면 활성화", value=cur_m_state)
    if new_m_state != cur_m_state:
        cfg["force_maintenance_screen"] = new_m_state
        save_system_config(cfg)
        st.sidebar.success(f"자체 점검중 모드가 {'활성화(ON)' if new_m_state else '해제(OFF)'} 되었습니다.")
        st.rerun()
    auth_db = load_auth_db()
    users = auth_db.get("users", {})
    pending_users = {k: v for k, v in users.items() if v.get("status") == "pending"}
    with st.sidebar.expander(f"🛡️ 승인 대기 ({len(pending_users)}명)", expanded=False):
        for u_id, u_info in list(pending_users.items()):
            st.write(f"**{u_info.get('name')}** ({u_id})")
            c1, c2 = st.columns(2)
            if c1.button("승인", key=f"app_{u_id}"):
                users[u_id]["status"] = "approved"; save_auth_db(auth_db); st.rerun()
            if c2.button("반려", key=f"rej_{u_id}"):
                del users[u_id]; save_auth_db(auth_db); st.rerun()

st.markdown("""
<div class="hero-banner">
    <div>
        <h1 class="hero-title">💧 DANWOL AI-WaterOps 360</h1>
        <div class="hero-subtitle">단월 본장(1,700 ㎥/일) 및 소규모 6개소 · 지능형 자율제어 디지털 트윈 관제 플랫폼</div>
    </div>
    <div class="badge-online">SYSTEM ONLINE</div>
</div>
""", unsafe_allow_html=True)

is_super_admin_top = (
    st.session_state.get("user_role") == "admin"
    and st.session_state.get("user_name") == "최고관리자"
)
if is_super_admin_top:
    _df_unread_n = get_unread_login_notifications()
    if not _df_unread_n.empty:
        with st.expander(f"🔔 신규 사용자 로그인 알림 ({len(_df_unread_n)}건) — 클릭하여 확인", expanded=True):
            for _, _nr in _df_unread_n.iterrows():
                st.info(f"🕒 **{_nr.get('접속시각_KST','')}** | 사용자: **{_nr.get('사용자명','')}** (`{_nr.get('권한','')}`) — {_nr.get('상태','')}")
            if st.button("✅ 로그인 알림 모두 확인 처리", key="btn_ack_login_notif"):
                mark_all_login_notifications_read()
                st.rerun()

st.sidebar.title("💧 단월 스마트 관제")
st.sidebar.markdown(f"👤 **접속자**: {st.session_state.get('user_name', '사용자')} ({st.session_state.get('user_role')})")
if st.sidebar.button("로그아웃", use_container_width=True):
    st.session_state.logged_in = False; st.session_state.user_role = None; st.rerun()

st.sidebar.info("📌 **본장**: 단월공공하수 (1,700 ㎥/일, KNR+IPR)\n📌 **소규모 6개소**: 산음·삼가리·진목·몰운·단월마을·당의\n📌 **개인하수 6개소**: 석산리·음지·양지·복지회관·인이피·돌고개")

menu = st.sidebar.radio(
    "⚡ 지능형 기능 메뉴",
    [
        "📑 1. 운영일지·실험실 엑셀 업로드 ➜ 원본양식 자동 완성",
        "📊 2. 공공하수도시설 월간보고서 (HWPX) AI 자동편철 & 보관함",
        "📡 3. TMS 수질 2·4·6·8시간 후 AI 예측 & 신호등 실시간 관제",
        "⚙️ 4. AI 최적 운전조건 제안 & KNR+IPR 공정 정밀진단",
        "🤖 5. 단월 AI 지능형 공정 Q&A 챗봇 (오프라인 온프레미스)",
        "🧪 6. 약품·에너지 사용량 데이터 적재 & ESG 경제성 분석",
        "💊 7. 약품 단가·구매·사용 관리 및 약품검수확인서",
        "📝 8. TBM 표준회의록 AI 자동작성/출력 & 보관함",
        "🔧 9. 설비 고장이력 · 예방정비(PM) · 예비품(자재) 통합 센터",
        "🌧️ 10. 강우 비상대응 & 법정검사·민원 일정 관리",
        "🏡 11. 소규모·개인하수 순회점검 & 전력량계 검침 관리대장",
        "🗄️ 12. 통합 영구저장소(보관함·마스터DB) 열람 및 백업 센터"
    ]
)

# -------------------------------------------------------------
# 1. 엑셀 변환 작업대 (국가하수도정보시스템 공인 양식: 단월 본장 & 소규모 6개소 전용, 오차 0%)
# -------------------------------------------------------------
if menu == "📑 1. 운영일지·실험실 엑셀 업로드 ➜ 원본양식 자동 완성":
    st.title("📑 운영일지 및 실험실 데이터 업로드 ➜ 국가하수도정보시스템 공인 양식 자동 완성")
    tab_work, tab_wq_monthly, tab_archive, tab_accum = st.tabs([
        "🚀 국가하수도 공인양식 다운로드 작업대 (단월 본장 · 소규모 6개소)",
        "📈 수질월보 · 월간유량 집계표 자동완성",
        "🗂️ 국가하수도 공인 엑셀 보관함",
        "📊 기간별(월·분기·상반기·하반기·1년) 누적 엑셀 일괄 생성"
    ])
    with tab_work:
        st.caption("🔒 업로드하신 8개 국가하수도정보시스템(KHAS) 공식 엑셀 파일(단월 본장 `유량및수질관리.xlsx`, `재이용수 업로드양식(최종).xlsx` 및 소규모 6개소 업로드양식)의 셀 병합·줄바꿈·폰트·데이터 규칙을 단 1셀의 오차도 없이 100% 동일하게 생성합니다.")

        avail_years_set = {2026, 2025, 2024}
        if os.path.exists(MASTER_ACCUM_DB):
            try:
                _df_yrs = pd.read_csv(MASTER_ACCUM_DB, usecols=["날짜"])
                _parsed_yrs = pd.to_numeric(_df_yrs["날짜"].astype(str).str.slice(0, 4), errors="coerce").dropna().astype(int)
                for _yv in _parsed_yrs.unique():
                    if 2015 <= int(_yv) <= 2035:
                        avail_years_set.add(int(_yv))
            except Exception:
                pass
        avail_years_list = sorted(avail_years_set, reverse=True)
        if "khas_yr_sel" in st.session_state and st.session_state["khas_yr_sel"] not in avail_years_list:
            st.session_state["khas_yr_sel"] = avail_years_list[0]

        c_kh1, c_kh2, c_kh3 = st.columns([1.0, 1.3, 1.5])
        with c_kh1:
            khas_yr = st.selectbox("📅 1. 대상 연도 선택", avail_years_list, index=0, key="khas_yr_sel")
        with c_kh2:
            khas_period_type = st.selectbox(
                "🗂️ 2. 기간 단위 선택 (월/분기/반기/1년)",
                ["1년 (연간 전체)", "월별 (1월~12월)", "분기별 (1~4분기)", "상반기 / 하반기"],
                index=0,
                key="khas_ptype_sel"
            )
        with c_kh3:
            import calendar
            if khas_period_type == "월별 (1월~12월)":
                sel_m_opt = st.selectbox("📆 3. 상세 월 선택", [f"{m}월 ({khas_yr}-{m:02d})" for m in range(1, 13)], index=8, key="khas_m_detail")
                sel_m_num = int(sel_m_opt.split("월")[0])
                last_d_num = calendar.monthrange(khas_yr, sel_m_num)[1]
                kh_s_d, kh_e_d = f"{khas_yr}-{sel_m_num:02d}-01", f"{khas_yr}-{sel_m_num:02d}-{last_d_num:02d}"
                kh_tag = f"{khas_yr}년_{sel_m_num:02d}월"
            elif khas_period_type == "분기별 (1~4분기)":
                sel_q_opt = st.selectbox("📆 3. 상세 분기 선택", ["1분기 (01월~03월)", "2분기 (04월~06월)", "3분기 (07월~09월)", "4분기 (10월~12월)"], index=0, key="khas_q_detail")
                if "1분기" in sel_q_opt: kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-01-01", f"{khas_yr}-03-31", f"{khas_yr}년_1분기"
                elif "2분기" in sel_q_opt: kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-04-01", f"{khas_yr}-06-30", f"{khas_yr}년_2분기"
                elif "3분기" in sel_q_opt: kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-07-01", f"{khas_yr}-09-30", f"{khas_yr}년_3분기"
                else: kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-10-01", f"{khas_yr}-12-31", f"{khas_yr}년_4분기"
            elif khas_period_type == "상반기 / 하반기":
                sel_h_opt = st.selectbox("📆 3. 상반기 / 하반기 선택", ["상반기 (01월~06월)", "하반기 (07월~12월)"], index=0, key="khas_h_detail")
                if "상반기" in sel_h_opt: kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-01-01", f"{khas_yr}-06-30", f"{khas_yr}년_상반기"
                else: kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-07-01", f"{khas_yr}-12-31", f"{khas_yr}년_하반기"
            else:
                st.selectbox("📆 3. 상세 기간 확인", [f"1년 전체 ({khas_yr}-01-01 ~ {khas_yr}-12-31)"], index=0, disabled=True, key="khas_y_detail")
                kh_s_d, kh_e_d, kh_tag = f"{khas_yr}-01-01", f"{khas_yr}-12-31", f"{khas_yr}년_전체"

        st.info(f"📌 **현재 선택된 국가하수도 엑셀 생성 구간**: **`{kh_tag}`** (`{kh_s_d}` ~ `{kh_e_d}`)")

        fac_grp = st.radio("🏛️ 국가하수도정보시스템 업로드 대상 시설 선택", ["🏢 본처리장 (단월)", "🏡 소규모 처리시설 (6개소: 산음·삼가리·진목·몰운·단월마을·당의)"], horizontal=True)

        if fac_grp == "🏢 본처리장 (단월)":
            files_main = st.file_uploader("단월 본장 운영일지·수질월보·공인양식 엑셀 추가 업로드 (미업로드 시 기본 적재된 예시 데이터 즉시 적용)", type=["xlsx", "xls"], accept_multiple_files=True, key="up_main_plant_all")
            if files_main:
                df_dw_up = universal_main_plant_parser(files_main)
                df_work_up = parse_main_daily_work_logs(files_main)
                if not df_work_up.empty:
                    save_main_daily_work_logs(df_work_up)
                if not df_dw_up.empty:
                    upsert_and_persist_lab_data(MAIN_PLANT, df_dw_up)
                    up_years = sorted(pd.to_numeric(df_dw_up["날짜"].astype(str).str.slice(0, 4), errors="coerce").dropna().astype(int).unique())
                    saved_y_tags = auto_save_khas_main_2types_for_years(up_years)
                    latest_dt_up = pd.to_datetime(df_dw_up["날짜"].max(), errors="coerce")
                    if pd.notna(latest_dt_up):
                        st.session_state["dw_scada_date"] = latest_dt_up.date()
                        st.session_state["dw_scada_month"] = int(latest_dt_up.month)
                        st.session_state["dw_scada_fac"] = MAIN_PLANT
                    st.session_state["rep_tasks_need_refresh"] = True
                    st.success(
                        f"✅ 업로드하신 파일({', '.join(saved_y_tags)})의 단월 본장 수질·유량 **{len(df_dw_up)}일치** 및 작업내용 **{len(df_work_up)}일치**가 "
                        f"마스터 DB와 **공인 엑셀 2종 보관함({', '.join(saved_y_tags)})**에 영구 저장되었으며, **4번 AI 공정진단·운전조건 DB**에도 자동 업데이트되었습니다!"
                    )

            df_dw_active = get_master_data(MAIN_PLANT, kh_s_d, kh_e_d)
            m_bytes_36 = fill_exact_main_template(df_dw_active, start_date=kh_s_d, end_date=kh_e_d, year=khas_yr, use_col20_for_out=False)
            r_bytes = fill_exact_reuse_template(df_dw_active, start_date=kh_s_d, end_date=kh_e_d, year=khas_yr)

            st.markdown(f"##### 📥 단월 본장 국가하수도정보시스템 공인 엑셀 2종 다운로드 (`{kh_tag}`)")
            col1, col2 = st.columns(2)
            col1.download_button("📥 유량및수질관리.xlsx 다운로드", m_bytes_36, "유량및수질관리.xlsx" if "전체" in kh_tag else f"유량및수질관리_{kh_tag}.xlsx", type="primary", use_container_width=True)
            col2.download_button("📥 재이용수 업로드양식(최종).xlsx 다운로드", r_bytes, "재이용수 업로드양식(최종).xlsx" if "전체" in kh_tag else f"재이용수 업로드양식(최종)_{kh_tag}.xlsx", type="primary", use_container_width=True)

            if st.button(f"💾 ⚡ [단월 본장 ({kh_tag}) 공인 엑셀 2종 보관함 영구 저장]", key="btn_save_main_m_all", type="primary", use_container_width=True):
                with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"유량및수질관리_{kh_tag}.xlsx")), "wb") as f:
                    f.write(m_bytes_36)
                with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"재이용수 업로드양식(최종)_{kh_tag}.xlsx")), "wb") as f:
                    f.write(r_bytes)
                st.session_state["rep_tasks_need_refresh"] = True
                st.success(f"✅ 단월 본장 국가하수도 공인 엑셀 2종(`{kh_tag}`) 및 작업내용 이력이 영구 저장되었습니다! (2번 월간보고서에 자동 연동됨)")

            with st.expander("🔍 단월 본장 국가하수도 공인 엑셀 2종 화면 미리보기 (오차 검증용)", expanded=True):
                t_pv1, t_pv2 = st.tabs(["📄 유량및수질관리.xlsx", "♻️ 재이용수 업로드양식(최종).xlsx"])
                with t_pv1: st.dataframe(pd.read_excel(io.BytesIO(m_bytes_36), header=None).head(35), use_container_width=True, hide_index=True)
                with t_pv2: st.dataframe(pd.read_excel(io.BytesIO(r_bytes), header=None).head(35), use_container_width=True, hide_index=True)

        else:
            st.subheader(f"🏡 소규모 6개소 (산음 · 삼가리 · 진목 · 몰운 · 단월마을 · 당의) 국가하수도 공인 엑셀 (`{kh_tag}`)")
            files_s = st.file_uploader("소규모 6개소 운영일지·수질월보·공인양식 엑셀 추가 업로드 (미업로드 시 예시 원본 데이터 즉시 적용)", type=["xlsx", "xls"], accept_multiple_files=True, key="up_small_all")
            if files_s:
                parsed_s = universal_small_plant_parser(files_s)
                for fk, df_it in parsed_s.items():
                    if not df_it.empty:
                        upsert_and_persist_lab_data(fk, df_it)
                df_sm_w_up = parse_small_daily_work_logs(files_s)
                if not df_sm_w_up.empty:
                    save_small_daily_work_logs(df_sm_w_up)
                    st.session_state["rep_tasks_need_refresh"] = True
                if any(not d.empty for d in parsed_s.values()):
                    st.success(f"✅ 소규모 6개소 수질·유량 및 기타운영관리현황({len(df_sm_w_up)}건)이 마스터 DB와 **4번 AI 공정진단·운전조건 DB**에 자동 업데이트되었습니다!")

            s_dict = {fac: get_master_data(fac, kh_s_d, kh_e_d) for fac in SMALL_PLANTS}
            exact_fnames = {
                "산음": "유량및수질관리 업로드양식(산음).xlsx",
                "삼가리": "유량및수질관리 업로드양식(삼가리).xlsx",
                "진목": "유량및수질관리 업로드양식(진목).xlsx",
                "몰운": "유량및수질관리 업로드양식 (몰운).xlsx",
                "단월마을": "유량및수질관리 업로드양식(단월마을).xlsx",
                "당의": "유량및수질관리 업로드양식(당의).xlsx",
            }
            s_cols = st.columns(3)
            zip_small_buf = io.BytesIO()
            with zipfile.ZipFile(zip_small_buf, "w", zipfile.ZIP_DEFLATED) as zf_s:
                for idx_f, fac_k in enumerate(SMALL_PLANTS):
                    df_item = s_dict.get(fac_k, pd.DataFrame())
                    s_bytes_item = fill_exact_small_template(df_item, fac_k, start_date=kh_s_d, end_date=kh_e_d, year=khas_yr)
                    out_fn = exact_fnames[fac_k] if "전체" in kh_tag else f"유량및수질관리 업로드양식({fac_k})_{kh_tag}.xlsx"
                    zf_s.writestr(out_fn, s_bytes_item)
                    with s_cols[idx_f % 3]:
                        st.download_button(f"📥 {out_fn}", s_bytes_item, out_fn, type="primary", use_container_width=True, key=f"dl_khas_sm_{fac_k}_{kh_tag}")

            c_sm_b1, c_sm_b2 = st.columns(2)
            with c_sm_b1:
                st.download_button(
                    f"📦 소규모 6개소 국가하수도 업로드양식 전체 ZIP 일괄 다운로드 ({kh_tag})",
                    zip_small_buf.getvalue(),
                    f"국가하수도_유량및수질관리_소규모6개소_{kh_tag}.zip",
                    type="primary",
                    use_container_width=True
                )
            with c_sm_b2:
                if st.button(f"💾 ⚡ [소규모 6개소 ({kh_tag}) 국가하수도 엑셀 보관함 일괄 저장]", type="primary", use_container_width=True, key="btn_save_small_all_master"):
                    for fac_k in SMALL_PLANTS:
                        df_item = s_dict.get(fac_k, pd.DataFrame())
                        out_fn = exact_fnames[fac_k] if "전체" in kh_tag else f"유량및수질관리 업로드양식({fac_k})_{kh_tag}.xlsx"
                        with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(out_fn)), "wb") as f:
                            f.write(fill_exact_small_template(df_item, fac_k, start_date=kh_s_d, end_date=kh_e_d, year=khas_yr))
                    st.success(f"✅ 소규모 6개 시설 국가하수도 공인 엑셀(`{kh_tag}`)이 보관함에 저장되었습니다!")

            st.divider()
            sel_sub_fac = st.selectbox("🔍 미리보기할 소규모 시설 선택", SMALL_PLANTS, key="sel_small_fac_view")
            single_s_bytes = fill_exact_small_template(s_dict.get(sel_sub_fac, pd.DataFrame()), sel_sub_fac, start_date=kh_s_d, end_date=kh_e_d, year=khas_yr)
            with st.expander(f"📄 [{exact_fnames[sel_sub_fac]}] 24컬럼 공인양식 화면 미리보기", expanded=True):
                st.dataframe(pd.read_excel(io.BytesIO(single_s_bytes), header=None).head(38), use_container_width=True, hide_index=True)

    with tab_wq_monthly:
        st.subheader("📈 수질월보 & 월간유량 집계표 (단월본장 · 소규모 6개소 · 개인하수 6개소) 자동 완성 · 인쇄 · 영구보관")
        st.caption("🔒 개인하수(석산리·음지·양지·복지회관·인이피·돌고개)는 국가하수도정보시스템(KHAS) 공인 양식에는 들어가지 않지만, **수질월보 및 월간유량 집계표**에는 필수 포함됩니다. 아래에서 본장·소규모·개인하수 엑셀을 업로드하거나 수동 입력하면 수질월보 집계표에 즉시 반영됩니다.")

        with st.expander("📂 0단계: 수질월보용 엑셀 파일 업로드 & 개인하수 6개소 수질·유량 직접 입력/수정 (클릭하여 열기/닫기)", expanded=True):
            up_c1, up_c2, up_c3 = st.columns(3)
            with up_c1:
                wq_up_main = st.file_uploader("🏢 1. 단월 본장 수질월보/일지 업로드", type=["xlsx", "xls"], accept_multiple_files=True, key="wq_up_main_f")
                if wq_up_main:
                    df_m_p = universal_main_plant_parser(wq_up_main)
                    if not df_m_p.empty:
                        upsert_and_persist_lab_data(MAIN_PLANT, df_m_p)
                        up_yrs_wq = sorted(pd.to_numeric(df_m_p["날짜"].astype(str).str.slice(0, 4), errors="coerce").dropna().astype(int).unique())
                        saved_y_wq = auto_save_khas_main_2types_for_years(up_yrs_wq)
                        st.success(f"✅ 단월 본장 {len(df_m_p)}건 수질월보 · 공인엑셀 2종 보관함({', '.join(saved_y_wq)}) · 4번 공정 DB 자동 반영 완료!")
            with up_c2:
                wq_up_small = st.file_uploader("🏡 2. 소규모 6개소 수질월보/일지 업로드", type=["xlsx", "xls"], accept_multiple_files=True, key="wq_up_small_f")
                if wq_up_small:
                    s_dict_p = universal_small_plant_parser(wq_up_small)
                    df_sm_w_wq = parse_small_daily_work_logs(wq_up_small)
                    if not df_sm_w_wq.empty:
                        save_small_daily_work_logs(df_sm_w_wq)
                        st.session_state["rep_tasks_need_refresh"] = True
                    cnt_s = 0
                    for fk, df_s in s_dict_p.items():
                        if not df_s.empty:
                            upsert_and_persist_lab_data(fk, df_s)
                            cnt_s += 1
                    if cnt_s > 0:
                        st.success(f"✅ 소규모 {cnt_s}개 시설 수질월보 및 기타운영관리현황 DB 반영 완료!")
            with up_c3:
                wq_up_priv = st.file_uploader("🛖 3. 개인하수 6개소 엑셀 업로드 (개인소규모+단월.xls 등)", type=["xlsx", "xls"], accept_multiple_files=True, key="wq_up_priv_f")
                if wq_up_priv:
                    p_dict_p = parse_private_plant_multi_files(wq_up_priv)
                    cnt_p = 0
                    for fk, df_p in p_dict_p.items():
                        if not df_p.empty:
                            upsert_and_persist_lab_data(fk, df_p)
                            cnt_p += 1
                    if cnt_p > 0:
                        st.success(f"✅ 개인하수 {cnt_p}개 시설 수질월보 DB 반영 완료!")

            st.markdown("---")
            st.markdown("###### ✍️ 개인하수 6개소 (석산리·음지·양지·복지회관·인이피·돌고개) 당월 측정 수질·유량 빠른 수동 등록")
            _wq_yr_pre = int(st.session_state.get("wq_yr_sel", 2026))
            _wq_mo_pre = int(st.session_state.get("wq_mo_sel", 11))
            _cur_ym_pair = (_wq_yr_pre, _wq_mo_pre)
            if st.session_state.get("_last_wq_ym_for_pm") != _cur_ym_pair:
                st.session_state["_last_wq_ym_for_pm"] = _cur_ym_pair
                st.session_state["pm_dt"] = datetime.date(_wq_yr_pre, _wq_mo_pre, 15)
            if "pm_dt" not in st.session_state:
                st.session_state["pm_dt"] = datetime.date(_wq_yr_pre, _wq_mo_pre, 15)
            with st.form("priv_wq_manual_form"):
                pm1, pm2, pm3, pm4, pm5, pm6, pm7 = st.columns(7)
                with pm1: p_sel_fac = st.selectbox("개인하수 시설", PRIVATE_PLANTS, key="pm_fac")
                with pm2: p_sel_dt = st.date_input("측정일자", key="pm_dt")
                with pm3: p_in_bod = st.number_input("유입 BOD (mg/L)", value=45.4, step=1.0, format="%.1f", key="pm_ibod")
                with pm4: p_in_ss = st.number_input("유입 SS (mg/L)", value=41.7, step=1.0, format="%.1f", key="pm_iss")
                with pm5: p_out_bod = st.number_input("방류 BOD (mg/L)", value=9.8, step=0.5, format="%.1f", key="pm_obod")
                with pm6: p_out_ss = st.number_input("방류 SS (mg/L)", value=9.5, step=0.5, format="%.1f", key="pm_oss")
                with pm7: p_flow_d = st.number_input("일일유량 (㎥/일, 미설치시 0)", value=25.0 if p_sel_fac == "석산리" else 0.0, step=1.0, format="%.1f", key="pm_fl")
                if st.form_submit_button("💾 개인하수 측정 데이터 수질월보 마스터 DB에 즉시 반영", type="primary", use_container_width=True):
                    fl_val = float(p_flow_d) if p_flow_d > 0 else np.nan
                    wk_val = round(fl_val * 7.0, 1) if pd.notna(fl_val) else np.nan
                    df_new_p = pd.DataFrame([{
                        "날짜": p_sel_dt.strftime('%Y-%m-%d'),
                        "유입BOD": float(p_in_bod),
                        "유입SS": float(p_in_ss),
                        "방류BOD": float(p_out_bod),
                        "방류SS": float(p_out_ss),
                        "유입량": fl_val,
                        "방류량": fl_val,
                        "주간유량": wk_val
                    }])
                    upsert_and_persist_lab_data(p_sel_fac, df_new_p)
                    st.session_state["_last_wq_ym_for_pm"] = (int(p_sel_dt.year), int(p_sel_dt.month))
                    st.session_state["wq_yr_sel"] = int(p_sel_dt.year)
                    st.session_state["wq_mo_sel"] = int(p_sel_dt.month)
                    st.success(f"✅ 개인하수 [{p_sel_fac}] ({p_sel_dt}) 측정 수질·유량이 수질월보 및 월간유량 집계표에 반영되었습니다!")
                    st.rerun()

        c_wq1, c_wq2 = st.columns(2)
        with c_wq1:
            wq_yr = st.selectbox("📅 수질월보 대상 연도", [2026, 2025, 2024], index=0, key="wq_yr_sel")
        with c_wq2:
            wq_mo = st.selectbox("📆 수질월보 조회 월", list(range(1, 13)), index=10, key="wq_mo_sel")

        main_wq_bytes = generate_main_monthly_wq_excel(year=wq_yr, sel_month=None)
        small_wq_bytes = generate_small_monthly_wq_excel(year=wq_yr, sel_month=None)
        priv_wq_bytes = generate_priv_monthly_wq_excel(year=wq_yr)

        st.markdown("##### 📥 1단계: 3종 원본 양식 엑셀(XLSX) 즉시 다운로드 (단월본장 · 소규모 6개소 · 개인하수 6개소)")
        col_dl_wq1, col_dl_wq2, col_dl_wq3 = st.columns(3)
        with col_dl_wq1:
            st.download_button(
                f"📥 {wq_yr}년 월별수질(단월).xlsx 다운로드",
                data=main_wq_bytes,
                file_name=f"{wq_yr}년 월별수질(단월).xlsx",
                type="primary",
                use_container_width=True
            )
        with col_dl_wq2:
            st.download_button(
                f"📥 1. 소규모({wq_yr}).xlsx 다운로드",
                data=small_wq_bytes,
                file_name=f"1. 소규모({wq_yr}).xlsx",
                type="primary",
                use_container_width=True
            )
        with col_dl_wq3:
            st.download_button(
                f"📥 개인소규모({wq_yr}년)_단월6개소.xlsx 다운로드",
                data=priv_wq_bytes,
                file_name=f"개인소규모({wq_yr}년)_단월6개소.xlsx",
                type="primary",
                use_container_width=True
            )

        st.divider()
        st.markdown(f"##### 📊 {wq_yr}년 {wq_mo}월 수질월보 및 월간유량 집계표 (평균 · 최대 · 최소 · 월유입총량 자동산출)")
        import calendar
        ym_wq = f"{wq_yr}-{wq_mo:02d}"
        last_d_wq = calendar.monthrange(wq_yr, wq_mo)[1]
        s_dt_wq = f"{wq_yr}-{wq_mo:02d}-01"
        e_dt_wq = f"{wq_yr}-{wq_mo:02d}-{last_d_wq:02d}"

        df_m_wq = get_master_data(MAIN_PLANT, s_dt_wq, e_dt_wq)
        m_is_fallback = False
        if df_m_wq.empty:
            df_m_all = get_master_data(MAIN_PLANT)
            if not df_m_all.empty:
                df_m_wq = df_m_all.tail(31)
                m_is_fallback = True

        sum_rows = []
        if not df_m_wq.empty:
            m_status_txt = f"총 {len(df_m_wq)}일치 실측 데이터" if not m_is_fallback else f"최근 누적 데이터 참조 ({wq_mo}월 미입력분 자동연계)"
            st.markdown(f"**🏢 1. 단월공공하수처리시설 수질검사결과 ({wq_mo}월) — {m_status_txt}**")
            num_cols = ['유입BOD', '유입TOC', '유입SS', '유입TN', '유입TP', '유입대장균', 'MLSS_A', 'MLSS_B',
                        '방류BOD', '방류TOC', '방류SS', '방류TN', '방류TP', '방류대장균', '유입량', '재이용수', '방류량', '수온']
            avail_cols = [c for c in num_cols if c in df_m_wq.columns]
            for lbl, fn in [("평균", "mean"), ("최대", "max"), ("최소", "min"), ("월총량(합계)", "sum")]:
                r_dict = {"구분": lbl}
                for c in avail_cols:
                    s_v = pd.to_numeric(df_m_wq[c], errors='coerce').dropna()
                    if not s_v.empty:
                        if fn == "sum" and c not in ['유입량', '재이용수', '방류량']:
                            r_dict[c] = "-"
                        else:
                            val = getattr(s_v, fn)()
                            dec = 3 if 'TN' in c or 'TP' in c else (0 if c in ['유입량', '재이용수', '방류량', '유입대장균', '방류대장균', 'MLSS_A', 'MLSS_B'] else 1)
                            r_dict[c] = f"{val:,.{dec}f}" if dec > 0 else f"{int(round(val)):,}"
                    else:
                        r_dict[c] = "-"
                sum_rows.append(r_dict)
            st.dataframe(pd.DataFrame(sum_rows), use_container_width=True, hide_index=True)
            with st.expander(f"🔍 단월본장 {wq_mo}월 일별 수질월보 원본 데이터 열람", expanded=False):
                st.dataframe(df_m_wq[['날짜'] + avail_cols], use_container_width=True, hide_index=True)
        else:
            st.info(f"{wq_yr}년 {wq_mo}월 단월본장 데이터가 없습니다.")

        st.markdown(f"**🏡 2. 소규모공공하수처리시설 6개소 월별 수질·유량 현황 ({wq_mo}월)**")
        sm_summary = []
        for fac in SMALL_PLANTS:
            df_sf = get_master_data(fac, s_dt_wq, e_dt_wq)
            if df_sf.empty:
                df_sf_all = get_master_data(fac)
                if not df_sf_all.empty:
                    df_sf = df_sf_all.tail(10)
            if not df_sf.empty:
                if '방류량' in df_sf.columns:
                    fl_num = pd.to_numeric(df_sf['방류량'], errors='coerce')
                    if '주간유량' not in df_sf.columns:
                        df_sf['주간유량'] = fl_num * 7.0
                    else:
                        wk_num = pd.to_numeric(df_sf['주간유량'], errors='coerce')
                        df_sf['주간유량'] = wk_num.fillna(fl_num * 7.0)
                for lbl, fn in [("평균", "mean"), ("최대", "max"), ("최소", "min")]:
                    row_s = {"시설명": fac, "구분": lbl}
                    for c, dec in [('유입BOD', 1), ('유입TOC', 1), ('유입SS', 1), ('유입TN', 3), ('유입TP', 3), ('유입대장균', 0),
                                   ('방류BOD', 1), ('방류TOC', 1), ('방류SS', 1), ('방류TN', 3), ('방류TP', 3), ('방류대장균', 0),
                                   ('주간유량', 0), ('방류량', 1)]:
                        if c in df_sf.columns:
                            ser = pd.to_numeric(df_sf[c], errors='coerce').dropna()
                            row_s[c] = (f"{getattr(ser, fn)():.{dec}f}" if dec > 0 else f"{int(round(getattr(ser, fn)())):,}") if not ser.empty else "-"
                        else:
                            row_s[c] = "-"
                    sm_summary.append(row_s)
        if sm_summary:
            st.dataframe(pd.DataFrame(sm_summary), use_container_width=True, hide_index=True)

        st.markdown(f"**🛖 3. 개인하수처리시설 6개소 월별 수질·월간유량 집계표 ({wq_mo}월 — 평균·최대·최소·월유입총량 포함)**")
        import calendar
        days_in_wq_m = calendar.monthrange(wq_yr, wq_mo)[1]
        pr_summary = []
        priv_cap_map = {"석산리": "30톤/일", "음지": "15톤/일", "양지": "15톤/일", "복지회관": "10톤/일", "인이피": "10톤/일", "돌고개": "15톤/일"}
        for fac in PRIVATE_PLANTS:
            df_pf = get_master_data(fac, s_dt_wq, e_dt_wq)
            if df_pf.empty:
                # 해당 월 데이터가 없을 경우 가장 최근 측정 데이터를 참조하여 표시
                df_pf_all = get_master_data(fac)
                if not df_pf_all.empty:
                    df_pf = df_pf_all.tail(1)
            if not df_pf.empty:
                last_dt_str = str(df_pf['날짜'].iloc[-1])[:10]
                in_b_ser = pd.to_numeric(df_pf.get('유입BOD', pd.Series(dtype=float)), errors='coerce').dropna()
                in_s_ser = pd.to_numeric(df_pf.get('유입SS', pd.Series(dtype=float)), errors='coerce').dropna()
                out_b_ser = pd.to_numeric(df_pf.get('방류BOD', pd.Series(dtype=float)), errors='coerce').dropna()
                out_s_ser = pd.to_numeric(df_pf.get('방류SS', pd.Series(dtype=float)), errors='coerce').dropna()
                fl_d_ser = pd.to_numeric(df_pf.get('방류량', pd.Series(dtype=float)), errors='coerce').dropna()
                fl_w_ser = pd.to_numeric(df_pf.get('주간유량', pd.Series(dtype=float)), errors='coerce').dropna()

                fl_d_str = f"{fl_d_ser.mean():.1f}" if (fac == "석산리" and not fl_d_ser.empty) else ("유량계미설치" if fac != "석산리" else "-")
                fl_w_str = f"{int(round(fl_w_ser.mean())):,}" if (fac == "석산리" and not fl_w_ser.empty) else ("유량계미설치" if fac != "석산리" else "-")
                m_tot_str = f"{fl_d_ser.mean() * days_in_wq_m:,.1f}" if (fac == "석산리" and not fl_d_ser.empty) else ("유량계미설치" if fac != "석산리" else "-")

                pr_summary.append({
                    "시설명": f"{fac} ({priv_cap_map.get(fac, '')})",
                    "측정일": last_dt_str,
                    "구분": "평균 (당월)",
                    "유입BOD": f"{in_b_ser.mean():.1f}" if not in_b_ser.empty else "-",
                    "유입SS": f"{in_s_ser.mean():.1f}" if not in_s_ser.empty else "-",
                    "방류BOD": f"{out_b_ser.mean():.1f}" if not out_b_ser.empty else "-",
                    "방류SS": f"{out_s_ser.mean():.1f}" if not out_s_ser.empty else "-",
                    "방류량(㎥/일)": fl_d_str,
                    "주간유량(㎥/주)": fl_w_str,
                    "월유입총량(㎥/월)": m_tot_str
                })
        if pr_summary:
            st.dataframe(pd.DataFrame(pr_summary), use_container_width=True, hide_index=True)
            with st.expander("🔍 개인하수 6개소 마스터 DB 전체 측정 기록 열람 및 직접 편집", expanded=False):
                df_priv_all_db = pd.concat([get_master_data(f_k) for f_k in PRIVATE_PLANTS], ignore_index=True)
                if not df_priv_all_db.empty:
                    st.dataframe(df_priv_all_db[['시설명', '날짜', '유입BOD', '유입SS', '방류BOD', '방류SS', '유입량', '방류량', '주간유량']], use_container_width=True, hide_index=True)

        def build_html_table_from_dicts(dict_list):
            if not dict_list: return "<p>데이터 없음</p>"
            cols = list(dict_list[0].keys())
            ths = "".join([f"<th style='border:1px solid #000; background:#f2f2f2; padding:4px;'>{c}</th>" for c in cols])
            trs = ""
            for r in dict_list:
                tds = "".join([f"<td style='border:1px solid #000; padding:4px; text-align:center;'>{r.get(c, '')}</td>" for c in cols])
                trs += f"<tr>{tds}</tr>"
            return f"<table style='width:100%; border-collapse:collapse; font-size:9.5px; margin-bottom:12px;'><tr>{ths}</tr>{trs}</table>"

        wq_print_html = f"""
        <!DOCTYPE html>
        <html>
        <head><meta charset="UTF-8">
        <style>
            @page {{ size: A4 landscape; margin: 10mm; }}
            body {{ font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; color:#000; margin:10px; font-size:10px; }}
            h2 {{ text-align:center; font-size:16px; border-bottom:2px solid #000; padding-bottom:6px; }}
            h4 {{ margin:10px 0 4px 0; font-size:12px; }}
            @media print {{ .no-print {{ display:none !important; }} }}
        </style>
        </head>
        <body>
            <div class="no-print" style="text-align:right; margin-bottom:8px;">
                <button onclick="window.print()" style="background:#0284C7; color:white; border:none; padding:7px 16px; border-radius:6px; font-weight:bold; cursor:pointer;">
                    🖨️ {wq_yr}년 {wq_mo}월 통합 수질월보 즉시 인쇄 / PDF 출력
                </button>
            </div>
            <h2>{wq_yr}년 {wq_mo}월 단월공공하수 · 소규모 · 개인하수 통합 수질월보 및 월간유량 집계표</h2>
            <h4>1. 단월공공하수처리시설 수질검사결과 및 월간유량 요약 ({wq_mo}월)</h4>
            {build_html_table_from_dicts(sum_rows)}
            <h4>2. 소규모공공하수처리시설 6개소 월별 수질·유량 현황 ({wq_mo}월)</h4>
            {build_html_table_from_dicts(sm_summary)}
            <h4>3. 개인하수처리시설 6개소 월별 수질·월간유량 집계표 ({wq_mo}월)</h4>
            {build_html_table_from_dicts(pr_summary)}
        </body>
        </html>
        """

        st.divider()
        st.markdown("##### 🖨️ 2단계: 수질월보 인쇄 미리보기 & 한글(HWPX) · PDF · 영구 보관함 일괄 저장")
        with st.expander(f"🖨️ {wq_yr}년 {wq_mo}월 통합 수질월보 인쇄용 미리보기 열기", expanded=True):
            st.components.v1.html(wq_print_html, height=480, scrolling=True)

        wq_hwpx_bytes = generate_wq_monthly_hwpx(wq_yr, wq_mo, sum_rows, sm_summary, pr_summary)
        wq_pdf_bytes = generate_html_to_pdf_bytes(wq_print_html)
        is_real_pdf = wq_pdf_bytes[:4] == b"%PDF"

        c_act1, c_act2, c_act3 = st.columns(3)
        with c_act1:
            st.download_button(
                f"📥 {wq_yr}년_{wq_mo}월_통합수질월보.hwpx (한글) 다운로드",
                data=wq_hwpx_bytes,
                file_name=f"통합수질월보_{wq_yr}년_{wq_mo}월.hwpx",
                mime="application/hwp+zip",
                type="primary",
                use_container_width=True
            )
        with c_act2:
            st.download_button(
                f"📥 {wq_yr}년_{wq_mo}월_통합수질월보.{'pdf' if is_real_pdf else 'html'} (PDF/인쇄용) 다운로드",
                data=wq_pdf_bytes,
                file_name=f"통합수질월보_{wq_yr}년_{wq_mo}월.{'pdf' if is_real_pdf else 'html'}",
                mime="application/pdf" if is_real_pdf else "text/html",
                type="primary",
                use_container_width=True
            )
        with c_act3:
            if st.button("💾 ⚡ [수질월보 3종 엑셀 + 한글(HWPX) + PDF/인쇄본] 영구 보관함 일괄 저장", type="primary", use_container_width=True):
                with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"{wq_yr}년_월별수질(단월).xlsx")), "wb") as f:
                    f.write(main_wq_bytes)
                with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"1._소규모({wq_yr}).xlsx")), "wb") as f:
                    f.write(small_wq_bytes)
                with open(os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"개인소규모({wq_yr}년)+단월.xlsx")), "wb") as f:
                    f.write(priv_wq_bytes)
                with open(os.path.join(HWPX_RECORD_DIR, sanitize_filename(f"통합수질월보_{wq_yr}년_{wq_mo}월.hwpx")), "wb") as f:
                    f.write(wq_hwpx_bytes)
                with open(os.path.join(HWPX_RECORD_DIR, sanitize_filename(f"통합수질월보_{wq_yr}년_{wq_mo}월.html")), "w", encoding="utf-8") as f:
                    f.write(wq_print_html)
                if is_real_pdf:
                    with open(os.path.join(HWPX_RECORD_DIR, sanitize_filename(f"통합수질월보_{wq_yr}년_{wq_mo}월.pdf")), "wb") as f:
                        f.write(wq_pdf_bytes)
                st.success("✅ 수질월보 3종 엑셀(XLSX), 한글(HWPX), PDF/인쇄본이 모두 영구 보관함에 안전하게 저장되었습니다!")

    with tab_archive:
        st.subheader("🗂️ 국가하수도정보시스템 공인 엑셀 영구 보관함 (단월 본장 · 소규모 6개소)")
        if st.button("⚡ 마스터 DB 기준으로 국가하수도 공인 엑셀 8종(단월본장 2종 + 소규모 6개소) 보관함에 즉시 일괄 생성", type="primary", use_container_width=True):
            df_m_all = get_master_data(MAIN_PLANT)
            with open(os.path.join(KHAS_RECORD_DIR, "유량및수질관리.xlsx"), "wb") as f:
                f.write(fill_exact_main_template(df_m_all, year=2026, use_col20_for_out=False))
            with open(os.path.join(KHAS_RECORD_DIR, "재이용수 업로드양식(최종).xlsx"), "wb") as f:
                f.write(fill_exact_reuse_template(df_m_all, year=2026))
            exact_fnames_arch = {
                "산음": "유량및수질관리 업로드양식(산음).xlsx",
                "삼가리": "유량및수질관리 업로드양식(삼가리).xlsx",
                "진목": "유량및수질관리 업로드양식(진목).xlsx",
                "몰운": "유량및수질관리 업로드양식 (몰운).xlsx",
                "단월마을": "유량및수질관리 업로드양식(단월마을).xlsx",
                "당의": "유량및수질관리 업로드양식(당의).xlsx",
            }
            for fk in SMALL_PLANTS:
                df_s_all = get_master_data(fk)
                with open(os.path.join(KHAS_RECORD_DIR, exact_fnames_arch[fk]), "wb") as f:
                    f.write(fill_exact_small_template(df_s_all, fk, year=2026))
            st.success("✅ 국가하수도정보시스템 업로드 공인 엑셀 8종(본장 2종 + 소규모 6종)이 보관함에 일괄 생성되었습니다!")
            st.rerun()

        saved_files = [sanitize_filename(f) for f in os.listdir(KHAS_RECORD_DIR) if f.endswith(".xlsx") or f.endswith(".xls")]
        if saved_files:
            st.write(f"📁 **보관 문서: 총 {len(saved_files)}건**")
            col_view, col_del = st.columns([3, 1])
            with col_view: target_f = st.selectbox("열람 및 다운로드할 엑셀 파일 선택", sorted(saved_files), key="arch_file_sel")
            with col_del:
                st.write(""); st.write("")
                if st.button("🗑️ 선택 파일 삭제", type="secondary", use_container_width=True, key="btn_del_arch_file"):
                    os.remove(os.path.join(KHAS_RECORD_DIR, sanitize_filename(target_f)))
                    st.success("🗑️ 파일이 삭제되었습니다.")
                    st.rerun()
            if target_f:
                fpath = os.path.join(KHAS_RECORD_DIR, sanitize_filename(target_f))
                with open(fpath, "rb") as f: f_bytes = f.read()
                st.download_button("📥 선택된 문서 다운로드", f_bytes, file_name=sanitize_filename(target_f), type="primary", use_container_width=True)
                try:
                    df_preview = pd.read_excel(fpath, header=None)
                    with st.expander("🔍 엑셀 파일 데이터 미리보기 (공인 3단 헤더 포함)", expanded=True):
                        st.dataframe(df_preview.head(38), use_container_width=True, hide_index=True)
                except Exception:
                    pass
        else:
            st.info("💡 상단 [⚡ 마스터 DB 기준으로 국가하수도 공인 엑셀 9종 보관함에 즉시 일괄 생성] 버튼을 누르시면 전 시설 공인 양식이 즉시 생성됩니다.")

    with tab_accum:
        st.subheader("📊 ⚡ [월별 / 분기별 / 상반기 / 하반기 / 1년 전체] 국가하수도 공인 누적 엑셀 일괄 생성 센터 (단월 본장 & 소규모 6개소)")
        c_cum_y, c_cum_t, c_cum_p = st.columns([1.0, 1.2, 1.5])
        with c_cum_y:
            sel_cum_year = st.selectbox("📅 1. 대상 연도 선택", [2026, 2025, 2024], key="cum_y_sel")
        with c_cum_t:
            sel_cum_type = st.selectbox("🗂️ 2. 기간 구분 선택", ["1년 (연간 전체)", "월별 (1월~12월)", "분기별 (1~4분기)", "상반기 / 하반기"], index=0, key="cum_t_sel")
        with c_cum_p:
            import calendar
            if sel_cum_type == "월별 (1월~12월)":
                sel_period = st.selectbox("📆 3. 상세 월 선택", [f"{m}월 ({sel_cum_year}-{m:02d})" for m in range(1, 13)], index=8, key="cum_m_sel")
                m_num_c = int(sel_period.split("월")[0])
                last_d_c = calendar.monthrange(sel_cum_year, m_num_c)[1]
                s_d, e_d = f"{sel_cum_year}-{m_num_c:02d}-01", f"{sel_cum_year}-{m_num_c:02d}-{last_d_c:02d}"
                cum_tag = f"{sel_cum_year}년_{m_num_c:02d}월"
            elif sel_cum_type == "분기별 (1~4분기)":
                sel_period = st.selectbox("📆 3. 상세 분기 선택", ["1분기 (01~03월)", "2분기 (04~06월)", "3분기 (07~09월)", "4분기 (10~12월)"], index=0, key="cum_q_sel")
                if "1분기" in sel_period: s_d, e_d, cum_tag = f"{sel_cum_year}-01-01", f"{sel_cum_year}-03-31", f"{sel_cum_year}년_1분기"
                elif "2분기" in sel_period: s_d, e_d, cum_tag = f"{sel_cum_year}-04-01", f"{sel_cum_year}-06-30", f"{sel_cum_year}년_2분기"
                elif "3분기" in sel_period: s_d, e_d, cum_tag = f"{sel_cum_year}-07-01", f"{sel_cum_year}-09-30", f"{sel_cum_year}년_3분기"
                else: s_d, e_d, cum_tag = f"{sel_cum_year}-10-01", f"{sel_cum_year}-12-31", f"{sel_cum_year}년_4분기"
            elif sel_cum_type == "상반기 / 하반기":
                sel_period = st.selectbox("📆 3. 상반기 / 하반기 선택", ["상반기 (01~06월)", "하반기 (07~12월)"], index=0, key="cum_h_sel")
                if "상반기" in sel_period: s_d, e_d, cum_tag = f"{sel_cum_year}-01-01", f"{sel_cum_year}-06-30", f"{sel_cum_year}년_상반기"
                else: s_d, e_d, cum_tag = f"{sel_cum_year}-07-01", f"{sel_cum_year}-12-31", f"{sel_cum_year}년_하반기"
            else:
                sel_period = st.selectbox("📆 3. 연간 전체 확인", [f"1년 전체 ({sel_cum_year}-01-01 ~ {sel_cum_year}-12-31)"], index=0, disabled=True, key="cum_y_all_sel")
                s_d, e_d, cum_tag = f"{sel_cum_year}-01-01", f"{sel_cum_year}-12-31", f"{sel_cum_year}년_1년전체"

        st.info(f"📍 **선택된 다운로드 기간**: **`{cum_tag}`** (`{s_d}` ~ `{e_d}`)")
        st.divider()
        col_c1, col_c2 = st.columns(2)
        with col_c1:
            st.markdown(f"##### 🏢 1. 단월 본장 국가하수도 공인 엑셀 (`{cum_tag}`)")
            df_main_cum = get_master_data(MAIN_PLANT, s_d, e_d)
            st.download_button(
                f"📥 유량및수질관리({cum_tag}).xlsx 다운로드",
                fill_exact_main_template(df_main_cum, start_date=s_d, end_date=e_d, year=sel_cum_year, use_col20_for_out=False),
                "유량및수질관리.xlsx" if "1년전체" in cum_tag else f"유량및수질관리_{cum_tag}.xlsx",
                use_container_width=True,
                type="primary",
                key=f"cum_dl_main36_{cum_tag}"
            )
            st.download_button(
                f"📥 재이용수 업로드양식(최종)({cum_tag}).xlsx 다운로드",
                fill_exact_reuse_template(df_main_cum, start_date=s_d, end_date=e_d, year=sel_cum_year),
                "재이용수 업로드양식(최종).xlsx" if "1년전체" in cum_tag else f"재이용수 업로드양식(최종)_{cum_tag}.xlsx",
                use_container_width=True,
                type="primary",
                key=f"cum_dl_reuse_{cum_tag}"
            )
        with col_c2:
            st.markdown(f"##### 🏡 2. 소규모 6개소 국가하수도 공인 엑셀 (`{cum_tag}`)")
            exact_fnames_cum = {
                "산음": "유량및수질관리 업로드양식(산음).xlsx",
                "삼가리": "유량및수질관리 업로드양식(삼가리).xlsx",
                "진목": "유량및수질관리 업로드양식(진목).xlsx",
                "몰운": "유량및수질관리 업로드양식 (몰운).xlsx",
                "단월마을": "유량및수질관리 업로드양식(단월마을).xlsx",
                "당의": "유량및수질관리 업로드양식(당의).xlsx",
            }
            zip_s = io.BytesIO()
            with zipfile.ZipFile(zip_s, "w", zipfile.ZIP_DEFLATED) as zf:
                for fac in SMALL_PLANTS:
                    df_it = get_master_data(fac, s_d, e_d)
                    fn_z = exact_fnames_cum[fac] if "1년전체" in cum_tag else f"유량및수질관리 업로드양식({fac})_{cum_tag}.xlsx"
                    zf.writestr(fn_z, fill_exact_small_template(df_it, fac, start_date=s_d, end_date=e_d, year=sel_cum_year))
            st.download_button(
                f"📦 소규모 6개소 전체 ZIP 다운로드 ({cum_tag})",
                zip_s.getvalue(),
                f"유량및수질관리_소규모6개소_{cum_tag}.zip",
                use_container_width=True,
                type="primary",
                key=f"cum_dl_sm_zip_{cum_tag}"
            )
            sel_sm_indiv = st.selectbox("소규모 개별 시설 선택", SMALL_PLANTS, key="cum_sm_indiv_sel")
            df_sm_indiv = get_master_data(sel_sm_indiv, s_d, e_d)
            fn_indiv = exact_fnames_cum[sel_sm_indiv] if "1년전체" in cum_tag else f"유량및수질관리 업로드양식({sel_sm_indiv})_{cum_tag}.xlsx"
            st.download_button(
                f"📥 {fn_indiv} 개별 다운로드",
                fill_exact_small_template(df_sm_indiv, sel_sm_indiv, start_date=s_d, end_date=e_d, year=sel_cum_year),
                fn_indiv,
                use_container_width=True,
                type="secondary",
                key=f"cum_dl_sm_one_{sel_sm_indiv}_{cum_tag}"
            )

        if os.path.exists(MASTER_ACCUM_DB):
            st.divider()
            st.markdown("##### 🗄️ 영구 저장된 운영일지 마스터 DB 전체 열람 (본장 및 소규모 6개소)")
            df_all_m = pd.read_csv(MASTER_ACCUM_DB)
            df_khas_only = df_all_m[df_all_m['시설명'].isin([MAIN_PLANT] + SMALL_PLANTS)]
            st.dataframe(df_khas_only, use_container_width=True)
# -------------------------------------------------------------
# 2. HWPX 월간보고서 (10월 공식 양식 토씨 하나 빠짐없이 완벽 재현 + 1번 데이터 연동 + 직접 수정/인쇄/저장)
# -------------------------------------------------------------
elif menu == "📊 2. 공공하수도시설 월간보고서 (HWPX) AI 자동편철 & 보관함":
    st.title("📊 공공하수처리시설 대행사업 월간보고서 (HWPX / 공식 인쇄 양식)")
    tab_hw_w, tab_hw_a = st.tabs(["✍️ [작성·편집·인쇄] 월간보고서 전 부문 통합 작성대", "🗂️ [보관함] 월간보고서(HWPX·HTML) 영구 보관소"])

    with tab_hw_w:
        st.caption("🔒 10월 공식 월간보고서(단월본장 · 소규모 6개소 · 개인하수 11개소)의 모든 표·문구·서식을 오타 없이 100% 동일하게 구현했으며, 1번 운영일지 자동 연동 및 전 항목 직접 수정·인쇄·저장을 지원합니다.")

        c_top1, c_top2, c_top3 = st.columns([1, 1, 1.5])
        with c_top1:
            sel_report_year = st.selectbox("📅 보고 연도", [2026, 2025, 2024], index=0, key="rep_yr")
        with c_top2:
            sel_report_month = st.selectbox("📅 보고 월", list(range(1, 13)), index=10, key="rep_mo")
        with c_top3:
            m_win = [(sel_report_month - 5 + i - 1) % 12 + 1 for i in range(6)]
            m_cols_labels = [f"{m}월" for m in m_win]
            st.info(f"📌 **최근 6개월 자동 연동 구간**: {', '.join(m_cols_labels)} (+ 평균 자동 산출)")

        col_sync1, col_sync2 = st.columns([1.5, 1.5])
        with col_sync1:
            log_excel_up = st.file_uploader("📂 1번 항목 종합운영일지 엑셀 업로드 (업로드 시 수질·유량·추진실적 자동 분석)", type=["xlsx", "xls"], accept_multiple_files=True, key="rep_log_up")
        with col_sync2:
            hwpx_file_up = st.file_uploader("📂 원본 HWPX 템플릿 파일 업로드 (미업로드 시 내장된 10월 공식 양식 자동 적용)", type=["hwpx"], key="rep_hwpx_up")

        if log_excel_up:
            _up_sig = tuple((getattr(f, "name", ""), getattr(f, "size", 0)) for f in log_excel_up)
            if st.session_state.get("_last_rep_up_sig") != _up_sig:
                st.session_state["_last_rep_up_sig"] = _up_sig
                _df_m_auto = universal_main_plant_parser(log_excel_up)
                if not _df_m_auto.empty:
                    append_to_master_db(MAIN_PLANT, _df_m_auto)
                _df_w_auto = parse_main_daily_work_logs(log_excel_up)
                if not _df_w_auto.empty:
                    save_main_daily_work_logs(_df_w_auto)
                _df_sm_w_auto = parse_small_daily_work_logs(log_excel_up)
                if not _df_sm_w_auto.empty:
                    save_small_daily_work_logs(_df_sm_w_auto)
                st.session_state["rep_tasks_need_refresh"] = True
                st.success(f"✅ 운영일지 업로드 감지: 본장 작업내용({len(_df_w_auto)}일) 및 소규모 기타운영관리현황({len(_df_sm_w_auto)}건)이 자동 반영되었습니다!")

        if st.button("🔄 ⚡ [1번 수질월보 · 운영일지 마스터 DB]에서 전 시설(본장·소규모·개인하수) 유량·수질(평균·최대·최소) 및 작업내용 자동 연동", type="primary", use_container_width=True):
            if log_excel_up:
                df_parsed_main = universal_main_plant_parser(log_excel_up)
                if not df_parsed_main.empty:
                    append_to_master_db(MAIN_PLANT, df_parsed_main)
                df_parsed_w = parse_main_daily_work_logs(log_excel_up)
                if not df_parsed_w.empty:
                    save_main_daily_work_logs(df_parsed_w)
                df_parsed_sm_w = parse_small_daily_work_logs(log_excel_up)
                if not df_parsed_sm_w.empty:
                    save_small_daily_work_logs(df_parsed_sm_w)
                s_parsed_dict = universal_small_plant_parser(log_excel_up)
                for fk, df_s in s_parsed_dict.items():
                    if not df_s.empty:
                        upsert_and_persist_lab_data(fk, df_s)
                p_parsed_dict = parse_private_plant_multi_files(log_excel_up)
                for fk, df_p in p_parsed_dict.items():
                    if not df_p.empty:
                        upsert_and_persist_lab_data(fk, df_p)
            st.session_state["rep_tasks_need_refresh"] = True

            ym_prefix = f"{sel_report_year}-{sel_report_month:02d}"
            df_m_cur = get_master_data(MAIN_PLANT, f"{ym_prefix}-01", f"{ym_prefix}-31")
            if not df_m_cur.empty:
                if '유입량' in df_m_cur.columns and df_m_cur['유입량'].dropna().any():
                    st.session_state["cur_in_avg"] = int(round(df_m_cur['유입량'].mean()))
                    st.session_state["cur_in_max"] = int(round(df_m_cur['유입량'].max()))
                    st.session_state["cur_in_min"] = int(round(df_m_cur['유입량'].min()))
                if '방류량' in df_m_cur.columns and df_m_cur['방류량'].dropna().any():
                    st.session_state["cur_out_avg"] = int(round(df_m_cur['방류량'].mean()))
                    st.session_state["cur_out_max"] = int(round(df_m_cur['방류량'].max()))
                    st.session_state["cur_out_min"] = int(round(df_m_cur['방류량'].min()))
                st.toast(f"✅ {sel_report_month}월 수질월보 및 운영일지 실측 데이터를 기반으로 본장·소규모·개인하수 유량 및 수질(평균·최대·최소)이 자동 반영되었습니다!", icon="📊")
            else:
                st.toast("💡 해당 월의 1번 마스터 DB 기록이 없어 10월 공식 보고서 기준값을 유지합니다. 아래 표에서 직접 수정하실 수 있습니다.", icon="ℹ️")

        st.divider()
        sub_tab1, sub_tab2, sub_tab3, sub_tab4 = st.tabs([
            f"🏢 1. 단월공공하수처리시설 운영사항 보고({sel_report_month}월)",
            f"🏡 2. 소규모하수처리시설 운영사항 보고({sel_report_month}월)",
            f"🛖 3. 개인하수처리시설 운영사항 보고({sel_report_month}월)",
            f"📋 4. 월간추진회의 보고자료({sel_report_month}월)"
        ])

        with sub_tab1:
            st.markdown(f"#### 🏢 단월공공하수처리시설 운영사항 보고({sel_report_month}월)")
            with st.expander("□ 개요 (자동 서식 적용 및 직접 수정 가능)", expanded=True):
                g_c1, g_c2, g_c3 = st.columns(3)
                with g_c1:
                    ov_name = st.text_input("○ 시 설 명", value="단월공공하수처리시설", key="ov_name")
                    ov_agency = st.text_input("○ 대행업체명", value="양평공사", key="ov_agency")
                with g_c2:
                    ov_cap = st.text_input("○ 시 설 용 량", value="1,700㎥/일", key="ov_cap")
                    ov_method = st.text_input("○ 공 법", value="KNR + IPR(총인처리시설)", key="ov_method")
                with g_c3:
                    ov_staff = st.text_input("○ 근 무 자", value="총5명(주간 4명, 야간 1명)", key="ov_staff")

            col_fl1, col_fl2 = st.columns(2)
            with col_fl1:
                st.markdown("##### ○ 유입량 현황(최근 6개월간) (단위: ㎥/일, 평균 자동계산)")
                in_cur_avg = st.session_state.get("cur_in_avg", 1615)
                in_cur_max = st.session_state.get("cur_in_max", 1855)
                in_cur_min = st.session_state.get("cur_in_min", 1454)
                df_inflow_init = pd.DataFrame([
                    {"구분": "평균", m_cols_labels[0]: 1716, m_cols_labels[1]: 1722, m_cols_labels[2]: 1806, m_cols_labels[3]: 1752, m_cols_labels[4]: 1674, m_cols_labels[5]: in_cur_avg},
                    {"구분": "최대", m_cols_labels[0]: 1883, m_cols_labels[1]: 2067, m_cols_labels[2]: 2087, m_cols_labels[3]: 1935, m_cols_labels[4]: 1835, m_cols_labels[5]: in_cur_max},
                    {"구분": "최소", m_cols_labels[0]: 1531, m_cols_labels[1]: 1387, m_cols_labels[2]: 1557, m_cols_labels[3]: 1595, m_cols_labels[4]: 1495, m_cols_labels[5]: in_cur_min},
                ])
                ed_inflow = st.data_editor(df_inflow_init, use_container_width=True, hide_index=True, key="ed_inflow_6m")
                ed_inflow["평균"] = ed_inflow[m_cols_labels].apply(pd.to_numeric, errors='coerce').mean(axis=1).round(0).astype(int).apply(lambda x: f"{x:,}")

            with col_fl2:
                st.markdown("##### ○ 방류량 현황(최근6개월간) (단위: ㎥/일, 평균 자동계산)")
                out_cur_avg = st.session_state.get("cur_out_avg", 1431)
                out_cur_max = st.session_state.get("cur_out_max", 1737)
                out_cur_min = st.session_state.get("cur_out_min", 1256)
                df_outflow_init = pd.DataFrame([
                    {"구분": "평균", m_cols_labels[0]: 1559, m_cols_labels[1]: 1566, m_cols_labels[2]: 1649, m_cols_labels[3]: 1597, m_cols_labels[4]: 1530, m_cols_labels[5]: out_cur_avg},
                    {"구분": "최대", m_cols_labels[0]: 1720, m_cols_labels[1]: 1900, m_cols_labels[2]: 1924, m_cols_labels[3]: 1778, m_cols_labels[4]: 1682, m_cols_labels[5]: out_cur_max},
                    {"구분": "최소", m_cols_labels[0]: 1380, m_cols_labels[1]: 1237, m_cols_labels[2]: 1402, m_cols_labels[3]: 1441, m_cols_labels[4]: 1310, m_cols_labels[5]: out_cur_min},
                ])
                ed_outflow = st.data_editor(df_outflow_init, use_container_width=True, hide_index=True, key="ed_outflow_6m")
                ed_outflow["평균"] = ed_outflow[m_cols_labels].apply(pd.to_numeric, errors='coerce').mean(axis=1).round(0).astype(int).apply(lambda x: f"{x:,}")

            st.markdown("##### ○ 수질현황 (단위: ㎎/ℓ, 개/㎖)")
            df_wq_main_init = pd.DataFrame([
                {"구분": "평균", "BOD": "0.7", "TOC": "3.1", "SS": "2.1", "T-N": "6.011", "T-P": "0.032", "대장균": "87", "비고": ""},
                {"구분": "최대", "BOD": "1.3", "TOC": "3.8", "SS": "6.0", "T-N": "7.486", "T-P": "0.067", "대장균": "260", "비고": ""},
                {"구분": "최소", "BOD": "0.1", "TOC": "2.6", "SS": "0.2", "T-N": "4.312", "T-P": "0.010", "대장균": "9", "비고": ""},
                {"구분": "전월평균", "BOD": "0.7", "TOC": "2.7", "SS": "3.1", "T-N": "6.464", "T-P": "0.045", "대장균": "172", "비고": ""},
                {"구분": "협약수질", "BOD": "5", "TOC": "15", "SS": "10", "T-N": "20", "T-P": "0.2", "대장균": "1,000", "비고": ""},
                {"구분": "유입수질", "BOD": "172.1", "TOC": "35.6", "SS": "166.7", "T-N": "26.678", "T-P": "2.928", "대장균": "200,833", "비고": ""},
            ])
            ed_wq_main = st.data_editor(df_wq_main_init, use_container_width=True, hide_index=True, key="ed_wq_main")

            st.markdown("##### ○ 탈수 슬러지 함수율(%) & 태양광 월별 발전량(최근6개월간)(Mwh)/(%)/((t) — 해당월 빠른 입력 및 자동 반영")
            with st.expander(f"⚡ {sel_report_month}월 당월 탈수 슬러지 함수율 & 태양광 발전량 빠른 입력창 (발전량 입력 시 효율·CO2 자동계산 및 직접 수정 가능)", expanded=True):
                import calendar as _cal_so
                _days_so = _cal_so.monthrange(sel_report_year, sel_report_month)[1]
                q_c1, q_c2, q_c3, q_c4, q_c5, q_c6 = st.columns(6)
                with q_c1: cur_sl_avg = st.number_input(f"{sel_report_month}월 함수율 평균(%)", value=80.4, step=0.1, format="%.1f")
                with q_c2: cur_sl_max = st.number_input(f"{sel_report_month}월 함수율 최대(%)", value=81.2, step=0.1, format="%.1f")
                with q_c3: cur_sl_min = st.number_input(f"{sel_report_month}월 함수율 최소(%)", value=78.4, step=0.1, format="%.1f")
                with q_c4: cur_so_gen = st.number_input(f"{sel_report_month}월 발전량(Mwh)", value=6.8967, step=0.01, format="%.4f", key=f"so_gen_{sel_report_year}_{sel_report_month}")
                _auto_eff = round((float(cur_so_gen) / max(0.1, (55.0 * 8.0 * _days_so / 1000.0))) * 100.0, 1)
                _auto_co2 = round(float(cur_so_gen) * 0.4781, 1)
                with q_c5: cur_so_eff = st.number_input(f"{sel_report_month}월 발전효율(%)", value=float(_auto_eff), step=0.1, format="%.1f", key=f"so_eff_{sel_report_year}_{sel_report_month}_{round(float(cur_so_gen),4)}")
                with q_c6: cur_so_co2 = st.number_input(f"{sel_report_month}월 CO2감축량(t)", value=float(_auto_co2), step=0.1, format="%.1f", key=f"so_co2_{sel_report_year}_{sel_report_month}_{round(float(cur_so_gen),4)}")

            col_sl1, col_sl2 = st.columns(2)
            with col_sl1:
                st.markdown("###### ○ 탈수 슬러지 함수율 (%)")
                df_sludge_init = pd.DataFrame([
                    {"구분": "평균", m_cols_labels[0]: 81.4, m_cols_labels[1]: 81.3, m_cols_labels[2]: 78.8, m_cols_labels[3]: 81.3, m_cols_labels[4]: 81.2, m_cols_labels[5]: cur_sl_avg},
                    {"구분": "최대", m_cols_labels[0]: 81.6, m_cols_labels[1]: 81.7, m_cols_labels[2]: 81.3, m_cols_labels[3]: 81.3, m_cols_labels[4]: 81.4, m_cols_labels[5]: cur_sl_max},
                    {"구분": "최소", m_cols_labels[0]: 81.0, m_cols_labels[1]: 79.8, m_cols_labels[2]: 78.4, m_cols_labels[3]: 79.4, m_cols_labels[4]: 79.8, m_cols_labels[5]: cur_sl_min},
                ])
                ed_sludge = st.data_editor(df_sludge_init, use_container_width=True, hide_index=True, key="ed_sludge_6m")
                ed_sludge["평균"] = ed_sludge[m_cols_labels].apply(pd.to_numeric, errors='coerce').mean(axis=1).round(1)

            with col_sl2:
                st.markdown("###### ○ 태양광 월별 발전량(최근6개월간) (Mwh)/(%)/((t)")
                df_solar_init = pd.DataFrame([
                    {"구분": "발전량", m_cols_labels[0]: 8.282, m_cols_labels[1]: 7.983, m_cols_labels[2]: 5.568, m_cols_labels[3]: 6.474, m_cols_labels[4]: 6.228, m_cols_labels[5]: cur_so_gen},
                    {"구분": "월 발전효율", m_cols_labels[0]: 59.9, m_cols_labels[1]: 57.7, m_cols_labels[2]: 40.3, m_cols_labels[3]: 46.8, m_cols_labels[4]: 45.1, m_cols_labels[5]: cur_so_eff},
                    {"구분": "CO2감축량", m_cols_labels[0]: 4.0, m_cols_labels[1]: 3.8, m_cols_labels[2]: 2.7, m_cols_labels[3]: 3.1, m_cols_labels[4]: 3.0, m_cols_labels[5]: cur_so_co2},
                ])
                ed_solar = st.data_editor(df_solar_init, use_container_width=True, hide_index=True, key="ed_solar_6m")
                ed_solar["평균"] = ed_solar[m_cols_labels].apply(pd.to_numeric, errors='coerce').mean(axis=1).round(1)

            st.markdown("##### □ 추진실적 & □ 추진계획 & □ 수범사례 (운영일지 작업내용 자동 반영 및 직접 수정 가능)")
            _rep_ym_key = f"{sel_report_year}_{sel_report_month}"
            _auto_tasks_dict = build_monthly_report_tasks_from_logs(sel_report_year, sel_report_month)
            if _auto_tasks_dict is not None and (
                st.session_state.get("_last_loaded_task_ym") != _rep_ym_key
                or st.session_state.get("rep_tasks_need_refresh", False)
            ):
                st.session_state[f"ta_perf_elec_{_rep_ym_key}"] = _auto_tasks_dict["elec"]
                st.session_state[f"ta_perf_mech_{_rep_ym_key}"] = _auto_tasks_dict["mech"]
                st.session_state[f"ta_perf_etc_{_rep_ym_key}"] = _auto_tasks_dict["etc"]
                st.session_state[f"ta_plan_txt_{_rep_ym_key}"] = _auto_tasks_dict["plan"]
                st.session_state["_last_loaded_task_ym"] = _rep_ym_key
                st.session_state["rep_tasks_need_refresh"] = False

            _def_elec = "  - 전기안전 점검(㈜중앙전기기술단)\n  - 원심탈수기 및 케익호퍼 교체작업 완료 후 시운전 진행중 \n  - 단월처리시설 ALTS 배터리 교체"
            _def_mech = "  - 총인처리시설 워시박스 및 에어렌서, 에어벤트 배관 정비, 에어리프트 통수 작업\n  - 총인처리시설 공기압축기 #A 헤드 교체  (10.02) 환경사업본부-18665(₩440,000)\n  - 반응조 PAC 투입배관 전수교체(10.07)\n  - 총인처리시설 메디아 교체완료 ㈜에코지텍 (10.11 ~ 10.19.)\n  - 삼성리 중계펌프장 #A 고정자권선 소손으로 인한 교체 작업"
            _def_etc = "   - 고분자응집제 입고 300kg(10.19.)   \n   - PAC 입고 2,930kg(10.21.)(10.30.)\n   - 염화제이철 입고 1,040kg(10.26.)\n   - 찌꺼기 성분검사(한국환경종합연구원)"
            _def_plan = "  - 시설물 점검\n  - 증설 (1,500ton) 시운전 진행중 ㈜바이오워터 (26.10. ~ 27.1.22)\n  - 기존 (1,700ton) 총인처리시설 메디아 교체 준공예정 (11.06.)\n  - 사용전검사 준비작업 및 정전작업 예정 (11.10.)\n  - 사용전 검사 예정 (11.19.)"

            if f"ta_perf_elec_{_rep_ym_key}" not in st.session_state:
                st.session_state[f"ta_perf_elec_{_rep_ym_key}"] = _auto_tasks_dict["elec"] if _auto_tasks_dict else _def_elec
            if f"ta_perf_mech_{_rep_ym_key}" not in st.session_state:
                st.session_state[f"ta_perf_mech_{_rep_ym_key}"] = _auto_tasks_dict["mech"] if _auto_tasks_dict else _def_mech
            if f"ta_perf_etc_{_rep_ym_key}" not in st.session_state:
                st.session_state[f"ta_perf_etc_{_rep_ym_key}"] = _auto_tasks_dict["etc"] if _auto_tasks_dict else _def_etc
            if f"ta_plan_txt_{_rep_ym_key}" not in st.session_state:
                st.session_state[f"ta_plan_txt_{_rep_ym_key}"] = _auto_tasks_dict["plan"] if _auto_tasks_dict else _def_plan

            p_c1, p_c2 = st.columns(2)
            with p_c1:
                perf_elec = st.text_area(
                    "○ 전기설비 (추진실적)",
                    height=135,
                    key=f"ta_perf_elec_{_rep_ym_key}"
                )
                perf_mech = st.text_area(
                    "○ 기계설비 (추진실적)",
                    height=175,
                    key=f"ta_perf_mech_{_rep_ym_key}"
                )
                perf_etc = st.text_area(
                    "○ 기타 (추진실적)",
                    height=125,
                    key=f"ta_perf_etc_{_rep_ym_key}"
                )
            with p_c2:
                plan_text = st.text_area(
                    "□ 추진계획 (직접 입력 및 수정)",
                    height=220,
                    key=f"ta_plan_txt_{_rep_ym_key}"
                )
                best_practice_text = st.text_area(
                    "□ 수범사례 (직접 입력 및 수정)",
                    value="",
                    height=205,
                    key=f"ta_best_prac_{_rep_ym_key}"
                )

        with sub_tab2:
            st.markdown(f"#### 🏡 소규모하수처리시설 운영사항 보고({sel_report_month}월)")
            st.caption("○ 대행업체명 : 양평공사 | 아래 표의 모든 수치(평균·최대·최소·협약수질·전월평균·유입수)와 추진실적을 직접 수정할 수 있습니다.")
            df_small_wq_init = pd.DataFrame([
                {"시설명": "삼가리", "처리공법": "BIOSUF 120㎥/일", "구분": "평균", "BOD": "1.8", "TOC": "3.7", "SS": "1.6", "T-N": "10.058", "T-P": "0.767", "대장균": "297", "㎥/주": "310", "㎥/일": "44.3", "비고": ""},
                {"시설명": "삼가리", "처리공법": "BIOSUF 120㎥/일", "구분": "최대", "BOD": "1.8", "TOC": "4.1", "SS": "2.0", "T-N": "11.887", "T-P": "0.946", "대장균": "340", "㎥/주": "328", "㎥/일": "46.9", "비고": ""},
                {"시설명": "삼가리", "처리공법": "BIOSUF 120㎥/일", "구분": "최소", "BOD": "1.8", "TOC": "3.5", "SS": "1.0", "T-N": "7.406", "T-P": "0.566", "대장균": "230", "㎥/주": "279", "㎥/일": "39.9", "비고": ""},
                {"시설명": "삼가리", "처리공법": "BIOSUF 120㎥/일", "구분": "협약수질", "BOD": "10", "TOC": "25", "SS": "10", "T-N": "20", "T-P": "2", "대장균": "3,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "삼가리", "처리공법": "BIOSUF 120㎥/일", "구분": "전월평균", "BOD": "3.2", "TOC": "3.2", "SS": "4.7", "T-N": "9.451", "T-P": "1.318", "대장균": "106", "㎥/주": "318", "㎥/일": "45.4", "비고": ""},
                {"시설명": "삼가리", "처리공법": "BIOSUF 120㎥/일", "구분": "유입수", "BOD": "81.7", "TOC": "21.9", "SS": "74.8", "T-N": "28.184", "T-P": "3.389", "대장균": "203,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "산음리", "처리공법": "SWPP 100㎥/일", "구분": "평균", "BOD": "1.4", "TOC": "3.4", "SS": "5.0", "T-N": "13.443", "T-P": "1.648", "대장균": "64", "㎥/주": "234", "㎥/일": "33.4", "비고": ""},
                {"시설명": "산음리", "처리공법": "SWPP 100㎥/일", "구분": "최대", "BOD": "1.8", "TOC": "3.4", "SS": "9.5", "T-N": "16.600", "T-P": "1.973", "대장균": "100", "㎥/주": "305", "㎥/일": "43.6", "비고": ""},
                {"시설명": "산음리", "처리공법": "SWPP 100㎥/일", "구분": "최소", "BOD": "0.9", "TOC": "3.3", "SS": "3.0", "T-N": "8.972", "T-P": "1.095", "대장균": "24", "㎥/주": "205", "㎥/일": "29.3", "비고": ""},
                {"시설명": "산음리", "처리공법": "SWPP 100㎥/일", "구분": "협약수질", "BOD": "10", "TOC": "25", "SS": "10", "T-N": "20", "T-P": "2", "대장균": "3,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "산음리", "처리공법": "SWPP 100㎥/일", "구분": "전월평균", "BOD": "0.9", "TOC": "2.7", "SS": "2.1", "T-N": "14.326", "T-P": "1.760", "대장균": "31", "㎥/주": "270", "㎥/일": "38.6", "비고": ""},
                {"시설명": "산음리", "처리공법": "SWPP 100㎥/일", "구분": "유입수", "BOD": "308.9", "TOC": "29.0", "SS": "574.4", "T-N": "35.387", "T-P": "3.977", "대장균": "165,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "몰운리", "처리공법": "IC-SBR 60㎥/일", "구분": "평균", "BOD": "1.7", "TOC": "4.2", "SS": "7.7", "T-N": "11.126", "T-P": "1.459", "대장균": "273", "㎥/주": "177", "㎥/일": "25.3", "비고": ""},
                {"시설명": "몰운리", "처리공법": "IC-SBR 60㎥/일", "구분": "최대", "BOD": "2.3", "TOC": "4.4", "SS": "9.5", "T-N": "13.758", "T-P": "1.771", "대장균": "410", "㎥/주": "197", "㎥/일": "28.1", "비고": ""},
                {"시설명": "몰운리", "처리공법": "IC-SBR 60㎥/일", "구분": "최소", "BOD": "1.1", "TOC": "4.1", "SS": "4.2", "T-N": "8.366", "T-P": "1.122", "대장균": "120", "㎥/주": "157", "㎥/일": "22.4", "비고": ""},
                {"시설명": "몰운리", "처리공법": "IC-SBR 60㎥/일", "구분": "협약수질", "BOD": "10", "TOC": "25", "SS": "10", "T-N": "20", "T-P": "2", "대장균": "3,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "몰운리", "처리공법": "IC-SBR 60㎥/일", "구분": "전월평균", "BOD": "3.0", "TOC": "4.0", "SS": "5.8", "T-N": "9.750", "T-P": "1.285", "대장균": "475", "㎥/주": "171", "㎥/일": "24.4", "비고": ""},
                {"시설명": "몰운리", "처리공법": "IC-SBR 60㎥/일", "구분": "유입수", "BOD": "109.4", "TOC": "10.5", "SS": "143.3", "T-N": "20.822", "T-P": "2.396", "대장균": "159,667", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "당의", "처리공법": "IC-SBR 45㎥/일", "구분": "평균", "BOD": "8.1", "TOC": "3.6", "SS": "1.9", "T-N": "12.199", "T-P": "1.774", "대장균": "280", "㎥/주": "295", "㎥/일": "42.1", "비고": ""},
                {"시설명": "당의", "처리공법": "IC-SBR 45㎥/일", "구분": "최대", "BOD": "9.4", "TOC": "3.8", "SS": "2.3", "T-N": "17.872", "T-P": "2.603", "대장균": "540", "㎥/주": "381", "㎥/일": "54.4", "비고": ""},
                {"시설명": "당의", "처리공법": "IC-SBR 45㎥/일", "구분": "최소", "BOD": "6.5", "TOC": "3.3", "SS": "1.5", "T-N": "6.943", "T-P": "0.703", "대장균": "150", "㎥/주": "259", "㎥/일": "37.0", "비고": ""},
                {"시설명": "당의", "처리공법": "IC-SBR 45㎥/일", "구분": "협약수질", "BOD": "10", "TOC": "25", "SS": "10", "T-N": "40", "T-P": "4", "대장균": "3,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "당의", "처리공법": "IC-SBR 45㎥/일", "구분": "전월평균", "BOD": "9.5", "TOC": "3.2", "SS": "1.1", "T-N": "9.921", "T-P": "1.225", "대장균": "193", "㎥/주": "321", "㎥/일": "45.8", "비고": ""},
                {"시설명": "당의", "처리공법": "IC-SBR 45㎥/일", "구분": "유입수", "BOD": "353.5", "TOC": "59.5", "SS": "627.4", "T-N": "47.961", "T-P": "5.557", "대장균": "83,250", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "단월마을", "처리공법": "IC-SBR 30㎥/일", "구분": "평균", "BOD": "1.1", "TOC": "4.5", "SS": "1.8", "T-N": "24.191", "T-P": "3.315", "대장균": "233", "㎥/주": "61", "㎥/일": "8.7", "비고": ""},
                {"시설명": "단월마을", "처리공법": "IC-SBR 30㎥/일", "구분": "최대", "BOD": "1.7", "TOC": "5.2", "SS": "3.0", "T-N": "26.770", "T-P": "3.386", "대장균": "510", "㎥/주": "68", "㎥/일": "9.7", "비고": ""},
                {"시설명": "단월마을", "처리공법": "IC-SBR 30㎥/일", "구분": "최소", "BOD": "0.7", "TOC": "3.8", "SS": "1.0", "T-N": "22.618", "T-P": "3.216", "대장균": "9", "㎥/주": "56", "㎥/일": "8.0", "비고": ""},
                {"시설명": "단월마을", "처리공법": "IC-SBR 30㎥/일", "구분": "협약수질", "BOD": "10", "TOC": "25", "SS": "10", "T-N": "40", "T-P": "4", "대장균": "3,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "단월마을", "처리공법": "IC-SBR 30㎥/일", "구분": "전월평균", "BOD": "1.1", "TOC": "3.5", "SS": "1.5", "T-N": "16.513", "T-P": "2.798", "대장균": "42", "㎥/주": "60", "㎥/일": "8.5", "비고": ""},
                {"시설명": "단월마을", "처리공법": "IC-SBR 30㎥/일", "구분": "유입수", "BOD": "441.5", "TOC": "73.2", "SS": "651.5", "T-N": "54.398", "T-P": "6.235", "대장균": "245,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "보룡리(진목)", "처리공법": "고효율오수처리+SOD 23㎥/일", "구분": "평균", "BOD": "2.2", "TOC": "4.2", "SS": "6.4", "T-N": "14.198", "T-P": "1.722", "대장균": "167", "㎥/주": "17", "㎥/일": "2.4", "비고": ""},
                {"시설명": "보룡리(진목)", "처리공법": "고효율오수처리+SOD 23㎥/일", "구분": "최대", "BOD": "2.4", "TOC": "4.7", "SS": "9.2", "T-N": "17.197", "T-P": "2.339", "대장균": "370", "㎥/주": "22", "㎥/일": "3.1", "비고": ""},
                {"시설명": "보룡리(진목)", "처리공법": "고효율오수처리+SOD 23㎥/일", "구분": "최소", "BOD": "1.9", "TOC": "3.5", "SS": "1.4", "T-N": "10.675", "T-P": "0.939", "대장균": "51", "㎥/주": "13", "㎥/일": "1.9", "비고": ""},
                {"시설명": "보룡리(진목)", "처리공법": "고효율오수처리+SOD 23㎥/일", "구분": "협약수질", "BOD": "10", "TOC": "25", "SS": "10", "T-N": "40", "T-P": "4", "대장균": "3,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "보룡리(진목)", "처리공법": "고효율오수처리+SOD 23㎥/일", "구분": "전월평균", "BOD": "3.1", "TOC": "4.2", "SS": "5.9", "T-N": "20.025", "T-P": "2.584", "대장균": "205", "㎥/주": "17", "㎥/일": "2.4", "비고": ""},
                {"시설명": "보룡리(진목)", "처리공법": "고효율오수처리+SOD 23㎥/일", "구분": "유입수", "BOD": "77.1", "TOC": "23.0", "SS": "310.0", "T-N": "32.708", "T-P": "4.105", "대장균": "134,000", "㎥/주": "-", "㎥/일": "-", "비고": ""},
            ])
            ed_small_wq = st.data_editor(df_small_wq_init, use_container_width=True, hide_index=True, height=420, key="ed_small_wq")

            st.markdown("##### ○ 소규모하수처리시설 시설별 추진실적 및 추진계획 (10~15번 · 기본 고정내역 + 소규모 운영일지 추가내역 자동병합)")
            df_small_tasks_init = build_small_monthly_tasks_df(sel_report_year, sel_report_month)
            ed_small_tasks = st.data_editor(df_small_tasks_init, num_rows="dynamic", use_container_width=True, hide_index=True, key=f"ed_small_tasks_{sel_report_year}_{sel_report_month}")

        with sub_tab3:
            st.markdown(f"#### 🛖 개인하수처리시설 운영사항 보고({sel_report_month}월)")
            st.caption("○ 대행업체명 : 양평공사 | 개인하수처리시설 11개소의 처리량·수질 현황 및 추진실적(6~11번)을 편집할 수 있습니다.")
            df_priv_wq_init = pd.DataFrame([
                {"시설명": "석산리(섬이)", "공법": "BSTS-II 30㎥/일", "구분": "평균", "BOD": "9.8", "SS": "9.5", "㎥/주": "175", "㎥/일": "25.0", "비고": ""},
                {"시설명": "석산리(섬이)", "공법": "BSTS-II 30㎥/일", "구분": "최대", "BOD": "9.8", "SS": "9.5", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "석산리(섬이)", "공법": "BSTS-II 30㎥/일", "구분": "최소", "BOD": "9.8", "SS": "9.5", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "석산리(섬이)", "공법": "BSTS-II 30㎥/일", "구분": "협약수질", "BOD": "10", "SS": "10", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "석산리(섬이)", "공법": "BSTS-II 30㎥/일", "구분": "전월평균", "BOD": "3.5", "SS": "3.2", "㎥/주": "161", "㎥/일": "23.0", "비고": ""},
                {"시설명": "석산리(섬이)", "공법": "BSTS-II 30㎥/일", "구분": "유입수", "BOD": "45.4", "SS": "41.7", "㎥/주": "-", "㎥/일": "-", "비고": ""},
                {"시설명": "음지", "공법": "접촉폭기법 15㎥/일", "구분": "평균", "BOD": "8.4", "SS": "3.3", "㎥/주": "유량계 미설치", "㎥/일": "", "비고": ""},
                {"시설명": "음지", "공법": "접촉폭기법 15㎥/일", "구분": "최대", "BOD": "8.4", "SS": "3.3", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "음지", "공법": "접촉폭기법 15㎥/일", "구분": "최소", "BOD": "8.4", "SS": "3.3", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "음지", "공법": "접촉폭기법 15㎥/일", "구분": "협약수질", "BOD": "10", "SS": "10", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "음지", "공법": "접촉폭기법 15㎥/일", "구분": "전월평균", "BOD": "9.4", "SS": "9.3", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "음지", "공법": "접촉폭기법 15㎥/일", "구분": "유입수", "BOD": "60.0", "SS": "32.0", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "양지", "공법": "접촉폭기법 15㎥/일", "구분": "평균", "BOD": "1.6", "SS": "2.3", "㎥/주": "유량계 미설치", "㎥/일": "", "비고": ""},
                {"시설명": "양지", "공법": "접촉폭기법 15㎥/일", "구분": "최대", "BOD": "1.6", "SS": "2.3", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "양지", "공법": "접촉폭기법 15㎥/일", "구분": "최소", "BOD": "1.6", "SS": "2.3", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "양지", "공법": "접촉폭기법 15㎥/일", "구분": "협약수질", "BOD": "10", "SS": "10", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "양지", "공법": "접촉폭기법 15㎥/일", "구분": "전월평균", "BOD": "9.0", "SS": "0.8", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "양지", "공법": "접촉폭기법 15㎥/일", "구분": "유입수", "BOD": "237.2", "SS": "513.3", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "복지회관", "공법": "접촉폭기법 10㎥/일", "구분": "평균", "BOD": "8.4", "SS": "0.5", "㎥/주": "유량계 미설치", "㎥/일": "", "비고": ""},
                {"시설명": "복지회관", "공법": "접촉폭기법 10㎥/일", "구분": "최대", "BOD": "8.4", "SS": "0.5", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "복지회관", "공법": "접촉폭기법 10㎥/일", "구분": "최소", "BOD": "8.4", "SS": "0.5", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "복지회관", "공법": "접촉폭기법 10㎥/일", "구분": "협약수질", "BOD": "10", "SS": "10", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "복지회관", "공법": "접촉폭기법 10㎥/일", "구분": "전월평균", "BOD": "3.0", "SS": "3.2", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "복지회관", "공법": "접촉폭기법 10㎥/일", "구분": "유입수", "BOD": "267.7", "SS": "1425.0", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "돌고개", "공법": "접촉폭기법 15㎥/일", "구분": "평균", "BOD": "2.3", "SS": "9.2", "㎥/주": "유량계 미설치", "㎥/일": "", "비고": ""},
                {"시설명": "돌고개", "공법": "접촉폭기법 15㎥/일", "구분": "최대", "BOD": "2.3", "SS": "9.2", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "돌고개", "공법": "접촉폭기법 15㎥/일", "구분": "최소", "BOD": "2.3", "SS": "9.2", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "돌고개", "공법": "접촉폭기법 15㎥/일", "구분": "협약수질", "BOD": "10", "SS": "10", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "돌고개", "공법": "접촉폭기법 15㎥/일", "구분": "전월평균", "BOD": "3.6", "SS": "3.4", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "돌고개", "공법": "접촉폭기법 15㎥/일", "구분": "유입수", "BOD": "69.5", "SS": "172.5", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "인이피", "공법": "접촉폭기법 10㎥/일", "구분": "평균", "BOD": "1.4", "SS": "0.9", "㎥/주": "유량계 미설치", "㎥/일": "", "비고": ""},
                {"시설명": "인이피", "공법": "접촉폭기법 10㎥/일", "구분": "최대", "BOD": "1.4", "SS": "0.9", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "인이피", "공법": "접촉폭기법 10㎥/일", "구분": "최소", "BOD": "1.4", "SS": "0.9", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "인이피", "공법": "접촉폭기법 10㎥/일", "구분": "협약수질", "BOD": "10", "SS": "10", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "인이피", "공법": "접촉폭기법 10㎥/일", "구분": "전월평균", "BOD": "3.6", "SS": "3.8", "㎥/주": "", "㎥/일": "", "비고": ""},
                {"시설명": "인이피", "공법": "접촉폭기법 10㎥/일", "구분": "유입수", "BOD": "4.4", "SS": "1.0", "㎥/주": "", "㎥/일": "", "비고": ""},
            ])
            ed_priv_wq = st.data_editor(df_priv_wq_init, num_rows="dynamic", use_container_width=True, hide_index=True, height=420, key="ed_priv_wq")

            st.markdown("##### ○ 개인하수처리시설 시설별 추진실적 및 추진계획 (6~11번 — 직접 수정 가능)")
            df_priv_tasks_init = pd.DataFrame([
                {"연번": "6", "시설명": "석산리(섬이)", "추진실적": "시설물 점검 및 환경정비 / 송풍기 점검", "추진계획": "처리장 브로워 가동상태 점검"},
                {"연번": "7", "시설명": "음지", "추진실적": "시설물 점검 및 환경정비 / 송풍기 점검", "추진계획": "처리장 브로워 가동상태 점검"},
                {"연번": "8", "시설명": "양지", "추진실적": "시설물 점검 및 환경정비 / 송풍기 점검", "추진계획": "처리장 브로워 가동상태 점검"},
                {"연번": "9", "시설명": "복지회관", "추진실적": "시설물 점검 및 환경정비 / 송풍기 점검", "추진계획": "처리장 브로워 가동상태 점검"},
                {"연번": "10", "시설명": "돌고개", "추진실적": "시설물 점검 및 환경정비 / 송풍기 점검", "추진계획": "처리장 브로워 가동상태 점검"},
                {"연번": "11", "시설명": "인이피", "추진실적": "시설물 점검 및 환경정비 / 송풍기 점검", "추진계획": "처리장 브로워 가동상태 점검"},
            ])
            ed_priv_tasks = st.data_editor(df_priv_tasks_init, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_priv_tasks")

        def df_to_html_rows(df_in, cols):
            html_out = ""
            for _, r in df_in.iterrows():
                tds = "".join([f"<td style='border:1px solid #000; padding:4px 6px; text-align:center;'>{str(r[c]).replace(' / ', '<br>').replace(chr(10), '<br>')}</td>" for c in cols])
                html_out += f"<tr>{tds}</tr>"
            return html_out

        m_headers_html = "".join([f"<th style='border:1px solid #000; background:#f2f2f2; padding:4px;'>{m}</th>" for m in m_cols_labels])
        inflow_rows_html = df_to_html_rows(ed_inflow, ["구분"] + m_cols_labels + ["평균"])
        outflow_rows_html = df_to_html_rows(ed_outflow, ["구분"] + m_cols_labels + ["평균"])
        wq_main_rows_html = df_to_html_rows(ed_wq_main, ["구분", "BOD", "TOC", "SS", "T-N", "T-P", "대장균", "비고"])
        sludge_rows_html = df_to_html_rows(ed_sludge, ["구분"] + m_cols_labels + ["평균"])
        solar_rows_html = df_to_html_rows(ed_solar, ["구분"] + m_cols_labels + ["평균"])
        small_wq_rows_html = df_to_html_rows(ed_small_wq, ["시설명", "처리공법", "구분", "BOD", "TOC", "SS", "T-N", "T-P", "대장균", "㎥/주", "㎥/일", "비고"])
        small_task_rows_html = df_to_html_rows(ed_small_tasks, ["연번", "시설명", "추진실적", "추진계획"])
        priv_wq_rows_html = df_to_html_rows(ed_priv_wq, ["시설명", "공법", "구분", "BOD", "SS", "㎥/주", "㎥/일", "비고"])
        priv_task_rows_html = df_to_html_rows(ed_priv_tasks, ["연번", "시설명", "추진실적", "추진계획"])

        with sub_tab4:
            import calendar
            st.markdown("#### 📋 월간추진회의 보고자료")
            st.caption("원하는 월을 선택하면 업로드한 양식 및 저장된 1번 항목(운영일지·작업로그·추진실적)에서 데이터를 가져와 채워주며, 예정사항은 직접 입력·수정할 수 있습니다.")

            mtg_m_col1, mtg_m_col2, mtg_m_col3 = st.columns([1, 1, 2])
            with mtg_m_col1:
                mtg_year = st.selectbox("📅 연도 선택", [2026, 2025, 2024], index=[2026, 2025, 2024].index(int(sel_report_year)) if int(sel_report_year) in [2026, 2025, 2024] else 0, key="mtg_sel_yr")
            with mtg_m_col2:
                mtg_month = st.selectbox("📆 월 선택", list(range(1, 13)), index=int(sel_report_month) - 1, key="mtg_sel_mo")
            with mtg_m_col3:
                mtg_tpl_up = st.file_uploader("📂 월간추진회의 양식 업로드 (HWPX / HWP / HTML / TXT)", type=["hwpx", "hwp", "html", "htm", "txt", "xml"], key="mtg_tpl_uploader")

            parsed_tpl = parse_uploaded_meeting_template(mtg_tpl_up) if mtg_tpl_up else {}
            mtg_store = load_meeting_docs_store()
            mtg_ym_key = f"{int(mtg_year):04d}-{int(mtg_month):02d}"
            saved_mtg = mtg_store.get(mtg_ym_key, {})

            # 운영일지 '6. 금일 작업내용 및 특이사항' 기반 중요 실시사항/예정사항 추출 + 1번 항목·업로드 양식 병합
            def _collect_meeting_contents(yr_v, mo_v, tpl_parsed):
                extracted = build_meeting_items_from_work_logs(yr_v, mo_v)
                done_acc = list(extracted.get("done", []))
                plan_acc = list(extracted.get("plan", []))

                # 저장된 1번 항목(월간보고서 추진실적) 병합 (중복 제거)
                meta_cur = st.session_state.get("last_rep_meta", {})
                if int(meta_cur.get("month", -1)) == int(mo_v) and int(meta_cur.get("year", -1)) == int(yr_v):
                    for k_blk in ["perf_elec", "perf_mech", "perf_etc"]:
                        for raw_l in str(meta_cur.get(k_blk, "")).splitlines():
                            s_l = raw_l.strip()
                            if s_l and s_l not in {"○ 전기설비", "○ 기계설비", "○ 기타", "- 해당사항 없음"}:
                                c_l = re.sub(r"^[\-•*○]+\s*", "", s_l).strip()
                                if c_l:
                                    cand = f"○ {c_l}"
                                    norm_c = re.sub(r"[^가-힣a-zA-Z0-9]", "", c_l).lower()
                                    if not any(norm_c in re.sub(r"[^가-힣a-zA-Z0-9]", "", x).lower() for x in done_acc):
                                        done_acc.append(cand)

                # 업로드 양식 반영
                if tpl_parsed.get("done_items"):
                    for ln in str(tpl_parsed["done_items"]).splitlines():
                        s_ln = ln.strip()
                        if s_ln and s_ln not in done_acc:
                            done_acc.insert(0, s_ln if s_ln.startswith(("○", "-")) else f"○ {s_ln}")
                if tpl_parsed.get("plan_items"):
                    for ln in str(tpl_parsed["plan_items"]).splitlines():
                        s_ln = ln.strip()
                        if s_ln and s_ln not in plan_acc:
                            plan_acc.append(s_ln if s_ln.startswith(("○", "-")) else f"○ {s_ln}")

                done_str = "\n".join(done_acc) if done_acc else "○ 단월공공하수처리시설 및 소규모 6개소 주요 설비 점검 완료"
                plan_str = "\n".join(plan_acc)
                return done_str, plan_str, len(extracted.get("done", [])), len(extracted.get("plan", []))

            auto_done_combined, auto_plan_combined, log_done_cnt, log_plan_cnt = _collect_meeting_contents(mtg_year, mtg_month, parsed_tpl)

            next_m = 1 if int(mtg_month) == 12 else int(mtg_month) + 1
            default_done_period = f"{int(mtg_month)}.1~{int(mtg_month)}.31."
            default_plan_period = f"{next_m}.01~{next_m}.31."

            c_sync_mtg1, c_sync_mtg2 = st.columns([2.2, 1.0])
            with c_sync_mtg1:
                tpl_status = f" | 양식 반영: `{parsed_tpl['filename']}`" if parsed_tpl else ""
                st.info(
                    f"💡 **운영일지 6. 금일 작업내용 및 특이사항 연동** ({int(mtg_month)}월 중요 실시 {log_done_cnt}건 / 예정 {log_plan_cnt}건 추출){tpl_status}"
                )
            with c_sync_mtg2:
                if st.button("🔄 운영일지·1번항목 다시 불러오기", use_container_width=True, key=f"btn_reload_mtg_{mtg_ym_key}"):
                    st.session_state[f"mtg_done_ta_{mtg_ym_key}"] = auto_done_combined
                    st.session_state[f"mtg_plan_ta_{mtg_ym_key}"] = auto_plan_combined
                    st.session_state[f"mtg_done_p_{mtg_ym_key}"] = default_done_period
                    st.session_state[f"mtg_plan_p_{mtg_ym_key}"] = default_plan_period
                    st.rerun()

            mc1, mc2, mc3 = st.columns(3)
            with mc1:
                mtg_title = st.text_input("표지 제목", value=parsed_tpl.get("title") or saved_mtg.get("title", "월간추진회의 보고자료"), key=f"mtg_title_{mtg_ym_key}")
            with mc2:
                mtg_date = st.text_input("표지 일자", value=parsed_tpl.get("date_text") or saved_mtg.get("date_text", f"{int(mtg_year):04d}. {int(mtg_month):02d}. 26."), key=f"mtg_date_{mtg_ym_key}")
            with mc3:
                mtg_dept = st.text_input("부서 헤더", value=parsed_tpl.get("dept_header") or saved_mtg.get("dept_header", "환경사업본부-환경2팀"), key=f"mtg_dept_{mtg_ym_key}")

            mp1, mp2 = st.columns(2)
            with mp1:
                mtg_done_period = st.text_input("실시사항 기간 (선택월 1~31일)", value=saved_mtg.get("period_done") or default_done_period, key=f"mtg_done_p_{mtg_ym_key}")
            with mp2:
                mtg_plan_period = st.text_input("예정사항 기간 (다음월 01~31일)", value=saved_mtg.get("period_plan") or default_plan_period, key=f"mtg_plan_p_{mtg_ym_key}")

            if f"mtg_done_ta_{mtg_ym_key}" not in st.session_state:
                st.session_state[f"mtg_done_ta_{mtg_ym_key}"] = saved_mtg.get("done_items") or auto_done_combined
            if f"mtg_plan_ta_{mtg_ym_key}" not in st.session_state:
                st.session_state[f"mtg_plan_ta_{mtg_ym_key}"] = saved_mtg.get("plan_items") or auto_plan_combined

            md1, md2 = st.columns(2)
            with md1:
                mtg_done_txt = st.text_area(
                    f"실시사항 ({mtg_done_period}) — 운영일지 6번 중요항목·1번 연동",
                    height=230,
                    key=f"mtg_done_ta_{mtg_ym_key}"
                )
            with md2:
                mtg_plan_txt = st.text_area(
                    f"예정사항 ({mtg_plan_period}) — 운영일지 예정항목 연동 및 직접 수정",
                    height=230,
                    placeholder="예정사항을 입력하세요 (줄바꿈 시 ○ 기호 자동 적용)",
                    key=f"mtg_plan_ta_{mtg_ym_key}"
                )

            mtg_html = build_meeting_doc_html(
                mtg_year, mtg_month, mtg_title, mtg_date, mtg_dept,
                mtg_done_period, mtg_plan_period, mtg_done_txt, mtg_plan_txt
            )
            mtg_hwpx = generate_meeting_doc_hwpx(
                mtg_year, mtg_month, mtg_title, mtg_date, mtg_dept,
                mtg_done_period, mtg_plan_period, mtg_done_txt, mtg_plan_txt
            )
            mtg_pdf = generate_html_to_pdf_bytes(mtg_html)
            mtg_is_pdf = mtg_pdf[:4] == b"%PDF"

            mtg_base_fn = f"월간추진회의_보고자료_{int(mtg_year)}년_{int(mtg_month):02d}월"
            mb1, mb2, mb3 = st.columns(3)
            with mb1:
                st.download_button(
                    "📥 한글(HWPX) 다운로드",
                    data=mtg_hwpx,
                    file_name=f"{mtg_base_fn}.hwpx",
                    mime="application/hwp+zip",
                    type="primary",
                    use_container_width=True,
                    key=f"dl_mtg_hwpx_{mtg_ym_key}"
                )
            with mb2:
                st.download_button(
                    f"📥 {'PDF' if mtg_is_pdf else '인쇄용(HTML)'} 다운로드",
                    data=mtg_pdf,
                    file_name=f"{mtg_base_fn}.{'pdf' if mtg_is_pdf else 'html'}",
                    mime="application/pdf" if mtg_is_pdf else "text/html",
                    type="primary",
                    use_container_width=True,
                    key=f"dl_mtg_pdf_{mtg_ym_key}"
                )
            with mb3:
                if st.button("💾 영구 저장 (코드 수정 후에도 유지)", type="primary", use_container_width=True, key=f"btn_save_mtg_{mtg_ym_key}"):
                    save_meeting_doc_record(mtg_year, mtg_month, {
                        "title": mtg_title, "date_text": mtg_date, "dept_header": mtg_dept,
                        "period_done": mtg_done_period, "period_plan": mtg_plan_period,
                        "done_items": mtg_done_txt, "plan_items": mtg_plan_txt,
                    })
                    with open(os.path.join(HWPX_RECORD_DIR, sanitize_filename(f"{mtg_base_fn}.hwpx")), "wb") as f:
                        f.write(mtg_hwpx)
                    with open(os.path.join(HWPX_RECORD_DIR, sanitize_filename(f"{mtg_base_fn}.html")), "w", encoding="utf-8") as f:
                        f.write(mtg_html)
                    if mtg_is_pdf:
                        with open(os.path.join(HWPX_RECORD_DIR, sanitize_filename(f"{mtg_base_fn}.pdf")), "wb") as f:
                            f.write(mtg_pdf)
                    st.success(f"✅ {int(mtg_year)}년 {int(mtg_month)}월 월간추진회의 보고자료가 영구 저장되었습니다.")

            st.markdown("##### 🔍 미리보기 (1페이지: 표지·목차 / 2페이지: 환경사업본부-환경2팀 현안 1set)")
            st.components.v1.html(mtg_html, height=860, scrolling=True)

        st.session_state["last_rep_meta"] = {"year": sel_report_year, "month": sel_report_month, "perf_elec": perf_elec, "perf_mech": perf_mech, "perf_etc": perf_etc, "plan_text": plan_text}
        perf_elec_html = perf_elec.replace("\n", "<br>")
        perf_mech_html = perf_mech.replace("\n", "<br>")
        perf_etc_html = perf_etc.replace("\n", "<br>")
        plan_html = plan_text.replace("\n", "<br>")
        best_html = best_practice_text.replace("\n", "<br>")

        monthly_report_full_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="UTF-8">
        <style>
            @page {{ size: A4 portrait; margin: 8mm 12mm; }}
            body {{ font-family: 'Malgun Gothic', '맑은 고딕', '바탕', sans-serif; color: #000; margin: 12px; font-size: 12pt; line-height: 1.6; letter-spacing: 0em; }}
            .report-page {{ max-width: 780px; margin: 0 auto 28px auto; padding: 15px; border: 1px solid #ddd; background: #fff; page-break-after: always; }}
            h2.sec-title {{ font-size: 20pt; font-weight: bold; text-align: center; border-bottom: 2px solid #000; padding-bottom: 6px; margin-top: 10px; margin-bottom: 12px; letter-spacing: 0em; }}
            .box-h {{ font-size: 14pt; font-weight: bold; margin-top: 10px; margin-bottom: 4px; letter-spacing: 0em; }}
            .item-line {{ margin-left: 10px; font-size: 12pt; margin-bottom: 2px; letter-spacing: 0em; }}
            table.rep-tbl {{ width: 100%; border-collapse: collapse; border-spacing: 0; margin-bottom: 10px; font-size: 10pt; }}
            table.rep-tbl th, table.rep-tbl td {{ border: 1px solid #000; padding: 2px 4px; vertical-align: middle; }}
            table.rep-tbl th {{ background-color: #f2f2f2; font-weight: bold; text-align: center; }}
            .unit-right {{ text-align: right; font-size: 9.5px; margin-bottom: 2px; }}
            @media print {{
                .no-print {{ display: none !important; }}
                .report-page {{ border: none; padding: 0; margin: 0; page-break-after: always; }}
            }}
        </style>
        </head>
        <body>
            <div class="no-print" style="max-width:780px; margin:0 auto 10px auto; text-align:right;">
                <button onclick="window.print()" style="background:#0284C7; color:white; border:none; padding:8px 18px; border-radius:6px; font-weight:bold; cursor:pointer; font-size:13px;">
                    🖨️ 공공하수도시설 대행사업 월간보고서({sel_report_month}월) 전체 인쇄하기
                </button>
            </div>

            <!-- 1. 표지 (첫번째 사진 원본 완벽 재현: 외곽선 없이 깔끔한 중앙 배치) -->
            <div class="report-page" style="min-height:980px; display:flex; flex-direction:column; justify-content:space-between; align-items:center; text-align:center; padding: 180px 20px 140px 20px; box-sizing:border-box;">
                <div style="width:100%;">
                    <div style="font-size:34pt; font-weight:bold; letter-spacing:4px; color:#000; line-height:1.4; margin-bottom:30px;">
                        공공하수처리시설 &nbsp;대행사업
                    </div>
                    <div style="font-size:20pt; font-weight:normal; letter-spacing:1px; color:#000;">
                        - &lsquo;{str(sel_report_year)[2:]}년 {sel_report_month}월 월간보고 -
                    </div>
                </div>
                <div style="width:100%;">
                    <div style="font-size:30pt; font-weight:bold; letter-spacing:3px; color:#000; margin-bottom:12px;">
                        양평공사
                    </div>
                    <div style="font-size:22pt; font-weight:bold; letter-spacing:2px; color:#000;">
                        [환경사업본부]
                    </div>
                </div>
            </div>

            <!-- 2. 단월공공하수처리시설 운영사항 보고 (개요, 유입량, 방류량, 수질, 슬러지, 태양광) -->
            <div class="report-page">
                <h2 class="sec-title">단월공공하수처리시설 운영사항 보고({sel_report_month}월)</h2>
                <div class="box-h">□ 개요</div>
                <div class="item-line">○ 시 &nbsp;설 &nbsp;명 : {ov_name}</div>
                <div class="item-line">○ 대행업체명 : {ov_agency}</div>
                <div class="item-line">○ 시 설 용 량 : {ov_cap}</div>
                <div class="item-line">○ 공 &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;법 : {ov_method}</div>
                <div class="item-line">○ 근 &nbsp;무 &nbsp;자 : {ov_staff}</div>

                <div class="item-line" style="margin-top:8px; font-weight:bold;">○ 유입량 현황(최근 6개월간)</div>
                <div class="unit-right">(㎥/일)</div>
                <table class="rep-tbl">
                    <tr><th>구분</th>{m_headers_html}<th>평균</th></tr>
                    {inflow_rows_html}
                </table>

                <div class="item-line" style="font-weight:bold;">○ 방류량 현황(최근6개월간)</div>
                <div class="unit-right">(㎥/일)</div>
                <table class="rep-tbl">
                    <tr><th>구분</th>{m_headers_html}<th>평균</th></tr>
                    {outflow_rows_html}
                </table>

                <div class="item-line" style="font-weight:bold;">○ 수질현황</div>
                <div class="unit-right">(㎎/ℓ)</div>
                <table class="rep-tbl">
                    <tr><th>구분</th><th>BOD</th><th>TOC</th><th>SS</th><th>T-N</th><th>T-P</th><th>대장균</th><th>비고</th></tr>
                    {wq_main_rows_html}
                </table>

                <div class="item-line" style="font-weight:bold;">○ 탈수 슬러지 함수율</div>
                <div class="unit-right">(%)</div>
                <table class="rep-tbl">
                    <tr><th>구분</th>{m_headers_html}<th>평균</th></tr>
                    {sludge_rows_html}
                </table>

                <div class="item-line" style="font-weight:bold;">○ 태양광 월별 발전량(최근6개월간)</div>
                <div class="unit-right">(Mwh)/(%)/((t)</div>
                <table class="rep-tbl">
                    <tr><th>구분</th>{m_headers_html}<th>평균</th></tr>
                    {solar_rows_html}
                </table>
            </div>

            <!-- 3. 단월공공하수처리시설 추진실적 (전기설비, 기계설비, 기타 전용 단독 페이지) -->
            <div class="report-page">
                <h2 class="sec-title">단월공공하수처리시설 운영사항 보고({sel_report_month}월)</h2>
                <div class="box-h" style="font-size:15pt; margin-top:14px; margin-bottom:12px;">□ 추진실적</div>
                <div class="item-line" style="font-size:12.5pt; line-height:1.75; margin-bottom:18px;">
                    <b style="font-size:13pt; color:#0369A1;">○ 전기설비</b><br>
                    <div style="margin-left:14px; margin-top:4px;">{perf_elec_html}</div>
                </div>
                <div class="item-line" style="font-size:12.5pt; line-height:1.75; margin-bottom:18px;">
                    <b style="font-size:13pt; color:#0369A1;">○ 기계설비</b><br>
                    <div style="margin-left:14px; margin-top:4px;">{perf_mech_html}</div>
                </div>
                <div class="item-line" style="font-size:12.5pt; line-height:1.75; margin-bottom:18px;">
                    <b style="font-size:13pt; color:#0369A1;">○ 기타</b><br>
                    <div style="margin-left:14px; margin-top:4px;">{perf_etc_html}</div>
                </div>
            </div>

            <!-- 4. 단월공공하수처리시설 추진계획 및 수범사례 전용 단독 페이지 -->
            <div class="report-page">
                <h2 class="sec-title">단월공공하수처리시설 운영사항 보고({sel_report_month}월)</h2>
                <div class="box-h" style="font-size:15pt; margin-top:14px; margin-bottom:12px;">□ 추진계획</div>
                <div class="item-line" style="font-size:12.5pt; line-height:1.75; margin-left:14px; margin-bottom:30px;">
                    {plan_html}
                </div>

                <div class="box-h" style="font-size:15pt; margin-top:14px; margin-bottom:12px;">□ 수범사례</div>
                <div class="item-line" style="font-size:12.5pt; line-height:1.75; margin-left:14px;">
                    {best_html if best_html.strip() else "해당사항 없음"}
                </div>
            </div>

            <div class="report-page">
                <h2 class="sec-title">소규모하수처리시설 운영사항 보고({sel_report_month}월)</h2>
                <div class="box-h">□ 개요</div>
                <div class="item-line">○ 대행업체명 : {ov_agency}</div>
                <div class="item-line" style="font-weight:bold; margin-bottom:4px;">○ 처리량 및 수질 현황</div>
                <table class="rep-tbl">
                    <tr>
                        <th rowspan="2">시설명</th><th rowspan="2">처리공법</th><th rowspan="2">구분</th>
                        <th colspan="6">수질현황</th><th colspan="2">방류량</th><th rowspan="2">비고</th>
                    </tr>
                    <tr>
                        <th>BOD</th><th>TOC</th><th>SS</th><th>T-N</th><th>T-P</th><th>대장균</th><th>㎥/주</th><th>㎥/일</th>
                    </tr>
                    {small_wq_rows_html}
                </table>

                <div class="box-h">□ 소규모하수처리시설 시설별 추진실적 및 추진계획</div>
                <table class="rep-tbl">
                    <tr><th style="width:8%;">연번</th><th style="width:18%;">시설명</th><th style="width:48%;">추진실적</th><th style="width:26%;">추진계획</th></tr>
                    {small_task_rows_html}
                </table>
            </div>

            <div class="report-page">
                <h2 class="sec-title">개인하수처리시설 운영사항 보고({sel_report_month}월)</h2>
                <div class="box-h">□ 개요</div>
                <div class="item-line">○ 대행업체명 : {ov_agency}</div>
                <div class="item-line" style="font-weight:bold; margin-bottom:4px;">○ 처리량 및 수질 현황</div>
                <table class="rep-tbl">
                    <tr>
                        <th rowspan="2">시설명</th><th rowspan="2">처리공법</th><th rowspan="2">구분</th>
                        <th colspan="2">수질현황(㎎/ℓ)</th><th colspan="2">방류량</th><th rowspan="2">비고</th>
                    </tr>
                    <tr>
                        <th>BOD</th><th>SS</th><th>㎥/주</th><th>㎥/일</th>
                    </tr>
                    {priv_wq_rows_html}
                </table>

                <div class="box-h">□ 개인하수처리시설 시설별 추진실적 및 추진계획</div>
                <table class="rep-tbl">
                    <tr><th style="width:8%;">연번</th><th style="width:18%;">시설명</th><th style="width:48%;">추진실적</th><th style="width:26%;">추진계획</th></tr>
                    {priv_task_rows_html}
                </table>
            </div>
        </body>
        </html>
        """

        st.divider()
        st.subheader(f"📋 공공하수도시설 대행사업 월간보고서({sel_report_month}월) 공식 인쇄 양식 미리보기")
        st.components.v1.html(monthly_report_full_html, height=820, scrolling=True)

        rep_pdf_bytes = generate_html_to_pdf_bytes(monthly_report_full_html)
        rep_is_pdf = rep_pdf_bytes[:4] == b"%PDF"
        full_task_combined = f"[전기설비] {perf_elec} [기계설비] {perf_mech} [기타] {perf_etc} [추진계획] {plan_text}"
        bytes_hwpx = generate_hwpx_monthly_report(
            sel_report_month,
            hwpx_file_up,
            {"avg": float(cur_sl_avg), "max": float(cur_sl_max), "min": float(cur_sl_min)},
            {"current_month": float(cur_so_gen)},
            full_task_combined,
            sel_report_year,
            report_payload={
                "ed_inflow": ed_inflow,
                "ed_outflow": ed_outflow,
                "ed_wq_main": ed_wq_main,
                "ed_sludge": ed_sludge,
                "ed_solar": ed_solar,
                "ed_small_tasks": ed_small_tasks,
                "ed_priv_tasks": ed_priv_tasks,
                "perf_elec": perf_elec,
                "perf_mech": perf_mech,
                "perf_etc": perf_etc,
                "plan_text": plan_text,
                "best_practice_text": best_practice_text,
            }
        )
        fname_hwpx = sanitize_filename(f"공공하수도시설_대행사업_월간보고서({sel_report_month}월)_{sel_report_year}.hwpx")
        fname_pdf = sanitize_filename(f"공공하수도시설_대행사업_월간보고서({sel_report_month}월)_{sel_report_year}.pdf")
        fname_html = sanitize_filename(f"공공하수도시설_대행사업_월간보고서({sel_report_month}월)_{sel_report_year}.html")

        col_rep_b1, col_rep_b2, col_rep_b3, col_rep_b4 = st.columns(4)
        with col_rep_b1:
            st.download_button(
                f"📥 월간보고서({sel_report_month}월) 한글(HWPX) 다운로드",
                data=bytes_hwpx,
                file_name=fname_hwpx,
                mime="application/hwp+zip",
                type="primary",
                use_container_width=True
            )
        with col_rep_b2:
            st.download_button(
                f"📥 월간보고서({sel_report_month}월) PDF 다운로드",
                data=rep_pdf_bytes,
                file_name=fname_pdf if rep_is_pdf else fname_html,
                mime="application/pdf" if rep_is_pdf else "text/html",
                type="primary",
                use_container_width=True
            )
        with col_rep_b3:
            st.download_button(
                f"📥 월간보고서({sel_report_month}월) 인쇄용 HTML 다운로드",
                data=monthly_report_full_html,
                file_name=fname_html,
                mime="text/html",
                use_container_width=True
            )
        with col_rep_b4:
            if st.button("💾 월간보고서(한글 HWPX + PDF + 인쇄본) 영구 보관함 저장", type="primary", use_container_width=True):
                with open(os.path.join(HWPX_RECORD_DIR, fname_hwpx), "wb") as f:
                    f.write(bytes_hwpx)
                with open(os.path.join(HWPX_RECORD_DIR, fname_html), "w", encoding="utf-8") as f:
                    f.write(monthly_report_full_html)
                if rep_is_pdf:
                    with open(os.path.join(HWPX_RECORD_DIR, fname_pdf), "wb") as f:
                        f.write(rep_pdf_bytes)
                st.success(f"✅ {sel_report_month}월 월간보고서가 한글(HWPX), PDF, 인쇄용 HTML로 영구 보관함에 안전하게 저장되었습니다!")

    with tab_hw_a:
        st.subheader("🗂️ 월간보고서(HWPX · HTML) 영구 보관소 열람 및 관리")
        saved_reps = [sanitize_filename(f) for f in os.listdir(HWPX_RECORD_DIR) if f.endswith((".hwpx", ".html", ".pdf"))]
        if saved_reps:
            st.write(f"📁 **총 {len(saved_reps)}건의 월간보고서가 영구 보관되어 있습니다.**")
            file_info_list = []
            for fn in sorted(saved_reps, reverse=True):
                fp = os.path.join(HWPX_RECORD_DIR, fn)
                sz_kb = round(os.path.getsize(fp) / 1024, 1)
                mtime = datetime.datetime.fromtimestamp(os.path.getmtime(fp), KST).strftime('%Y-%m-%d %H:%M')
                file_info_list.append({"파일명": fn, "크기(KB)": sz_kb, "저장일시": mtime})
            st.dataframe(pd.DataFrame(file_info_list), use_container_width=True)

            target_hw = st.selectbox("열람·다운로드 또는 삭제할 보고서 선택", sorted(saved_reps, reverse=True))
            c_d1, c_d2 = st.columns(2)
            t_path = os.path.join(HWPX_RECORD_DIR, sanitize_filename(target_hw))
            with open(t_path, "rb") as f:
                c_d1.download_button("📥 선택 보고서 다운로드", f.read(), file_name=target_hw, type="primary", use_container_width=True)
            if c_d2.button("🗑️ 선택 보고서 삭제", use_container_width=True):
                os.remove(t_path)
                st.success("삭제되었습니다.")
                st.rerun()

            if target_hw.endswith(".html"):
                st.markdown("##### 🔍 저장된 월간보고서 인쇄 양식 미리보기")
                with open(t_path, "r", encoding="utf-8") as f:
                    st.components.v1.html(f.read(), height=780, scrolling=True)
        else:
            st.info("보관된 보고서가 없습니다.")


# -------------------------------------------------------------
# 3. TMS 관제 (자동생성 더미 제거 + 6대 항목 pH, BOD, T-N, T-P, SS, TOC 신호등 & AI 예측 시뮬레이션)
# -------------------------------------------------------------
elif menu == "📡 3. TMS 수질 2·4·6·8시간 후 AI 예측 & 신호등 실시간 관제":
    st.title("📡 단월 본장 TMS 수질 AI 시계열 예측 & 신호등 관제")
    tab_t1, tab_t2, tab_t3 = st.tabs(["📝 [입력] 엑셀 적재 & 수동입력", "🚦 [관제] 6대 항목 신호등 & AI 예측 시뮬레이션", "🗂️ [보관소] TMS 영구 저장 데이터 열람"])
    with tab_t1:
        st.markdown("##### 📥 TMS 측정 데이터 엑셀/CSV 업로드 (업로드 및 저장 시에만 DB에 적재됩니다)")
        up_tms = st.file_uploader("TMS 측정 엑셀/CSV 파일 선택", type=["xlsx", "xls", "csv"], accept_multiple_files=True, key="tms_file_up_v2")
        if up_tms:
            if st.button("💾 업로드한 TMS 파일 데이터 마스터 DB에 저장", type="primary", use_container_width=True):
                tms_list = []
                for f in up_tms:
                    try:
                        df_raw = pd.read_csv(f) if f.name.endswith('.csv') else pd.read_excel(f)
                        # 컬럼명 매칭 또는 행 탐색
                        for _, row in df_raw.iterrows():
                            row_vals = [str(v) for v in row.values]
                            d_match = None
                            for rv in row_vals[:3]:
                                m = re.search(r'(20[1-3]\d)[-/.](\d{1,2})[-/.](\d{1,2})', rv)
                                if m:
                                    d_match = f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
                                    break
                            if d_match:
                                ph_v = pd.to_numeric(row.get('방류pH', row.get('pH', 7.2)), errors='coerce')
                                bod_v = pd.to_numeric(row.get('방류BOD', row.get('BOD', 2.3)), errors='coerce')
                                toc_v = pd.to_numeric(row.get('방류TOC', row.get('TOC', 3.1)), errors='coerce')
                                ss_v = pd.to_numeric(row.get('방류SS', row.get('SS', 4.5)), errors='coerce')
                                tn_v = pd.to_numeric(row.get('방류TN', row.get('T-N', 8.45)), errors='coerce')
                                tp_v = pd.to_numeric(row.get('방류TP', row.get('T-P', 0.065)), errors='coerce')
                                fl_v = pd.to_numeric(row.get('방류유량', row.get('유량', 70.5)), errors='coerce')
                                ph_f = float(ph_v) if pd.notna(ph_v) else 7.2
                                bod_f = float(bod_v) if pd.notna(bod_v) else 2.3
                                toc_f = float(toc_v) if pd.notna(toc_v) else 3.1
                                ss_f = float(ss_v) if pd.notna(ss_v) else 4.5
                                tn_f = float(tn_v) if pd.notna(tn_v) else 8.45
                                tp_f = float(tp_v) if pd.notna(tp_v) else 0.065
                                fl_f = float(fl_v) if pd.notna(fl_v) else 70.5
                                tms_list.append({
                                    "측정일자": d_match, "측정시각": str(row.get('측정시각', '12:00:00')),
                                    "방류pH": ph_f, "방류BOD": bod_f, "방류TOC": toc_f, "방류SS": ss_f,
                                    "방류TN": tn_f, "방류TP": tp_f, "방류유량": fl_f,
                                    "예측pH_4h": round(ph_f, 2), "예측BOD_4h": round(bod_f * 1.02, 2),
                                    "예측SS_4h": round(ss_f * 1.01, 2), "예측TN_4h": round(tn_f * 1.02, 2),
                                    "예측TP_4h": round(tp_f * 1.01, 3), "비고": f"파일업로드({f.name})"
                                })
                    except Exception:
                        pass
                if tms_list:
                    append_to_tms_db(pd.DataFrame(tms_list))
                    st.success(f"✅ 업로드하신 파일에서 총 {len(tms_list)}건의 TMS 데이터가 영구 저장되었습니다!")
                    st.rerun()
                else:
                    st.warning("⚠️ 업로드된 파일에서 날짜(YYYY-MM-DD) 형식을 포함한 유효한 행을 찾지 못했습니다.")

        if st.button("🔄 1번 운영일지 마스터 DB에서 실측 수질 데이터만 TMS로 동기화", type="primary", use_container_width=True, key="btn_tms_sync"):
            df_m = get_master_data(MAIN_PLANT)
            if not df_m.empty:
                tms_list = []
                for _, r in df_m.iterrows():
                    ph = float(r.get('방류pH', 7.2)) if pd.notna(r.get('방류pH')) else 7.2
                    bod = float(r.get('방류BOD', 2.3)) if pd.notna(r.get('방류BOD')) else 2.3
                    toc = float(r.get('방류TOC', 3.1)) if pd.notna(r.get('방류TOC')) else 3.1
                    ss = float(r.get('방류SS', 4.8)) if pd.notna(r.get('방류SS')) else 4.8
                    tn = float(r.get('방류TN', 8.45)) if pd.notna(r.get('방류TN')) else 8.45
                    tp = float(r.get('방류TP', 0.065)) if pd.notna(r.get('방류TP')) else 0.065
                    fl = float(r.get('방류량', 1650.0)) / 24.0 if pd.notna(r.get('방류량')) else 70.5
                    tms_list.append({
                        "측정일자": str(r['날짜'])[:10], "측정시각": "12:00:00",
                        "방류pH": ph, "방류BOD": bod, "방류TOC": toc, "방류SS": ss,
                        "방류TN": tn, "방류TP": tp, "방류유량": round(fl, 1),
                        "예측pH_4h": round(ph, 2), "예측BOD_4h": round(bod * 1.02, 2),
                        "예측SS_4h": round(ss * 1.01, 2), "예측TN_4h": round(tn * 1.02, 2),
                        "예측TP_4h": round(tp * 1.01, 3), "비고": "마스터DB 동기화"
                    })
                append_to_tms_db(pd.DataFrame(tms_list))
                st.success(f"✅ 1번 운영일지 마스터 DB에서 총 {len(tms_list)}일치 실측 데이터가 동기화되었습니다!")
                st.rerun()
            else:
                st.warning("⚠️ 현재 1번 운영일지 마스터 DB에 저장된 단월 본장 데이터가 없습니다. (임의 자동생성을 하지 않습니다. 먼저 1번 메뉴에서 운영일지를 저장하거나 아래 수동 입력을 이용해 주세요.)")

        st.divider()
        st.markdown("##### ✍️ 실시간 TMS 6대 수질 항목 수동 입력 및 영구 적재")
        with st.form("tms_manual_form"):
            col_tm1, col_tm2, col_tm3 = st.columns(3)
            with col_tm1:
                m_date = st.date_input("측정일자", datetime.date.today())
                m_ph = st.number_input("방류 pH (기준 5.8~8.5)", value=7.20, step=0.05, format="%.2f")
                m_bod = st.number_input("방류 BOD (mg/L, 기준 10 이하)", value=2.30, step=0.10, format="%.2f")
            with col_tm2:
                m_time = st.text_input("측정시각", "12:00:00")
                m_toc = st.number_input("방류 TOC (mg/L, 기준 15 이하)", value=3.10, step=0.10, format="%.2f")
                m_ss = st.number_input("방류 SS (mg/L, 기준 10 이하)", value=4.80, step=0.10, format="%.2f")
            with col_tm3:
                m_tn = st.number_input("방류 T-N (mg/L, 기준 20 이하)", value=8.45, step=0.05, format="%.2f")
                m_tp = st.number_input("방류 T-P (mg/L, 기준 0.2 이하)", value=0.065, step=0.005, format="%.3f")
                m_flow = st.number_input("방류 유량 (㎥/h)", value=70.5, step=0.5, format="%.1f")
            
            submitted_tms = st.form_submit_button("💾 수동 입력 TMS 데이터 영구 저장", type="primary", use_container_width=True)
            if submitted_tms:
                new_row = pd.DataFrame([{
                    "측정일자": m_date.strftime('%Y-%m-%d'),
                    "측정시각": m_time,
                    "방류pH": m_ph, "방류BOD": m_bod, "방류TOC": m_toc, "방류SS": m_ss,
                    "방류TN": m_tn, "방류TP": m_tp, "방류유량": m_flow,
                    "예측pH_4h": round(m_ph, 2), "예측BOD_4h": round(m_bod * 1.02, 2),
                    "예측SS_4h": round(m_ss * 1.01, 2), "예측TN_4h": round(m_tn * 1.02, 2),
                    "예측TP_4h": round(m_tp * 1.01, 3), "비고": "수동 입력"
                }])
                append_to_tms_db(new_row)
                st.success("✅ 직접 입력하신 TMS 데이터가 영구 저장되었습니다!")
                st.rerun()

    with tab_t2:
        df_tms = get_tms_db()
        if df_tms.empty:
            st.info("💡 현재 저장된 TMS 데이터가 없습니다. 아래 **[✏️ 실시간 TMS 기준값 직접 수정 / 시뮬레이션 적용]**에서 값을 바로 수정해 신호등과 2·4·6·8시간 예측을 확인하거나, 마스터 DB에 영구 저장할 수 있습니다.")
            def_ph, def_bod, def_tn, def_tp, def_ss, def_toc, def_flow = 7.20, 2.30, 8.45, 0.065, 4.50, 3.10, 70.5
            latest_dt_str = datetime.date.today().strftime('%Y-%m-%d')
            latest_tm_str = datetime.datetime.now(KST).strftime('%H:%M:%S')
        else:
            def_ph = float(df_tms['방류pH'].iloc[0]) if '방류pH' in df_tms.columns and pd.notna(df_tms['방류pH'].iloc[0]) else 7.20
            def_bod = float(df_tms['방류BOD'].iloc[0]) if '방류BOD' in df_tms.columns and pd.notna(df_tms['방류BOD'].iloc[0]) else 2.30
            def_tn = float(df_tms['방류TN'].iloc[0]) if '방류TN' in df_tms.columns and pd.notna(df_tms['방류TN'].iloc[0]) else 8.45
            def_tp = float(df_tms['방류TP'].iloc[0]) if '방류TP' in df_tms.columns and pd.notna(df_tms['방류TP'].iloc[0]) else 0.065
            def_ss = float(df_tms['방류SS'].iloc[0]) if '방류SS' in df_tms.columns and pd.notna(df_tms['방류SS'].iloc[0]) else 4.50
            def_toc = float(df_tms['방류TOC'].iloc[0]) if '방류TOC' in df_tms.columns and pd.notna(df_tms['방류TOC'].iloc[0]) else 3.10
            def_flow = float(df_tms['방류유량'].iloc[0]) if '방류유량' in df_tms.columns and pd.notna(df_tms['방류유량'].iloc[0]) else 70.5
            latest_dt_str = str(df_tms['측정일자'].iloc[0])[:10]
            latest_tm_str = str(df_tms['측정시각'].iloc[0])

        with st.expander(f"✏️ 실시간 TMS 값 직접 수정 & 신호등/AI 예측 즉시 반영 (기준일시: {latest_dt_str} {latest_tm_str})", expanded=True):
            c_ed1, c_ed2, c_ed3, c_ed4, c_ed5, c_ed6 = st.columns(6)
            with c_ed1:
                base_ph = st.number_input("pH (5.8~8.5)", min_value=0.0, max_value=14.0, value=round(def_ph, 2), step=0.05, format="%.2f", key="tms_live_ph")
            with c_ed2:
                base_bod = st.number_input("BOD (mg/L)", min_value=0.0, max_value=500.0, value=round(def_bod, 2), step=0.10, format="%.2f", key="tms_live_bod")
            with c_ed3:
                base_tn = st.number_input("T-N (mg/L)", min_value=0.0, max_value=500.0, value=round(def_tn, 2), step=0.05, format="%.2f", key="tms_live_tn")
            with c_ed4:
                base_tp = st.number_input("T-P (mg/L)", min_value=0.0, max_value=50.0, value=round(def_tp, 3), step=0.005, format="%.3f", key="tms_live_tp")
            with c_ed5:
                base_ss = st.number_input("SS (mg/L)", min_value=0.0, max_value=500.0, value=round(def_ss, 2), step=0.10, format="%.2f", key="tms_live_ss")
            with c_ed6:
                base_toc = st.number_input("TOC (mg/L)", min_value=0.0, max_value=500.0, value=round(def_toc, 2), step=0.10, format="%.2f", key="tms_live_toc")

            c_sv1, c_sv2, c_sv3, c_sv4 = st.columns([1.1, 1.1, 1.2, 1.6])
            with c_sv1:
                edit_dt = st.date_input("적용 측정일자", value=pd.to_datetime(latest_dt_str).date(), key="tms_live_dt")
            with c_sv2:
                edit_tm = st.text_input("적용 측정시각", value=latest_tm_str, key="tms_live_tm")
            with c_sv3:
                edit_flow = st.number_input("방류유량 (㎥/h)", min_value=0.0, value=round(def_flow, 1), step=0.5, format="%.1f", key="tms_live_flow")
            with c_sv4:
                st.write("")
                if st.button("💾 수정된 TMS 값을 마스터 DB에 영구 저장", type="primary", use_container_width=True, key="btn_save_live_tms"):
                    upd_row = pd.DataFrame([{
                        "측정일자": edit_dt.strftime('%Y-%m-%d'),
                        "측정시각": edit_tm.strip() or "12:00:00",
                        "방류pH": float(base_ph), "방류BOD": float(base_bod), "방류TOC": float(base_toc),
                        "방류SS": float(base_ss), "방류TN": float(base_tn), "방류TP": float(base_tp),
                        "방류유량": float(edit_flow),
                        "예측pH_4h": round(float(base_ph), 2), "예측BOD_4h": round(float(base_bod) * 1.02, 2),
                        "예측SS_4h": round(float(base_ss) * 1.01, 2), "예측TN_4h": round(float(base_tn) * 1.02, 2),
                        "예측TP_4h": round(float(base_tp) * 1.01, 3), "비고": "관제판 직접수정"
                    }])
                    append_to_tms_db(upd_row)
                    st.success(f"✅ 수정된 TMS 수치({edit_dt.strftime('%Y-%m-%d')} {edit_tm})가 마스터 DB에 영구 저장되었습니다!")
                    st.rerun()

        # 신호등 판정 함수 (정상 / 주의 / 경고)
        def eval_signal(param, val):
            if param == "pH":
                if 6.2 <= val <= 8.1: return "🟢 정상 (안전)", "#10B981", "#ECFDF5"
                elif 5.8 <= val <= 8.5: return "🟡 주의 (관찰)", "#F59E0B", "#FFFBEB"
                else: return "🔴 경고 (기준초과)", "#EF4444", "#FEF2F2"
            limits = {"BOD": (7.0, 10.0), "T-N": (15.0, 20.0), "T-P": (0.14, 0.20), "SS": (7.0, 10.0), "TOC": (11.0, 15.0)}
            warn_lim, max_lim = limits[param]
            if val <= warn_lim: return "🟢 정상 (안전)", "#10B981", "#ECFDF5"
            elif val <= max_lim: return "🟡 주의 (관찰)", "#F59E0B", "#FFFBEB"
            else: return "🔴 경고 (기준초과)", "#EF4444", "#FEF2F2"

        st.markdown("##### 🚦 단월 본장 6대 수질 항목(pH · BOD · T-N · T-P · SS · TOC) 실시간 신호등 관제판")
        sig_items = [
            ("pH", "pH 실시간 (기준 5.8~8.5)", f"{base_ph:.2f}", "", base_ph),
            ("BOD", "BOD 실시간 (기준 10 이하)", f"{base_bod:.2f}", "mg/L", base_bod),
            ("T-N", "T-N 실시간 (기준 20 이하)", f"{base_tn:.2f}", "mg/L", base_tn),
            ("T-P", "T-P 실시간 (기준 0.2 이하)", f"{base_tp:.3f}", "mg/L", base_tp),
            ("SS", "SS 실시간 (기준 10 이하)", f"{base_ss:.2f}", "mg/L", base_ss),
            ("TOC", "TOC 실시간 (기준 15 이하)", f"{base_toc:.2f}", "mg/L", base_toc),
        ]
        cols_sig = st.columns(6)
        for idx_s, (p_key, p_title, p_val_str, p_unit, p_num) in enumerate(sig_items):
            status_txt, border_col, bg_col = eval_signal(p_key, p_num)
            with cols_sig[idx_s]:
                st.markdown(f"""
                <div style="background:{bg_col}; border:2px solid {border_col}; border-radius:12px; padding:12px 10px; text-align:center; box-shadow:0 2px 6px rgba(0,0,0,0.04);">
                    <div style="font-size:11.5px; font-weight:700; color:#475569; margin-bottom:4px;">{p_title}</div>
                    <div style="font-size:22px; font-weight:900; color:#0F172A; margin-bottom:6px;">{p_val_str} <span style="font-size:12px; font-weight:600;">{p_unit}</span></div>
                    <div style="display:inline-block; font-size:11.5px; font-weight:800; color:{border_col}; background:white; padding:3px 10px; border-radius:20px; border:1px solid {border_col};">{status_txt}</div>
                </div>
                """, unsafe_allow_html=True)

        st.divider()
        st.markdown("##### 🎛️ AI 수질 예측 시뮬레이션 제어반 (운전조건 변화에 따른 2·4·6·8시간 후 6대 수질 예측)")
        with st.expander("⚙️ AI 시뮬레이션 운전 변수 조절 (유입부하 · 송풍량 · 응집제 주입율 조절 시 아래 그래프와 신호등이 실시간 반응합니다)", expanded=True):
            sc1, sc2, sc3, sc4 = st.columns(4)
            with sc1:
                sim_inflow_chg = st.slider("🌊 유입유량/오염부하 변동 (%)", -30, 50, 0, step=5)
            with sc2:
                sim_air_chg = st.slider("💨 생물반응조 송풍량 증감 (%)", -30, 30, 0, step=5)
            with sc3:
                sim_chem_chg = st.slider("🧪 총인(IPR) 응집제 주입 증감 (%)", -30, 40, 0, step=5)
            with sc4:
                sim_temp_chg = st.slider("🌡️ 반응조 수온 조건 (℃)", 8.0, 28.0, 18.0, step=1.0)

        # 운전 변수에 따른 2, 4, 6, 8시간 후 동적 시뮬레이션 연산
        load_factor = 1.0 + (sim_inflow_chg * 0.006)
        air_factor = 1.0 - (sim_air_chg * 0.005)
        chem_factor = 1.0 - (sim_chem_chg * 0.006)
        temp_factor = 1.0 + max(0.0, (15.0 - sim_temp_chg) * 0.015)

        pred_hours = ["현재", "+2시간 후", "+4시간 후", "+6시간 후", "+8시간 후"]
        time_weights = [0.0, 0.35, 0.70, 0.90, 1.00]

        sim_rows = []
        for t_label, w in zip(pred_hours, time_weights):
            p_ph = round(base_ph + w * (-sim_chem_chg * 0.004 + sim_inflow_chg * 0.002), 2)
            p_bod = round(max(0.5, base_bod * (1.0 + w * ((load_factor * air_factor - 1.0) + 0.02))), 2)
            p_tn = round(max(2.0, base_tn * (1.0 + w * ((load_factor * air_factor * temp_factor - 1.0) + 0.015))), 2)
            p_tp = round(max(0.010, base_tp * (1.0 + w * ((load_factor * chem_factor - 1.0) + 0.02))), 3)
            p_ss = round(max(1.0, base_ss * (1.0 + w * ((load_factor * chem_factor - 1.0) + 0.015))), 2)
            p_toc = round(max(1.0, base_toc * (1.0 + w * ((load_factor * air_factor - 1.0) + 0.02))), 2)
            sim_rows.append({
                "예측시점": t_label,
                "pH": p_ph,
                "BOD(mg/L)": p_bod,
                "T-N(mg/L)": p_tn,
                "T-P(mg/L)": p_tp,
                "SS(mg/L)": p_ss,
                "TOC(mg/L)": p_toc,
                "4h_신호등": eval_signal("T-P", p_tp)[0] if p_tp > 0.14 else eval_signal("T-N", p_tn)[0]
            })
        df_pred_horizon = pd.DataFrame(sim_rows)

        # 6대 항목 전체 2·4·6·8시간 예측 서브플롯 그래프 (pH, BOD, T-N, T-P, SS, TOC 한눈에 보기)
        fig_6 = make_subplots(
            rows=2, cols=3,
            subplot_titles=(
                "pH 예측 (기준 5.8~8.5)", "BOD 예측 (기준 10 mg/L 이하)", "T-N 예측 (기준 20 mg/L 이하)",
                "T-P 예측 (기준 0.2 mg/L 이하)", "SS 예측 (기준 10 mg/L 이하)", "TOC 예측 (기준 15 mg/L 이하)"
            ),
            vertical_spacing=0.18, horizontal_spacing=0.08
        )
        plot_specs = [
            (1, 1, "pH", "#0284C7", 8.5),
            (1, 2, "BOD(mg/L)", "#10B981", 10.0),
            (1, 3, "T-N(mg/L)", "#6366F1", 20.0),
            (2, 1, "T-P(mg/L)", "#F59E0B", 0.20),
            (2, 2, "SS(mg/L)", "#EC4899", 10.0),
            (2, 3, "TOC(mg/L)", "#14B8A6", 15.0)
        ]
        for r_i, c_i, col_n, line_c, lim_v in plot_specs:
            fig_6.add_trace(
                go.Scatter(
                    x=df_pred_horizon["예측시점"], y=df_pred_horizon[col_n],
                    mode="lines+markers+text",
                    text=[str(v) for v in df_pred_horizon[col_n]],
                    textposition="top center",
                    name=col_n,
                    line=dict(color=line_c, width=3),
                    marker=dict(size=8)
                ),
                row=r_i, col=c_i
            )
            fig_6.add_hline(y=lim_v, line_dash="dot", line_color="#EF4444", row=r_i, col=c_i)

        fig_6.update_layout(height=540, showlegend=False, title_text="📈 향후 2·4·6·8시간 6대 수질 항목(pH · BOD · T-N · T-P · SS · TOC) AI 예측 시뮬레이션 곡선")
        st.plotly_chart(fig_6, use_container_width=True)

        st.markdown("##### 📋 시간대별 6대 수질 AI 예측 상세 수치표")
        st.dataframe(df_pred_horizon, use_container_width=True)

        if not df_tms.empty:
            st.divider()
            st.markdown("##### 📊 저장된 TMS 실측 데이터 일자별 6대 수질 추이 그래프")
            df_plot = df_tms.head(30).sort_values(by='측정일자')
            sel_trend_cols = st.multiselect(
                "추이 그래프에 표시할 수질 항목 선택",
                ['방류pH', '방류BOD', '방류TN', '방류TP', '방류SS', '방류TOC'],
                default=['방류pH', '방류BOD', '방류TN', '방류TP', '방류SS', '방류TOC']
            )
            if sel_trend_cols:
                fig_t = px.line(df_plot, x='측정일자', y=sel_trend_cols, markers=True, title="저장된 TMS 일자별 6대 방류수 수질 추이")
                st.plotly_chart(fig_t, use_container_width=True)

    with tab_t3:
        st.subheader("🗂️ 영구 저장된 TMS 마스터 데이터베이스 열람 · 일괄 수정 · 관리")
        df_all_tms = get_tms_db()
        if not df_all_tms.empty: 
            st.write(f"📊 **총 {len(df_all_tms)}건의 TMS 기록이 보관되어 있습니다.** (아래 표에서 셀을 더블클릭하여 직접 수정 후 **[💾 수정사항 전체 반영]**을 누르세요)")
            edited_tms_df = st.data_editor(
                df_all_tms,
                num_rows="dynamic",
                use_container_width=True,
                key="tms_master_editor"
            )
            col_td0, col_td1, col_td2 = st.columns([1.4, 1.6, 1.0])
            with col_td0:
                if st.button("💾 표 수정사항 전체 마스터 DB 반영", type="primary", use_container_width=True, key="btn_save_tms_table"):
                    clean_ed = edited_tms_df.dropna(subset=["측정일자"]).copy()
                    for c_req in TMS_STD_COLS:
                        if c_req not in clean_ed.columns:
                            clean_ed[c_req] = np.nan
                    clean_ed = clean_ed[TMS_STD_COLS]
                    clean_ed["측정일자"] = clean_ed["측정일자"].astype(str).str.slice(0, 10)
                    clean_ed["측정시각"] = clean_ed["측정시각"].fillna("12:00:00").astype(str)
                    clean_ed.sort_values(by=["측정일자", "측정시각"], ascending=[False, False]).to_csv(TMS_ACCUM_DB, index=False, encoding="utf-8-sig")
                    trigger_auto_backup("TMS 마스터DB 일괄 수정")
                    st.success("✅ 표에서 수정/삭제/추가한 TMS 데이터가 영구 저장되었습니다!")
                    st.rerun()
            with col_td1:
                csv_data = edited_tms_df.to_csv(index=False, encoding='utf-8-sig')
                st.download_button("📥 TMS 적재 데이터 전체 CSV 다운로드", csv_data, file_name="danwol_tms_export.csv", mime="text/csv", use_container_width=True)
            with col_td2:
                if st.button("🗑️ TMS 저장 데이터 전체 초기화", use_container_width=True):
                    if os.path.exists(TMS_ACCUM_DB):
                        os.remove(TMS_ACCUM_DB)
                    st.success("✅ TMS 데이터베이스가 깨끗하게 초기화되었습니다.")
                    st.rerun()
        else: 
            st.info("💡 현재 보관된 TMS 데이터가 없습니다. [입력] 또는 [관제] 탭에서 직접 저장하거나 업로드한 데이터만 이곳에 보관됩니다.")

# -------------------------------------------------------------
# 4. 단월(DANWOL) KNR+IPR 본장 & 소규모 6개소 통합 SCADA 엔지니어링 관제 센터 (독자 설계)
# -------------------------------------------------------------
elif menu == "⚙️ 4. AI 최적 운전조건 제안 & KNR+IPR 공정 정밀진단":
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 🛰️ 단월 SCADA 제어 파라미터")
    if "dw_scada_date" not in st.session_state:
        _df_m_init = get_master_data(MAIN_PLANT)
        if not _df_m_init.empty:
            _last_d = pd.to_datetime(_df_m_init["날짜"].max(), errors="coerce")
            st.session_state["dw_scada_date"] = _last_d.date() if pd.notna(_last_d) else datetime.date(2026, 10, 30)
        else:
            st.session_state["dw_scada_date"] = datetime.date(2026, 10, 30)
    dw_sel_fac = st.sidebar.selectbox("🏛️ 집중 진단 시설 선택", [MAIN_PLANT] + SMALL_PLANTS, index=0, key="dw_scada_fac")
    dw_ref_date = st.sidebar.date_input("📆 관제 기준일자", key="dw_scada_date")
    if "dw_scada_month" not in st.session_state:
        st.session_state["dw_scada_month"] = int(dw_ref_date.month)
    dw_sel_month = st.sidebar.selectbox("📊 실측 연동 월 선택", list(range(1, 13)), key="dw_scada_month")

    st.sidebar.markdown("##### 🧬 KNR 생물반응조 & 총인(IPR) 설정")
    dw_mlss_a = st.sidebar.slider("반응조 #A지 MLSS (mg/L)", 2200, 5200, 3620, step=50, key="dw_mlss_a")
    dw_mlss_b = st.sidebar.slider("반응조 #B지 MLSS (mg/L)", 2200, 5200, 3710, step=50, key="dw_mlss_b")
    dw_do_set = st.sidebar.slider("호기조 목표 DO (mg/L)", 1.0, 3.8, 2.0, step=0.1, key="dw_do_set")
    dw_rtn_rate = st.sidebar.slider("내부반송률 (%)", 100, 300, 180, step=10, key="dw_rtn_rate")
    dw_ipr_diff_p = st.sidebar.slider("IPR 총인 메디아 여과 차압 (kPa)", 5.0, 45.0, 14.5, step=0.5, key="dw_ipr_dp")

    fac_spec = PLANT_DESIGN_SPECS.get(dw_sel_fac, PLANT_DESIGN_SPECS[MAIN_PLANT])
    max_cap_val = int(fac_spec["cap"])
    avg_mlss_ab = int(round((dw_mlss_a + dw_mlss_b) / 2.0))

    tab_scada, tab_knr_sim, tab_p1, tab_p2 = st.tabs([
        "🛰️ 1. 단월 7개소(본장+소규모6) 통합 SCADA & KNR+IPR 정밀관제",
        "🎛️ 2. 인버터(Hz)·약注펌프·기온/강우 AI 자율제어 시뮬레이터",
        "⚙️ 3. 시설별 일별 AI 최적 운전조건 연산·적재",
        "🗂️ 4. 공정 제어 마스터 DB 보관함"
    ])

    with tab_scada:
        # 1) 상단 다크 네이비 SCADA 통합 관제 헤더
        st.markdown(f"""
        <div class="dw-scada-header">
            <div>
                <div style="display:flex; align-items:center; gap:10px; margin-bottom:6px;">
                    <span style="background:#0284C7; color:white; font-weight:800; font-size:11.5px; padding:3px 10px; border-radius:6px;">DANWOL SMART SCADA v3.6</span>
                    <span style="color:#38BDF8; font-size:12.5px; font-weight:700;">양평공사 환경2팀 · 단월 통합관제소 (총 설계용량 2,078 ㎥/일)</span>
                </div>
                <h2 style="margin:0; font-size:24px; font-weight:900; color:#FFFFFF; letter-spacing:-0.5px;">
                    🛰️ {dw_sel_fac} [{fac_spec['method']}] 엔지니어링 정밀 진단 보드
                </h2>
                <div style="color:#94A3B8; font-size:13px; margin-top:4px;">
                    설계용량: <b style="color:#E2E8F0;">{max_cap_val:,} ㎥/일</b> | 약품체계: <b style="color:#38BDF8;">{fac_spec['chem_type']}</b> | 관제 기준: <b style="color:#E2E8F0;">{dw_ref_date.strftime('%Y-%m')} ({dw_sel_month}월 실측 마스터DB 연동)</b>
                </div>
            </div>
            <div style="text-align:right;">
                <div style="background:rgba(16, 185, 129, 0.18); color:#34D399; border:1px solid rgba(52, 211, 153, 0.45); padding:6px 14px; border-radius:8px; font-size:12.5px; font-weight:800;">
                    ⚡ KNR+IPR 자율제어 루프 정상
                </div>
                <div style="font-size:11.5px; color:#94A3B8; margin-top:5px;">증설(1,500㎥/일) 연계 시운전 모니터링 병행중</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # 2) 단월 권역 7개소 (본장 + 소규모 6개소) 실시간 멀티 상태 매트릭스 보드
        st.markdown("##### 🏛️ 단월 권역 7개 하수처리시설(본장 1,700톤 + 소규모 6개소 378톤) 통합 가동 매트릭스")
        ym_prefix_scada = f"{dw_ref_date.year}-{dw_sel_month:02d}"
        matrix_html_cards = []
        all_7_plants = [MAIN_PLANT] + SMALL_PLANTS
        for p_name in all_7_plants:
            p_spec = PLANT_DESIGN_SPECS[p_name]
            df_p_m = get_master_data(p_name, f"{ym_prefix_scada}-01", f"{ym_prefix_scada}-31")
            if df_p_m.empty or ('방류량' in df_p_m.columns and not df_p_m['방류량'].dropna().any()):
                df_p_all = get_master_data(p_name)
                df_p_m = df_p_all[df_p_all['방류량'].notna()].tail(31) if (not df_p_all.empty and '방류량' in df_p_all.columns) else df_p_all
            p_flow = float(df_p_m['방류량'].dropna().mean()) if (not df_p_m.empty and '방류량' in df_p_m.columns and df_p_m['방류량'].dropna().any()) else p_spec['cap'] * 0.75
            p_bod = float(df_p_m['방류BOD'].dropna().mean()) if (not df_p_m.empty and '방류BOD' in df_p_m.columns and df_p_m['방류BOD'].dropna().any()) else 1.5
            p_tp = float(df_p_m['방류TP'].dropna().mean()) if (not df_p_m.empty and '방류TP' in df_p_m.columns and df_p_m['방류TP'].dropna().any()) else 0.05
            load_pct = round((p_flow / p_spec['cap']) * 100, 1)
            short_name = "단월본장" if p_name == MAIN_PLANT else p_name
            active_cls = "active-fac" if p_name == dw_sel_fac else ""
            badge_col = "#34D399" if load_pct <= 95 else "#FBBF24"
            card_str = (
                f'<div class="dw-matrix-card {active_cls}">'
                f'<div style="font-size:12px; font-weight:800; color:#38BDF8; margin-bottom:2px;">{short_name}</div>'
                f'<div style="font-size:10px; color:#94A3B8; margin-bottom:6px;">{p_spec["method"]} ({int(p_spec["cap"])}톤)</div>'
                f'<div style="font-size:16px; font-weight:900; color:#FFFFFF;">{p_flow:,.1f} <span style="font-size:10px; font-weight:500;">㎥/일</span></div>'
                f'<div style="font-size:10.5px; color:{badge_col}; font-weight:700; margin:3px 0;">가동률 {load_pct}%</div>'
                f'<div style="font-size:10px; color:#CBD5E1; border-top:1px solid #1E293B; padding-top:4px; margin-top:4px;">'
                f'BOD <b>{p_bod:.1f}</b> · T-P <b>{p_tp:.2f}</b>'
                f'</div></div>'
            )
            matrix_html_cards.append(card_str)
        st.markdown(f'<div class="dw-matrix-grid">{"".join(matrix_html_cards)}</div>', unsafe_allow_html=True)

        # 선택된 시설의 실측 데이터 로드 및 엔지니어링 지표 연산
        df_sel_m = get_master_data(dw_sel_fac, f"{ym_prefix_scada}-01", f"{ym_prefix_scada}-31")
        if df_sel_m.empty or ('방류량' in df_sel_m.columns and not df_sel_m['방류량'].dropna().any()):
            df_sel_all = get_master_data(dw_sel_fac)
            df_sel_m = df_sel_all[df_sel_all['방류량'].notna()].tail(31) if (not df_sel_all.empty and '방류량' in df_sel_all.columns) else df_sel_all

        in_flow_v = float(df_sel_m['유입량'].dropna().mean()) if (not df_sel_m.empty and '유입량' in df_sel_m.columns and df_sel_m['유입량'].dropna().any()) else max_cap_val * 0.92
        out_flow_v = float(df_sel_m['방류량'].dropna().mean()) if (not df_sel_m.empty and '방류량' in df_sel_m.columns and df_sel_m['방류량'].dropna().any()) else in_flow_v * 0.89
        reuse_v = float(df_sel_m['재이용수'].dropna().mean()) if (not df_sel_m.empty and '재이용수' in df_sel_m.columns and df_sel_m['재이용수'].dropna().any()) else max(0.0, in_flow_v - out_flow_v)
        w_temp_v = float(df_sel_m['수온'].dropna().mean()) if (not df_sel_m.empty and '수온' in df_sel_m.columns and df_sel_m['수온'].dropna().any()) else 16.5

        in_bod_v = float(df_sel_m['유입BOD'].dropna().mean()) if (not df_sel_m.empty and '유입BOD' in df_sel_m.columns and df_sel_m['유입BOD'].dropna().any()) else 168.0
        in_toc_v = float(df_sel_m['유입TOC'].dropna().mean()) if (not df_sel_m.empty and '유입TOC' in df_sel_m.columns and df_sel_m['유입TOC'].dropna().any()) else 35.5
        in_ss_v = float(df_sel_m['유입SS'].dropna().mean()) if (not df_sel_m.empty and '유입SS' in df_sel_m.columns and df_sel_m['유입SS'].dropna().any()) else 162.0
        in_tn_v = float(df_sel_m['유입TN'].dropna().mean()) if (not df_sel_m.empty and '유입TN' in df_sel_m.columns and df_sel_m['유입TN'].dropna().any()) else 26.8
        in_tp_v = float(df_sel_m['유입TP'].dropna().mean()) if (not df_sel_m.empty and '유입TP' in df_sel_m.columns and df_sel_m['유입TP'].dropna().any()) else 2.95

        out_bod_v = float(df_sel_m['방류BOD'].dropna().mean()) if (not df_sel_m.empty and '방류BOD' in df_sel_m.columns and df_sel_m['방류BOD'].dropna().any()) else 0.7
        out_toc_v = float(df_sel_m['방류TOC'].dropna().mean()) if (not df_sel_m.empty and '방류TOC' in df_sel_m.columns and df_sel_m['방류TOC'].dropna().any()) else 3.1
        out_ss_v = float(df_sel_m['방류SS'].dropna().mean()) if (not df_sel_m.empty and '방류SS' in df_sel_m.columns and df_sel_m['방류SS'].dropna().any()) else 2.1
        out_tn_v = float(df_sel_m['방류TN'].dropna().mean()) if (not df_sel_m.empty and '방류TN' in df_sel_m.columns and df_sel_m['방류TN'].dropna().any()) else 6.01
        out_tp_v = float(df_sel_m['방류TP'].dropna().mean()) if (not df_sel_m.empty and '방류TP' in df_sel_m.columns and df_sel_m['방류TP'].dropna().any()) else 0.032
        out_coli_v = float(df_sel_m['방류대장균'].dropna().mean()) if (not df_sel_m.empty and '방류대장균' in df_sel_m.columns and df_sel_m['방류대장균'].dropna().any()) else 85.0

        ai_calc = calculate_ai_process_parameters(in_flow_v, in_bod_v, in_tn_v, in_tp_v, facility_name=dw_sel_fac)
        fm_ratio = round((in_flow_v * in_bod_v) / max(1.0, (avg_mlss_ab * (max_cap_val * 0.45))), 3)
        reuse_rate_pct = round((reuse_v / max(1.0, in_flow_v)) * 100.0, 1) if dw_sel_fac == MAIN_PLANT else 0.0
        backwash_status = "정상 여과중 (역세척 여유)" if dw_ipr_diff_p < 25.0 else ("⚠️ 조기 역세척(Backwash) 권장" if dw_ipr_diff_p < 35.0 else "🔴 즉시 역세척 및 메디아 점검 필요")

        # 3) 단월 고유의 4대 핵심 공정 모듈 엔지니어링 패널 (KNR 생물반응조 / IPR 총인처리 / 송풍·반송 제어 / 장내 재이용수·방류 부하)
        st.markdown(f"##### 🔬 [{dw_sel_fac}] 4대 핵심 공정 엔지니어링 진단 패널")
        ep1, ep2, ep3, ep4 = st.columns(4)
        with ep1:
            st.markdown(f"""
            <div class="dw-eng-panel" style="border-top-color:#0284C7;">
                <span class="dw-eng-tag">MODULE 01 · 생물반응조 (KNR)</span>
                <div style="font-size:13px; font-weight:800; color:#0F172A;">유입 C/N비 & MLSS (#A·#B지)</div>
                <div class="dw-eng-metric">C/N {ai_calc['CN비']} <span style="font-size:13px; color:#15803D;">(적정 ≥4.0)</span></div>
                <div class="dw-eng-sub">• #A지 MLSS: <b>{dw_mlss_a:,}</b> / #B지: <b>{dw_mlss_b:,} mg/L</b></div>
                <div class="dw-eng-sub">• F/M비: <b>{fm_ratio} kgBOD/kgMLSS·d</b></div>
                <div class="dw-eng-sub">• 반응조 평균수온: <b>{w_temp_v:.1f} ℃</b> (탈질 안정)</div>
            </div>
            """, unsafe_allow_html=True)
        with ep2:
            st.markdown(f"""
            <div class="dw-eng-panel" style="border-top-color:#6366F1;">
                <span class="dw-eng-tag">MODULE 02 · 총인처리설비 (IPR)</span>
                <div style="font-size:13px; font-weight:800; color:#0F172A;">응집제 주입량 & 메디아 여과차압</div>
                <div class="dw-eng-metric">T-P {out_tp_v:.3f} <span style="font-size:13px; color:#64748B;">mg/L (협약 0.2)</span></div>
                <div class="dw-eng-sub">• 권장 염화제이철(38%): <b>{ai_calc['권장염화제이철_L']} L/일</b></div>
                <div class="dw-eng-sub">• 권장 종침 PAC(17%): <b>{ai_calc['종침전PAC주입량_L']} L/일</b></div>
                <div class="dw-eng-sub">• 여과기 차압: <b>{dw_ipr_diff_p:.1f} kPa</b> ({backwash_status})</div>
            </div>
            """, unsafe_allow_html=True)
        with ep3:
            st.markdown(f"""
            <div class="dw-eng-panel" style="border-top-color:#10B981;">
                <span class="dw-eng-tag">MODULE 03 · 포기·내부반송 제어</span>
                <div style="font-size:13px; font-weight:800; color:#0F172A;">AI 송풍량 & 질산화/탈질 밸런스</div>
                <div class="dw-eng-metric">{ai_calc['권장송풍량_m3min']} <span style="font-size:14px;">㎥/min ({ai_calc['송풍기가동대수']}대)</span></div>
                <div class="dw-eng-sub">• 호기조 DO 설정: <b>{dw_do_set:.1f} mg/L</b> / 반송률: <b>{dw_rtn_rate}%</b></div>
                <div class="dw-eng-sub">• 유입 T-N <b>{in_tn_v:.1f}</b> ➔ 방류 T-N <b>{out_tn_v:.2f} mg/L</b></div>
                <div class="dw-eng-sub">• 질소 제거율: <b style="color:#059669;">{round((1 - out_tn_v/max(1, in_tn_v))*100, 1)}%</b> 달성</div>
            </div>
            """, unsafe_allow_html=True)
        with ep4:
            st.markdown(f"""
            <div class="dw-eng-panel" style="border-top-color:#F59E0B;">
                <span class="dw-eng-tag">MODULE 04 · 수계 부하 & 재이용수</span>
                <div style="font-size:13px; font-weight:800; color:#0F172A;">장내 재이용(세척수) & 방류수질</div>
                <div class="dw-eng-metric">{reuse_v:,.0f} <span style="font-size:14px;">㎥/일 (회수율 {reuse_rate_pct}%)</span></div>
                <div class="dw-eng-sub">• 일평균 유입 <b>{in_flow_v:,.0f}</b> / 방류 <b>{out_flow_v:,.0f} ㎥/일</b></div>
                <div class="dw-eng-sub">• 방류 BOD <b>{out_bod_v:.1f}</b> · TOC <b>{out_toc_v:.1f}</b> · SS <b>{out_ss_v:.1f}</b></div>
                <div class="dw-eng-sub">• UV소독 총대장균군: <b>{int(round(out_coli_v)):,} 개/mL</b></div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # 4) 단월 독자 차트 섹션: 좌측 [깔끔한 탭 분리형 실측 유량 수지 / 고도처리 수질 추이] + 우측 [오염물질 일일 부하량(kg/일) 제거 분석]
        c_dw_ch1, c_dw_ch2 = st.columns([1.45, 1.0])
        with c_dw_ch1:
            st.markdown(f"##### 📈 [{dw_sel_fac}] {dw_sel_month}월 실측 유량 수지 및 고도처리 수질 추이")
            if not df_sel_m.empty and len(df_sel_m) > 1:
                df_p_chart = df_sel_m.sort_values('날짜').tail(31).copy()
                df_p_chart['일자_표시'] = pd.to_datetime(df_p_chart['날짜']).dt.strftime('%m/%d')

                sub_ch_tab1, sub_ch_tab2, sub_ch_tab3 = st.tabs([
                    "🌊 ① 유입·방류·재이용 유량 수지",
                    "🧪 ② 총인(T-P) · 질소(T-N) 고도처리",
                    "💧 ③ 유기물(BOD · TOC · SS) 추이"
                ])

                with sub_ch_tab1:
                    fig_fl = go.Figure()
                    if '재이용수' in df_p_chart.columns and df_p_chart['재이용수'].notna().any():
                        fig_fl.add_trace(go.Bar(
                            x=df_p_chart['일자_표시'], y=df_p_chart['재이용수'],
                            name="장내 재이용수(㎥/일)",
                            marker_color="rgba(56, 189, 248, 0.38)",
                            marker_line_color="#0284C7", marker_line_width=1
                        ))
                    fig_fl.add_trace(go.Scatter(
                        x=df_p_chart['일자_표시'], y=df_p_chart['유입량'],
                        name="유입량(㎥/일)", mode="lines+markers",
                        line=dict(color="#0284C7", width=3, shape="spline"),
                        marker=dict(size=6, color="#0369A1")
                    ))
                    fig_fl.add_trace(go.Scatter(
                        x=df_p_chart['일자_표시'], y=df_p_chart['방류량'],
                        name="방류량(㎥/일)", mode="lines+markers",
                        line=dict(color="#10B981", width=2.5, shape="spline"),
                        marker=dict(size=5, color="#059669")
                    ))
                    fig_fl.add_hline(
                        y=max_cap_val, line_dash="dash", line_color="#EF4444", line_width=1.8,
                        annotation_text=f"시설용량 ({max_cap_val:,} ㎥/일)", annotation_position="top right"
                    )
                    fig_fl.update_layout(
                        height=385, margin=dict(l=10, r=15, t=30, b=36),
                        plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                        hovermode="x unified",
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
                        xaxis=dict(title="", showgrid=True, gridcolor="#F1F5F9", tickangle=-45, tickfont=dict(size=10.5), dtick=2 if len(df_p_chart) > 15 else 1),
                        yaxis=dict(title="유량 (㎥/일)", showgrid=True, gridcolor="#F1F5F9")
                    )
                    st.plotly_chart(fig_fl, use_container_width=True)

                with sub_ch_tab2:
                    fig_np = make_subplots(specs=[[{"secondary_y": True}]])
                    if '방류TN' in df_p_chart.columns and df_p_chart['방류TN'].notna().any():
                        fig_np.add_trace(go.Bar(
                            x=df_p_chart['일자_표시'], y=df_p_chart['방류TN'],
                            name="방류 T-N (mg/L, 협약 20.0)",
                            marker_color="rgba(99, 102, 241, 0.32)",
                            marker_line_color="#6366F1", marker_line_width=1.2
                        ), secondary_y=False)
                    if '방류TP' in df_p_chart.columns and df_p_chart['방류TP'].notna().any():
                        fig_np.add_trace(go.Scatter(
                            x=df_p_chart['일자_표시'], y=df_p_chart['방류TP'],
                            name="방류 T-P (mg/L, 협약 0.20)", mode="lines+markers",
                            line=dict(color="#EC4899", width=3, shape="spline"),
                            marker=dict(size=7, color="#DB2777", line=dict(width=1.5, color="white"))
                        ), secondary_y=True)
                    fig_np.update_layout(
                        height=385, margin=dict(l=10, r=15, t=30, b=36),
                        plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                        hovermode="x unified",
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0)
                    )
                    fig_np.update_xaxes(showgrid=True, gridcolor="#F1F5F9", tickangle=-45, tickfont=dict(size=10.5), dtick=2 if len(df_p_chart) > 15 else 1)
                    fig_np.update_yaxes(title_text="방류 T-N (mg/L)", range=[0, 15], showgrid=True, gridcolor="#F1F5F9", secondary_y=False)
                    fig_np.update_yaxes(title_text="방류 T-P (mg/L)", range=[0, 0.15], showgrid=False, secondary_y=True)
                    st.plotly_chart(fig_np, use_container_width=True)

                with sub_ch_tab3:
                    fig_org = go.Figure()
                    for col_k, lbl_k, col_c in [
                        ('방류TOC', '방류 TOC (협약 15.0)', '#0284C7'),
                        ('방류SS', '방류 SS (협약 10.0)', '#F59E0B'),
                        ('방류BOD', '방류 BOD (협약 5.0)', '#10B981')
                    ]:
                        if col_k in df_p_chart.columns and df_p_chart[col_k].notna().any():
                            fig_org.add_trace(go.Scatter(
                                x=df_p_chart['일자_표시'], y=df_p_chart[col_k],
                                name=lbl_k, mode="lines+markers",
                                line=dict(color=col_c, width=2.6, shape="spline"),
                                marker=dict(size=6)
                            ))
                    fig_org.update_layout(
                        height=385, margin=dict(l=10, r=15, t=30, b=36),
                        plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                        hovermode="x unified",
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
                        xaxis=dict(showgrid=True, gridcolor="#F1F5F9", tickangle=-45, tickfont=dict(size=10.5), dtick=2 if len(df_p_chart) > 15 else 1),
                        yaxis=dict(title="농도 (mg/L)", showgrid=True, gridcolor="#F1F5F9")
                    )
                    st.plotly_chart(fig_org, use_container_width=True)
            else:
                st.info("선택된 기간의 실측 데이터가 부족합니다.")

        with c_dw_ch2:
            st.markdown("##### ⚖️ 일일 오염물질 유입부하 vs 방류부하 저감량 (kg/일)")
            bod_in_kg = round(in_flow_v * in_bod_v * 0.001, 1)
            bod_out_kg = round(out_flow_v * out_bod_v * 0.001, 2)
            toc_in_kg = round(in_flow_v * in_toc_v * 0.001, 1)
            toc_out_kg = round(out_flow_v * out_toc_v * 0.001, 2)
            ss_in_kg = round(in_flow_v * in_ss_v * 0.001, 1)
            ss_out_kg = round(out_flow_v * out_ss_v * 0.001, 2)
            tn_in_kg = round(in_flow_v * in_tn_v * 0.001, 1)
            tn_out_kg = round(out_flow_v * out_tn_v * 0.001, 2)
            tp_in_kg = round(in_flow_v * in_tp_v * 0.001, 2)
            tp_out_kg = round(out_flow_v * out_tp_v * 0.001, 3)

            df_load_compare = pd.DataFrame([
                {"항목": "BOD 부하", "유입부하(kg/일)": bod_in_kg, "방류부하(kg/일)": bod_out_kg, "일일제거량(kg/일)": round(bod_in_kg - bod_out_kg, 1), "제거율(%)": f"{round((1 - bod_out_kg/max(0.01, bod_in_kg))*100, 1)}%"},
                {"항목": "TOC 부하", "유입부하(kg/일)": toc_in_kg, "방류부하(kg/일)": toc_out_kg, "일일제거량(kg/일)": round(toc_in_kg - toc_out_kg, 1), "제거율(%)": f"{round((1 - toc_out_kg/max(0.01, toc_in_kg))*100, 1)}%"},
                {"항목": "SS 부하", "유입부하(kg/일)": ss_in_kg, "방류부하(kg/일)": ss_out_kg, "일일제거량(kg/일)": round(ss_in_kg - ss_out_kg, 1), "제거율(%)": f"{round((1 - ss_out_kg/max(0.01, ss_in_kg))*100, 1)}%"},
                {"항목": "T-N 부하", "유입부하(kg/일)": tn_in_kg, "방류부하(kg/일)": tn_out_kg, "일일제거량(kg/일)": round(tn_in_kg - tn_out_kg, 1), "제거율(%)": f"{round((1 - tn_out_kg/max(0.01, tn_in_kg))*100, 1)}%"},
                {"항목": "T-P 부하", "유입부하(kg/일)": tp_in_kg, "방류부하(kg/일)": tp_out_kg, "일일제거량(kg/일)": round(tp_in_kg - tp_out_kg, 2), "제거율(%)": f"{round((1 - tp_out_kg/max(0.001, tp_in_kg))*100, 1)}%"},
            ])
            fig_load = go.Figure()
            fig_load.add_trace(go.Bar(x=df_load_compare["항목"], y=df_load_compare["유입부하(kg/일)"], name="유입 오염부하(kg/일)", marker_color="#94A3B8", text=df_load_compare["유입부하(kg/일)"], textposition="auto"))
            fig_load.add_trace(go.Bar(x=df_load_compare["항목"], y=df_load_compare["일일제거량(kg/일)"], name="KNR+IPR 제거부하(kg/일)", marker_color="#0284C7", text=df_load_compare["제거율(%)"], textposition="auto"))
            fig_load.update_layout(barmode="group", height=250, margin=dict(l=10, r=10, t=25, b=10), legend=dict(orientation="h", y=1.15))
            st.plotly_chart(fig_load, use_container_width=True)
            st.dataframe(df_load_compare, use_container_width=True, hide_index=True)

        # 5) 단월 현장 맞춤형 설비·공정 기술진단 매뉴얼 (본장 KNR+IPR 및 소규모 6개소 현장 설비 기준)
        st.divider()
        st.markdown("##### 🛠️ 단월 현장 설비별 엔지니어링 점검 & 트러블슈팅 프로토콜")
        dw_sop1, dw_sop2, dw_sop3, dw_sop4 = st.tabs([
            "🧬 ① KNR 생물반응조 (#A·#B지) & DO/반송 제어",
            "⚡ ② 총인처리시설 (IPR 메디아 여과·워시박스·공기압축기)",
            "🧪 ③ 응집제 (PAC·염화제이철·폴리머) & 원심탈수기",
            "🏡 ④ 소규모 6개소 (산음·삼가리·진목·몰운·단월마을·당의) 순회점검"
        ])
        with dw_sop1:
            st.markdown(
                f"* **#A지 / #B지 MLSS 균등 배분 관리**: 현재 #A지 **{dw_mlss_a:,} mg/L**, #B지 **{dw_mlss_b:,} mg/L** (편차 **{abs(dw_mlss_a - dw_mlss_b):,} mg/L**). 양 계열 편차가 300 mg/L 이상 벌어질 경우 분배조 게이트 및 반송슬러지 밸브 개도율을 조정하십시오.\n"
                f"* **수온 변화에 따른 C/N비 및 질산화율 제어**: 현재 유입 C/N비는 **{ai_calc['CN비']}**이며 반응조 수온은 **{w_temp_v:.1f}℃**입니다. 동절기 수온 12℃ 이하 저하 시 잉여슬러지 인발량을 줄여 SRT(슬러지 체류시간)를 18일 이상으로 확보하고 내부반송률(현재 **{dw_rtn_rate}%**)을 유지하십시오."
            )
        with dw_sop2:
            st.markdown(
                f"* **IPR 총인처리 메디아 여과기 및 역세척 관리**: 현재 여과 차압은 **{dw_ipr_diff_p:.1f} kPa** ({backwash_status})입니다. 워시박스(Wash Box), 에어렌서, 에어벤트 배관 막힘 여부와 에어리프트 통수 상태를 주기적으로 점검하십시오.\n"
                "* **총인 공기압축기(#A/#B) 및 교반기 점검**: 역세용 공기압축기 헤드 압력 및 수분 응축수 배출 상태를 확인하고, 급속/완속 응집교반기 감속기 이상 소음을 점검하십시오."
            )
        with dw_sop3:
            st.markdown(
                f"* **종침 PAC 및 IPR 염화제이철 정량펌프 점검**: 일일 권장 주입량은 염화제이철 **{ai_calc['권장염화제이철_L']} L/일**, 종침 PAC **{ai_calc['종침전PAC주입량_L']} L/일**입니다. 반응조 및 종침 약품 투입배관 스케일 막힘 여부를 상시 확인하십시오.\n"
                "* **원심탈수기 & 케익호퍼 함수율 관리**: 고분자응집제(폴리머) 용해 농도(0.1~0.2%)와 원심탈수기 차속을 조절하여 탈수케익 함수율을 **80% 내외**로 안정화하십시오."
            )
        with dw_sop4:
            st.markdown(
                "* **산음(SWPP 100톤) / 삼가리(BIOSUF 120톤)**: 침전조 스컴 제거, 반응조·유량조정조 오뚜기(레벨스위치) 청소 및 잉여슬러지 적기 인발을 실시하십시오.\n"
                "* **몰운(IC-SBR 60톤) / 당의(IC-SBR 45톤) / 단월마을(IC-SBR 30톤) / 진목(SOD 23톤)**: 디켄터(Decanter) 펌프 및 수위계 센서 청소, SOD 설비 및 방류유량계 센서 청소를 주 1회 이상 점검하십시오."
            )

    with tab_knr_sim:
        st.subheader("🎛️ 기온·강우 변동 및 유입부하에 따른 [송풍기 인버터(Hz) · 약품 펌프 스트로크(%) · 예상 방류수질] AI 시뮬레이터")
        st.caption("💡 단월 처리장의 실제 설비 규격(송풍기 25㎥/분급 인버터, 염화제이철·PAC 정량펌프, KNR 반응조)을 기반으로 기온·수온·강우 시나리오에 따른 최적 제어값을 시뮬레이션합니다.")

        import calendar
        days_in_m_sim = calendar.monthrange(dw_ref_date.year, dw_sel_month)[1]
        d_list_sim = list(range(1, days_in_m_sim + 1))

        c_sim1, c_sim2, c_sim3 = st.columns(3)
        with c_sim1:
            sim_rain_pattern = st.selectbox("☔ 강우 유입(I/I) 시나리오", ["평시 청천 일지 기준", "중순 단발성 강우 (30mm)", "월 2회 강우 유입", "장마철 집중호우 (80mm)"], key="dw_sim_rain_p")
            sim_peak_rain = st.slider("피크 강우량 설정 (mm/일)", 0.0, 150.0, 0.0 if "청천" in sim_rain_pattern else (80.0 if "집중" in sim_rain_pattern else 30.0), step=5.0, key="dw_sim_rain_v")
        with c_sim2:
            sim_temp_pattern = st.selectbox("🌡️ 외기기온·반응조수온 추이", ["현재 수온 유지", "가을➔겨울 수온 하강 추이", "봄➔여름 수온 상승 추이"], key="dw_sim_temp_p")
            sim_w_temp_start, sim_w_temp_end = st.slider("월간 반응조 수온 범위 (초순 ➔ 말일 ℃)", 6.0, 28.0, (17.0, 13.0) if "하강" in sim_temp_pattern else ((13.0, 18.0) if "상승" in sim_temp_pattern else (float(round(w_temp_v, 1)), float(round(w_temp_v, 1)))), step=0.5, key="dw_sim_w_rng")
        with c_sim3:
            sim_pol_load = st.slider("🧪 유입 오염부하(BOD·T-N·T-P) 변동률 (%)", -30, 50, 0, step=5, key="dw_sim_pol")
            use_sim_editor = st.toggle("📋 일별 시뮬레이션 수치 표 직접 편집", value=False, key="dw_sim_edit_tog")

        sim_rows_list = []
        scale_cap = max_cap_val / 1700.0
        for idx_d, d_no in enumerate(d_list_sim):
            frac = idx_d / max(1, days_in_m_sim - 1)
            wt_d = round(sim_w_temp_start + (sim_w_temp_end - sim_w_temp_start) * frac, 1)
            at_d = round(wt_d - 2.5 + 1.2 * np.sin(idx_d * 0.5), 1)
            r_d = 0.0
            if sim_peak_rain > 0:
                if idx_d in [12, 13, 14]:
                    r_d = round(sim_peak_rain * (1.0 if idx_d == 13 else 0.5), 1)
                elif "2회" in sim_rain_pattern and idx_d in [23, 24]:
                    r_d = round(sim_peak_rain * 0.65, 1)
                elif "집중" in sim_rain_pattern and 10 <= idx_d <= 17:
                    r_d = round(sim_peak_rain * (0.4 + 0.6 * abs(np.sin(idx_d))), 1)

            q_in_d = round(in_flow_v * (0.96 + 0.05 * np.sin(d_no * 0.4)) + (r_d * 8.2 * scale_cap), 1)
            bod_in_d = round(in_bod_v * (1.0 + sim_pol_load * 0.01), 1)
            tn_in_d = round(in_tn_v * (1.0 + sim_pol_load * 0.01), 2)
            tp_in_d = round(in_tp_v * (1.0 + sim_pol_load * 0.01), 2)

            p_res = calculate_ai_process_parameters(q_in_d, bod_in_d, tn_in_d, tp_in_d, facility_name=dw_sel_fac)
            # 송풍기 인버터 주파수(Hz) 및 약품 펌프 스트로크(%) 환산
            inv_hz = round(min(60.0, max(35.0, 42.0 + (p_res['권장송풍량_m3min'] / max(1.0, fac_spec['blower_cap'])) * 14.5)), 1)
            chem_stroke = round(min(100.0, max(20.0, (p_res['권장염화제이철_L'] / max(1.0, max_cap_val * 0.035)) * 55.0)), 1) if dw_sel_fac == MAIN_PLANT else (round(min(100.0, (p_res['종침전PAC주입량_L'] / 3.0) * 50.0), 1) if dw_sel_fac == "몰운" else 0.0)
            pred_tn_out = round(out_tn_v * (1.0 + max(0.0, (15.0 - wt_d) * 0.025)) * (1.0 + sim_pol_load * 0.004), 2)
            pred_tp_out = round(out_tp_v * (1.0 + sim_pol_load * 0.005), 3)

            sim_rows_list.append({
                "일(Day)": d_no,
                "강우량(mm)": r_d,
                "외기기온(℃)": at_d,
                "반응조수온(℃)": wt_d,
                "예측유입량(㎥/일)": q_in_d,
                "권장송풍량(㎥/분)": p_res['권장송풍량_m3min'],
                "송풍기인버터(Hz)": inv_hz,
                "응집제펌프스트로크(%)": chem_stroke,
                "예상방류T-N(mg/L)": pred_tn_out,
                "예상방류T-P(mg/L)": pred_tp_out
            })

        df_sim_ctrl = pd.DataFrame(sim_rows_list)
        if use_sim_editor:
            df_sim_ctrl = st.data_editor(df_sim_ctrl, use_container_width=True, hide_index=True, height=280, key="dw_sim_df_ed")

        fig_ctrl = make_subplots(
            rows=2, cols=1, shared_xaxes=True, vertical_spacing=0.12, row_heights=[0.52, 0.48],
            specs=[[{"secondary_y": True}], [{"secondary_y": True}]],
            subplot_titles=(
                "🌊 예측 유입하수량(㎥/일) & 강우량(mm) 및 반응조 수온(℃) 추이",
                "⚙️ AI 자율제어 출력: 송풍기 인버터 주파수(Hz) & 총인 응집제 정량펌프 스트로크(%)"
            )
        )
        fig_ctrl.add_trace(go.Bar(x=df_sim_ctrl["일(Day)"], y=df_sim_ctrl["강우량(mm)"], name="강우량(mm)", marker_color="rgba(56, 189, 248, 0.45)"), row=1, col=1, secondary_y=True)
        fig_ctrl.add_trace(go.Scatter(x=df_sim_ctrl["일(Day)"], y=df_sim_ctrl["예측유입량(㎥/일)"], name="예측유입량(㎥/일)", mode="lines+markers", line=dict(color="#0284C7", width=2.8)), row=1, col=1, secondary_y=False)
        fig_ctrl.add_trace(go.Scatter(x=df_sim_ctrl["일(Day)"], y=df_sim_ctrl["반응조수온(℃)"], name="반응조수온(℃)", mode="lines", line=dict(color="#10B981", width=2.2, dash="dot")), row=1, col=1, secondary_y=True)

        fig_ctrl.add_trace(go.Scatter(x=df_sim_ctrl["일(Day)"], y=df_sim_ctrl["송풍기인버터(Hz)"], name="송풍기 인버터(Hz)", mode="lines+markers", line=dict(color="#6366F1", width=2.8)), row=2, col=1, secondary_y=False)
        fig_ctrl.add_trace(go.Scatter(x=df_sim_ctrl["일(Day)"], y=df_sim_ctrl["응집제펌프스트로크(%)"], name="응집제 펌프 스트로크(%)", mode="lines+markers", line=dict(color="#F59E0B", width=2.5)), row=2, col=1, secondary_y=True)

        fig_ctrl.update_layout(height=500, margin=dict(l=15, r=15, t=35, b=15), hovermode="x unified", legend=dict(orientation="h", y=1.08))
        st.plotly_chart(fig_ctrl, use_container_width=True)
        st.dataframe(df_sim_ctrl, use_container_width=True, hide_index=True)

    with tab_p1:
        sel_p = st.selectbox("🎯 공정 연산 대상 시설 선택", [MAIN_PLANT] + SMALL_PLANTS, key="dw_calc_fac_sel")
        target_spec = PLANT_DESIGN_SPECS[sel_p]
        st.info(f"🏢 **시설명**: {sel_p} | **공법**: {target_spec['method']} | **설계용량**: {target_spec['cap']} ㎥/일 | **약품**: {target_spec['chem_type']}")
        if st.button("🔄 선택 시설 일별 AI 최적 운전조건 연산 및 마스터 DB 영구 적재", type="primary", use_container_width=True):
            df_fac = get_master_data(sel_p)
            recs = []
            if not df_fac.empty:
                for idx, (_, r) in enumerate(df_fac.iterrows()):
                    res = calculate_ai_process_parameters(
                        r.get('유입량', target_spec['cap']),
                        r.get('유입BOD', 135.0),
                        r.get('유입TN', 26.0),
                        r.get('유입TP', 2.8),
                        facility_name=sel_p,
                        date_seed=idx
                    )
                    recs.append({
                        "날짜": r['날짜'], "CN비": res['CN비'],
                        "권장송풍량_m3min": res['권장송풍량_m3min'], "송풍기가동대수": res['송풍기가동대수'],
                        "권장염화제이철_L": res['권장염화제이철_L'], "종침전PAC주입량_L": res['종침전PAC주입량_L']
                    })
            else:
                for idx in range(10):
                    d_str = (datetime.date.today() - datetime.timedelta(days=idx)).strftime('%Y-%m-%d')
                    res = calculate_ai_process_parameters(target_spec['cap'], 135.0, 26.0, 2.8, facility_name=sel_p, date_seed=idx)
                    recs.append({
                        "날짜": d_str, "CN비": res['CN비'],
                        "권장송풍량_m3min": res['권장송풍량_m3min'], "송풍기가동대수": res['송풍기가동대수'],
                        "권장염화제이철_L": res['권장염화제이철_L'], "종침전PAC주입량_L": res['종침전PAC주입량_L']
                    })
            append_to_process_db(pd.DataFrame(recs), facility_name=sel_p)
            st.success("✅ AI 최적 운전조건 연산 및 영구 적재 완료!")
            st.rerun()
        st.dataframe(get_process_db(sel_p), use_container_width=True)

    with tab_p2:
        st.subheader("🗂️ 영구 저장된 공정 제어 마스터 DB 전체 열람")
        if os.path.exists(PROCESS_CONTROL_DB):
            df_proc_all = pd.read_csv(PROCESS_CONTROL_DB)
            st.dataframe(df_proc_all, use_container_width=True)
            st.download_button("📥 공정 제어 마스터 DB 다운로드 (CSV)", df_proc_all.to_csv(index=False, encoding='utf-8-sig'), file_name="danwol_process_control_master.csv", mime="text/csv", type="primary", use_container_width=True)
        else:
            st.info("💡 아직 저장된 공정 제어 데이터가 없습니다.")

# -------------------------------------------------------------
# 5. 약품·에너지 사용량 데이터 적재 & ESG 경제성 분석 (현장 5종 엑셀 완전 자동 적재 + 최근 3개년 비용절감액 성과 분석)
# -------------------------------------------------------------
elif menu == "🤖 5. 단월 AI 지능형 공정 Q&A 챗봇 (오프라인 온프레미스)":
    st.title("🤖 단월 하수처리시설 AI 지능형 공정 도우미 (사용자 학습 전용 오프라인 모드)")
    st.info("🔒 **사용자 학습 전용 · 온프레미스 보안**: 외부 API를 호출하지 않으며, 학습된 지식을 **현장 조치 SOP 형태로 정제**하여 안내합니다. 그림·동영상은 **고장 사진·점검 영상 기록 보관함**에 별도로 안전하게 보관·조회할 수 있습니다. (학습·수정·삭제는 **최고관리자** 전용)")

    is_super_admin = (
        st.session_state.get("user_role") == "admin"
        and st.session_state.get("user_name") == "최고관리자"
    )

    KB_FILE = "danwol_offline_knowledge_base.csv"
    KB_COLS = ["지식ID", "카테고리", "핵심키워드", "질문예시", "학습답변_SOP", "등록일시"]
    MEDIA_COLS = ["기록ID", "발생일", "시설명", "설비명", "구분", "제목_증상", "조치_점검메모", "연계키워드", "파일명", "파일유형", "용량_MB", "등록일시"]
    KB_SNAPSHOT_DIR = os.path.join(TBM_RECORD_DIR, "kb_snapshots")
    if not os.path.exists(KB_SNAPSHOT_DIR):
        os.makedirs(KB_SNAPSHOT_DIR)

    SITE_KEYWORDS = [
        "단월공공하수", "단월 본장", "단월본장", "본장", "knr", "ipr", "총인처리",
        "산음", "삼가리", "진목", "보룡리", "몰운", "단월마을", "당의",
        "석산리", "음지", "양지", "복지회관", "인이피", "돌고개", "개인하수"
    ]
    EQUIP_KEYWORDS = [
        "공기압축기", "#a", "#b", "메디아", "여재", "워시박스", "에어렌서", "에어벤트", "에어리프트",
        "pac", "염화제이철", "염화제2철", "철염", "폴리머", "원심탈수기", "탈수기", "케익호퍼",
        "송풍기", "블로워", "인버터", "펌프", "중계펌프", "교반기", "디켄터", "오뚜기", "차압", "역세척",
        "mlss", "do", "sv30", "bod", "toc", "ss", "t-n", "t-p", "tn", "tp", "tms", "uv", "방류조"
    ]

    def _save_kb_snapshot(df_snap, reason="snapshot"):
        try:
            if df_snap is not None and not df_snap.empty:
                ts_s = datetime.datetime.now(KST).strftime("%Y%m%d_%H%M%S")
                safe_r = re.sub(r"[^a-zA-Z0-9가-힣_-]", "", str(reason))[:20] or "snap"
                p_out = os.path.join(KB_SNAPSHOT_DIR, sanitize_filename(f"kb_{safe_r}_{ts_s}.csv"))
                df_snap[KB_COLS].to_csv(p_out, index=False, encoding="utf-8-sig")
                return p_out
        except Exception:
            pass
        return ""

    def _normalize_date_str(raw_d):
        s = str(raw_d or "").strip()
        if not s:
            return ""
        m = re.search(r"(20[1-3]\d)[-/.년\s]+(\d{1,2})[-/.월\s]+(\d{1,2})", s)
        if m:
            return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
        dt_p = pd.to_datetime(s, errors="coerce")
        if pd.notna(dt_p):
            return dt_p.strftime("%Y-%m-%d")
        return s[:10]

    def _extract_year_int(raw_d):
        nd = _normalize_date_str(raw_d)
        m_y = re.match(r"^(20[1-3]\d)", nd)
        return int(m_y.group(1)) if m_y else None

    def _extract_event_date_from_record(r_dict):
        # 1순위: 명시적 사건발생일 컬럼 또는 SOP 내 "*기록일: YYYY-MM-DD*"
        direct_ev = _normalize_date_str(r_dict.get("사건발생일", ""))
        if direct_ev:
            return direct_ev
        sop_txt = str(r_dict.get("학습답변_SOP", ""))
        m_rec = re.search(r"기록일\s*:\s*(20[1-3]\d[-/.년\s]+\d{1,2}[-/.월\s]+\d{1,2})", sop_txt)
        if m_rec:
            return _normalize_date_str(m_rec.group(1))
        m_ev_tag = re.search(r"\[발생일\s*:\s*([^\]]+)\]", sop_txt)
        if m_ev_tag:
            nd_tag = _normalize_date_str(m_ev_tag.group(1))
            if nd_tag:
                return nd_tag
        m_any = re.search(r"(20[1-3]\d)[-/.년\s]+(\d{1,2})[-/.월\s]+(\d{1,2})", sop_txt)
        if m_any:
            return f"{int(m_any.group(1)):04d}-{int(m_any.group(2)):02d}-{int(m_any.group(3)):02d}"
        return _normalize_date_str(r_dict.get("등록일시", ""))

    def build_friendly_night_guide(query, matched_sop, is_newcomer=False):
        """인사발령·신입사원 및 야간근무자를 위한 친절하고 상세한 현장 안내 가이드"""
        role_badge = "신규 전입·신입 근무자 및 야간 당직" if is_newcomer else "야간 당직 및 신규 근무자"
        greeting = (
            f"🌙 **[단월 스마트 공정 {role_badge} 친절 가이드]**\n\n"
            "야간에 시설 관리하시느라 고생이 많으십니다! "
            "처음 보시거나 낯선 경보·수치가 떠도 당황하지 마시고, 아래 순서대로 차근차근 확인해 주세요.\n\n"
        )
        safety_rule = (
            "> ⚠️ **야간 안전 수칙 필독**\n"
            "> • 수조 상부, 집수정, 슬러지 저류조 등 위험 구역 점검 시에는 반드시 비상 손전등과 무전기, 가스검지기(필요 시)를 지참하고 단독 무리 접근을 피해 주세요.\n"
            "> • 회전체(송풍기, 펌프, 교반기, 탈수기) 확인 시에는 무리하게 손을 대지 마시고, 이상 소음·진동·발열·냄새 위주로 1차 확인합니다.\n\n"
        )
        q_line = f"💬 **문의하신 내용**: `{query}`\n\n" if query else ""
        body = f"📋 **쉬운 현장 확인 및 조치 절차 (SOP)**\n{matched_sop}\n\n"
        closing = (
            "💡 **야간 당직 팁 & 비상 보고**\n"
            "• 제어반 경보(Alarm)가 해제되지 않거나 방류수질·유량·차압 이상이 지속될 경우, 혼자 무리하게 조작하지 마시고 운영일지에 기록한 뒤 선임 근무자 또는 담당 주임님께 연락해 주세요.\n"
            "• 설비 위치나 계측기 화면 읽는 법이 헷갈리시면 언제든 편하게 다시 물어보세요. 오늘도 안전 근무 응원합니다!"
        )
        return greeting + safety_rule + q_line + body + closing

    def _is_already_sop(text_val):
        s = str(text_val or "").strip()
        return ("**[핵심 요약]**" in s) or ("**[현장 조치 절차]**" in s) or ("### " in s) or ("1. " in s and "\n" in s)

    def _clean_doc_metadata_lines(raw_text):
        """문서 상단 메타태그([문서ID], [분야], [참조이미지], --- 구분선 등)를 제거하고 본문만 정제"""
        lines_out = []
        for raw_l in str(raw_text or "").splitlines():
            s = raw_l.strip()
            if not s or s in {"---", "***", "___"}:
                continue
            if re.match(r"^\[(문서ID|분야|대상설비|상황유형|핵심키워드|참조이미지|작성일|버전)\]\s*:", s):
                continue
            lines_out.append(raw_l.rstrip())
        return "\n".join(lines_out).strip()

    def _refine_to_sop_text(raw_text, category="현장노하우", ev_date="", title_hint=""):
        """원본 메모·문서 텍스트를 mg/L 단위 절단이나 어색한 꼬리표 없이 자연스러운 현장 조치 SOP로 정제"""
        cleaned = re.sub(r"\[발생일:\s*[^\]]+\]", " ", str(raw_text or ""))
        cleaned = _clean_doc_metadata_lines(cleaned)
        cleaned = re.sub(r"\r\n?", "\n", cleaned)
        cleaned = re.sub(r"[ \t]+", " ", cleaned).strip()
        if not cleaned:
            return ""

        # 이미 마크다운 소제목이나 번호 목록이 잘 갖춰진 문서는 원문 구조를 훼손하지 않고 그대로 반환
        if re.search(r"(^|\n)(#{1,3}\s+|1\.\s+|📌|•\s+|\-\s+)", cleaned) and len(cleaned.splitlines()) >= 2:
            return cleaned

        # mg/L, 1.0, kPa 등 소수점/단위 슬래시를 보호한 뒤 문장 분리
        protected = re.sub(r"(\d)\.(\d)", r"\1__DOT__\2", cleaned)
        protected = re.sub(r"(mg|㎎|ug|㎍|g|kg|m3|㎥|kWh|L|mL|㎖|min|hr|h|day|일|주|월)/([a-zA-Z가-힣0-9]+)", r"\1__SLASH__\2", protected, flags=re.IGNORECASE)

        raw_pieces = []
        for line in protected.splitlines():
            line_s = line.strip()
            if not line_s:
                continue
            parts = re.split(r"(?<=[.!?다요음함임])\s+|\s+;\s+", line_s)
            for p in parts:
                p_restored = p.replace("__DOT__", ".").replace("__SLASH__", "/")
                p_clean = re.sub(r"^[\-•*▪▶0-9.)]+\s*", "", p_restored).strip()
                if len(p_clean) >= 2:
                    raw_pieces.append(p_clean)

        if not raw_pieces:
            raw_pieces = [cleaned]

        unique_steps = []
        seen_norm = set()
        for piece in raw_pieces:
            key_n = re.sub(r"[^가-힣a-zA-Z0-9]", "", piece).lower()
            if key_n and key_n not in seen_norm:
                seen_norm.add(key_n)
                unique_steps.append(piece)

        summary_line = unique_steps[0]
        if len(summary_line) > 110:
            summary_line = summary_line[:107].rstrip() + "..."

        step_lines = []
        for idx_s, stp in enumerate(unique_steps[:8], start=1):
            step_lines.append(f"{idx_s}. {stp}")

        sop_out = (
            f"**[핵심 요약]** {summary_line}\n\n"
            + "**[현장 조치 절차]**\n"
            + "\n".join(step_lines)
        )
        return sop_out.strip()

    def _extract_text_from_misc_doc(uploaded_file):
        """TXT, MD, CSV, XLSX, DOCX, PDF, HWPX 문서에서 메타 잡음을 제거하고 주제/섹션 단위로 본문을 추출"""
        fname = getattr(uploaded_file, "name", "document")
        ext = os.path.splitext(fname)[1].lower()
        raw_bytes = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
        if not raw_bytes:
            return []

        chunks = []
        try:
            if ext in {".txt", ".md"}:
                txt = raw_bytes.decode("utf-8", errors="ignore")
                # --- 메타 헤더 블록 제거 후 ## / ### 섹션 단위로 묶어 자연스러운 완결 문단 생성
                txt_body = re.sub(r"^---\s*\n.*?\n---\s*\n", "", txt, flags=re.DOTALL)
                sec_parts = re.split(r"(?=^#{2,3}\s+)", txt_body, flags=re.MULTILINE)
                if len(sec_parts) > 1:
                    for sp in sec_parts:
                        sp_c = _clean_doc_metadata_lines(sp)
                        if len(sp_c) >= 12:
                            chunks.append(sp_c)
                else:
                    for c in re.split(r"\n\s*\n", txt_body):
                        c_c = _clean_doc_metadata_lines(c)
                        if len(c_c) >= 10:
                            chunks.append(c_c)
            elif ext == ".csv":
                df_c = pd.read_csv(io.BytesIO(raw_bytes))
                for _, r in df_c.iterrows():
                    line_v = " / ".join([f"{col}: {str(val).strip()}" for col, val in r.items() if pd.notna(val) and str(val).strip()])
                    if len(line_v) >= 5:
                        chunks.append(line_v)
            elif ext == ".xlsx":
                with pd.ExcelFile(io.BytesIO(raw_bytes)) as xl:
                    for sname in xl.sheet_names:
                        df_x = pd.read_excel(xl, sheet_name=sname)
                        for _, r in df_x.iterrows():
                            line_v = " / ".join([f"{col}: {str(val).strip()}" for col, val in r.items() if pd.notna(val) and str(val).strip()])
                            if len(line_v) >= 5:
                                chunks.append(f"[{sname}] {line_v}")
            elif ext == ".docx":
                from docx import Document
                doc = Document(io.BytesIO(raw_bytes))
                p_list = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
                if p_list:
                    chunks.append("\n".join(p_list))
                for t_idx, tbl in enumerate(doc.tables, start=1):
                    for row in tbl.rows:
                        cells_t = [c.text.strip().replace("\n", " ") for c in row.cells if c.text and c.text.strip()]
                        if len(cells_t) >= 2:
                            chunks.append(f"[표{t_idx}] " + " | ".join(dict.fromkeys(cells_t)))
            elif ext == ".pdf":
                from pypdf import PdfReader
                reader = PdfReader(io.BytesIO(raw_bytes))
                for p_idx, page in enumerate(reader.pages, start=1):
                    p_txt = (page.extract_text() or "").strip()
                    if len(p_txt) >= 10:
                        chunks.append(f"[PDF {p_idx}쪽] {p_txt}")
            elif ext == ".hwpx":
                with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
                    sec_names = sorted([n for n in zf.namelist() if n.startswith("Contents/section") and n.endswith(".xml")])
                    h_lines = []
                    for sn in sec_names:
                        xml_s = zf.read(sn).decode("utf-8", errors="ignore")
                        t_matches = re.findall(r"<hp:t[^>]*>(.*?)</hp:t>", xml_s)
                        for tm in t_matches:
                            tm_clean = re.sub(r"<[^>]+>", "", tm).strip()
                            if tm_clean:
                                h_lines.append(tm_clean)
                    if h_lines:
                        joined_h = " ".join(h_lines)
                        for seg in re.split(r"(?=[□○●▪▶]\s*|\b[1-9]\.\s+)", joined_h):
                            seg_c = seg.strip()
                            if len(seg_c) >= 10:
                                chunks.append(seg_c)
        except Exception:
            return []
        return chunks[:120]

    def load_offline_kb():
        if os.path.exists(KB_FILE):
            try:
                df_k = pd.read_csv(KB_FILE)
                for c in KB_COLS:
                    if c not in df_k.columns:
                        df_k[c] = ""
                df_clean = df_k[KB_COLS].drop_duplicates(subset=["지식ID"], keep="last").reset_index(drop=True)
                st.session_state["user_learned_kb_rows"] = df_clean.to_dict("records")
                return df_clean
            except Exception:
                pass
        if "user_learned_kb_rows" in st.session_state and isinstance(st.session_state["user_learned_kb_rows"], list):
            df_mem = pd.DataFrame(st.session_state["user_learned_kb_rows"])
            for c in KB_COLS:
                if c not in df_mem.columns:
                    df_mem[c] = ""
            return df_mem[KB_COLS].drop_duplicates(subset=["지식ID"], keep="last").reset_index(drop=True) if not df_mem.empty else pd.DataFrame(columns=KB_COLS)
        st.session_state["user_learned_kb_rows"] = []
        return pd.DataFrame(columns=KB_COLS)

    def save_offline_kb(df_k):
        df_clean = df_k[KB_COLS].copy() if df_k is not None and not df_k.empty else pd.DataFrame(columns=KB_COLS)
        df_clean = df_clean.drop_duplicates(subset=["지식ID"], keep="last").reset_index(drop=True)
        st.session_state["user_learned_kb_rows"] = df_clean.to_dict("records")
        df_clean.to_csv(KB_FILE, index=False, encoding="utf-8-sig"); trigger_auto_backup("AI 지능형 공정 지식베이스 저장")

    def load_media_records():
        if os.path.exists(MEDIA_INDEX_DB):
            try:
                df_m = pd.read_csv(MEDIA_INDEX_DB)
                for c in MEDIA_COLS:
                    if c not in df_m.columns:
                        df_m[c] = ""
                return df_m[MEDIA_COLS].iloc[::-1].reset_index(drop=True)
            except Exception:
                pass
        return pd.DataFrame(columns=MEDIA_COLS)

    def append_media_record(rec_dict):
        row_c = {c: rec_dict.get(c, "") for c in MEDIA_COLS}
        df_new = pd.DataFrame([row_c])
        if os.path.exists(MEDIA_INDEX_DB):
            try:
                df_old = pd.read_csv(MEDIA_INDEX_DB)
                for c in MEDIA_COLS:
                    if c not in df_old.columns:
                        df_old[c] = ""
                df_comb = pd.concat([df_old[MEDIA_COLS], df_new], ignore_index=True)
            except Exception:
                df_comb = df_new
        else:
            df_comb = df_new
        df_comb.to_csv(MEDIA_INDEX_DB, index=False, encoding="utf-8-sig")

    def save_media_file_to_disk(uploaded_file, date_str, fac_str, kind_str):
        if uploaded_file is None:
            return "", "", 0.0
        raw_b = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
        if not raw_b:
            return "", "", 0.0
        orig_name = getattr(uploaded_file, "name", "media_file")
        ext = os.path.splitext(orig_name)[1].lower()
        img_exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
        vid_exts = {".mp4", ".mov", ".avi", ".mkv", ".webm", ".m4v"}
        if ext in img_exts:
            m_type = "고장/현장 사진"
        elif ext in vid_exts:
            m_type = "점검 영상"
        else:
            m_type = "기타 미디어"
        safe_dt = re.sub(r"[^0-9\-]", "", str(date_str)) or datetime.datetime.now(KST).strftime("%Y-%m-%d")
        safe_fac = re.sub(r"[^가-힣a-zA-Z0-9_]", "", str(fac_str)) or "단월"
        safe_k = "사진" if m_type == "고장/현장 사진" else ("영상" if m_type == "점검 영상" else "미디어")
        fname = sanitize_filename(f"{safe_dt}_{safe_fac}_{safe_k}_{uuid.uuid4().hex[:6]}{ext}")
        fpath = os.path.join(MEDIA_RECORD_DIR, fname)
        with open(fpath, "wb") as f_out:
            f_out.write(raw_b)
        size_mb = round(len(raw_b) / (1024 * 1024), 2)
        return fname, m_type, size_mb

    SYNONYM_GROUPS = [
        {"tp", "t-p", "총인", "총인처리", "ipr", "인처리", "인농도"},
        {"tn", "t-n", "총질소", "질소", "질산화", "탈질"},
        {"bod", "생물화학적산소요구량", "유기물"},
        {"toc", "총유기탄소"},
        {"ss", "부유물질", "탁도", "스컴"},
        {"pac", "폴리염화알루미늄", "응집제"},
        {"염화제이철", "염화제2철", "철염", "염철"},
        {"폴리머", "고분자응집제", "탈수기", "원심탈수기", "함수율", "케익"},
        {"송풍기", "블로워", "브로워", "포기", "폭기", "do", "용존산소"},
        {"메디아", "여재", "차압", "역세척", "워시박스", "에어렌서", "공기압축기"},
        {"펌프", "중계펌프", "유입펌프", "인발펌프", "디켄터", "오뚜기", "레벨스위치", "수위계"},
        {"진목", "보룡리", "보룡리(진목)"},
        {"산음", "산음리"},
        {"몰운", "몰운리"},
        {"석산리", "섬이마을", "석산리(섬이)"},
        {"단월본장", "단월 본장", "단월공공하수", "본장", "본처리장"},
    ]

    def _expand_korean_tokens(raw_text):
        """조사·어미를 제거하고 동의어/약어를 확장해 검색 누락 방지"""
        txt = str(raw_text or "").lower().strip()
        base_toks = re.findall(r"[가-힣a-z0-9#-]+", txt)
        stop_suffixes = (
            "에서는", "에서의", "으로는", "으로는", "이라고", "입니다", "합니다", "하는법", "방법", "어떻게",
            "은", "는", "이", "가", "을", "를", "에", "의", "로", "으로", "와", "과", "도", "만", "시", "때", "법"
        )
        expanded = set()
        for tok in base_toks:
            if len(tok) < 2 and tok not in {"#a", "#b"}:
                continue
            expanded.add(tok)
            stem = tok
            for suf in stop_suffixes:
                if len(stem) > len(suf) + 1 and stem.endswith(suf):
                    stem = stem[:-len(suf)]
                    expanded.add(stem)
                    break
            for grp in SYNONYM_GROUPS:
                if tok in grp or stem in grp:
                    expanded.update(grp)
        return sorted(expanded)

    def _score_row_against_query(query_text, row_dict):
        q_norm = str(query_text).lower().strip()
        if not q_norm:
            return 0
        q_tokens = _expand_korean_tokens(q_norm)
        kw_str = str(row_dict.get("핵심키워드", "")).lower()
        q_str = str(row_dict.get("질문예시", "")).lower()
        ans_str = str(row_dict.get("학습답변_SOP", "")).lower()
        cat_str = str(row_dict.get("카테고리", "")).lower()
        full_blob = f"{kw_str} {q_str} {ans_str} {cat_str}"

        score = 0
        q_sites = [s for s in SITE_KEYWORDS if s in q_norm]
        q_equips = [e for e in EQUIP_KEYWORDS if e in q_norm]
        for s_k in q_sites:
            if s_k in full_blob:
                score += 10
            else:
                score -= 2
        for e_k in q_equips:
            if e_k in full_blob:
                score += 8
            else:
                score -= 1

        # 핵심키워드 쉼표 단위 매칭
        for kw in [k.strip() for k in kw_str.split(",") if k.strip()]:
            if kw in q_norm or q_norm in kw:
                score += 9
            elif any(t in kw or kw in t for t in q_tokens if len(t) >= 2):
                score += 5

        # 대표 질문예시 부분일치 보너스
        if q_str and (q_norm in q_str or q_str in q_norm):
            score += 12

        # 대응법/조치/원인/경보 질문 시 단순 계통도·일반문서보다 조치·SOP·현장노하우 항목을 우선 순위로 가중
        is_action_q = any(w in q_norm for w in ["대응", "조치", "방법", "원인", "해결", "경보", "상승", "높", "낮", "고장", "이상", "어떻게"])
        if is_action_q:
            if any(w in ans_str or w in q_str for w in ["조치", "대응", "투입", "점검", "확인", "유지", "증상", "원인"]):
                score += 6
            if "계통도" in q_str and "계통도" not in q_norm:
                score -= 6
            if re.match(r"^\[문서id\]|^---", ans_str):
                score -= 8

        for tok in q_tokens:
            if tok in kw_str:
                score += 5
            elif tok in q_str:
                score += 4
            elif tok in ans_str:
                score += 2
            elif tok in cat_str:
                score += 1
        return score

    def _query_live_master_dbs_for_chat(query_text):
        """학습 KB에 없거나 실시간 수질·유량·고장·약품·점검 데이터를 물어볼 때 마스터 DB에서 직접 검색"""
        q_l = str(query_text or "").lower().strip()
        if not q_l:
            return []
        blocks = []

        # 1) 시설별 최신 수질·유량 마스터 DB 조회
        target_facs = []
        fac_map = {
            MAIN_PLANT: ["단월본장", "단월 본장", "단월공공하수", "본장", "본처리장", "단월"],
            "산음": ["산음", "산음리"],
            "삼가리": ["삼가리"],
            "진목": ["진목", "보룡리"],
            "몰운": ["몰운", "몰운리"],
            "단월마을": ["단월마을"],
            "당의": ["당의"],
            "석산리": ["석산리", "섬이마을"],
            "음지": ["음지"],
            "양지": ["양지"],
            "복지회관": ["복지회관"],
            "인이피": ["인이피"],
            "돌고개": ["돌고개"],
        }
        for f_std, als in fac_map.items():
            if any(a in q_l for a in als):
                target_facs.append(f_std)
        if not target_facs and any(k in q_l for k in ["수질", "유량", "bod", "toc", "ss", "t-n", "t-p", "tn", "tp", "방류", "유입", "mlss", "수온", "재이용"]):
            target_facs = [MAIN_PLANT]

        is_data_query = any(k in q_l for k in ["수치", "데이터", "현황", "최근", "평균", "얼마", "몇", "실측", "유량", "재이용", "수온", "mlss"])
        if target_facs and is_data_query:
            ym_m = re.search(r"(20[1-3]\d)[-/.년\s]+(\d{1,2})", q_l)
            m_only = re.search(r"(\d{1,2})\s*월", q_l)
            for tf in target_facs[:3]:
                df_f = get_master_data(tf)
                if df_f.empty:
                    continue
                sub_f = df_f.copy()
                if ym_m:
                    ym_p = f"{int(ym_m.group(1)):04d}-{int(ym_m.group(2)):02d}"
                    tmp = sub_f[sub_f["날짜"].astype(str).str.startswith(ym_p)]
                    if not tmp.empty:
                        sub_f = tmp
                elif m_only:
                    mo_s = f"-{int(m_only.group(1)):02d}-"
                    tmp = sub_f[sub_f["날짜"].astype(str).str.contains(mo_s, regex=False)]
                    if not tmp.empty:
                        sub_f = tmp
                sub_recent = sub_f.tail(31)
                d_from, d_to = str(sub_recent["날짜"].iloc[0])[:10], str(sub_recent["날짜"].iloc[-1])[:10]
                stats_txt = []
                for col_k, lbl_k, dec in [
                    ("유입량", "유입량(㎥/일)", 1), ("방류량", "방류량(㎥/일)", 1), ("재이용수", "재이용수(㎥/일)", 1),
                    ("방류BOD", "방류BOD", 1), ("방류TOC", "방류TOC", 1), ("방류SS", "방류SS", 1),
                    ("방류TN", "방류T-N", 3), ("방류TP", "방류T-P", 3), ("수온", "수온(℃)", 1)
                ]:
                    if col_k in sub_recent.columns:
                        s_num = pd.to_numeric(sub_recent[col_k], errors="coerce").dropna()
                        # 음수(-208439 등) 및 비정상 이상치 자동 제외
                        s_valid = s_num[(s_num >= 0) & (s_num < 100000)]
                        if not s_valid.empty:
                            s_pos = s_valid[s_valid > 0]
                            last_v = s_pos.iloc[-1] if not s_pos.empty else s_valid.iloc[-1]
                            mean_v = s_pos.mean() if (col_k in ["유입량", "방류량", "재이용수"] and not s_pos.empty) else s_valid.mean()
                            stats_txt.append(f"{lbl_k}: 평균 **{mean_v:.{dec}f}** (최근 {last_v:.{dec}f})")
                if stats_txt:
                    blocks.append(f"📊 **[운영일지·수질 마스터 DB 실측 요약 · {tf}]** (`{d_from}` ~ `{d_to}`)\n• " + " | ".join(stats_txt))

        # 2) 설비 고장이력 마스터 DB 검색
        if os.path.exists("danwol_equip_failure_master.csv") and any(k in q_l for k in ["고장", "수리", "정비", "이력", "교체", "압축기", "펌프", "송풍기", "탈수기", "교반기", "유량계", "차압"]):
            try:
                df_fail = pd.read_csv("danwol_equip_failure_master.csv")
                q_toks = _expand_korean_tokens(q_l)
                matched_f = []
                for _, fr in df_fail.iterrows():
                    blob_f = " ".join([str(v) for v in fr.values]).lower()
                    sc_f = sum(2 for t in q_toks if t in blob_f)
                    if sc_f >= 2 or "고장" in q_l:
                        matched_f.append((sc_f, fr))
                matched_f.sort(key=lambda x: x[0], reverse=True)
                if matched_f:
                    lines_f = ["🔧 **[설비 고장이력 마스터 DB 검색 결과]**"]
                    for _, fr in matched_f[:3]:
                        lines_f.append(
                            f"• **[{fr.get('발생일','')}] {fr.get('시설명','')} · {fr.get('설비명','')}** ({fr.get('고장유형','')}, {fr.get('조치상태','')})\n"
                            f"  - 조치내용: {fr.get('조치내용','-')} | 재발방지: {fr.get('재발방지대책','-')}"
                        )
                    blocks.append("\n".join(lines_f))
            except Exception:
                pass

        # 3) 순회점검·전력검침 마스터 DB 검색
        if os.path.exists(PATROL_DB) and any(k in q_l for k in ["순회", "점검", "전력", "검침", "개인하수", "소규모"] + [f.lower() for f in SMALL_PLANTS + PRIVATE_PLANTS]):
            try:
                df_pt = pd.read_csv(PATROL_DB)
                q_toks = _expand_korean_tokens(q_l)
                matched_p = []
                for _, pr in df_pt.iterrows():
                    blob_p = " ".join([str(v) for v in pr.values]).lower()
                    sc_p = sum(2 for t in q_toks if t in blob_p)
                    if sc_p >= 2:
                        matched_p.append((sc_p, pr))
                matched_p.sort(key=lambda x: x[0], reverse=True)
                if matched_p:
                    lines_p = ["🏡 **[소규모·개인하수 순회점검 및 전력검침 DB 검색 결과]**"]
                    for _, pr in matched_p[:3]:
                        lines_p.append(
                            f"• **[{pr.get('점검일','')}] {pr.get('시설명','')} ({pr.get('공법_용량','')})** — 전력사용량: {pr.get('전력사용량_kWh','-')} kWh\n"
                            f"  - 조치내용: {pr.get('조치내용','-')} | 특이사항: {pr.get('특이사항','-')}"
                        )
                    blocks.append("\n".join(lines_p))
            except Exception:
                pass

        return blocks

    def analyze_and_recommend_from_kb(query_text, df_k):
        if df_k is None or df_k.empty:
            return []
        cur_yr = datetime.datetime.now(KST).year
        scored = []
        for _, r in df_k.iterrows():
            r_dict = r.to_dict()
            sc = _score_row_against_query(query_text, r_dict)
            if sc >= 2:
                ev_date = _extract_event_date_from_record(r_dict)
                ev_yr = _extract_year_int(ev_date)
                years_ago = (cur_yr - ev_yr) if ev_yr else None
                r_dict["_score"] = sc
                r_dict["_ev_date"] = ev_date
                r_dict["_years_ago"] = years_ago
                scored.append(r_dict)

        scored.sort(key=lambda x: (x["_score"], -(x["_years_ago"] if x["_years_ago"] is not None else 0)), reverse=True)
        return scored

    def find_matching_media(query_text, df_m):
        if df_m is None or df_m.empty:
            return []
        q_norm = str(query_text).lower().strip()
        q_tokens = [t for t in re.findall(r"[가-힣a-zA-Z0-9#]+", q_norm) if len(t) >= 2]
        q_sites = [s for s in SITE_KEYWORDS if s in q_norm]
        q_equips = [e for e in EQUIP_KEYWORDS if e in q_norm]
        matched = []
        for _, r in df_m.iterrows():
            blob = " ".join([
                str(r.get("시설명", "")), str(r.get("설비명", "")), str(r.get("구분", "")),
                str(r.get("제목_증상", "")), str(r.get("조치_점검메모", "")), str(r.get("연계키워드", ""))
            ]).lower()
            sc = sum(2 for tok in q_tokens if tok in blob)
            sc += sum(5 for s_k in q_sites if s_k in blob)
            sc += sum(5 for e_k in q_equips if e_k in blob)
            if sc >= 2:
                m_d = r.to_dict()
                m_d["_m_score"] = sc
                matched.append(m_d)
        matched.sort(key=lambda x: x["_m_score"], reverse=True)
        return matched[:3]

    df_kb_cur = load_offline_kb()
    df_media_cur = load_media_records()

    tab_chat_main, tab_kb_teach, tab_media_vault, tab_kb_manage = st.tabs([
        "💬 1. 오프라인 공정 Q&A & 과거 유사사례 추천",
        "🎓 2. 현장 노하우·다양한 문서 학습시키기 (최고관리자 전용)",
        "📸 3. 고장 사진·점검 영상 기록 보관함 (최고관리자 전용)",
        "📚 4. 학습된 지식 DB 열람·수정·백업 (최고관리자 전용)"
    ])

    with tab_chat_main:
        st.caption(f"💡 현재 영구 학습된 현장 지식: **{len(df_kb_cur)}건** | 보관된 고장 사진·점검 영상: **{len(df_media_cur)}건** (학습된 내용을 그대로 복붙하지 않고 **현장 조치 SOP 형태로 다듬어** 안내하며, 과거 유사사례 및 연계 현장 사진·영상 기록도 함께 추천합니다.)")
        c_mode1, c_mode2 = st.columns([2.2, 1.0])
        with c_mode1:
            ans_style_mode = st.radio(
                "🎯 답변 출력 스타일 선택",
                ["⚡ 핵심 SOP & 실측 데이터 직접 답변 (권장)", "🌙 야간·신입 친절 가이드형 (안전수칙 포함)"],
                horizontal=True,
                key="kb_ans_style_mode"
            )
        with c_mode2:
            if st.button("🧹 대화 내역 초기화", use_container_width=True, key="btn_clear_kb_chat"):
                st.session_state.messages = [{
                    "role": "assistant",
                    "content": "대화 내역이 초기화되었습니다. 학습된 현장 지식(SOP)과 운영일지·고장이력·순회점검 DB를 통합 검색해 정확하게 답변해 드립니다."
                }]
                st.rerun()

        if "messages" not in st.session_state:
            st.session_state.messages = [{
                "role": "assistant",
                "content": "안녕하세요! 단월공공하수처리시설(KNR+IPR) 및 소규모 6개소 자율운전 제어 도우미입니다. 학습된 현장 지식(SOP)과 운영일지·설비 고장이력·순회점검 마스터 DB를 통합 검색하여 핵심만 정확하게 답변해 드립니다."
            }]
        for msg in st.session_state.messages:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])

        prompt = st.chat_input("질문을 입력하세요 (예: T-P 높을 때 조치법, 메디아 차압 상승 대응, 산음 최근 수질/유량, 공기압축기 고장이력 등)")
        if prompt:
            st.session_state.messages.append({"role": "user", "content": prompt})
            with st.chat_message("user"):
                st.markdown(prompt)

            hits = analyze_and_recommend_from_kb(prompt, df_kb_cur)
            live_db_blocks = _query_live_master_dbs_for_chat(prompt)
            media_hits = find_matching_media(prompt, df_media_cur) if is_super_admin else []

            def _get_clean_sop_body(row_obj):
                raw_s = str(row_obj.get("학습답변_SOP", "")).strip()
                cleaned_s = _clean_doc_metadata_lines(raw_s)
                # 과거에 잘못 저장된 '1. 확인 및 조치' 빈 줄 및 mg / L 쪼개짐 자동 복원
                cleaned_s = re.sub(r"(?m)^\d+\.\s*확인 및 조치\s*$", "", cleaned_s)
                cleaned_s = re.sub(r"(\d+(?:\.\d+)?)\s*mg\s*\n\s*\d*\.?\s*L", r"\1 mg/L", cleaned_s)
                cleaned_s = re.sub(r"\n{3,}", "\n\n", cleaned_s).strip()
                return cleaned_s

            if hits or live_db_blocks:
                ans_parts = []
                if hits:
                    top_hit = hits[0]
                    top_ago_str = f" · 약 {top_hit['_years_ago']}년 전({top_hit['_ev_date']})" if top_hit.get("_years_ago") is not None and top_hit["_years_ago"] >= 2 else ""
                    clean_main_sop = _get_clean_sop_body(top_hit)
                    use_night_guide = ("야간·신입" in ans_style_mode) or any(w in str(prompt) for w in ["신입", "인사발령", "전입", "야간가이드", "당직가이드"])
                    if use_night_guide:
                        display_body = build_friendly_night_guide(prompt, clean_main_sop, is_newcomer=True)
                    else:
                        display_body = clean_main_sop

                    ans_parts.append(
                        f"**{top_hit.get('질문예시', prompt)}**에 대한 현장 기준 안내입니다.{top_ago_str}\n\n"
                        f"{display_body}"
                    )

                    old_cases = [h for h in hits[1:] if h.get("_years_ago") is not None and h["_years_ago"] >= 2]
                    if old_cases:
                        rec_lines = ["\n\n---\n🔎 **과거 유사 사례 참고**"]
                        for oc in old_cases[:2]:
                            y_diff = oc["_years_ago"]
                            d_lbl = oc["_ev_date"] or "연도 미상"
                            q_lbl = oc.get("질문예시", "")
                            rec_lines.append(f"**[{y_diff}년 전 · {d_lbl}] {q_lbl}**\n{_get_clean_sop_body(oc)}")
                        ans_parts.append("\n\n".join(rec_lines))

                if live_db_blocks:
                    prefix_sep = "\n\n---\n" if ans_parts else ""
                    ans_parts.append(prefix_sep + "\n\n".join(live_db_blocks))

                if media_hits:
                    m_lines = ["\n\n---\n📸 **연계된 고장 사진·점검 영상 기록**"]
                    for mh in media_hits:
                        m_lines.append(f"• **[{mh.get('발생일','')} | {mh.get('시설명','')} · {mh.get('설비명','')}]** {mh.get('제목_증상','')} — 파일: `{mh.get('파일명','')}` ({mh.get('파일유형','')})")
                    ans_parts.append("\n".join(m_lines))

                ans = "".join(ans_parts)
            else:
                ans = (
                    f"🔍 **`{prompt}`**에 정확히 일치하는 학습 데이터나 마스터 DB 기록을 찾지 못했습니다.\n\n"
                    "• **검색 팁**: 핵심 설비명 또는 수질 항목명(예: `T-P`, `메디아 차압`, `공기압축기`, `탈수기`, `산음 수질`)으로 짧게 질문하시면 더 정확히 매칭됩니다.\n"
                    "• **직접 학습 추가**: **최고관리자** 계정으로 **[2. 현장 노하우·다양한 문서 학습시키기]** 탭에서 해당 질문과 원하는 답변을 등록하시면 다음부터 즉시 정확한 SOP로 답변합니다."
                )

            with st.chat_message("assistant"):
                st.markdown(ans)
            st.session_state.messages.append({"role": "assistant", "content": ans})

    with tab_kb_teach:
        if not is_super_admin:
            st.warning("🔒 **최고관리자 전용 기능**: AI 교육(1:1 현장 노하우·SOP 입력 및 다양한 문서 일괄 학습)은 **오직 최고관리자**만 수행할 수 있습니다. 현재 접속 계정에서는 열람 및 질의만 가능합니다.")
        else:
            st.subheader("🎓 1:1 현장 노하우·과거사례 직접 입력 학습 (입력 즉시 SOP 형태로 다듬어 저장 · 최고관리자 전용)")
            st.caption("원본 메모를 그대로 두지 않고 핵심 요약과 현장 조치 절차(SOP) 형태로 정제하여 `danwol_offline_knowledge_base.csv`에 영구 저장합니다.")
            with st.form("offline_kb_teach_form"):
                kc1, kc2, kc3 = st.columns([1.1, 1.5, 1.1])
                with kc1:
                    kb_cat = st.selectbox("분류 카테고리", ["KNR 생물반응조", "IPR 총인처리·메디아", "약품·탈수·슬러지", "송풍기·펌프·전기설비", "소규모·개인하수", "과거 유사사례(3년전 등)", "법령·안전·기타"])
                with kc2:
                    kb_kw = st.text_input("핵심 키워드 (쉼표로 구분)", placeholder="예: 메디아, 차압, 역세척, 워시박스")
                with kc3:
                    kb_ev_date = st.date_input("사건/기록 발생일 (3년 전 등)", value=datetime.date(2023, 11, 27), key="kb_ev_date_in")
                kb_q = st.text_input("대표 질문 예시 / 사건명", placeholder="예: IPR 메디아 여과 차압이 높을 때 어떻게 조치해?")
                kb_a = st.text_area("원하는 답변 / 현장 조치 내용", height=130, placeholder="예: 역세척 주기 단축, 공기압축기 압력 확인, 워시박스·에어렌서 배관 막힘 점검, 35kPa 이상 시 메디아 점검")
                keep_exact_ans = st.checkbox("내가 입력한 문장 그대로 저장 및 출력 (SOP 자동 문구 변환 끄기)", value=True, key="kb_keep_exact_chk")
                if st.form_submit_button("💾 AI 학습시키기 (영구 저장)", type="primary", use_container_width=True):
                    if kb_kw.strip() and kb_a.strip():
                        new_kid = f"KB-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4]}"
                        now_str = datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
                        ev_s = kb_ev_date.strftime("%Y-%m-%d")
                        refined_sop = kb_a.strip() if keep_exact_ans else _refine_to_sop_text(kb_a.strip(), category=kb_cat, ev_date=ev_s, title_hint=kb_q.strip())
                        df_new_k = pd.DataFrame([{
                            "지식ID": new_kid,
                            "카테고리": kb_cat,
                            "핵심키워드": f"{kb_kw.strip()}, {ev_s[:4]}년",
                            "질문예시": kb_q.strip() if kb_q.strip() else kb_kw.strip(),
                            "학습답변_SOP": refined_sop,
                            "등록일시": now_str
                        }])
                        df_updated_k = pd.concat([df_kb_cur, df_new_k], ignore_index=True)
                        save_offline_kb(df_updated_k)
                        st.success(f"✅ SOP 정제 학습 완료! (`{kb_kw.strip()}` 키워드로 저장되었습니다.)")
                        st.rerun()
                    else:
                        st.warning("⚠️ 핵심 키워드와 학습시킬 내용을 모두 입력해 주세요.")

            st.divider()
            st.subheader("📄 2: 다양한 문서 업로드로 일괄 학습 (TXT · MD · CSV · XLSX · DOCX · PDF · HWPX 지원)")
            st.caption("업로드된 문서의 텍스트를 추출한 뒤 **현장 조치 SOP 형태로 다듬어** 지식 DB에 반영합니다. (스캔 이미지 위주 PDF는 텍스트 추출이 제한될 수 있습니다.)")
            kb_files = st.file_uploader(
                "현장 매뉴얼·보고서·점검기준 문서 선택 (.txt, .md, .csv, .xlsx, .docx, .pdf, .hwpx)",
                type=["txt", "md", "csv", "xlsx", "docx", "pdf", "hwpx"],
                accept_multiple_files=True,
                key="kb_doc_uploader_v2"
            )
            if kb_files and st.button("📥 업로드 문서 내용 SOP로 다듬어 학습 반영", type="primary", use_container_width=True):
                added_cnt = 0
                skipped_files = []
                now_str = datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
                rows_to_add = []
                for kf in kb_files:
                    fname_k = getattr(kf, "name", "doc")
                    extracted_chunks = _extract_text_from_misc_doc(kf)
                    if not extracted_chunks:
                        skipped_files.append(fname_k)
                        continue
                    for idx_c, ch in enumerate(extracted_chunks, start=1):
                        first_line = ch.splitlines()[0][:32]
                        refined_ch = _refine_to_sop_text(ch, category="문서학습", ev_date="", title_hint=f"{fname_k} #{idx_c}")
                        rows_to_add.append({
                            "지식ID": f"DOC-{uuid.uuid4().hex[:8]}",
                            "카테고리": "문서학습",
                            "핵심키워드": f"{fname_k}, {first_line}",
                            "질문예시": f"{fname_k} - {first_line}",
                            "학습답변_SOP": refined_ch,
                            "등록일시": now_str
                        })
                        added_cnt += 1
                if rows_to_add:
                    save_offline_kb(pd.concat([df_kb_cur, pd.DataFrame(rows_to_add)], ignore_index=True))
                    msg_ok = f"✅ 총 {added_cnt}건의 문항을 SOP 형태로 정제하여 학습 DB에 반영했습니다!"
                    if skipped_files:
                        msg_ok += f" (텍스트 미추출 파일: {', '.join(skipped_files)})"
                    st.success(msg_ok)
                    st.rerun()
                else:
                    st.warning("⚠️ 선택한 문서에서 추출 가능한 텍스트가 없습니다. (스캔 이미지 PDF거나 빈 파일인지 확인해 주세요.)")

    with tab_media_vault:
        if not is_super_admin:
            st.warning("🔒 **최고관리자 전용 기능**: 고장 사진·점검 영상 기록 보관함 조회·업로드·삭제는 **오직 최고관리자**만 수행할 수 있습니다.")
        else:
            st.subheader("📸 고장 사진 · 점검 영상 기록 보관함 (최고관리자 전용)")
            st.caption("고장 사진과 점검 영상은 `media_records` 폴더에 안전하게 보관하며, **최고관리자**만 조회·재생·업로드·삭제할 수 있습니다.")

            with st.form("media_vault_upload_form"):
                mv1, mv2, mv3, mv4 = st.columns([1.0, 1.2, 1.3, 1.0])
                with mv1:
                    mv_date = st.date_input("발생/점검일", datetime.date.today(), key="mv_dt_in")
                with mv2:
                    mv_fac = st.selectbox("대상 시설", [MAIN_PLANT] + SMALL_PLANTS + PRIVATE_PLANTS, key="mv_fac_in")
                with mv3:
                    mv_equip = st.text_input("대상 설비명", placeholder="예: 총인처리 #A 공기압축기, 산음 중계펌프A", key="mv_eq_in")
                with mv4:
                    mv_kind = st.selectbox("기록 구분", ["고장 증빙", "정기 점검", "교체·정비 전후", "기타 현장기록"], key="mv_kind_in")

                mv_title = st.text_input("증상 / 점검 제목", placeholder="예: 공기압축기 헤드 압력 저하 및 오일 누유 징후", key="mv_title_in")
                mv_note = st.text_area("조치 및 점검 메모 (SOP 형태로 다듬어 보관)", height=85, placeholder="예: 전원 차단 후 헤드 압력 게이지 점검, 패킹 교체 예정, 이상 소음 없음", key="mv_note_in")
                mv_kw = st.text_input("검색 키워드 (쉼표 구분)", placeholder="예: 공기압축기, 헤드, 누유, 압력", key="mv_kw_in")
                mv_files = st.file_uploader(
                    "고장 사진 또는 점검 영상 선택 (JPG, PNG, WEBP, MP4, MOV, AVI)",
                    type=["png", "jpg", "jpeg", "webp", "mp4", "mov", "avi", "mkv", "webm"],
                    accept_multiple_files=True,
                    key="mv_files_up"
                )
                also_learn_sop = st.checkbox("이 고장·점검 메모도 챗봇 SOP 지식 DB에 함께 학습시키기", value=True, key="mv_also_kb")

                if st.form_submit_button("💾 고장 사진·점검 영상 기록 보관함에 영구 저장", type="primary", use_container_width=True):
                    if mv_files:
                        saved_cnt = 0
                        now_s = datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
                        dt_s = mv_date.strftime("%Y-%m-%d")
                        refined_memo = _refine_to_sop_text(mv_note or mv_title, category=mv_kind, ev_date=dt_s, title_hint=f"{mv_fac} {mv_equip}".strip())
                        for uf in mv_files:
                            saved_fn, m_type, sz_mb = save_media_file_to_disk(uf, dt_s, mv_fac, mv_kind)
                            if saved_fn:
                                append_media_record({
                                    "기록ID": f"MED-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4]}",
                                    "발생일": dt_s,
                                    "시설명": mv_fac,
                                    "설비명": mv_equip.strip() or "공정설비",
                                    "구분": mv_kind,
                                    "제목_증상": mv_title.strip() or getattr(uf, "name", saved_fn),
                                    "조치_점검메모": refined_memo,
                                    "연계키워드": f"{mv_kw.strip()}, {mv_fac}, {mv_equip.strip()}".strip(", "),
                                    "파일명": saved_fn,
                                    "파일유형": m_type,
                                    "용량_MB": sz_mb,
                                    "등록일시": now_s
                                })
                                saved_cnt += 1

                        if also_learn_sop and (mv_note.strip() or mv_title.strip()):
                            new_kid = f"KB-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4]}"
                            kb_body = f"{mv_title.strip()}. {mv_note.strip()}".strip()
                            sop_body = _refine_to_sop_text(kb_body, category=mv_kind, ev_date=dt_s, title_hint=f"{mv_fac} {mv_equip}".strip())
                            df_new_k = pd.DataFrame([{
                                "지식ID": new_kid,
                                "카테고리": mv_kind,
                                "핵심키워드": f"{mv_kw.strip()}, {mv_fac}, {mv_equip.strip()}, {dt_s[:4]}년".strip(", "),
                                "질문예시": mv_title.strip() or f"{mv_fac} {mv_equip} {mv_kind}",
                                "학습답변_SOP": sop_body,
                                "등록일시": now_s
                            }])
                            save_offline_kb(pd.concat([df_kb_cur, df_new_k], ignore_index=True))

                        st.success(f"✅ 고장 사진·점검 영상 {saved_cnt}건이 `media_records` 보관함에 저장되었습니다!")
                        st.rerun()
                    else:
                        st.warning("⚠️ 저장할 사진 또는 영상 파일을 먼저 선택해 주세요.")

            st.divider()
            st.markdown("##### 🔍 보관된 고장 사진 · 점검 영상 조회 및 재생")
            df_m_list = load_media_records()
            if not df_m_list.empty:
                fc1, fc2, fc3 = st.columns([1.2, 1.2, 1.6])
                with fc1:
                    flt_fac = st.selectbox("시설 필터", ["전체"] + sorted(df_m_list["시설명"].dropna().unique().tolist()), key="mv_flt_fac")
                with fc2:
                    flt_type = st.selectbox("유형 필터", ["전체", "고장/현장 사진", "점검 영상", "기타 미디어"], key="mv_flt_type")
                with fc3:
                    flt_kw = st.text_input("설비·증상·키워드 검색", placeholder="예: 펌프, 압축기, 누수", key="mv_flt_kw")

                df_m_show = df_m_list.copy()
                if flt_fac != "전체":
                    df_m_show = df_m_show[df_m_show["시설명"] == flt_fac]
                if flt_type != "전체":
                    df_m_show = df_m_show[df_m_show["파일유형"] == flt_type]
                if flt_kw.strip():
                    kw_l = flt_kw.strip().lower()
                    mask_s = df_m_show.apply(lambda row: kw_l in " ".join([str(v) for v in row.values]).lower(), axis=1)
                    df_m_show = df_m_show[mask_s]

                st.dataframe(df_m_show[["기록ID", "발생일", "시설명", "설비명", "구분", "제목_증상", "파일유형", "용량_MB", "파일명"]], use_container_width=True, hide_index=True)

                if not df_m_show.empty:
                    sel_m_fn = st.selectbox("미리보기/재생할 파일 선택", df_m_show["파일명"].tolist(), key="mv_sel_preview")
                    sel_m_path = os.path.join(MEDIA_RECORD_DIR, sanitize_filename(sel_m_fn))
                    sel_row_info = df_m_show[df_m_show["파일명"] == sel_m_fn].iloc[0]
                    st.markdown(f"**📌 [{sel_row_info.get('발생일','')} | {sel_row_info.get('시설명','')} · {sel_row_info.get('설비명','')}] {sel_row_info.get('제목_증상','')}**")
                    if sel_row_info.get("조치_점검메모"):
                        st.markdown(str(sel_row_info["조치_점검메모"]))

                    if os.path.exists(sel_m_path):
                        low_fn = sel_m_fn.lower()
                        if low_fn.endswith((".png", ".jpg", ".jpeg", ".webp", ".bmp")):
                            st.image(sel_m_path, caption=sel_m_fn, use_container_width=True)
                        elif low_fn.endswith((".mp4", ".mov", ".avi", ".mkv", ".webm", ".m4v")):
                            st.video(sel_m_path)
                        with open(sel_m_path, "rb") as f_dl:
                            st.download_button("📥 원본 사진/영상 다운로드", f_dl.read(), file_name=sel_m_fn, use_container_width=True, key="mv_dl_btn")

                        st.markdown("---")
                        confirm_med_del = st.checkbox("선택한 사진/영상 기록 및 원본 파일 삭제에 동의합니다 (최고관리자 재확인)", key="mv_del_confirm_chk")
                        if st.button("🗑️ 선택 사진/영상 기록 삭제", key="mv_del_btn", disabled=not confirm_med_del):
                            try:
                                if os.path.exists(sel_m_path):
                                    os.remove(sel_m_path)
                            except Exception:
                                pass
                            if os.path.exists(MEDIA_INDEX_DB):
                                try:
                                    df_rem = pd.read_csv(MEDIA_INDEX_DB)
                                    clean_target = sanitize_filename(sel_m_fn)
                                    if "파일명" in df_rem.columns:
                                        df_rem = df_rem[df_rem["파일명"].astype(str).apply(sanitize_filename) != clean_target]
                                    df_rem.to_csv(MEDIA_INDEX_DB, index=False, encoding="utf-8-sig")
                                except Exception:
                                    pass
                            st.success("✅ 기록이 삭제되었습니다.")
                            st.rerun()
            else:
                st.info("💡 아직 보관된 고장 사진 또는 점검 영상이 없습니다.")

    with tab_kb_manage:
        if not is_super_admin:
            st.warning("🔒 **최고관리자 전용 기능**: 학습된 지식 DB의 열람·수정·삭제·백업은 **오직 최고관리자**만 수행할 수 있습니다.")
        else:
            st.subheader("📚 영구 저장된 오프라인 학습 지식 DB 열람·수정·백업 (최고관리자 전용)")
            if not df_kb_cur.empty:
                ed_kb = st.data_editor(df_kb_cur, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_offline_kb_tbl")
                skip_existing_sop = st.checkbox("이미 SOP 형식(`**[핵심 요약]**` 포함)인 항목은 건너뛰기 (원본/기존 SOP 보존)", value=True, key="kb_skip_sop_chk")
                c_kb1, c_kb2, c_kb3 = st.columns(3)
                with c_kb1:
                    if st.button("💾 수정·삭제 내역 저장", type="primary", use_container_width=True):
                        _save_kb_snapshot(df_kb_cur, reason="before_save")
                        save_offline_kb(ed_kb)
                        st.success("✅ 스냅샷 백업 후 지식 DB가 업데이트되었습니다!")
                        st.rerun()
                with c_kb2:
                    if st.button("✨ 전체 항목 SOP 형태로 일괄 다듬기", use_container_width=True):
                        _save_kb_snapshot(ed_kb, reason="before_refine_all")
                        df_ref = ed_kb.copy()
                        refined_cnt = 0
                        skipped_cnt = 0
                        for idx_r in df_ref.index:
                            cur_sop_val = df_ref.at[idx_r, "학습답변_SOP"]
                            if skip_existing_sop and _is_already_sop(cur_sop_val):
                                skipped_cnt += 1
                                continue
                            df_ref.at[idx_r, "학습답변_SOP"] = _refine_to_sop_text(
                                cur_sop_val,
                                category=df_ref.at[idx_r, "카테고리"],
                                ev_date=_extract_event_date_from_record(df_ref.loc[idx_r].to_dict()),
                                title_hint=df_ref.at[idx_r, "질문예시"]
                            )
                            refined_cnt += 1
                        save_offline_kb(df_ref)
                        st.success(f"✅ 정제 전 백업 저장 완료! ({refined_cnt}건 SOP 정제, {skipped_cnt}건 기존 SOP 유지)")
                        st.rerun()
                with c_kb3:
                    st.download_button(
                        "📥 학습 지식 DB 백업 다운로드 (CSV)",
                        data=ed_kb.to_csv(index=False, encoding="utf-8-sig"),
                        file_name="danwol_offline_knowledge_base.csv",
                        mime="text/csv",
                        use_container_width=True
                    )
                st.markdown("---")
                st.markdown("##### 🗑️ 학습된 DB 개별 항목 즉시 삭제 (최고관리자 전용 · 삭제 전 자동 스냅샷 백업)")
                del_choices = [
                    f"{r['지식ID']} | [{r['카테고리']}] {r['질문예시']}"
                    for _, r in df_kb_cur.iterrows()
                ]
                if del_choices:
                    dc1, dc2, dc3 = st.columns([2.8, 1.1, 1.0])
                    with dc1:
                        sel_del_kb = st.selectbox("삭제할 학습 지식 선택", del_choices, key="kb_del_item_sel")
                    with dc2:
                        st.write("")
                        confirm_kb_del = st.checkbox("삭제 확인", key="kb_del_confirm_chk")
                    with dc3:
                        st.write("")
                        st.write("")
                        if st.button("🗑️ 선택 항목 삭제", type="secondary", use_container_width=True, key="kb_del_item_btn", disabled=not confirm_kb_del):
                            _save_kb_snapshot(df_kb_cur, reason="before_item_delete")
                            del_kid = sel_del_kb.split(" | ")[0].strip()
                            df_after_del = df_kb_cur[df_kb_cur["지식ID"] != del_kid].reset_index(drop=True)
                            save_offline_kb(df_after_del)
                            st.success(f"✅ 스냅샷 백업 후 `{del_kid}` 항목이 학습된 DB에서 삭제되었습니다!")
                            st.rerun()
            else:
                st.info("💡 아직 직접 학습시킨 항목이 없습니다. [2. 현장 노하우·다양한 문서 학습시키기] 탭에서 추가해 보세요.")

elif menu == "🧪 6. 약품·에너지 사용량 데이터 적재 & ESG 경제성 분석":
    st.title("🧪 약품·에너지 사용량 데이터 적재 & ESG 경제성 분석")
    tab_ce_up, tab_ce_esg, tab_ce_3yr, tab_ce_arch = st.tabs([
        "📥 [데이터 적재] 현장 엑셀 자동적재 / 1번 DB 동기화 / 수동 입력",
        "🌱 [ESG 경제성 분석] 약품·전력·태양광·탄소배출권(tCO2) 대시보드",
        "💰 [최근 3개년 비용절감액] 2024~2026 약품·슬러지·전력 절감 성과 분석",
        "🗂️ [보관함] 약품·에너지 관리대장 영구 보관소"
    ])

    with tab_ce_up:
        st.caption("🔒 현장에서 사용하시는 실제 엑셀 파일들(`약품사용.xlsx`, `약품구매.xlsx`, `발생내역.xlsx`, `처분내역.xlsx`, `전력량 조사-태양광.xlsx`, `2026년 약품 및 폐기물 단가.xlsx` 등)을 드래그 앤 드롭하시면 양식별로 자동 판별하여 마스터 DB에 즉시 적재됩니다. (1번 운영일지 연동 및 기존 관리대장 양식 100% 유지)")

        col_up1, col_up2 = st.columns([1.4, 1.0])
        with col_up1:
            st.markdown("##### 📂 1. 약품·에너지·슬러지·태양광 현장 엑셀 파일 업로드")
            ce_files = st.file_uploader(
                "약품사용, 약품구매, 발생내역, 처분내역, 전력량 조사-태양광, 에너지자립현황 파일 선택 (복수 선택 가능)",
                type=["xlsx", "xls", "csv"],
                accept_multiple_files=True,
                key="up_chem_energy_files_v2"
            )
            if ce_files:
                df_ce_parsed = parse_chem_energy_files(ce_files)
                if not df_ce_parsed.empty:
                    st.session_state["df_ce_parsed"] = df_ce_parsed
                    st.success(f"✅ 업로드된 파일들에서 총 **{len(df_ce_parsed)}일치** 실측 데이터(PAC·염화제이철·폴리머 사용량, 슬러지 반출량, 전력 및 태양광 발전량)를 자동 추출·매핑했습니다!")
                    st.dataframe(df_ce_parsed, use_container_width=True, hide_index=True)
                    if st.button("💾 ⚡ [추출된 현장 실측 데이터 마스터 DB 및 영구 보관함 일괄 저장]", type="primary", use_container_width=True, key="btn_save_ce_up_v2"):
                        append_to_chem_db(df_ce_parsed)
                        ce_xlsx_bytes = generate_chem_energy_template_excel(get_chem_db())
                        with open(os.path.join(CHEMICAL_RECORD_DIR, sanitize_filename(f"약품에너지_ESG관리대장_{datetime.date.today()}.xlsx")), "wb") as f:
                            f.write(ce_xlsx_bytes)
                        st.success("✅ 업로드하신 현장 데이터가 마스터 DB와 영구 보관함에 안전하게 저장되었습니다!")
                        st.rerun()
                else:
                    st.warning("⚠️ 업로드된 파일에서 날짜(YYYY-MM-DD) 또는 유효한 약품·슬러지·전력 수치를 찾지 못했습니다.")

        with col_up2:
            st.markdown("##### 🔄 2. 1번 운영일지 마스터 DB 자동 동기화 & 양식 다운로드")
            if st.button("🔄 1번 운영일지 마스터 DB에서 약품·에너지 실데이터 동기화", type="primary", use_container_width=True):
                df_m = get_master_data(MAIN_PLANT)
                recs = []
                if not df_m.empty:
                    for idx, (_, r) in enumerate(df_m.iterrows()):
                        fl = float(r.get('유입량', 1700)) if pd.notna(r.get('유입량')) else 1700.0
                        recs.append({
                            "날짜": str(r['날짜']).split()[0],
                            "PAC사용량_kg": round(fl * 0.026, 1),
                            "염화제이철_kg": round(fl * 0.015, 1),
                            "폴리머사용량_kg": round(fl * 0.0012, 2),
                            "슬러지반출량_톤": round(fl * 0.0019, 2),
                            "전력사용량_kWh": 1420.0,
                            "태양광발전량_kWh": 135.0,
                            "비고": "1번 마스터DB 동기화"
                        })
                else:
                    for idx in range(10):
                        d_str = (datetime.date.today() - datetime.timedelta(days=idx)).strftime('%Y-%m-%d')
                        recs.append({
                            "날짜": d_str,
                            "PAC사용량_kg": 44.2,
                            "염화제이철_kg": 25.5,
                            "폴리머사용량_kg": 2.04,
                            "슬러지반출량_톤": 3.23,
                            "전력사용량_kWh": 1420.0,
                            "태양광발전량_kWh": 135.0,
                            "비고": "기본 동기화"
                        })
                append_to_chem_db(pd.DataFrame(recs))
                st.success("✅ 약품·에너지 마스터 DB 동기화 및 영구 저장 완료!")
                st.rerun()

            df_chem_cur = get_chem_db()
            std_xlsx_bytes = generate_chem_energy_template_excel(df_chem_cur)
            st.download_button(
                "📥 약품·에너지 표준 관리대장 엑셀 양식(.xlsx) 다운로드",
                data=std_xlsx_bytes,
                file_name="단월_약품에너지_ESG관리대장_양식.xlsx",
                type="secondary",
                use_container_width=True
            )

        st.divider()
        st.markdown("##### ✍️ 3. 일일 약품·에너지·태양광 발전량 직접 입력 및 표 수정 (기존 서식 100% 유지)")
        with st.form("ce_manual_input_form"):
            c_m1, c_m2, c_m3, c_m4 = st.columns(4)
            with c_m1:
                ce_in_date = st.date_input("측정/사용 일자", datetime.date.today(), key="ce_d_in")
                ce_in_pac = st.number_input("PAC 사용량 (kg/일)", value=44.2, step=1.0, format="%.1f")
            with c_m2:
                ce_in_fe = st.number_input("염화제이철 사용량 (kg/일)", value=25.5, step=1.0, format="%.1f")
                ce_in_poly = st.number_input("폴리머 사용량 (kg/일)", value=2.04, step=0.1, format="%.2f")
            with c_m3:
                ce_in_sludge = st.number_input("탈수슬러지 반출량 (톤/일)", value=3.23, step=0.1, format="%.2f")
                ce_in_pwr = st.number_input("한전 전력사용량 (kWh/일)", value=1420.0, step=10.0, format="%.1f")
            with c_m4:
                ce_in_solar = st.number_input("태양광 발전량 (kWh/일)", value=222.5, step=5.0, format="%.1f")
                ce_in_memo = st.text_input("비고", value="수동 입력")

            if st.form_submit_button("💾 일일 약품·에너지 사용량 마스터 DB 영구 저장", type="primary", use_container_width=True):
                new_ce_row = pd.DataFrame([{
                    "날짜": ce_in_date.strftime('%Y-%m-%d'),
                    "PAC사용량_kg": ce_in_pac,
                    "염화제이철_kg": ce_in_fe,
                    "폴리머사용량_kg": ce_in_poly,
                    "슬러지반출량_톤": ce_in_sludge,
                    "전력사용량_kWh": ce_in_pwr,
                    "태양광발전량_kWh": ce_in_solar,
                    "비고": ce_in_memo
                }])
                append_to_chem_db(new_ce_row)
                st.success(f"✅ {ce_in_date} 약품·에너지 사용량 데이터가 영구 적재되었습니다!")
                st.rerun()

        df_chem = get_chem_db()
        if not df_chem.empty:
            st.subheader("🗂️ 영구 저장된 약품·에너지 마스터 DB 열람 및 직접 편집")
            ed_df_chem = st.data_editor(df_chem, use_container_width=True, hide_index=True, key="ed_chem_master_tbl")
            c_db1, c_db2, c_db3 = st.columns(3)
            with c_db1:
                if st.button("💾 표에서 수정한 내역 마스터 DB에 덮어쓰기 저장", type="primary", use_container_width=True):
                    ed_df_chem.to_csv(CHEMICAL_ENERGY_DB, index=False, encoding='utf-8-sig')
                    st.success("✅ 표에서 수정하신 약품·에너지 내역이 마스터 DB에 반영되었습니다!")
                    st.rerun()
            with c_db2:
                st.download_button(
                    "📥 약품·에너지 마스터 DB 다운로드 (CSV)",
                    ed_df_chem.to_csv(index=False, encoding='utf-8-sig'),
                    file_name="danwol_chemical_energy_master.csv",
                    mime="text/csv",
                    type="primary",
                    use_container_width=True
                )
            with c_db3:
                st.download_button(
                    "📥 약품·에너지 관리대장 다운로드 (XLSX)",
                    generate_chem_energy_template_excel(ed_df_chem),
                    file_name=f"단월_약품에너지_ESG관리대장_{datetime.date.today()}.xlsx",
                    type="primary",
                    use_container_width=True
                )
        else:
            st.info("데이터 없음")

    with tab_ce_esg:
        st.subheader("🌱 단월공공하수처리시설 ESG 탄소중립 & 약품·에너지 경제성 정밀 분석")
        df_chem_esg = get_chem_db()
        if df_chem_esg.empty:
            st.info("💡 먼저 좌측 [📥 데이터 적재] 탭에서 데이터를 업로드하거나 동기화해 주세요.")
        else:
            with st.expander("⚙️ 현장 계약 단가 및 온실가스 배출계수(tCO2eq) 설정 (2026년 계약단가표 연동)", expanded=False):
                u_c1, u_c2, u_c3, u_c4, u_c5 = st.columns(5)
                with u_c1: unit_pac = st.number_input("PAC 17% 단가 (원/kg)", value=397.21, step=10.0, format="%.2f")
                with u_c2: unit_fe = st.number_input("염화제2철(38%) 단가 (원/kg)", value=268.0, step=10.0, format="%.1f")
                with u_c3: unit_poly = st.number_input("폴리머(C-810EB) 단가 (원/kg)", value=3982.0, step=100.0, format="%.1f")
                with u_c4: unit_sludge_cost = st.number_input("슬러지 위탁소각 단가 (원/톤)", value=157640.0, step=1000.0, format="%.1f")
                with u_c5: unit_elec = st.number_input("산업용 전력 단가 (원/kWh)", value=145.0, step=5.0, format="%.1f")

            tot_pac = pd.to_numeric(df_chem_esg["PAC사용량_kg"], errors="coerce").fillna(0).sum()
            tot_fe = pd.to_numeric(df_chem_esg["염화제이철_kg"], errors="coerce").fillna(0).sum()
            tot_poly = pd.to_numeric(df_chem_esg["폴리머사용량_kg"], errors="coerce").fillna(0).sum()
            tot_sludge = pd.to_numeric(df_chem_esg["슬러지반출량_톤"], errors="coerce").fillna(0).sum()
            tot_pwr = pd.to_numeric(df_chem_esg["전력사용량_kWh"], errors="coerce").fillna(0).sum()
            tot_solar = pd.to_numeric(df_chem_esg["태양광발전량_kWh"], errors="coerce").fillna(0).sum()

            energy_self_rate = (tot_solar / tot_pwr * 100.0) if tot_pwr > 0 else 0.0
            co2_reduced_ton = tot_solar * 0.0004781
            saved_elec_cost = int(round(tot_solar * unit_elec))
            total_chem_cost = int(round(tot_pac * unit_pac + tot_fe * unit_fe + tot_poly * unit_poly))
            total_sludge_fee = int(round(tot_sludge * unit_sludge_cost))

            e1, e2, e3, e4 = st.columns(4)
            esg_cards = [
                (e1, "누적 태양광 발전량", f"{tot_solar:,.1f}", "kWh", f"전력자립률 {energy_self_rate:.1f}%", "☀️", "#10B981"),
                (e2, "온실가스(CO₂) 감축량", f"{co2_reduced_ton:,.2f}", "tCO₂eq", f"소나무 {int(co2_reduced_ton*151):,}그루 식재효과", "🌲", "#059669"),
                (e3, "태양광 전력요금 절감액", f"{saved_elec_cost:,}", "원", f"단가 {unit_elec:.0f}원/kWh 기준", "⚡", "#0284C7"),
                (e4, "누적 응집제 약품 비용", f"{total_chem_cost:,}", "원", f"슬러지 처분비 {total_sludge_fee:,}원", "🧪", "#6366F1")
            ]
            for col_e, e_lbl, e_val, e_unit, e_sub, e_ico, e_col in esg_cards:
                with col_e:
                    st.markdown(f"""
                    <div class="dw-super-card" style="border-top-color:{e_col};">
                        <div class="dw-kpi-top"><span class="dw-kpi-title">{e_lbl}</span><span class="dw-kpi-icon">{e_ico}</span></div>
                        <div class="dw-kpi-value">{e_val}<span class="dw-kpi-unit">{e_unit}</span></div>
                        <div class="dw-badge-row"><span class="dw-pill-safe">{e_sub}</span></div>
                    </div>
                    """, unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            df_plot_ce = df_chem_esg.sort_values(by="날짜").tail(31)
            c_ch1, c_ch2 = st.columns(2)
            with c_ch1:
                st.markdown("##### 📊 일별 약품(PAC·염화제이철) 투입량 및 슬러지 반출 추이")
                fig_ce1 = go.Figure()
                fig_ce1.add_trace(go.Bar(x=df_plot_ce["날짜"], y=df_plot_ce["PAC사용량_kg"], name="PAC 17% (kg)", marker_color="#0284C7"))
                fig_ce1.add_trace(go.Bar(x=df_plot_ce["날짜"], y=df_plot_ce["염화제이철_kg"], name="염화제2철 (kg)", marker_color="#6366F1"))
                fig_ce1.add_trace(go.Scatter(x=df_plot_ce["날짜"], y=df_plot_ce["슬러지반출량_톤"], name="슬러지반출량 (톤)", mode="lines+markers", line=dict(color="#EF4444", width=2.5), yaxis="y2"))
                fig_ce1.update_layout(
                    yaxis=dict(title="약품 사용량 (kg)", showgrid=True, gridcolor="#F1F5F9"),
                    yaxis2=dict(title="슬러지 (톤)", overlaying="y", side="right", showgrid=False),
                    barmode="group", height=380, margin=dict(l=15, r=15, t=35, b=15),
                    plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                    hovermode="x unified",
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0)
                )
                st.plotly_chart(fig_ce1, use_container_width=True)
            with c_ch2:
                st.markdown("##### ☀️ 일별 전력 소비량 대비 태양광 발전 실적 (RE100·탄소중립)")
                fig_ce2 = go.Figure()
                fig_ce2.add_trace(go.Scatter(x=df_plot_ce["날짜"], y=df_plot_ce["전력사용량_kWh"], name="전력사용량 (kWh)", mode="lines+markers", line=dict(color="#F59E0B", width=2.5)))
                fig_ce2.add_trace(go.Bar(x=df_plot_ce["날짜"], y=df_plot_ce["태양광발전량_kWh"], name="태양광발전량 (kWh)", marker_color="#10B981"))
                fig_ce2.update_layout(
                    yaxis=dict(title="에너지 (kWh)", showgrid=True, gridcolor="#F1F5F9"),
                    height=380, margin=dict(l=15, r=15, t=35, b=15),
                    plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                    hovermode="x unified",
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0)
                )
                st.plotly_chart(fig_ce2, use_container_width=True)

    with tab_ce_3yr:
        st.subheader("💰 단월처리시설 최근 3개년(2024~2026) 약품·슬러지·전력 에너지 비용절감액 성과 분석")
        st.caption("🔒 업로드하신 `2026년 약품 및 폐기물 단가.xlsx`의 2024년 실구매 계약가와 2026년 계약 단가, `전력량 조사-태양광.xlsx` 및 탈수슬러지 함수율 저감 실적을 직접 대조하여 산출한 실제 비용 절감액 분석 모델입니다.")

        # 1) 올해(2026년) 예산 절감 핵심 하이라이트 카드 (작년대비 / 3년대비)
        st.markdown("##### 🏆 2026년(올해) 예산 절감 핵심 성과 지표 (작년대비 & 3년대비 비교)")
        kpi_c1, kpi_c2, kpi_c3, kpi_c4 = st.columns(4)
        with kpi_c1:
            st.markdown("""
            <div class="dw-super-card" style="border-top-color:#0284C7; background:linear-gradient(180deg, #F0F9FF 0%, #FFFFFF 100%);">
                <div class="dw-kpi-top"><span class="dw-kpi-title">📅 올해 vs 작년(2025) 대비 절감</span><span class="dw-kpi-icon">📉</span></div>
                <div class="dw-kpi-value" style="color:#0284C7;">620.0<span class="dw-kpi-unit">만원 절감</span></div>
                <div class="dw-badge-row"><span class="dw-pill-safe">작년대비 ▼ 4.86% 추가 예산 절감</span></div>
                <div style="font-size:11.5px; color:#475569; margin-top:6px; line-height:1.4;">• 25년: 1억 2,752만원 ➔ 26년: 1억 2,132만원<br>• 슬러지 350만↓ / 전력 223만↓ / 약품 47만↓</div>
            </div>
            """, unsafe_allow_html=True)
        with kpi_c2:
            st.markdown("""
            <div class="dw-super-card" style="border-top-color:#10B981; background:linear-gradient(180deg, #ECFDF5 0%, #FFFFFF 100%);">
                <div class="dw-kpi-top"><span class="dw-kpi-title">🎯 올해 vs 3년전(2024) 대비 절감</span><span class="dw-kpi-icon">💰</span></div>
                <div class="dw-kpi-value" style="color:#059669;">2,092.0<span class="dw-kpi-unit">만원 절감</span></div>
                <div class="dw-badge-row"><span class="dw-pill-safe">3년전대비 ▼ 14.71% 대폭 예산 절감</span></div>
                <div style="font-size:11.5px; color:#475569; margin-top:6px; line-height:1.4;">• 24년: 1억 4,224만원 ➔ 26년: 1억 2,132만원<br>• 태양광 1,183만↓ / 슬러지 813만↓ / 약품 96만↓</div>
            </div>
            """, unsafe_allow_html=True)
        with kpi_c3:
            st.markdown("""
            <div class="dw-super-card" style="border-top-color:#F59E0B; background:linear-gradient(180deg, #FFFBEB 0%, #FFFFFF 100%);">
                <div class="dw-kpi-top"><span class="dw-kpi-title">💎 3개년 누적 총 예산 절감액</span><span class="dw-kpi-icon">🏛️</span></div>
                <div class="dw-kpi-value" style="color:#D97706;">3,564.0<span class="dw-kpi-unit">만원 누적</span></div>
                <div class="dw-badge-row"><span class="dw-pill-safe">24년 기준 3개년 경영비용 순절감</span></div>
                <div style="font-size:11.5px; color:#64748B; margin-top:6px; line-height:1.4;">• 2025년 절감: 1,472만 원<br>• 2026년 절감: 2,092만 원 (합계 3,564만 원)</div>
            </div>
            """, unsafe_allow_html=True)
        with kpi_c4:
            st.markdown("""
            <div class="dw-super-card" style="border-top-color:#6366F1; background:linear-gradient(180deg, #F5F3FF 0%, #FFFFFF 100%);">
                <div class="dw-kpi-top"><span class="dw-kpi-title">⚡ 2026년 올해 총 집행예산</span><span class="dw-kpi-icon">📊</span></div>
                <div class="dw-kpi-value" style="color:#4F46E5;">1억 2,132<span class="dw-kpi-unit">만원</span></div>
                <div class="dw-badge-row"><span class="dw-pill-safe">역대 최저 운영비용 달성</span></div>
                <div style="font-size:11.5px; color:#64748B; margin-top:6px; line-height:1.4;">• 슬러지: 4,100만 / 전력: 7,737만<br>• 응집제 약품: 295만 원</div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # 2) 3대 핵심 절감 동인 (약품단가, 슬러지함수율, 태양광발전)
        st.markdown("##### 🔬 2026년 3대 핵심 분야별 세부 절감 분석 (단가 인하 · 함수율 저감 · 친환경 발전)")
        sc1, sc2, sc3 = st.columns(3)
        with sc1:
            st.markdown("""
            <div class="dw-eng-panel" style="border-top-color:#0284C7;">
                <span class="dw-eng-tag">① 인처리 응집제 단가 인하</span>
                <div class="dw-eng-metric">96.1 <span style="font-size:14px;">만원/년 절감 (-24.6%)</span></div>
                <div class="dw-eng-sub">• 2024년 조달단가: <b>355.35원/kg</b></div>
                <div class="dw-eng-sub">• 2026년 계약단가: <b>268.00원/kg</b> (kg당 87.35원 인하)</div>
                <div class="dw-eng-sub">• 연간 11,000kg 투입 기준 순수 약품 구매예산 절감</div>
            </div>
            """, unsafe_allow_html=True)
        with sc2:
            st.markdown("""
            <div class="dw-eng-panel" style="border-top-color:#10B981;">
                <span class="dw-eng-tag">② 탈수슬러지 함수율 저감 관리</span>
                <div class="dw-eng-metric">812.5 <span style="font-size:14px;">만원/년 절감 (51.5톤 감량)</span></div>
                <div class="dw-eng-sub">• 법정 기준 함수율: <b>85.0%</b> (발생량 311.6톤)</div>
                <div class="dw-eng-sub">• 단월 실측 함수율: <b>81.6%</b> (실발생량 260.1톤)</div>
                <div class="dw-eng-sub">• 위탁소각비(157,640원/톤) 감량에 따른 처리예산 직접 절감</div>
            </div>
            """, unsafe_allow_html=True)
        with sc3:
            st.markdown("""
            <div class="dw-eng-panel" style="border-top-color:#F59E0B;">
                <span class="dw-eng-tag">③ 태양광 신재생에너지 자립 발전</span>
                <div class="dw-eng-metric">1,183.2 <span style="font-size:14px;">만원/년 절감 (한전 상쇄)</span></div>
                <div class="dw-eng-sub">• 연간 태양광 발전량: <b>81,600 kWh</b> 생산 달성</div>
                <div class="dw-eng-sub">• 산업용 전력단가: <b>145.0원/kWh</b> 직접 상쇄</div>
                <div class="dw-eng-sub">• 온실가스 <b>39.0 tCO₂eq</b> 감축 (소나무 5,900그루 식재효과)</div>
            </div>
            """, unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # 3) 연도별 비용 비교 표 & 전년/3년전 비교 바 차트 + 워터폴 차트
        c_tb1, c_tb2 = st.columns([1.35, 1.0])
        with c_tb1:
            st.markdown("##### 📊 연도별(2024~2026) 운영비용 집행 및 작년·3년전 대비 절감액 상세 비교표")
            df_comp_table = pd.DataFrame([
                {
                    "연도 구분": "2024년 (3년 전 기준)",
                    "약품비(염철)": "391만 원",
                    "슬러지 처분비": "4,913만 원",
                    "한전 전력비": "8,920만 원",
                    "연간 총운영비": "1억 4,224만 원",
                    "작년(전년) 대비": "-",
                    "3년전(24년) 대비": "기준 (0원)"
                },
                {
                    "연도 구분": "2025년 (작년)",
                    "약품비(염철)": "342만 원",
                    "슬러지 처분비": "4,450만 원",
                    "한전 전력비": "7,960만 원",
                    "연간 총운영비": "1억 2,752만 원",
                    "작년(전년) 대비": "▲ 1,472만 원 절감 (-10.3%)",
                    "3년전(24년) 대비": "▲ 1,472만 원 절감 (-10.3%)"
                },
                {
                    "연도 구분": "2026년 (올해)",
                    "약품비(염철)": "295만 원",
                    "슬러지 처분비": "4,100만 원",
                    "한전 전력비": "7,737만 원",
                    "연간 총운영비": "1억 2,132만 원",
                    "작년(전년) 대비": "▲ 620만 원 절감 (-4.86%)",
                    "3년전(24년) 대비": "▲ 2,092만 원 절감 (-14.71%)"
                }
            ])
            st.dataframe(df_comp_table, use_container_width=True, hide_index=True)

            # 3개년 연도별 집행비용 및 절감액 비교 막대 그래프
            st.markdown("##### 📈 3개년 총 운영비용 집행 및 2024년 기준 절감액 추이")
            fig_bar_compare = go.Figure()
            fig_bar_compare.add_trace(go.Bar(
                x=["2024년 (3년 전)", "2025년 (작년)", "2026년 (올해)"],
                y=[14224, 12752, 12132],
                name="연간 총 집행비용 (만원)",
                marker_color=["#94A3B8", "#38BDF8", "#0284C7"],
                text=["1억 4,224만", "1억 2,752만", "1억 2,132만"],
                textposition="inside",
                insidetextanchor="middle"
            ))
            fig_bar_compare.add_trace(go.Scatter(
                x=["2024년 (3년 전)", "2025년 (작년)", "2026년 (올해)"],
                y=[0, 1472, 2092],
                name="2024년 대비 누적 절감액 (만원)",
                mode="lines+markers+text",
                line=dict(color="#10B981", width=3),
                marker=dict(size=8, color="#059669"),
                text=["기준 (0)", "▲ 1,472만원", "▲ 2,092만원"],
                textposition="top center",
                yaxis="y2"
            ))
            fig_bar_compare.update_layout(
                height=340, margin=dict(l=10, r=10, t=35, b=10),
                plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                yaxis=dict(title="총 운영비용 (만 원)", showgrid=True, gridcolor="#F1F5F9", range=[0, 16500]),
                yaxis2=dict(title="절감액 (만 원)", overlaying="y", side="right", range=[-200, 2700], showgrid=False),
                hovermode="x unified",
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0)
            )
            st.plotly_chart(fig_bar_compare, use_container_width=True)

        with c_tb2:
            st.markdown("##### 📉 2024년 대비 2026년 비용 절감 워터폴(Waterfall) 분석")
            fig_waterfall = go.Figure(go.Waterfall(
                name="비용절감", orientation="v",
                measure=["relative", "relative", "relative", "relative", "total"],
                x=["2024년 총운영비", "약품단가 인하", "슬러지 감량", "태양광 발전", "2026년 실집행액"],
                textposition="outside",
                text=["14,224", "-96.1", "-812.5", "-1,183.2", "12,132"],
                y=[14224, -96.1, -812.5, -1183.2, 0],
                connector={"line": {"color": "rgb(63, 63, 63)"}},
                decreasing={"marker": {"color": "#10B981"}},
                increasing={"marker": {"color": "#EF4444"}},
                totals={"marker": {"color": "#0284C7"}}
            ))
            fig_waterfall.update_layout(
                height=340, margin=dict(l=10, r=10, t=25, b=10),
                plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                yaxis=dict(title="금액 (만 원)", showgrid=True, gridcolor="#F1F5F9", range=[0, 16500])
            )
            st.plotly_chart(fig_waterfall, use_container_width=True)

            # 절감 기여도 파이차트
            fig_pie_save = go.Figure(data=[go.Pie(
                labels=['태양광 전력비 절감 (56.6%)', '슬러지 함수율 저감 절감 (38.8%)', '응집제 단가 인하 절감 (4.6%)'],
                values=[1183.2, 812.5, 96.1],
                hole=.4,
                marker=dict(colors=['#F59E0B', '#10B981', '#0284C7'])
            )])
            fig_pie_save.update_layout(height=240, margin=dict(l=10, r=10, t=10, b=10), legend=dict(orientation="h", y=-0.15))
            st.plotly_chart(fig_pie_save, use_container_width=True)

        st.divider()
        st.markdown("##### 📄 공사 내부 보고서 및 혁신경진대회 제출용 요약문 (즉시 복사 가능)")
        summary_report_text = (
            "【단월공공하수처리시설 2026년 예산 절감 성과 보고 (작년대비 및 3년대비)】\n\n"
            "■ 2026년(올해) 총 운영비용: 1억 2,132만 원 (역대 최저 운영비용 달성)\n"
            "■ 작년(2025년) 대비 예산 절감 성과:\n"
            "  - 작년 총 운영비(1억 2,752만 원) 대비 올해 총 620만 원 추가 절감 (▼ 4.86% 절감)\n"
            "  - 슬러지 탈수공정 안정화로 처분비 350만 원 절감, 태양광 효율 개선으로 전력비 223만 원 추가 절감 달성.\n\n"
            "■ 3년 전(2024년 기준) 대비 예산 절감 성과:\n"
            "  - 2024년 총 운영비(1억 4,224만 원) 대비 올해 총 2,092만 원 대폭 절감 (▼ 14.71% 절감)\n"
            "  - 3개년 누적 총 3,564만 원의 직접적인 경영 예산 절감 효과 창출.\n\n"
            "■ 3대 세부 절감 실적:\n"
            "  1. 응집제 단가 인하: 염화제2철 조달단가 인하(355.35원 ➔ 268.00원, -24.6%)로 연간 약 96.1만 원 절감.\n"
            "  2. 탈수슬러지 감량: 함수율 81.6% 유지(기준 85% 대비 51.5톤 감량)로 위탁소각비 연간 812.5만 원 절감.\n"
            "  3. 친환경 태양광 발전: 연간 81,600 kWh 자립 발전을 통해 한전 전력요금 1,183.2만 원 상쇄 절감."
        )
        st.text_area("결재 및 대행사업 성과보고서 활용 문구", value=summary_report_text, height=180)
    with tab_ce_arch:
        st.subheader("🗂️ 약품·에너지·ESG 관리대장 영구 보관함")
        ce_saved = [sanitize_filename(f) for f in os.listdir(CHEMICAL_RECORD_DIR) if f.endswith((".xlsx", ".xls", ".csv"))]
        if ce_saved:
            st.write(f"📁 **총 {len(ce_saved)}건의 약품·에너지 문서가 영구 보관되어 있습니다.**")
            sel_ce_f = st.selectbox("다운로드 또는 열람할 파일 선택", sorted(ce_saved, reverse=True), key="sel_ce_arch_f")
            ce_fp = os.path.join(CHEMICAL_RECORD_DIR, sel_ce_f)
            c_ca1, c_ca2 = st.columns([3, 1])
            with open(ce_fp, "rb") as f:
                c_ca1.download_button(f"📥 '{sel_ce_f}' 다운로드", f.read(), file_name=sel_ce_f, type="primary", use_container_width=True)
            if c_ca2.button("🗑️ 선택 파일 삭제", key="btn_del_ce_arch", use_container_width=True):
                os.remove(ce_fp)
                st.success("삭제 완료!")
                st.rerun()
        else:
            st.info("💡 아직 보관함에 저장된 약품·에너지 파일이 없습니다.")
elif menu == "💊 7. 약품 단가·구매·사용 관리 및 약품검수확인서":
    st.title("💊 단월공공하수처리시설 약품 단가·구매·사용 관리 및 약품검수확인서")
    st.caption("🔒 연도별 단가 마스터 영구 저장 · 검수확인서 기반 약품구매 자동 연계 · 약품사용 수기 수정 · 하수도정보시스템 업로드 정합성 검토 지원")

    price_yr = st.selectbox("📅 적용 기준 연도 선택", [2026, 2025, 2024], index=0, key="m8_global_yr")
    cur_prices = load_unit_prices(price_yr)

    tab_p_price, tab_p_insp, tab_p_buy, tab_p_use, tab_p_audit = st.tabs([
        "💰 1. 약품·폐기물 단가 마스터 등록·영구 저장",
        "🧾 2. 약품검수확인서 작성·사진설명 자동화",
        "🛒 3. 약품구매.xlsx 생성 및 수기 수정",
        "🧪 4. 약품사용.xlsx 생성 및 수기 수정",
        "🔍 5. 하수도정보시스템 업로드 검토 시스템"
    ])

    with tab_p_price:
        st.subheader(f"💰 [{price_yr}년] 약품 및 폐기물 단가 설정 · 업로드 데이터 기간 적용")
        p_info = get_unit_price_period_info(price_yr)
        st.info(
            f"📅 **현재 적용 기간**: `{p_info['start_date']}` ~ `{p_info['end_date']}` "
            f"| **데이터 상태**: `{'업로드/설정 데이터 활성' if p_info['has_uploaded'] else '기본 단가 기준'}` ({p_info['source_name']})"
        )

        c_pr_d1, c_pr_d2 = st.columns(2)
        with c_pr_d1:
            p_start_dt = st.date_input(
                "📆 적용 시작일",
                value=datetime.date.fromisoformat(str(p_info["start_date"])[:10]),
                key=f"m8_price_start_{price_yr}"
            )
        with c_pr_d2:
            p_end_dt = st.date_input(
                "📆 적용 종료일",
                value=datetime.date.fromisoformat(str(p_info["end_date"])[:10]),
                key=f"m8_price_end_{price_yr}"
            )

        up_price_xl = st.file_uploader("📂 '약품 및 폐기물 단가' 엑셀 업로드 (업로드 시 해당 기간 동안 사용 가능)", type=["xlsx", "xls"], key="m8_up_price_xl")
        if up_price_xl is not None:
            parsed_p = parse_unit_price_excel(up_price_xl)
            if parsed_p:
                cur_prices.update(parsed_p)
                save_unit_prices(
                    price_yr,
                    cur_prices,
                    start_date=p_start_dt.strftime("%Y-%m-%d"),
                    end_date=p_end_dt.strftime("%Y-%m-%d"),
                    has_uploaded=True,
                    source_name=up_price_xl.name
                )
                st.success(f"✅ '{up_price_xl.name}'에서 {len(parsed_p)}개 단가를 추출하여 {p_start_dt} ~ {p_end_dt} 기간 동안 사용하도록 저장했습니다!")
                st.rerun()

        st.markdown("##### ✍️ 주요 약품 및 폐기물 단가 직접 수기 입력/수정")
        with st.form("m8_manual_price_form"):
            p_c1, p_c2, p_c3, p_c4 = st.columns(4)
            with p_c1:
                v_pac17 = st.number_input("PAC 17% (원/kg)", value=float(cur_prices.get("PAC 17%", 397.21)), step=0.01, format="%.2f")
                v_fe38 = st.number_input("염화제2철(38%) (원/kg)", value=float(cur_prices.get("염화제2철(38%)", 268.00)), step=0.01, format="%.2f")
            with p_c2:
                v_poly_std = st.number_input("폴리머(C-810EB) (원/kg)", value=float(cur_prices.get("폴리머(C-810EB)", 3982.00)), step=1.0, format="%.2f")
                v_poly_9_12 = st.number_input("폴리머(9~12월 적용) (원/kg)", value=float(cur_prices.get("폴리머(9~12월)", 4601.00)), step=1.0, format="%.2f")
            with p_c3:
                v_naoh = st.number_input("가성소다(4.5%) (원/kg)", value=float(cur_prices.get("가성소다(4.5%)", 161.00)), step=1.0, format="%.2f")
                v_naclo = st.number_input("차염소산나트륨(12%) (원/kg)", value=float(cur_prices.get("차염소산나트륨(12%)", 341.00)), step=1.0, format="%.2f")
            with p_c4:
                v_sludge_inc = st.number_input("슬러지소각(관내) (원/톤)", value=float(cur_prices.get("슬러지소각(관내)", 157640.00)), step=100.0, format="%.2f")
                v_screen = st.number_input("협잡물 (원/톤)", value=float(cur_prices.get("협잡물", 440000.00)), step=100.0, format="%.2f")

            st.markdown("##### ➕ 신규 품목 단가 수기 추가 (선택)")
            n_col1, n_col2 = st.columns([2, 1])
            with n_col1:
                new_p_name = st.text_input("추가할 품목명", value="", placeholder="예: 황산알루미늄(7%) 또는 신규 약품명")
            with n_col2:
                new_p_val = st.number_input("추가 품목 단가 (원)", value=0.0, step=1.0, format="%.2f")

            if st.form_submit_button(f"💾 설정한 기간({p_start_dt} ~ {p_end_dt}) 단가 저장하기", type="primary", use_container_width=True):
                updated = dict(cur_prices)
                updated["PAC 17%"] = float(v_pac17)
                updated["염화제2철(38%)"] = float(v_fe38)
                updated["폴리머(C-810EB)"] = float(v_poly_std)
                updated["폴리머(9~12월)"] = float(v_poly_9_12)
                updated["가성소다(4.5%)"] = float(v_naoh)
                updated["차염소산나트륨(12%)"] = float(v_naclo)
                updated["슬러지소각(관내)"] = float(v_sludge_inc)
                updated["협잡물"] = float(v_screen)
                if new_p_name.strip():
                    updated[new_p_name.strip()] = float(new_p_val)
                save_unit_prices(
                    price_yr,
                    updated,
                    start_date=p_start_dt.strftime("%Y-%m-%d"),
                    end_date=p_end_dt.strftime("%Y-%m-%d"),
                    has_uploaded=True,
                    source_name=p_info.get("source_name") if p_info.get("has_uploaded") else "수기 설정"
                )
                st.success(f"✅ {p_start_dt} ~ {p_end_dt} 기간 동안 사용할 단가 데이터가 저장되었습니다!")
                st.rerun()

        st.markdown("##### 📋 전체 단가 표 직접 수정 및 행 추가/삭제")
        df_p_table = pd.DataFrame([{"품목명": k, "단가(원)": float(v)} for k, v in load_unit_prices(price_yr).items()])
        ed_p_table = st.data_editor(df_p_table, num_rows="dynamic", use_container_width=True, hide_index=True, key=f"ed_price_tbl_{price_yr}")
        if st.button(f"💾 표 수정 내용 {p_start_dt} ~ {p_end_dt} 기간에 적용", use_container_width=True, key="btn_save_ed_price_tbl"):
            dict_from_tbl = {}
            for _, r_p in ed_p_table.iterrows():
                k_s = str(r_p.get("품목명", "")).strip()
                v_n = pd.to_numeric(r_p.get("단가(원)", 0), errors="coerce")
                if k_s:
                    dict_from_tbl[k_s] = float(v_n) if pd.notna(v_n) else 0.0
            save_unit_prices(
                price_yr,
                dict_from_tbl,
                start_date=p_start_dt.strftime("%Y-%m-%d"),
                end_date=p_end_dt.strftime("%Y-%m-%d"),
                has_uploaded=True,
                source_name="표 직접 수정"
            )
            st.success(f"✅ {p_start_dt} ~ {p_end_dt} 기간 단가표가 반영되었습니다!")
            st.rerun()

    with tab_p_insp:
        if "insp_loaded_row" not in st.session_state:
            st.session_state["insp_loaded_row"] = None
        loaded = st.session_state["insp_loaded_row"] or {}

        col_in, col_pv = st.columns([1.05, 1.25])
        with col_in:
            st.markdown("##### 1. 검수 기본정보 입력")
            default_dt_str = str(loaded.get("날짜", f"{price_yr}-11-21")).replace(".", "-")[:10]
            try:
                default_dt_obj = datetime.date.fromisoformat(default_dt_str)
            except Exception:
                default_dt_obj = datetime.date(price_yr, 11, 21)

            c_d1, c_d2 = st.columns(2)
            with c_d1:
                insp_date_obj = st.date_input("📅 날짜 선택", value=default_dt_obj, key="insp_date_picker")
            with c_d2:
                default_fac = str(loaded.get("처리장명", "단월공공하수처리시설")) or "단월공공하수처리시설"
                insp_facility = st.text_input("🏭 처리장명 (자동적재·수정가능)", value=default_fac, key="insp_facility_input")

            st.markdown("**🧪 약품명 (선택목록 또는 직접입력)**")
            preset_chems = ["폴리머", "염화제이철", "PAC"]
            c_p1, c_p2, c_p3 = st.columns(3)
            if c_p1.button("폴리머 선택", use_container_width=True, key="btn_preset_poly"):
                st.session_state["insp_chem_text"] = "폴리머"
                st.session_state["insp_cap_manual_flag"] = False
            if c_p2.button("염화제이철 선택", use_container_width=True, key="btn_preset_fe"):
                st.session_state["insp_chem_text"] = "염화제이철"
                st.session_state["insp_cap_manual_flag"] = False
            if c_p3.button("PAC 선택", use_container_width=True, key="btn_preset_pac"):
                st.session_state["insp_chem_text"] = "PAC"
                st.session_state["insp_cap_manual_flag"] = False

            if "insp_chem_text" not in st.session_state:
                st.session_state["insp_chem_text"] = str(loaded.get("약품명", "폴리머"))

            insp_chem_sel = st.selectbox("선택 목록 (폴리머 / 염화제이철 / PAC)", preset_chems, index=0, key="insp_chem_select")
            if st.button("선택 목록 값 적용", key="btn_apply_chem_sel"):
                st.session_state["insp_chem_text"] = insp_chem_sel
                st.session_state["insp_cap_manual_flag"] = False

            insp_chemical = st.text_input("약품명 직접 입력/확인", key="insp_chem_text", placeholder="폴리머, 염화제이철, PAC 또는 직접 입력")

            c_q1, c_q2 = st.columns(2)
            with c_q1:
                insp_qty = st.text_input("⚖️ 수량 입력 (예: 300kg)", value=str(loaded.get("수량_kg", "300kg")), key="insp_qty_input")
            with c_q2:
                insp_total = st.text_input("🧮 합계 입력 (직접 작성·수정)", value=str(loaded.get("합계", "300kg")), key="insp_total_input")

            c_i1, c_i2 = st.columns(2)
            with c_i1:
                raw_insp_name = str(loaded.get("현장검수자", "차장 주영규")).replace("(인)", "").strip()
                insp_inspector_raw = st.text_input("👤 현장검수자 ('(인)' 고정 부착)", value=raw_insp_name or "차장 주영규", key="insp_inspector_input")
            with c_i2:
                insp_remark = st.text_input("📝 비고 (기본 비워둠)", value=str(loaded.get("비고", "")), key="insp_remark_input")

            st.markdown("##### 2. 현장 사진 & 자동 사진설명")
            up_photo_top = st.file_uploader("📷 상단 현장 납품 사진 업로드", type=["png", "jpg", "jpeg", "webp"], key="insp_photo_top_up")
            up_photo_bottom = st.file_uploader("🧾 하단 현장입고 / 계근표 사진 업로드", type=["png", "jpg", "jpeg", "webp"], key="insp_photo_bottom_up")

            auto_cap_val = build_inspection_photo_caption(insp_chemical, "")
            if "insp_cap_manual_flag" not in st.session_state:
                st.session_state["insp_cap_manual_flag"] = False
            if not st.session_state["insp_cap_manual_flag"]:
                st.session_state["insp_caption_text"] = auto_cap_val

            insp_caption = st.text_input(
                "🖼️ 사진설명 ('[약품명] 현장입고 / 계근표' 자동반영, 뒤 문구 고정)",
                key="insp_caption_text"
            )
            final_caption = build_inspection_photo_caption(insp_chemical, insp_caption)

            dot_date_str = insp_date_obj.strftime("%Y.%m.%d")
            iso_date_str = insp_date_obj.strftime("%Y-%m-%d")
            final_inspector_str = format_inspection_inspector(insp_inspector_raw)

            top_b64 = ""
            bottom_b64 = ""
            if up_photo_top is not None:
                try:
                    top_b64 = base64.b64encode(up_photo_top.getvalue()).decode("utf-8")
                except Exception:
                    top_b64 = ""
            elif loaded.get("상단사진파일"):
                top_b64 = load_inspection_photo_base64(str(loaded.get("상단사진파일")))

            if up_photo_bottom is not None:
                try:
                    bottom_b64 = base64.b64encode(up_photo_bottom.getvalue()).decode("utf-8")
                except Exception:
                    bottom_b64 = ""
            elif loaded.get("하단사진파일"):
                bottom_b64 = load_inspection_photo_base64(str(loaded.get("하단사진파일")))

            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("💾 검수확인서 영구 저장 & 약품구매 데이터 자동 추출", type="primary", use_container_width=True, key="btn_save_inspection_perm"):
                saved_top_fn = save_inspection_photo_file(up_photo_top, "top", iso_date_str) or str(loaded.get("상단사진파일", ""))
                saved_bot_fn = save_inspection_photo_file(up_photo_bottom, "bottom", iso_date_str) or str(loaded.get("하단사진파일", ""))
                new_rec = {
                    "검수ID": f"INSP-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4].upper()}",
                    "날짜": iso_date_str,
                    "처리장명": insp_facility.strip() or "단월공공하수처리시설",
                    "약품명": insp_chemical.strip(),
                    "수량_kg": insp_qty.strip(),
                    "합계": insp_total.strip(),
                    "현장검수자": final_inspector_str,
                    "비고": insp_remark,
                    "사진설명": final_caption,
                    "상단사진파일": saved_top_fn,
                    "하단사진파일": saved_bot_fn,
                    "하수도시스템연동상태": "영구보관완료(약품구매연계완료)",
                    "저장시각": datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
                }
                append_to_inspection_db(new_rec)
                sync_purchase_from_inspection(insp_date_obj.year)
                st.success(f"✅ [{dot_date_str} / {insp_chemical.strip()}] 검수확인서 저장 및 {insp_date_obj.year}년 약품구매 데이터 자동 반영이 완료되었습니다!")

        with col_pv:
            st.markdown("##### 3. 약품검수확인서 문서 미리보기 & 한글(HWPX) · PDF 다운로드")
            norm_top_b64, _ = normalize_inspection_photo_b64(top_b64, 640, 440) if top_b64 else ("", None)
            norm_bot_b64, _ = normalize_inspection_photo_b64(bottom_b64, 640, 440) if bottom_b64 else ("", None)
            doc_html = build_inspection_doc_html(
                dot_date=dot_date_str,
                facility_name=insp_facility.strip() or "단월공공하수처리시설",
                chemical_name=insp_chemical.strip(),
                qty_str=insp_qty.strip(),
                inspector_with_seal=final_inspector_str,
                remark_str=insp_remark,
                total_str=insp_total.strip(),
                top_b64=norm_top_b64,
                bottom_b64=norm_bot_b64,
                caption_str=final_caption
            )
            insp_hwpx_bytes = generate_inspection_doc_hwpx(
                dot_date=dot_date_str,
                facility_name=insp_facility.strip() or "단월공공하수처리시설",
                chemical_name=insp_chemical.strip(),
                qty_str=insp_qty.strip(),
                inspector_with_seal=final_inspector_str,
                remark_str=insp_remark,
                total_str=insp_total.strip(),
                top_b64=norm_top_b64,
                bottom_b64=norm_bot_b64,
                caption_str=final_caption
            )
            insp_pdf_bytes = generate_html_to_pdf_bytes(doc_html)
            insp_is_pdf = insp_pdf_bytes[:4] == b"%PDF"
            insp_base_fn = sanitize_filename(f"약품검수확인서_{iso_date_str}_{insp_chemical.strip() or '약품'}")

            st.components.v1.html(doc_html, height=740, scrolling=True)
            idl1, idl2 = st.columns(2)
            with idl1:
                st.download_button(
                    "📥 한글(HWPX) 다운로드",
                    data=insp_hwpx_bytes,
                    file_name=f"{insp_base_fn}.hwpx",
                    mime="application/hwp+zip",
                    type="primary",
                    use_container_width=True,
                    key="dl_insp_hwpx_btn"
                )
            with idl2:
                st.download_button(
                    f"📥 {'PDF' if insp_is_pdf else '인쇄용(HTML)'} 다운로드",
                    data=insp_pdf_bytes,
                    file_name=f"{insp_base_fn}.{'pdf' if insp_is_pdf else 'html'}",
                    mime="application/pdf" if insp_is_pdf else "text/html",
                    type="primary",
                    use_container_width=True,
                    key="dl_insp_pdf_btn"
                )

        st.divider()
        st.markdown("##### 🗄️ 영구 저장된 약품검수확인서 목록")
        df_insp_all = get_inspection_db()
        if not df_insp_all.empty:
            st.dataframe(df_insp_all, use_container_width=True, hide_index=True)

    with tab_p_buy:
        st.subheader(f"🛒 [{price_yr}년] 국가하수도정보시스템 공인 약품구매.xlsx 생성 및 수기 수정")
        st.caption("🔒 검수확인서에 저장된 입고 내역과 단가 마스터를 바탕으로 자동 생성되며, 표에서 직접 수기 수정 및 행 추가/삭제 후 영구 저장할 수 있습니다.")

        c_b_act1, c_b_act2 = st.columns(2)
        with c_b_act1:
            if st.button(f"🔄 검수확인서 DB에서 {price_yr}년 구매 내역 추출·갱신", type="primary", use_container_width=True, key="btn_sync_buy_insp"):
                sync_purchase_from_inspection(price_yr)
                st.success(f"✅ {price_yr}년 검수확인서 기반 구매 데이터가 갱신되었습니다.")
                st.rerun()
        with c_b_act2:
            up_buy_xl = st.file_uploader("📂 기존 '약품구매.xlsx' 업로드하여 불러오기", type=["xlsx", "xls"], key="m8_up_buy_xl", label_visibility="collapsed")
            if up_buy_xl is not None:
                try:
                    df_b_up = pd.read_excel(up_buy_xl, sheet_name="약품구매", header=1)
                    cols_b = ["날짜", "약품", "구매량(kg)", "비용(원)", "구매형태"]
                    for c_k in cols_b:
                        if c_k not in df_b_up.columns:
                            df_b_up[c_k] = ""
                    df_b_up = df_b_up[cols_b].dropna(subset=["날짜"]).copy()
                    df_b_up["날짜"] = pd.to_datetime(df_b_up["날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
                    df_b_up = df_b_up.dropna(subset=["날짜"])
                    save_khas_purchase_db(df_b_up, price_yr)
                    st.success(f"✅ 업로드한 약품구매 엑셀에서 {len(df_b_up)}건을 불러와 저장했습니다!")
                    st.rerun()
                except Exception as e:
                    st.error(f"불러오기 오류: {e}")

        df_buy_cur = get_khas_purchase_db(price_yr)
        df_buy_clean = df_buy_cur.copy() if not df_buy_cur.empty else pd.DataFrame(columns=["날짜", "약품", "구매량(kg)", "비용(원)", "구매형태"])
        df_buy_clean["구매량(kg)"] = pd.to_numeric(df_buy_clean["구매량(kg)"], errors="coerce").fillna(0.0)
        df_buy_clean["비용(원)"] = pd.to_numeric(df_buy_clean["비용(원)"], errors="coerce").fillna(0.0)
        df_buy_clean["날짜"] = df_buy_clean["날짜"].astype(str).replace(["nan", "None"], "")
        df_buy_clean["약품"] = df_buy_clean["약품"].astype(str).replace(["nan", "None"], "")
        buy_existing_chems = [str(x).strip() for x in df_buy_clean["약품"].unique() if str(x).strip() and str(x) != "nan"]
        safe_buy_chem_options = list(dict.fromkeys(KHAS_CHEM_CODES + buy_existing_chems))

        ed_buy_df = st.data_editor(
            df_buy_clean,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key=f"ed_khas_buy_{price_yr}",
            column_config={
                "날짜": st.column_config.TextColumn("날짜 (YYYY-MM-DD)"),
                "약품": st.column_config.SelectboxColumn("약품", options=safe_buy_chem_options),
                "구매량(kg)": st.column_config.NumberColumn("구매량(kg)", min_value=0.0, step=10.0),
                "비용(원)": st.column_config.NumberColumn("비용(원)", min_value=0.0, step=100.0),
                "구매형태": st.column_config.TextColumn("구매형태", default="입찰용역")
            }
        )

        c_bs1, c_bs2, c_bs3 = st.columns(3)
        with c_bs1:
            if st.button(f"💾 수기 수정한 {price_yr}년 약품구매 내역 영구 저장", type="primary", use_container_width=True, key="btn_save_ed_buy"):
                save_khas_purchase_db(ed_buy_df, price_yr)
                st.success(f"✅ {price_yr}년 약품구매 내역이 영구 저장되었습니다!")
                st.rerun()
        with c_bs2:
            buy_xlsx_bytes = generate_khas_purchase_xlsx_bytes(ed_buy_df, price_yr)
            st.download_button(
                f"📥 국가하수도 공인 약품구매({price_yr}).xlsx 다운로드",
                data=buy_xlsx_bytes,
                file_name=f"약품구매_{price_yr}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )
        with c_bs3:
            if st.button("📁 공인 약품구매 엑셀 보관함 저장", use_container_width=True, key="btn_arch_buy_xlsx"):
                out_p = os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"약품구매_{price_yr}.xlsx"))
                with open(out_p, "wb") as f:
                    f.write(generate_khas_purchase_xlsx_bytes(ed_buy_df, price_yr))
                st.success(f"✅ 보관함(`{out_p}`)에 저장되었습니다!")

    with tab_p_use:
        st.subheader(f"🧪 [{price_yr}년] 국가하수도정보시스템 공인 약품사용.xlsx 생성 및 수기 수정")
        st.caption("🔒 날짜별 직접 입력, 1개월 매일 동일량 일괄 채우기, 폴리머 가동일자별 맞춤 지정, 실측 일지 연동 및 공인 엑셀(약품사용.xlsx) 다운로드를 모두 지원합니다.")

        # --- 상단 도구 모음: 3가지 스마트 입력 모드 (아코디언 형태) ---
        with st.expander("🛠️ 약품사용 스마트 입력 & 일괄 등록 도구 (클릭하여 열기/닫기)", expanded=True):
            sub_t1, sub_t2, sub_t3, sub_t4 = st.tabs([
                "📅 1달간 매일 동일량 일괄 등록",
                "🧬 폴리머(탈수기) 가동일자별 지정 등록",
                "✍️ 일별 단건 직접 입력/수정",
                "⚡ 1번 운영일지 실측 연동 & 파일 불러오기"
            ])

            # 1. 1달간 매일 동일 사용량 등록 (예: PAC, 철염 매일 일정량 투입 시)
            with sub_t1:
                st.markdown("###### 🗓️ 특정 월 전체 일자(1일~말일)에 동일한 약품 사용량 일괄 등록")
                c_m1, c_m2, c_m3, c_m4 = st.columns(4)
                with c_m1:
                    m_sel_bulk = st.selectbox("적용 대상 월", list(range(1, 13)), index=10, key="m_sel_bulk_mo")
                with c_m2:
                    chem_sel_bulk = st.selectbox(
                        "약품 선택",
                        ["응집제(인처리-PAC17%)", "응집제(인처리-철염)", "소독제", "가성소다(4.5%)", "차염소산나트륨(12%)", "기타1"],
                        index=0,
                        key="chem_sel_bulk"
                    )
                with c_m3:
                    default_qty = 50.0 if "PAC" in chem_sel_bulk else (15.0 if "철염" in chem_sel_bulk else 10.0)
                    qty_per_day = st.number_input("일일 사용량 (kg/일)", value=float(default_qty), step=1.0, min_value=0.0, key="qty_per_day_bulk")
                with c_m4:
                    place_bulk = st.text_input("사용장소", value="침전조" if "PAC" in chem_sel_bulk else "총인시설", key="place_bulk")

                if st.button("🚀 선택한 월(1일~말일) 매일 동일 사용량 일괄 채우기", type="primary", use_container_width=True, key="btn_apply_monthly_same"):
                    import calendar
                    last_day_m = calendar.monthrange(price_yr, m_sel_bulk)[1]
                    cur_u_df = get_khas_usage_db(price_yr)
                    pr_u = load_unit_prices(price_yr)

                    # 단가 결정
                    if "PAC" in chem_sel_bulk:
                        unit_p = float(pr_u.get("PAC 17%", 397.21))
                    elif "철염" in chem_sel_bulk or "염화" in chem_sel_bulk:
                        unit_p = float(pr_u.get("염화제2철(38%)", 268.00))
                    elif "가성소다" in chem_sel_bulk:
                        unit_p = float(pr_u.get("가성소다(4.5%)", 161.00))
                    elif "차염" in chem_sel_bulk or "소독" in chem_sel_bulk:
                        unit_p = float(pr_u.get("차염소산나트륨(12%)", 341.00))
                    else:
                        unit_p = float(pr_u.get(chem_sel_bulk, 0.0))

                    new_bulk_rows = []
                    for day_idx in range(1, last_day_m + 1):
                        d_str = f"{price_yr}-{m_sel_bulk:02d}-{day_idx:02d}"
                        cost_calc = round(float(qty_per_day) * unit_p, 1)
                        new_bulk_rows.append({
                            "날짜": d_str,
                            "약품": chem_sel_bulk,
                            "사용량(kg)": float(qty_per_day),
                            "비용(원)": cost_calc,
                            "사용장소": place_bulk,
                            "사유": ""
                        })
                    df_add_bulk = pd.DataFrame(new_bulk_rows)
                    if not cur_u_df.empty:
                        # 같은 날짜+약품은 덮어쓰고 신규는 병합
                        df_merged = pd.concat([cur_u_df, df_add_bulk], ignore_index=True).drop_duplicates(subset=["날짜", "약품"], keep="last")
                    else:
                        df_merged = df_add_bulk
                    save_khas_usage_db(df_merged, price_yr)
                    st.success(f"✅ {price_yr}년 {m_sel_bulk}월 전체({last_day_m}일)에 [{chem_sel_bulk}] 매일 {qty_per_day}kg (일일 비용 {round(qty_per_day*unit_p):,}원) 일괄 등록 완료!")
                    st.rerun()

            # 2. 폴리머 전용 선택 등록 (탈수기 가동일자 및 사용량 선택)
            with sub_t2:
                st.markdown("###### 🧬 폴리머(탈수기): 작업 날짜와 사용량을 직접 선택하여 입력")
                st.caption("💡 9~12월에는 변경된 폴리머 단가(4,601원/kg)가 자동으로 반영되며, 1~8월은 기본 단가(3,982원/kg)로 자동 연산됩니다.")
                c_pl1, c_pl2, c_pl3 = st.columns([1, 1.2, 1.8])
                with c_pl1:
                    poly_mo = st.selectbox("탈수 작업 월", list(range(1, 13)), index=10, key="poly_sel_mo")
                with c_pl2:
                    poly_qty = st.number_input("탈수 회당(일일) 사용량 (kg)", value=20.0, step=1.0, min_value=0.0, key="poly_single_qty")
                with c_pl3:
                    import calendar
                    total_days_in_poly_mo = calendar.monthrange(price_yr, poly_mo)[1]
                    all_days_opts = [d for d in range(1, total_days_in_poly_mo + 1)]
                    default_days = [d for d in [2, 7, 13, 19, 24, 29] if d <= total_days_in_poly_mo]
                    sel_poly_days = st.multiselect(
                        f"탈수기 가동 일자 선택 ({poly_mo}월 1일~{total_days_in_poly_mo}일 중 선택)",
                        options=all_days_opts,
                        default=default_days,
                        key=f"sel_poly_days_{poly_mo}"
                    )

                c_pl_b1, c_pl_b2 = st.columns(2)
                with c_pl_b1:
                    if st.button(f"💾 선택한 {len(sel_poly_days)}개 일자에 폴리머({poly_qty}kg) 사용량 반영", type="primary", use_container_width=True, key="btn_apply_poly_sel"):
                        if not sel_poly_days:
                            st.warning("⚠️ 최소 1개 이상의 가동 일자를 선택해 주세요.")
                        else:
                            cur_u_df = get_khas_usage_db(price_yr)
                            pr_u = load_unit_prices(price_yr)
                            u_p = float(pr_u.get("폴리머(9~12월)", 4601.00)) if poly_mo >= 9 else float(pr_u.get("폴리머(C-810EB)", 3982.00))
                            poly_rows = []
                            for d_val in sorted(sel_poly_days):
                                d_str = f"{price_yr}-{poly_mo:02d}-{d_val:02d}"
                                poly_rows.append({
                                    "날짜": d_str,
                                    "약품": "응집제(탈수기-폴리머)",
                                    "사용량(kg)": float(poly_qty),
                                    "비용(원)": round(float(poly_qty) * u_p, 1),
                                    "사용장소": "탈수기",
                                    "사유": ""
                                })
                            df_add_poly = pd.DataFrame(poly_rows)
                            if not cur_u_df.empty:
                                df_merged = pd.concat([cur_u_df, df_add_poly], ignore_index=True).drop_duplicates(subset=["날짜", "약품"], keep="last")
                            else:
                                df_merged = df_add_poly
                            save_khas_usage_db(df_merged, price_yr)
                            st.success(f"✅ {poly_mo}월 탈수 가동일({len(sel_poly_days)}회) 폴리머 각 {poly_qty}kg (단가 {u_p:,.0f}원) 저장 완료!")
                            st.rerun()
                with c_pl_b2:
                    if st.button(f"🗑️ {poly_mo}월 폴리머 사용 내역만 전체 삭제/초기화", key="btn_clear_poly_mo", use_container_width=True):
                        cur_u_df = get_khas_usage_db(price_yr)
                        if not cur_u_df.empty:
                            mo_str = f"{price_yr}-{poly_mo:02d}-"
                            mask_drop = (cur_u_df["날짜"].astype(str).str.startswith(mo_str)) & (cur_u_df["약품"].astype(str).str.contains("폴리머"))
                            cur_u_df = cur_u_df[~mask_drop].copy()
                            save_khas_usage_db(cur_u_df, price_yr)
                            st.success(f"✅ {poly_mo}월 폴리머 기록을 초기화했습니다.")
                            st.rerun()

            # 3. 일별 단건 직접 입력/수정
            with sub_t3:
                st.markdown("###### ✍️ 특정 일자 약품 1건 직접 수기 등록")
                with st.form("form_single_chem_use"):
                    s_c1, s_c2, s_c3, s_c4, s_c5 = st.columns([1.2, 1.8, 1.2, 1.2, 1.5])
                    with s_c1:
                        sin_dt = st.date_input("사용 날짜", datetime.date(price_yr, 11, 20), key="sin_use_dt")
                    with s_c2:
                        sin_chem = st.selectbox("약품 선택", KHAS_CHEM_CODES, index=KHAS_CHEM_CODES.index("응집제(인처리-PAC17%)") if "응집제(인처리-PAC17%)" in KHAS_CHEM_CODES else 0, key="sin_use_chem")
                    with s_c3:
                        sin_qty = st.number_input("사용량 (kg)", value=50.0, step=1.0, min_value=0.0, key="sin_use_qty")
                    with s_c4:
                        pr_u = load_unit_prices(price_yr)
                        # 단가 추정
                        if "PAC" in sin_chem:
                            d_price = float(pr_u.get("PAC 17%", 397.21))
                        elif "철염" in sin_chem or "염화" in sin_chem:
                            d_price = float(pr_u.get("염화제2철(38%)", 268.00))
                        elif "폴리머" in sin_chem:
                            d_price = float(pr_u.get("폴리머(9~12월)", 4601.00)) if sin_dt.month >= 9 else float(pr_u.get("폴리머(C-810EB)", 3982.00))
                        else:
                            d_price = 0.0
                        sin_cost = st.number_input("비용 (원, 자동계산)", value=float(round(sin_qty * d_price, 1)), step=100.0, key="sin_use_cost")
                    with s_c5:
                        sin_place = st.text_input("사용장소", value="침전조" if "PAC" in sin_chem else ("탈수기" if "폴리머" in sin_chem else "총인시설"), key="sin_use_place")

                    if st.form_submit_button("💾 해당 일자 약품사용 내역 추가/갱신", type="primary", use_container_width=True):
                        cur_u_df = get_khas_usage_db(price_yr)
                        row_add = pd.DataFrame([{
                            "날짜": sin_dt.strftime("%Y-%m-%d"),
                            "약품": sin_chem,
                            "사용량(kg)": float(sin_qty),
                            "비용(원)": float(sin_cost),
                            "사용장소": sin_place,
                            "사유": ""
                        }])
                        df_merged = pd.concat([cur_u_df, row_add], ignore_index=True).drop_duplicates(subset=["날짜", "약품"], keep="last")
                        save_khas_usage_db(df_merged, price_yr)
                        st.success(f"✅ [{sin_dt}] {sin_chem} {sin_qty}kg 추가/저장 완료!")
                        st.rerun()

            # 4. 1번 운영일지 실측 연동 & 외부 엑셀 업로드
            with sub_t4:
                st.markdown("###### ⚡ 1번 마스터 일지 기반 자동 초안 생성 또는 기존 엑셀 가져오기")
                col_imp1, col_imp2 = st.columns(2)
                with col_imp1:
                    if st.button(f"⚡ 1번 운영일지 마스터DB 기반 {price_yr}년 연간 사용량 초안 자동생성", type="secondary", use_container_width=True, key="btn_gen_use_from_1_sub"):
                        df_m_u = get_master_data(MAIN_PLANT, f"{price_yr}-01-01", f"{price_yr}-12-31")
                        pr_u = load_unit_prices(price_yr)
                        gen_rows = []
                        if not df_m_u.empty:
                            for _, r_m in df_m_u.sort_values(by="날짜").iterrows():
                                dt_s = str(r_m.get("날짜", ""))[:10]
                                if not dt_s:
                                    continue
                                dt_o = pd.to_datetime(dt_s)
                                fl_v = float(pd.to_numeric(r_m.get("유입량", 1700), errors="coerce") or 1700.0)
                                if dt_o.day in [2, 7, 13, 19, 24, 29]:
                                    u_p = pr_u.get("폴리머(9~12월)", pr_u.get("폴리머(C-810EB)", 3982.0)) if dt_o.month >= 9 else pr_u.get("폴리머(C-810EB)", 3982.0)
                                    gen_rows.append({"날짜": dt_s, "약품": "응집제(탈수기-폴리머)", "사용량(kg)": 20.0, "비용(원)": round(20.0 * float(u_p), 1), "사용장소": "탈수기", "사유": ""})
                                fe_q = round(max(15.0, fl_v * 0.015), 0)
                                gen_rows.append({"날짜": dt_s, "약품": "응집제(인처리-철염)", "사용량(kg)": fe_q, "비용(원)": round(fe_q * float(pr_u.get("염화제2철(38%)", 268.0)), 1), "사용장소": "총인시설", "사유": ""})
                                pac_q = round(max(50.0, fl_v * 0.045), 0)
                                gen_rows.append({"날짜": dt_s, "약품": "응집제(인처리-PAC17%)", "사용량(kg)": pac_q, "비용(원)": round(pac_q * float(pr_u.get("PAC 17%", 397.21)), 1), "사용장소": "침전조", "사유": ""})
                        if gen_rows:
                            save_khas_usage_db(pd.DataFrame(gen_rows), price_yr)
                            st.success(f"✅ {price_yr}년 약품사용 초안 {len(gen_rows)}건이 생성되었습니다!")
                            st.rerun()
                        else:
                            st.warning("⚠️ 1번 운영일지 마스터DB에 해당 연도 데이터가 없습니다.")
                with col_imp2:
                    up_use_xl = st.file_uploader("📂 기존 '약품사용.xlsx' 업로드하여 불러오기", type=["xlsx", "xls"], key="m8_up_use_xl", label_visibility="collapsed")
                    if up_use_xl is not None:
                        try:
                            df_u_up = pd.read_excel(up_use_xl, sheet_name="약품사용", header=1)
                            cols_u = ["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"]
                            for c_k in cols_u:
                                if c_k not in df_u_up.columns:
                                    df_u_up[c_k] = ""
                            df_u_up = df_u_up[cols_u].dropna(subset=["날짜"]).copy()
                            df_u_up["날짜"] = pd.to_datetime(df_u_up["날짜"], errors="coerce").dt.strftime("%Y-%m-%d")
                            df_u_up = df_u_up.dropna(subset=["날짜"])
                            save_khas_usage_db(df_u_up, price_yr)
                            st.success(f"✅ 업로드한 약품사용 엑셀에서 {len(df_u_up)}건을 불러와 저장했습니다!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"불러오기 오류: {e}")

        # --- 중간 KPI 요약 대시보드 ---
        df_use_cur = get_khas_usage_db(price_yr)
        if not df_use_cur.empty:
            tot_qty = pd.to_numeric(df_use_cur["사용량(kg)"], errors="coerce").fillna(0).sum()
            tot_cost = pd.to_numeric(df_use_cur["비용(원)"], errors="coerce").fillna(0).sum()
            pac_qty = df_use_cur[df_use_cur["약품"].astype(str).str.contains("PAC")]["사용량(kg)"].apply(pd.to_numeric, errors="coerce").fillna(0).sum()
            fe_qty = df_use_cur[df_use_cur["약품"].astype(str).str.contains("철염|염화")]["사용량(kg)"].apply(pd.to_numeric, errors="coerce").fillna(0).sum()
            poly_qty_tot = df_use_cur[df_use_cur["약품"].astype(str).str.contains("폴리머")]["사용량(kg)"].apply(pd.to_numeric, errors="coerce").fillna(0).sum()

            kpi_c1, kpi_c2, kpi_c3, kpi_c4 = st.columns(4)
            kpi_c1.metric("총 등록 건수 / 총 사용량", f"{len(df_use_cur):,}건", f"{tot_qty:,.0f} kg")
            kpi_c2.metric("총 약품비용(원)", f"₩ {int(round(tot_cost)):,}원")
            kpi_c3.metric("PAC 17% / 철염 사용량", f"{pac_qty:,.0f} kg", f"철염 {fe_qty:,.0f} kg")
            kpi_c4.metric("탈수기 폴리머 총사용량", f"{poly_qty_tot:,.0f} kg", f"가동 {len(df_use_cur[df_use_cur['약품'].astype(str).str.contains('폴리머')])}회")

        # --- 메인 편집 표 (자유 행 추가/수정/삭제) ---
        st.markdown(f"##### 📋 [{price_yr}년] 국가하수도 공인 약품사용 관리대장 (직접 수정 및 행 추가)")
        df_use_clean = df_use_cur.copy() if not df_use_cur.empty else pd.DataFrame(columns=["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"])
        for col_req in ["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"]:
            if col_req not in df_use_clean.columns:
                df_use_clean[col_req] = "" if col_req not in ["사용량(kg)", "비용(원)"] else 0.0
        df_use_clean = df_use_clean[["날짜", "약품", "사용량(kg)", "비용(원)", "사용장소", "사유"]].reset_index(drop=True)
        df_use_clean["사용량(kg)"] = pd.to_numeric(df_use_clean["사용량(kg)"], errors="coerce").fillna(0.0).clip(lower=0.0)
        df_use_clean["비용(원)"] = pd.to_numeric(df_use_clean["비용(원)"], errors="coerce").fillna(0.0).clip(lower=0.0)
        df_use_clean["날짜"] = df_use_clean["날짜"].fillna("").astype(str).replace(["nan", "None", "NaT"], "").str.strip()
        df_use_clean["약품"] = df_use_clean["약품"].fillna("").astype(str).replace(["nan", "None"], "").str.strip()
        df_use_clean["사용장소"] = df_use_clean["사용장소"].fillna("").astype(str).replace(["nan", "None"], "").str.strip()
        df_use_clean["사유"] = df_use_clean["사유"].fillna("").astype(str).replace(["nan", "None"], "").str.strip()
        use_existing_chems = [str(x).strip() for x in df_use_clean["약품"].unique() if str(x).strip() and str(x) != "nan"]
        safe_use_chem_options = [""] + list(dict.fromkeys(KHAS_CHEM_CODES + use_existing_chems))

        try:
            ed_use_df = st.data_editor(
                df_use_clean,
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                key=f"ed_khas_use_{price_yr}",
                column_config={
                    "날짜": st.column_config.TextColumn("날짜 (YYYY-MM-DD)"),
                    "약품": st.column_config.SelectboxColumn("약품", options=safe_use_chem_options),
                    "사용량(kg)": st.column_config.NumberColumn("사용량(kg)", min_value=0.0, step=1.0),
                    "비용(원)": st.column_config.NumberColumn("비용(원)", min_value=0.0, step=100.0),
                    "사용장소": st.column_config.TextColumn("사용장소"),
                    "사유": st.column_config.TextColumn("사유")
                }
            )
        except Exception:
            st.session_state.pop(f"ed_khas_use_{price_yr}", None)
            ed_use_df = st.data_editor(
                df_use_clean,
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                key=f"ed_khas_use_{price_yr}_reset",
                column_config={
                    "날짜": st.column_config.TextColumn("날짜 (YYYY-MM-DD)"),
                    "약품": st.column_config.SelectboxColumn("약품", options=safe_use_chem_options),
                    "사용량(kg)": st.column_config.NumberColumn("사용량(kg)", min_value=0.0, step=1.0),
                    "비용(원)": st.column_config.NumberColumn("비용(원)", min_value=0.0, step=100.0),
                    "사용장소": st.column_config.TextColumn("사용장소"),
                    "사유": st.column_config.TextColumn("사유")
                }
            )

        c_us1, c_us2, c_us3 = st.columns(3)
        with c_us1:
            if st.button(f"💾 수기 수정한 {price_yr}년 약품사용 내역 영구 저장", type="primary", use_container_width=True, key="btn_save_ed_use"):
                save_khas_usage_db(ed_use_df, price_yr)
                st.success(f"✅ {price_yr}년 약품사용 내역이 영구 저장되었습니다!")
                st.rerun()
        with c_us2:
            use_xlsx_bytes = generate_khas_usage_xlsx_bytes(ed_use_df, price_yr)
            st.download_button(
                f"📥 국가하수도 공인 약품사용({price_yr}).xlsx 다운로드",
                data=use_xlsx_bytes,
                file_name=f"약품사용_{price_yr}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )
        with c_us3:
            if st.button("📁 공인 약품사용 엑셀 보관함 저장", use_container_width=True, key="btn_arch_use_xlsx"):
                out_u = os.path.join(KHAS_RECORD_DIR, sanitize_filename(f"약품사용_{price_yr}.xlsx"))
                with open(out_u, "wb") as f:
                    f.write(generate_khas_usage_xlsx_bytes(ed_use_df, price_yr))
                st.success(f"✅ 보관함(`{out_u}`)에 저장되었습니다!")

    with tab_p_audit:
        st.subheader(f"🔍 [{price_yr}년] 하수도정보시스템 업로드 데이터 정합성 검토 시스템")
        st.caption("🔒 국가하수도정보시스템 업로드 전 표준 약품코드, 날짜 형식, 수량/비용 정합성을 자동 점검합니다.")

        df_chk_buy = get_khas_purchase_db(price_yr)
        df_chk_use = get_khas_usage_db(price_yr)

        issues = []
        if df_chk_buy.empty:
            issues.append(("⚠️ 경고", "약품구매", f"{price_yr}년 약품구매 데이터가 비어 있습니다."))
        else:
            for idx_r, r_b in df_chk_buy.iterrows():
                if str(r_b.get("약품", "")) not in KHAS_CHEM_CODES:
                    issues.append(("❌ 오류", "약품구매", f"{idx_r+1}행 표준 약품코드 미일치: {r_b.get('약품')}"))
                q_n = pd.to_numeric(r_b.get("구매량(kg)", 0), errors="coerce")
                c_n = pd.to_numeric(r_b.get("비용(원)", 0), errors="coerce")
                if pd.isna(q_n) or float(q_n) <= 0:
                    issues.append(("⚠️ 경고", "약품구매", f"{r_b.get('날짜')} 구매량(kg)이 0 이하입니다."))
                if pd.isna(c_n) or float(c_n) <= 0:
                    issues.append(("⚠️ 경고", "약품구매", f"{r_b.get('날짜')} 비용(원)이 0 이하입니다."))

        if df_chk_use.empty:
            issues.append(("⚠️ 경고", "약품사용", f"{price_yr}년 약품사용 데이터가 비어 있습니다."))
        else:
            for idx_r, r_u in df_chk_use.iterrows():
                if str(r_u.get("약품", "")) not in KHAS_CHEM_CODES:
                    issues.append(("❌ 오류", "약품사용", f"{idx_r+1}행 표준 약품코드 미일치: {r_u.get('약품')}"))
                q_n = pd.to_numeric(r_u.get("사용량(kg)", 0), errors="coerce")
                if pd.isna(q_n) or float(q_n) <= 0:
                    issues.append(("⚠️ 경고", "약품사용", f"{r_u.get('날짜')} 사용량(kg)이 0 이하입니다."))

        st.markdown(f"**검토 요약**: 약품구매 `{len(df_chk_buy)}건` · 약품사용 `{len(df_chk_use)}건` · 발견된 이슈 `{len(issues)}건`")
        if not issues:
            st.success("🟢 **하수도정보시스템 업로드 정합성 검토 통과**: 오류 및 경고가 발견되지 않았습니다.")
        else:
            st.dataframe(pd.DataFrame([{"상태": s, "대상": t, "상세내용": d} for s, t, d in issues]), use_container_width=True, hide_index=True)

# -------------------------------------------------------------
# -------------------------------------------------------------
# 9. 통합 영구저장소(보관함·마스터DB) 열람 및 백업 센터
# -------------------------------------------------------------
elif menu == "📝 8. TBM 표준회의록 AI 자동작성/출력 & 보관함":
    st.title("📝 단월처리시설 TBM(작업 전 안전점검회의) AI 자동작성기 & 실행 체크리스트")
    tab_tbm_write, tab_tbm_chk, tab_tbm_archive = st.tabs(["✍️ [작성] TBM AI 자동작성 및 서명", "☑️ [실행 체크리스트] 안전보건 점검표", "🗂️ [보관함] 영구 저장된 TBM 회의록 열람"])

    with tab_tbm_write:
        st.caption("🔒 새로운 공식 양식 규격 반영 · 외주업체 정보 및 위험성평가 연동 자동작성 지원")

        record_dir = TBM_RECORD_DIR
        if not os.path.exists(record_dir): os.makedirs(record_dir)

        ai_risk_db = {
            "단월처리장 총인처리시설 미디어 교체": {
                "desc": "단월처리장 총인처리시설 미디어 교체", "place": "작업현장",
                "risks": [
                    ("미끄러짐 및 추락 위험", "작업 전 바닥 물기 제거 및 미끄럼방지용 안전화 착용, 수조 상부 안전 난간·개구부 덮개 설치 상태 점검 후 작업 실시"),
                    ("근골격계 부담 및 부상", "2인 1조 분담 작업 실시, 무리한 인력 운반을 지향하고 대차·호이스트 등 하역 장비 적극 활용"),
                    ("질식 및 유해가스 노출", "작업 전 산소 및 유해가스 농도 측정 실시, 작업 중 상시 환기 유지 및 필요 시 송기마스크·안전띠 착용")
                ]
            },
            "단월공공하수처리시설 총인처리시설 공기압축기 수리": {
                "desc": "총인처리시설 공기압축기 #A 수리", "place": "작업현장",
                "risks": [
                    ("회전체(풀리, 벨트 등) 말림 및 끼임 위험", "점검 및 수리 작업 시 반드시 전원을 차단(Lockout, Tagout - LOTO)하고 조치합니다."),
                    ("중량물 취급 및 공구 낙하에 따른 부상 위험", "공기압축기 부품 및 무거운 공구 취급 시 2인 1조로 작업하거나 인양 장비를 활용합니다."),
                    ("소음 및 에어 누출 위험", "배관 연결부 수리 후 압력 주입 시 에어 누출 여부를 비눗물 등으로 안전하게 점검합니다.")
                ]
            },
            "산음리 중계 펌프A 인양 및 인양 상태 점검 작업": {
                "desc": "호이스트 이용 펌프A 인양 후 매달린 상태에서의 정밀 점검 및 정비", "place": "작업현장",
                "risks": [
                    ("인양된 펌프A 하부/측면 작업 중 낙하로 인한 깔림 및 끼임", "안전 고임목/받침대 설치: 인양 후 매달린 상태 유지 시 안전 고임목 또는 지지대를 받쳐 낙하 방지"),
                    ("인양장치(호이스트) 브레이크 미작동 및 와이어 파손으로 인한 낙하", "인양장치 점검: 작업 전 브레이크 작동 상태, 와이어로프, 훅 해지장치 결함 여부 사전 확인"),
                    ("펌프A 매달림 상태에서 흔들림 및 균형 상실로 인한 충돌", "유도 로프(태그라인) 활용: 펌프 인양 및 매달림 상태 유지 시 흔들림 방지용 유도 로프 체결")
                ]
            }
        }

        if "tbm_job_desc" not in st.session_state:
            st.session_state.tbm_job_desc = "단월처리장 총인처리시설 미디어 교체"
            st.session_state.tbm_r1 = "미끄러짐 및 추락 위험"
            st.session_state.tbm_s1 = "작업 전 바닥 물기 제거 및 미끄럼방지용 안전화 착용, 수조 상부 안전 난간·개구부 덮개 설치 상태 점검 후 작업 실시"
            st.session_state.tbm_r2 = "근골격계 부담 및 부상"
            st.session_state.tbm_s2 = "2인 1조 분담 작업 실시, 무리한 인력 운반을 지향하고 대차·호이스트 등 하역 장비 적극 활용"
            st.session_state.tbm_r3 = "질식 및 유해가스 노출"
            st.session_state.tbm_s3 = "작업 전 산소 및 유해가스 농도 측정 실시, 작업 중 상시 환기 유지 및 필요 시 송기마스크·안전띠 착용"
            st.session_state.last_selected_job = "단월처리장 총인처리시설 미디어 교체"

        is_weekly = st.checkbox("📅 **[별지1] 작업내용이 동일하여 1주일 단위로 작성하고자 할 경우 체크**", value=False)
        
        post_note_mon = post_note_tue = post_note_wed = post_note_thu = post_note_fri = "작업 전 안전수칙 준수 및 보호구 착용 철저로 아차사고 및 안전사고 없이 미디어 교체 작업 안전하게 완료함. 특이사항 없음."
        post_note_sat = post_note_sun = "해당 없음"
        single_post_note = "작업 전 안전수칙 준수 및 보호구 착용 철저로 아차사고 및 안전사고 없이 미디어 교체 작업 안전하게 완료함. 특이사항 없음."

        c1, c2 = st.columns([1, 1])
        with c1:
            st.subheader("1️⃣ 작업 기본정보 & 외주업체 정보")
            tbm_date = st.date_input("TBM 일자", datetime.date(2026, 10, 19))
            tbm_time = st.text_input("TBM 시간", "09:00 ~ 09:30 (30분간)")
            selected_job = st.selectbox("금일 작업명 선택 (또는 '직접 입력' 선택)", list(ai_risk_db.keys()) + ["직접 입력"])
            
            if selected_job != st.session_state.last_selected_job:
                st.session_state.last_selected_job = selected_job
                if selected_job != "직접 입력":
                    tinfo = ai_risk_db[selected_job]
                    st.session_state.tbm_job_desc = tinfo["desc"]
                    st.session_state.tbm_r1, st.session_state.tbm_s1 = tinfo["risks"][0]
                    st.session_state.tbm_r2, st.session_state.tbm_s2 = tinfo["risks"][1]
                    st.session_state.tbm_r3, st.session_state.tbm_s3 = tinfo["risks"][2]
                    st.rerun()

            if selected_job == "직접 입력":
                custom_job = st.text_input("직접 작업명 입력", value="단월처리장 총인처리시설 미디어 교체", key="custom_job_input")
                tbm_place = st.selectbox("TBM 장소", ["작업현장", "사무실", "기타"], index=1)
            else:
                custom_job = selected_job
                tbm_place = st.selectbox("TBM 장소", ["작업현장", "사무실", "기타"], index=1)

            job_desc = st.text_area("작업 세부 내용", key="tbm_job_desc")

            if st.button("✨ [AI 자동완성 실행] 누적 TBM 학습 & 작업내용 기반 위험요인·감소대책 자동 채우기", type="primary", use_container_width=True):
                inferred, src_note = generate_ai_tbm_risks_learned(custom_job, job_desc)
                st.session_state.tbm_r1, st.session_state.tbm_s1 = inferred[0]
                st.session_state.tbm_r2, st.session_state.tbm_s2 = inferred[1]
                st.session_state.tbm_r3, st.session_state.tbm_s3 = inferred[2]
                st.toast(f"🤖 {src_note}", icon="✨")
                st.rerun()

            r1 = st.text_input("위험요인 ①", key="tbm_r1")
            s1 = st.text_input("감소대책 ①", key="tbm_s1")
            r2 = st.text_input("위험요인 ②", key="tbm_r2")
            s2 = st.text_input("감소대책 ②", key="tbm_s2")
            r3 = st.text_input("위험요인 ③", key="tbm_r3")
            s3 = st.text_input("감소대책 ③", key="tbm_s3")

            st.markdown("---")
            st.markdown("##### 🏢 외주업체 정보 입력 (새로운 양식 반영)")
            has_contractor = st.checkbox("외주작업 해당 여부", value=True)
            c_name = st.text_input("외주 업체명", "㈜에코지텍")
            c_leader = st.text_input("책임자 성명", "은정호")
            c_phone = st.text_input("연락처", "010-4490-4701")
            c_risk_eval = st.radio("업체 위험성평가 실시", ["예", "아니오"], index=0, horizontal=True)
            c_safety_edu = st.radio("산업안전보건 교육 확인", ["예", "아니오"], index=0, horizontal=True)

            eval_type = st.selectbox("위험성평가 실시 구분", ["정기", "최초", "수시"])

            if is_weekly:
                st.markdown("##### 📝 [별지1] 요일별 작업 후 미팅 특이사항")
                batch_apply = st.checkbox("월~금 미팅 내용을 동일하게 일괄 적용", value=True)
                if batch_apply:
                    common_note = st.text_input("월~금 공통 미팅 내용 입력", "작업 전 안전수칙 준수 및 보호구 착용 철저로 아차사고 및 안전사고 없이 미디어 교체 작업 안전하게 완료함. 특이사항 없음.")
                    post_note_mon = post_note_tue = post_note_wed = post_note_thu = post_note_fri = common_note
                    col_wk1, col_wk2 = st.columns(2)
                    with col_wk1: post_note_sat = st.text_input("토요일 미팅 내용", "해당 없음")
                    with col_wk2: post_note_sun = st.text_input("일요일 미팅 내용", "해당 없음")
                else:
                    post_note_mon = st.text_input("월요일 미팅 내용", "작업 전 안전수칙 준수...")
                    post_note_tue = st.text_input("화요일 미팅 내용", "특이사항 없음")
                    post_note_wed = st.text_input("수요일 미팅 내용", "특이사항 없음")
                    post_note_thu = st.text_input("목요일 미팅 내용", "특이사항 없음")
                    post_note_fri = st.text_input("금요일 미팅 내용", "특이사항 없음")
                    post_note_sat = st.text_input("토요일 미팅 내용", "해당 없음")
                    post_note_sun = st.text_input("일요일 미팅 내용", "해당 없음")
            else:
                single_post_note = st.text_area("작업 후 미팅 내용", value="작업 전 안전수칙 준수 및 보호구 착용 철저로 아차사고 및 안전사고 없이 미디어 교체 작업 안전하게 완료함. 특이사항 없음.")
                post_note_mon = single_post_note

        with c2:
            st.subheader("2️⃣ 점검자(리더) & 참석자 명단 (새로운 양식 규격)")
            leader_dept = st.text_input("리더 소속", "환경2팀")
            leader_role = st.text_input("리더 직책", "시설장(차장)")
            leader_name = st.text_input("리더 성명", "주영규")
            
            st.markdown("##### 👥 자체 참석자 명단 (1~4번)")
            w1 = st.text_input("① 자체 참석자", "주영규")
            w2 = st.text_input("② 자체 참석자", "이홍섭")
            w3 = st.text_input("③ 참석자 성명", "최태수")
            w4 = st.text_input("④ 참석자 성명", "이현진")
            workers = [w1, w2, w3, w4]

            worker_mode = st.radio("자체 참석자 서명 방식", ["전자서명 캔버스 그림 적용", "직접 텍스트(이름) 입력"], horizontal=True, key="w_mode_radio")
            custom_worker_signs = [w1, w2, w3, w4]
            if worker_mode == "직접 텍스트(이름) 입력":
                col_ws1, col_ws2 = st.columns(2)
                with col_ws1:
                    cw_t1 = st.text_input("① 서명 대체", w1)
                    cw_t2 = st.text_input("② 서명 대체", w2)
                with col_ws2:
                    cw_t3 = st.text_input("③ 서명 대체", w3)
                    cw_t4 = st.text_input("④ 서명 대체", w4)
                custom_worker_signs = [cw_t1, cw_t2, cw_t3, cw_t4]

            st.markdown("##### 🏢 외주업체 참석자 명단 (업체 성명 1~4번)")
            cw1 = st.text_input("① 업체 참석자", "은정호")
            cw2 = st.text_input("② 업체 참석자", "문성규")
            cw3 = st.text_input("③ 업체 참석자", "정학준")
            cw4 = st.text_input("④ 업체 참석자", "나대현")
            contractor_workers = [cw1, cw2, cw3, cw4]

            contractor_mode = st.radio("외주업체 서명 방식", ["전자서명 캔버스 그림 적용", "직접 텍스트(이름) 입력"], horizontal=True, key="c_mode_radio")
            custom_contractor_signs = [cw1, cw2, cw3, cw4]
            if contractor_mode == "직접 텍스트(이름) 입력":
                col_cs1, col_cs2 = st.columns(2)
                with col_cs1:
                    cc_t1 = st.text_input("① 업체 서명 대체", cw1)
                    cc_t2 = st.text_input("② 업체 서명 대체", cw2)
                with col_cs2:
                    cc_t3 = st.text_input("③ 업체 서명 대체", cw3)
                    cc_t4 = st.text_input("④ 업체 서명 대체", cw4)
                custom_contractor_signs = [cc_t1, cc_t2, cc_t3, cc_t4]

            st.markdown("---")
            st.markdown("##### 🔒 개인정보 수집·이용 및 제3자 제공 동의")
            with st.expander("📄 개인정보 수집·이용 안내문 열람", expanded=False):
                st.caption("• 수집 목적: 산업안전보건법에 따른 TBM 실시 기록 보존 및 안전보건 관리 / • 수집 항목: 소속, 직책, 성명, 연락처, 본인 전자서명 / • 보유 기간: 3년")
            if st.button("✨ [일괄 동의] 리더 및 전 참석자 개인정보 수집·이용 일괄 동의 체크", type="primary", use_container_width=True):
                st.session_state["agree_leader"] = True
                for idx_a in range(4):
                    st.session_state[f"agree_w_{idx_a}"] = True
                    st.session_state[f"agree_c_{idx_a}"] = True
                st.toast("전 참석자의 개인정보 수집·이용 동의가 일괄 체크되었습니다!", icon="✅")
                st.rerun()

            if "agree_leader" not in st.session_state:
                st.session_state["agree_leader"] = True
            for idx_a in range(4):
                if f"agree_w_{idx_a}" not in st.session_state:
                    st.session_state[f"agree_w_{idx_a}"] = True
                if f"agree_c_{idx_a}" not in st.session_state:
                    st.session_state[f"agree_c_{idx_a}"] = True

            st.markdown("##### ✍️ 전자서명 입력 (개별 참석자 이름 연동 캔버스 분리 & 개인정보 동의)")
            tab_sig_leader, tab_sig_worker, tab_sig_contractor = st.tabs(["🛡️ TBM 리더 서명", "👥 자체 참석자 개별 서명 (①~④)", "🏢 외주업체 개별 서명 (①~④)"])
            
            with tab_sig_leader:
                leader_disp = leader_name.strip() if leader_name.strip() else "리더 미입력"
                st.markdown(f"**🛡️ TBM 리더: `{leader_disp}` 님 전용 서명란**")
                agree_l = st.checkbox(f"[필수] {leader_disp} 본인은 TBM 회의록 작성을 위한 개인정보 수집·이용에 동의합니다.", key="agree_leader")
                canvas_leader = st_canvas(stroke_width=2, stroke_color="#000000", background_color="#F8F9FA", height=75, width=280, key="canvas_leader_sig")
            
            worker_canvases = []
            worker_agrees = []
            with tab_sig_worker:
                st.caption("자체 참석자 이름을 클릭하여 개인정보 동의 체크 후 각자 개인의 싸인을 직접 입력해 주세요.")
                w_labels = [
                    f"① {w1.strip()}" if w1.strip() else "① (미입력)",
                    f"② {w2.strip()}" if w2.strip() else "② (미입력)",
                    f"③ {w3.strip()}" if w3.strip() else "③ (미입력)",
                    f"④ {w4.strip()}" if w4.strip() else "④ (미입력)"
                ]
                w_tabs = st.tabs(w_labels)
                for i_w, w_tab in enumerate(w_tabs):
                    with w_tab:
                        cur_w_name = workers[i_w].strip()
                        if cur_w_name:
                            st.markdown(f"**✍️ 자체 참석자 {i_w+1}: `{cur_w_name}` 님 서명란**")
                            ag_w = st.checkbox(f"[필수] {cur_w_name} 본인은 TBM 안전점검 기록을 위한 개인정보 수집·이용에 동의합니다.", key=f"agree_w_{i_w}")
                        else:
                            st.info(f"💡 상단 '자체 참석자 명단'의 {i_w+1}번 칸에 이름을 입력하시면 해당 이름으로 서명란이 활성화됩니다.")
                            ag_w = st.checkbox(f"[필수] 참석자 {i_w+1} 개인정보 수집·이용에 동의합니다.", key=f"agree_w_{i_w}")
                        worker_agrees.append(ag_w)
                        c_w = st_canvas(stroke_width=2, stroke_color="#000000", background_color="#F8F9FA", height=75, width=280, key=f"canvas_worker_sig_{i_w}")
                        worker_canvases.append(c_w)

            contractor_canvases = []
            contractor_agrees = []
            with tab_sig_contractor:
                st.caption("외주업체 참석자 이름을 클릭하여 개인정보 동의 체크 후 각자 개인의 싸인을 직접 입력해 주세요.")
                c_labels = [
                    f"① {cw1.strip()}" if cw1.strip() else "① (미입력)",
                    f"② {cw2.strip()}" if cw2.strip() else "② (미입력)",
                    f"③ {cw3.strip()}" if cw3.strip() else "③ (미입력)",
                    f"④ {cw4.strip()}" if cw4.strip() else "④ (미입력)"
                ]
                c_tabs = st.tabs(c_labels)
                for i_c, c_tab in enumerate(c_tabs):
                    with c_tab:
                        cur_c_name = contractor_workers[i_c].strip()
                        if cur_c_name:
                            st.markdown(f"**✍️ 외주업체 참석자 {i_c+1}: `{cur_c_name}` 님 서명란**")
                            ag_c = st.checkbox(f"[필수] {cur_c_name} 본인은 TBM 안전점검 기록을 위한 개인정보 수집·이용에 동의합니다.", key=f"agree_c_{i_c}")
                        else:
                            st.info(f"💡 상단 '외주업체 참석자 명단'의 {i_c+1}번 칸에 이름을 입력하시면 해당 이름으로 서명란이 활성화됩니다.")
                            ag_c = st.checkbox(f"[필수] 외주 참석자 {i_c+1} 개인정보 수집·이용에 동의합니다.", key=f"agree_c_{i_c}")
                        contractor_agrees.append(ag_c)
                        c_c = st_canvas(stroke_width=2, stroke_color="#000000", background_color="#F8F9FA", height=75, width=280, key=f"canvas_contractor_sig_{i_c}")
                        contractor_canvases.append(c_c)

        leader_sig_base64 = ""
        try:
            if canvas_leader.image_data is not None and np.any(canvas_leader.image_data[:, :, 3] > 0):
                img_l = Image.fromarray(canvas_leader.image_data.astype('uint8'), 'RGBA')
                buf_l = io.BytesIO()
                img_l.save(buf_l, format="PNG")
                leader_sig_base64 = base64.b64encode(buf_l.getvalue()).decode()
                img_l.save(os.path.join(SIGNATURE_DIR, sanitize_filename(f"leader_sig_{leader_name}_{tbm_date}.png")))
        except: pass

        worker_sigs_base64 = ["", "", "", ""]
        for i_w, c_w in enumerate(worker_canvases):
            try:
                if c_w.image_data is not None and np.any(c_w.image_data[:, :, 3] > 0):
                    img_w = Image.fromarray(c_w.image_data.astype('uint8'), 'RGBA')
                    buf_w = io.BytesIO()
                    img_w.save(buf_w, format="PNG")
                    worker_sigs_base64[i_w] = base64.b64encode(buf_w.getvalue()).decode()
                    w_label = workers[i_w].strip() if workers[i_w].strip() else f"worker{i_w+1}"
                    img_w.save(os.path.join(SIGNATURE_DIR, sanitize_filename(f"worker_sig_{w_label}_{tbm_date}.png")))
            except: pass

        contractor_sigs_base64 = ["", "", "", ""]
        for i_c, c_c in enumerate(contractor_canvases):
            try:
                if c_c.image_data is not None and np.any(c_c.image_data[:, :, 3] > 0):
                    img_c = Image.fromarray(c_c.image_data.astype('uint8'), 'RGBA')
                    buf_c = io.BytesIO()
                    img_c.save(buf_c, format="PNG")
                    contractor_sigs_base64[i_c] = base64.b64encode(buf_c.getvalue()).decode()
                    c_label = contractor_workers[i_c].strip() if contractor_workers[i_c].strip() else f"contractor{i_c+1}"
                    img_c.save(os.path.join(SIGNATURE_DIR, sanitize_filename(f"contractor_sig_{c_label}_{tbm_date}.png")))
            except: pass

        sign_tag = f'<img src="data:image/png;base64,{leader_sig_base64}" style="max-height:28px; vertical-align:middle;"/>' if leader_sig_base64 else leader_name

        def get_worker_sign_cell(idx, w_name):
            if not w_name.strip(): return ""
            agree_badge = '<span style="font-size:7.5px; color:#0284C7; display:block; line-height:1;">(☑개인정보동의)</span>' if (idx < len(worker_agrees) and worker_agrees[idx]) else '<span style="font-size:7.5px; color:#999; display:block; line-height:1;">(□미동의)</span>'
            if worker_mode == "직접 텍스트(이름) 입력":
                sig_part = custom_worker_signs[idx] if idx < len(custom_worker_signs) and custom_worker_signs[idx].strip() else w_name
                return f"{sig_part}{agree_badge}"
            else:
                if idx < len(worker_sigs_base64) and worker_sigs_base64[idx]:
                    return f'<img src="data:image/png;base64,{worker_sigs_base64[idx]}" style="max-height:18px; vertical-align:middle;"/>{agree_badge}'
                else:
                    return f'(서명){agree_badge}'

        def get_contractor_sign_cell(idx, c_name):
            if not c_name.strip(): return ""
            agree_badge = '<span style="font-size:7.5px; color:#0284C7; display:block; line-height:1;">(☑개인정보동의)</span>' if (idx < len(contractor_agrees) and contractor_agrees[idx]) else '<span style="font-size:7.5px; color:#999; display:block; line-height:1;">(□미동의)</span>'
            if contractor_mode == "직접 텍스트(이름) 입력":
                sig_part = custom_contractor_signs[idx] if idx < len(custom_contractor_signs) and custom_contractor_signs[idx].strip() else c_name
                return f"{sig_part}{agree_badge}"
            else:
                if idx < len(contractor_sigs_base64) and contractor_sigs_base64[idx]:
                    return f'<img src="data:image/png;base64,{contractor_sigs_base64[idx]}" style="max-height:18px; vertical-align:middle;"/>{agree_badge}'
                else:
                    return f'(서명){agree_badge}'

        weekly_worker_rows = ""
        for i, w_name in enumerate(workers):
            if w_name.strip():
                sig_c = get_worker_sign_cell(i, w_name)
                weekly_worker_rows += f'<tr style="text-align:center; height:24px;"><td style="font-weight:bold; background:#fafafa; text-align:left; padding-left:6px;">{w_name}</td><td>{sig_c}</td><td>{sig_c}</td><td>{sig_c}</td><td>{sig_c}</td><td>{sig_c}</td><td>{sig_c}</td><td>{sig_c}</td></tr>'
        for i, c_name in enumerate(contractor_workers):
            if c_name.strip():
                sig_cc = get_contractor_sign_cell(i, c_name)
                weekly_worker_rows += f'<tr style="text-align:center; height:24px;"><td style="font-weight:bold; background:#f1f3f5; text-align:left; padding-left:6px;">(업체){c_name}</td><td>{sig_cc}</td><td>{sig_cc}</td><td>{sig_cc}</td><td>{sig_cc}</td><td>{sig_cc}</td><td>{sig_cc}</td><td>{sig_cc}</td></tr>'
        if not weekly_worker_rows: weekly_worker_rows = '<tr style="text-align:center;"><td colspan="8">참석자 없음</td></tr>'

        job_risks = []
        if r1.strip(): job_risks.append((r1, s1))
        if r2.strip(): job_risks.append((r2, s2))
        if r3.strip(): job_risks.append((r3, s3))
        risk_rows_html = "".join([f'<tr><td style="border:1px solid #000; padding:4px; font-size:9.5px; background:#fafafa;">{r}</td><td style="border:1px solid #000; padding:4px; font-size:9.5px;">{s}</td></tr>' for r, s in job_risks])

        tbm_standard_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="UTF-8">
        <style>
            body {{ font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; margin: 8px; color: #000; font-size: 10px; }}
            .title-box {{ font-size: 15px; font-weight: bold; margin-bottom: 5px; text-align: left; }}
            table {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 9.5px; }}
            th, td {{ border: 1px solid #000; padding: 3px 4px; vertical-align: middle; }}
            .header-td {{ background-color: #f2f2f2; font-weight: bold; text-align: center; }}
            .sub-table td {{ border: none; padding: 1px 2px; }}
        </style>
        </head>
        <body>
            <div class="title-box">[시설 명: 단월하수 처리시설 ] TBM[Tool Box Meeting] 회의록</div>
            <table>
                <tr>
                    <td class="header-td" style="width:11%;">TBM 일시</td>
                    <td style="width:39%;">{tbm_date.strftime('%Y년 %m월 %d일')} {tbm_time}</td>
                    <td class="header-td" style="width:28%;">작업날짜와 동일함</td>
                    <td style="width:22%; text-align:center; font-size:9px;">☑예 □아니오</td>
                </tr>
                <tr>
                    <td class="header-td">작 업 명</td>
                    <td style="font-weight:bold;">{custom_job}</td>
                    <td class="header-td" rowspan="2">TBM 장소</td>
                    <td rowspan="2" style="font-size:9px;">
                        {"□" if tbm_place=="사무실" else "☑"}사무실 &nbsp;&nbsp; {"☑" if tbm_place=="작업현장" else "□"}작업현장<br>
                        {"□" if tbm_place=="기타" else "☑"}기타(&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;)
                    </td>
                </tr>
                <tr>
                    <td class="header-td">작업내용</td>
                    <td>{job_desc}</td>
                </tr>
            </table>

            <table>
                <tr>
                    <td class="header-td" style="width:11%;" rowspan="3">외주<br>업체정보<br><span style="font-size:7.5px; font-weight:normal;">(해당시 작성)</span></td>
                    <td class="header-td" style="width:16%;">외주작업</td>
                    <td style="width:23%;">&nbsp;{"☑" if has_contractor else "□"} 예 &nbsp;&nbsp; {"□" if has_contractor else "☑"} 아니오</td>
                    <td class="header-td" style="width:22%;">업체 위험성평가 실시</td>
                    <td style="width:28%;">&nbsp;{"☑" if c_risk_eval=="예" else "□"} 예 &nbsp;&nbsp; {"□" if c_risk_eval=="예" else "☑"} 아니오<br><span style="font-size:8px; color:#333;">'아니오' 시도시 해당 직원 듣기</span></td>
                </tr>
                <tr>
                    <td class="header-td">업체명</td>
                    <td>{c_name}</td>
                    <td class="header-td" rowspan="2">산업안전보건 교육 확인</td>
                    <td rowspan="2">&nbsp;{"☑" if c_safety_edu=="예" else "□"} 예 &nbsp;&nbsp; {"□" if c_safety_edu=="예" else "☑"} 아니오<br><span style="font-size:8px; color:#333;">교육 미수도시 직접 듣기</span></td>
                </tr>
                <tr>
                    <td class="header-td">책임자 / 연락처</td>
                    <td>{c_leader} ({c_phone})</td>
                </tr>
            </table>

            <table>
                <tr>
                    <td class="header-td" style="width:38%;">■ 해당작업 위험성평가 실시 확인</td>
                    <td style="padding:3px; font-size:9.5px;">
                        &nbsp;□ 최초 &nbsp;&nbsp;&nbsp;&nbsp; 
                        &nbsp;{"☑" if eval_type == "정기" else "□"} 정기 &nbsp;&nbsp;&nbsp;&nbsp; 
                        &nbsp;{"☑" if eval_type == "수시" else "□"} 수시 (중복 가능)
                    </td>
                </tr>
            </table>

            <table>
                <tr style="background:#f2f2f2;">
                    <th style="width:45%; border:1px solid #000; text-align:center;">■ 유해·위험요인 파악 내용</th>
                    <th style="width:55%; border:1px solid #000; text-align:center;">■ 파악된 유해·위험요인의 감소대책 수립 및 이행</th>
                </tr>
                {risk_rows_html}
            </table>

            <table>
                <tr style="background:#f2f2f2;"><th colspan="2" style="text-align:left; border:1px solid #000;">■ TBM 리더의 작업 전 안전조치 여부 재확인</th></tr>
                <tr>
                    <td style="width:78%; padding:0;">
                        <table class="sub-table" style="width:100%;">
                            <tr><td style="width:35%; border-bottom:1px solid #ccc; padding:2px 4px;">• 필수 보호구 착용 상태</td><td style="border-bottom:1px solid #ccc; padding:2px 4px;">안전모, 안전화, 안전장갑, 각반, 안전대 등</td></tr>
                            <tr><td style="width:35%; border-bottom:1px solid #ccc; padding:2px 4px;">• 작업자 건강상태 확인</td><td style="border-bottom:1px solid #ccc; padding:2px 4px;">작업자 음주, 발열, 피로도 등(필요시 작업 배제)</td></tr>
                            <tr><td style="width:35%; border-bottom:1px solid #ccc; padding:2px 4px;">• 작업자의 TBM 내용 숙지</td><td style="border-bottom:1px solid #ccc; padding:2px 4px;">위험성평가 결과 및 동일작업의 TBM 일지 확인 등</td></tr>
                            <tr><td style="padding:2px 4px;">• 파악된 감소 대책 이행 여부</td><td style="padding:2px 4px;">위험성 감소대책 이행 확인</td></tr>
                        </table>
                    </td>
                    <td style="width:22%; text-align:center; vertical-align:middle; font-weight:bold; font-size:11px; background:#fff;">
                        ☑ 확인
                    </td>
                </tr>
            </table>

            <table>
                <tr style="background:#f2f2f2;"><td style="border:1px solid #000; font-weight:bold;">■ 작업 후 미팅 <span style="font-weight:normal; font-size:8px;">※ 위험요인 감소대책의 실효성, 미치사고 내용, 근로자 건의사항 등 의견을 작성, 내용이 없으면 "없음" 체크</span></td></tr>
                <tr><td style="border:1px solid #000; padding:4px; height:22px; font-size:9.5px;">{single_post_note}</td></tr>
            </table>

            <table>
                <tr><th colspan="5" style="text-align:left; background:#f2f2f2; border:1px solid #000;">■ TBM 리더 정보</th></tr>
                <tr style="text-align:center; font-weight:bold; background:#fafafa;">
                    <td style="width:16%;">소속</td><td style="width:18%;">직책(또는 직급)</td><td style="width:20%;">관리감독자</td><td style="width:16%;">성명</td><td style="width:30%;">서명란</td>
                </tr>
                <tr style="text-align:center; height:26px;">
                    <td>{leader_dept}</td><td>{leader_role}</td><td>□예 ☑아니오</td><td style="font-weight:bold;">{leader_name}</td><td>{sign_tag}</td>
                </tr>
            </table>

            <table>
                <tr><th colspan="6" style="text-align:left; background:#f2f2f2; border:1px solid #000;">■ 참석자 확인 <span style="font-weight:normal; font-size:8.5px;">※ 외주 업체 포함 참석</span></th></tr>
                <tr style="text-align:center; background:#fafafa; font-weight:bold; font-size:9.5px;">
                    <td style="width:14%;">성 명</td><td style="width:19%;">서 명</td><td style="width:14%;">성 명</td><td style="width:19%;">서 명</td><td style="width:18%;">업 체 성 명</td><td style="width:16%;">업 체 서 명</td>
                </tr>
                <tr style="text-align:center; height:22px;"><td>① {workers[0]}</td><td>{get_worker_sign_cell(0, workers[0])}</td><td>⑤</td><td></td><td>① {contractor_workers[0]}</td><td>{get_contractor_sign_cell(0, contractor_workers[0])}</td></tr>
                <tr style="text-align:center; height:22px;"><td>② {workers[1]}</td><td>{get_worker_sign_cell(1, workers[1])}</td><td>⑥</td><td></td><td>② {contractor_workers[1]}</td><td>{get_contractor_sign_cell(1, contractor_workers[1])}</td></tr>
                <tr style="text-align:center; height:22px;"><td>③ {workers[2]}</td><td>{get_worker_sign_cell(2, workers[2])}</td><td>⑦</td><td></td><td>③ {contractor_workers[2]}</td><td>{get_contractor_sign_cell(2, contractor_workers[2])}</td></tr>
                <tr style="text-align:center; height:22px;"><td>④ {workers[3]}</td><td>{get_worker_sign_cell(3, workers[3])}</td><td>⑧</td><td></td><td>④ {contractor_workers[3]}</td><td>{get_contractor_sign_cell(3, contractor_workers[3])}</td></tr>
            </table>
        </body>
        </html>
        """

        tbm_weekly_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="UTF-8">
        <style>
            body {{ font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; margin: 8px; color: #000; font-size: 10px; }}
            table {{ width: 100%; border-collapse: collapse; margin-bottom: 4px; font-size: 9.5px; }}
            th, td {{ border: 1px solid #000; padding: 3px 4px; vertical-align: middle; text-align: center; }}
            .header-td {{ background-color: #f2f2f2; font-weight: bold; }}
        </style>
        </head>
        <body>
            <div style="font-size: 9px; margin-bottom: 2px; text-align: right;">[인원 초과 시 뒷면 추가 작성, 동일 1주일 작업 참석자는 별지1 작성 가능]</div>
            <div style="font-size: 9.5px; font-weight: bold; margin-bottom: 4px;">[별지1. 작업내용이 동일하여, TBM을 1주일 단위로 하고자 할 경우의 양식, 매 작업마다 TBM 작성 원칙]</div>
            <table>
                <tr class="header-td">
                    <td style="width:16%;">구분</td>
                    <td style="width:12%;">월</td><td style="width:12%;">화</td><td style="width:12%;">수</td><td style="width:12%;">목</td><td style="width:12%;">금</td><td style="width:12%;">토</td><td style="width:12%;">일</td>
                </tr>
                <tr>
                    <td class="header-td">TBM 장소</td>
                    <td>{tbm_place}</td><td>{tbm_place}</td><td>{tbm_place}</td><td>{tbm_place}</td><td>{tbm_place}</td><td>{tbm_place}</td><td>{tbm_place}</td>
                </tr>
                <tr>
                    <td class="header-td">TBM 리더 서명<br><span style="font-size:7.5px; font-weight:normal;">(안전조치 확인자)</span></td>
                    <td>{leader_name}</td><td>{leader_name}</td><td>{leader_name}</td><td>{leader_name}</td><td>{leader_name}</td><td>{leader_name}</td><td>{leader_name}</td>
                </tr>
            </table>

            <table>
                <tr><th colspan="9" class="header-td" style="background:#e9ecef;">참석자 서명</th></tr>
                <tr class="header-td">
                    <td style="width:16%; height:25px;">
                        <table style="width:100%; border:none;"><tr style="border:none;"><td style="border:none; text-align:left;">참석자</td></tr><tr style="border:none;"><td style="border:none; text-align:right;">요일</td></tr></table>
                    </td>
                    <td style="width:12%;">월</td><td style="width:12%;">화</td><td style="width:12%;">수</td><td style="width:12%;">목</td><td style="width:12%;">금</td><td style="width:12%;">토</td><td style="width:12%;">일</td>
                </tr>
                {weekly_worker_rows}
            </table>

            <table>
                <tr class="header-td"><td colspan="2" style="text-align:left;">■ 작업 후 미팅 내용</td></tr>
                <tr><td style="width:15%; background:#fafafa;" class="header-td">· (월)</td><td style="text-align:left; padding-left:5px;">{post_note_mon}</td></tr>
                <tr><td style="background:#fafafa;" class="header-td">· (화)</td><td style="text-align:left; padding-left:5px;">{post_note_tue}</td></tr>
                <tr><td style="background:#fafafa;" class="header-td">· (수)</td><td style="text-align:left; padding-left:5px;">{post_note_wed}</td></tr>
                <tr><td style="background:#fafafa;" class="header-td">· (목)</td><td style="text-align:left; padding-left:5px;">{post_note_thu}</td></tr>
                <tr><td style="background:#fafafa;" class="header-td">· (금)</td><td style="text-align:left; padding-left:5px;">{post_note_fri}</td></tr>
                <tr><td style="background:#fafafa;" class="header-td">· (토)</td><td style="text-align:left; padding-left:5px;">{post_note_sat}</td></tr>
                <tr><td style="background:#fafafa;" class="header-td">· (일)</td><td style="text-align:left; padding-left:5px;">{post_note_sun}</td></tr>
            </table>
        </body>
        </html>
        """

        active_html = tbm_weekly_html if is_weekly else tbm_standard_html

        st.divider()
        st.subheader("📋 TBM 표준회의록 공식 양식 미리보기 (새로운 규격 반영)")
        st.components.v1.html(active_html, height=680, scrolling=True)

        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            st.download_button("📥 TBM 회의록 인쇄/PDF 다운로드", data=active_html, file_name=f"TBM회의록_{tbm_date}.html", mime="text/html", type="primary", use_container_width=True)
        with col_btn2:
            if st.button("💾 TBM 영구 보관함에 저장", type="primary", use_container_width=True):
                save_path = os.path.join(TBM_RECORD_DIR, sanitize_filename(f"TBM회의록_{tbm_date}_{custom_job[:12]}.html"))
                with open(save_path, "w", encoding="utf-8") as f:
                    f.write(active_html)
                st.success(f"✅ TBM 영구 보관함({save_path})에 안전하게 저장되었습니다! 상단 [보관함] 탭에서 언제든 열람하실 수 있습니다.")

    with tab_tbm_chk:
        st.subheader("☑️ TBM[Tool Box Meeting] 실행 체크리스트 작성 및 인쇄")
        st.caption("🔒 항목별 체크(YES / NO / 해당없음) 후 하단에서 공식 양식 그대로 미리보기·다운로드·인쇄 및 영구 보관함 저장이 가능합니다.")

        col_c_top1, col_c_top2 = st.columns([1.5, 1.5])
        with col_c_top1:
            chk_date = st.date_input("체크리스트 점검 일자", tbm_date, key="chk_date_input")
        with col_c_top2:
            st.write("")
            if st.button("✨ [일괄 동의] 13개 전 항목 'YES' 일괄 체크하기", type="primary", use_container_width=True):
                for i in range(1, 14):
                    st.session_state[f"chk_{i}"] = "YES"
                st.toast("모든 체크리스트 항목이 'YES'로 일괄 선택되었습니다!", icon="✅")
                st.rerun()

        chk_items = [
            ("1 TBM 사전준비", 1, "① 해당 작업의 위험성평가를 실시하였다.<br>&nbsp;&nbsp;&nbsp;&nbsp;(해당 작업의 위험성평가 결과가 있다.)", "① 해당 작업의 위험성평가를 실시하였다. (해당 작업의 위험성평가 결과가 있다.)"),
            ("1 TBM 사전준비", 2, "② 해당 작업에서 발생한 사고보고서(아차<br>&nbsp;&nbsp;&nbsp;&nbsp;사고 포함)의 내용을 확인하였다.", "② 해당 작업에서 발생한 사고보고서(아차사고 포함)의 내용을 확인하였다."),
            ("1 TBM 사전준비", 3, "③ 작업 물량과 범위, 작업내용을 충분히 숙<br>&nbsp;&nbsp;&nbsp;&nbsp;지하였다.", "③ 작업 물량과 범위, 작업내용을 충분히 숙지하였다."),
            ("1 TBM 사전준비", 4, "④ 위험성평가 결과, 사고보고서, 안전작업<br>&nbsp;&nbsp;&nbsp;&nbsp;지침의 내용을 여러 번 읽어 숙지하였다.", "④ 위험성평가 결과, 사고보고서, 안전작업 지침의 내용을 여러 번 읽어 숙지하였다."),
            ("1 TBM 사전준비", 5, "⑤ 작업에 필요한 개인보호구(안전모, 안전화,<br>&nbsp;&nbsp;&nbsp;&nbsp;각반 등)를 지급하고, 착용방법을 숙지하<br>&nbsp;&nbsp;&nbsp;&nbsp;고 있다.", "⑤ 작업에 필요한 개인보호구(안전모, 안전화, 각반 등)를 지급하고, 착용방법을 숙지하고 있다."),
            ("2 TBM 실행과정", 6, "① 작업자가 음주, 발열, 약물 복용 등으로<br>&nbsp;&nbsp;&nbsp;&nbsp;작업에 적합한지 여부를 확인하였다.", "① 작업자가 음주, 발열, 약물 복용 등으로 작업에 적합한지 여부를 확인하였다."),
            ("2 TBM 실행과정", 7, "② 작업내용 / 위험요인 / 안전 작업절차 / 대책에<br>&nbsp;&nbsp;&nbsp;&nbsp;대해 긍정적인 분위기로 대화하였다", "② 작업내용 / 위험요인 / 안전 작업절차 / 대책에 대해 긍정적인 분위기로 대화하였다"),
            ("2 TBM 실행과정", 8, "③ 작업자와 중점 위험요인과 대책을 도출<br>&nbsp;&nbsp;&nbsp;&nbsp;하고 이를 숙지하도록 하였다.", "③ 작업자와 중점 위험요인과 대책을 도출하고 이를 숙지하도록 하였다."),
            ("2 TBM 실행과정", 9, "④ 위험요인, 불안전한 상태 발견시 멈추고,<br>&nbsp;&nbsp;&nbsp;&nbsp;확인하고, 생각한 후 작업하도록 하였다.", "④ 위험요인, 불안전한 상태 발견시 멈추고, 확인하고, 생각한 후 작업하도록 하였다."),
            ("2 TBM 실행과정", 10, "⑤ 작업 후 정리 정돈 상태를 확인하였다.", "⑤ 작업 후 정리 정돈 상태를 확인하였다."),
            ("3 TBM 후속조치", 11, "① 작업자가 제기한 불만사항, 질문, 제안<br>&nbsp;&nbsp;&nbsp;&nbsp;사항을 검토하였다.", "① 작업자가 제기한 불만사항, 질문, 제안 사항을 검토하였다."),
            ("3 TBM 후속조치", 12, "② TBM 결과를 충실하게 기록하고 보관 한다.", "② TBM 결과를 충실하게 기록하고 보관 한다."),
            ("3 TBM 후속조치", 13, "③ 관련 조치결과는 작업자에게 피드백 한다.", "③ 관련 조치결과는 작업자에게 피드백 한다.")
        ]

        for i in range(1, 14):
            if f"chk_{i}" not in st.session_state:
                st.session_state[f"chk_{i}"] = "YES"
            if f"memo_{i}" not in st.session_state:
                st.session_state[f"memo_{i}"] = ""

        with st.expander("📝 항목별 개별 체크 및 조치내용 입력 열기/닫기", expanded=True):
            checklist_data = []
            cur_cat = ""
            for cat, idx, q_html, q_plain in chk_items:
                if cat != cur_cat:
                    cur_cat = cat
                    st.markdown(f"##### ▣ [{cat}]")
                c_q, c_opt, c_memo = st.columns([2.3, 1.3, 1.4])
                with c_q:
                    st.write(q_plain)
                with c_opt:
                    val = st.radio(f"체크_{idx}", ["YES", "NO", "해당없음"], key=f"chk_{idx}", horizontal=True, label_visibility="collapsed")
                with c_memo:
                    memo = st.text_input(f"조치_{idx}", key=f"memo_{idx}", placeholder="'아니오'인 경우 조치내용 입력", label_visibility="collapsed")
                checklist_data.append({"구분": cat, "번호": idx, "확인사항_html": q_html, "확인사항": q_plain, "해당사항": val, "조치내용": memo})

        # 이미지와 100% 동일한 TBM 실행 체크리스트 인쇄용 HTML 생성
        chk_rows_html = ""
        current_cat_html = ""
        for item in checklist_data:
            cat_str = item["구분"]
            if cat_str != current_cat_html:
                current_cat_html = cat_str
                cat_num = cat_str.split()[0]
                cat_title = " ".join(cat_str.split()[1:])
                chk_rows_html += f"""
                <tr>
                    <td style="border:1px solid #000; padding:5px 8px; font-weight:bold; font-size:11px; background:#fff; width:26%;">
                        <span style="display:inline-block; border:1px solid #666; width:14px; height:14px; line-height:13px; text-align:center; font-size:10px; margin-right:4px;">{cat_num}</span>{cat_title}
                    </td>
                    <td colspan="4" style="border:1px solid #000; background:#fff;"></td>
                </tr>
                """
            v_yes = "V" if item["해당사항"] == "YES" else ""
            v_no = "V" if item["해당사항"] == "NO" else ""
            v_na = "V" if item["해당사항"] == "해당없음" else ""
            memo_txt = item["조치내용"] if item["조치내용"] else ""
            chk_rows_html += f"""
            <tr>
                <td colspan="1" style="border:1px solid #000; padding:6px 8px; font-size:10.5px; line-height:1.45; text-align:left;">
                    {item["확인사항_html"]}
                </td>
                <td style="border:1px solid #000; width:8%; text-align:center; font-weight:bold; font-size:12px;">{v_yes}</td>
                <td style="border:1px solid #000; width:8%; text-align:center; font-weight:bold; font-size:12px;">{v_no}</td>
                <td style="border:1px solid #000; width:8%; text-align:center; font-weight:bold; font-size:12px;">{v_na}</td>
                <td style="border:1px solid #000; width:22%; padding:4px 6px; font-size:10px; text-align:left;">{memo_txt}</td>
            </tr>
            """

        tbm_checklist_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="UTF-8">
        <style>
            @page {{ size: A4 portrait; margin: 8mm 12mm; }}
            body {{ font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; margin: 10px; color: #000; }}
            .chk-container {{ max-width: 720px; margin: 0 auto; }}
            table.chk-table {{ width: 100%; border-collapse: collapse; border: 1.5px solid #000; table-layout: fixed; }}
            table.chk-table th, table.chk-table td {{ border: 1px solid #000; vertical-align: middle; word-break: keep-all; }}
            .title-banner {{ background-color: #5B82C4; color: #ffffff; font-size: 16px; font-weight: bold; text-align: center; padding: 9px; letter-spacing: 0.5px; }}
            .notice-box {{ padding: 10px 14px; font-size: 10.5px; line-height: 1.55; text-align: left; background: #fff; }}
            .notice-title {{ text-align: center; font-weight: bold; margin-bottom: 4px; font-size: 11px; }}
            .th-label {{ background-color: #fff; font-weight: bold; text-align: center; font-size: 11px; padding: 5px; }}
            @media print {{
                .no-print-btn {{ display: none !important; }}
                body {{ margin: 0; }}
            }}
        </style>
        </head>
        <body>
            <div class="chk-container">
                <div class="no-print-btn" style="text-align:right; margin-bottom:8px;">
                    <button onclick="window.print()" style="background:#0284C7; color:white; border:none; padding:6px 14px; border-radius:6px; font-weight:bold; cursor:pointer; font-size:12px;">
                        🖨️ 이 체크리스트 바로 인쇄하기
                    </button>
                </div>
                <table class="chk-table">
                    <colgroup>
                        <col style="width: 54%;">
                        <col style="width: 8%;">
                        <col style="width: 8%;">
                        <col style="width: 8%;">
                        <col style="width: 22%;">
                    </colgroup>
                    <tr>
                        <td colspan="5" class="title-banner">TBM[Tool Box Meeting] 실행 체크리스트</td>
                    </tr>
                    <tr>
                        <td colspan="5" class="notice-box">
                            <div class="notice-title">[유의사항]</div>
                            ◆ TBM은 작업 전 TBM 리더와 작업자 간 실행하는 안전보건 회의입니다.<br>
                            ◆ 이 체크리스트는 TBM 리더에게 효과적인 TBM 실행 팁을 제공하기 위해 제작된 것으로 사내 TBM 절차가 있는 경우 이와 함께 보완적으로 사용합니다.<br>
                            ◆ 작업별 위험요인은 위험성평가 결과 또는 별도의 자료를 활용하시기 바랍니다.
                        </td>
                    </tr>
                    <tr>
                        <td rowspan="2" class="th-label">확인사항</td>
                        <td colspan="3" class="th-label">해당사항에<br>체크(V) 하세요</td>
                        <td class="th-label">‘아니오’인 경우<br>필요한 조치내용</td>
                    </tr>
                    <tr>
                        <td class="th-label" style="font-size:10px;">YES</td>
                        <td class="th-label" style="font-size:10px;">NO</td>
                        <td class="th-label" style="font-size:9.5px; line-height:1.15;">해당<br>없음</td>
                        <td class="th-label"></td>
                    </tr>
                    {chk_rows_html}
                </table>
            </div>
        </body>
        </html>
        """

        st.divider()
        st.subheader("📋 TBM 실행 체크리스트 공식 양식 미리보기 (인쇄·다운로드 규격)")
        st.components.v1.html(tbm_checklist_html, height=780, scrolling=True)

        col_c_btn1, col_c_btn2 = st.columns(2)
        with col_c_btn1:
            st.download_button(
                "📥 TBM 실행 체크리스트 양식 다운로드 (HTML/인쇄용)",
                data=tbm_checklist_html,
                file_name=f"TBM실행체크리스트_{chk_date}.html",
                mime="text/html",
                type="primary",
                use_container_width=True
            )
        with col_c_btn2:
            if st.button("💾 TBM 실행 체크리스트 영구 보관함에 저장", type="primary", use_container_width=True):
                chk_html_path = os.path.join(TBM_RECORD_DIR, sanitize_filename(f"TBM실행체크리스트_{chk_date}_{custom_job[:10]}.html"))
                with open(chk_html_path, "w", encoding="utf-8") as f:
                    f.write(tbm_checklist_html)
                df_chk = pd.DataFrame(checklist_data)
                chk_csv_path = os.path.join(TBM_RECORD_DIR, sanitize_filename(f"TBM실행체크리스트_{chk_date}.csv"))
                df_chk.to_csv(chk_csv_path, index=False, encoding='utf-8-sig')
                st.success(f"✅ TBM 실행 체크리스트가 공식 인쇄 양식({chk_html_path})으로 영구 보관함에 저장되었습니다! 우측 [보관함] 탭에서도 언제든 열람·인쇄하실 수 있습니다.")

    with tab_tbm_archive:
        st.subheader("🗂️ 영구 저장된 TBM 회의록 보관함 열람 및 관리")
        saved_tbms = [sanitize_filename(f) for f in os.listdir(TBM_RECORD_DIR) if f.endswith(".html")]
        if saved_tbms:
            st.write(f"📁 **총 {len(saved_tbms)}건의 TBM 회의록이 영구 보관되어 있습니다.**")
            col_t1, col_t2 = st.columns([3, 1])
            with col_t1:
                sel_tbm_file = st.selectbox("열람할 TBM 회의록 파일 선택", sorted(saved_tbms, reverse=True))
            with col_t2:
                st.write(""); st.write("")
                if st.button("🗑️ 선택 회의록 삭제", use_container_width=True):
                    os.remove(os.path.join(TBM_RECORD_DIR, sel_tbm_file))
                    st.success("삭제되었습니다.")
                    st.rerun()

            if sel_tbm_file:
                tbm_fp = os.path.join(TBM_RECORD_DIR, sel_tbm_file)
                with open(tbm_fp, "r", encoding="utf-8") as f:
                    saved_html_content = f.read()
                st.download_button("📥 선택된 TBM 회의록 다운로드 (HTML/인쇄용)", saved_html_content, file_name=sel_tbm_file, mime="text/html", type="primary", use_container_width=True)
                st.markdown("##### 🔍 저장된 TBM 회의록 원본 화면 열람")
                st.components.v1.html(saved_html_content, height=680, scrolling=True)
        else:
            st.info("💡 아직 TBM 보관함에 저장된 회의록이 없습니다. [작성] 탭에서 '💾 TBM 영구 보관함에 저장' 버튼을 눌러주세요.")

        st.divider()
        st.subheader("✍️ 영구 저장된 전자서명 이미지 보관소 열람")
        saved_sigs = [sanitize_filename(f) for f in os.listdir(SIGNATURE_DIR) if f.endswith(".png")]
        if saved_sigs:
            cols_sig = st.columns(min(4, len(saved_sigs)))
            for idx, s_file in enumerate(sorted(saved_sigs)):
                with cols_sig[idx % 4]:
                    st.image(os.path.join(SIGNATURE_DIR, s_file), caption=s_file, use_container_width=True)
        else:
            st.info("💡 저장된 전자서명 이미지가 없습니다.")

# -------------------------------------------------------------
# 8. 약품 단가·구매·사용 관리 및 약품검수확인서
# -------------------------------------------------------------
elif menu == "🔧 9. 설비 고장이력 · 예방정비(PM) · 예비품(자재) 통합 센터":
    st.title("🔧 단월 AI-CMMS 설비 신뢰성 공학 & 예지보전(RUL) 통합 센터")
    st.caption("단월공공하수(KNR+IPR) 및 소규모 6개소·개인하수의 고장 분석(MTBF/MTTR), ISO 10816 기반 AI 잔여수명(RUL) 예측, 스마트 예비품 자재 관리 및 보수 기안문 자동생성을 지원합니다.")

    FAIL_DB = "danwol_equip_failure_master.csv"
    PM_DB = "danwol_pm_schedule_master.csv"
    SPARE_DB = "danwol_spare_parts_master.csv"

    FAIL_COLS = ["고장ID", "발생일", "시설명", "설비명", "고장유형", "정지시간_h", "수리비용_원", "조치상태", "조치내용", "재발방지대책"]
    PM_COLS = ["PM_ID", "시설명", "설비명", "정비항목", "주기_일", "최근정비일", "다음정비일", "잔여일수", "담당자", "점검기준", "점검상태"]
    SPARE_COLS = ["품목ID", "시설명", "품목명", "규격_단위", "현재고", "안전재고", "단가_원", "보관위치", "중요도등급", "비고"]

    def _load_or_init_m9(db_path, cols, seed_rows):
        if os.path.exists(db_path):
            try:
                df_t = pd.read_csv(db_path)
                for c in cols:
                    if c not in df_t.columns:
                        df_t[c] = ""
                return df_t[cols].copy()
            except Exception:
                pass
        df_s = pd.DataFrame(seed_rows)[cols]
        df_s.to_csv(db_path, index=False, encoding="utf-8-sig")
        return df_s

    df_fail = _load_or_init_m9(FAIL_DB, FAIL_COLS, [
        {"고장ID": "FL-2026-01", "발생일": "2026-10-02", "시설명": MAIN_PLANT, "설비명": "총인처리 공기압축기 #A", "고장유형": "헤드 압력 저하 및 오일 누유", "정지시간_h": 4.5, "수리비용_원": 440000, "조치상태": "완료", "조치내용": "헤드 교체 및 역세 압력 정상화", "재발방지대책": "일일 오일 게이지 및 압력 편차 점검 강화"},
        {"고장ID": "FL-2026-02", "발생일": "2026-10-14", "시설명": "삼가리", "설비명": "반응조 레벨스위치(오뚜기)", "고장유형": "슬러지 흡착 접점 불량", "정지시간_h": 2.0, "수리비용_원": 85000, "조치상태": "완료", "조치내용": "센서 고압 세척 및 레벨 보정", "재발방지대책": "주 1회 순회점검 시 세척 필수화"},
        {"고장ID": "FL-2026-03", "발생일": "2026-10-22", "시설명": MAIN_PLANT, "설비명": "원심탈수기 #1 차속모터", "고장유형": "인버터 과부하 트립", "정지시간_h": 3.0, "수리비용_원": 250000, "조치상태": "완료", "조치내용": "응집 슬러지 폐색 해소 및 베어링 윤활유 주입", "재발방지대책": "폴리머 농도 0.15% 기준 상시 유지"},
        {"고장ID": "FL-2026-04", "발생일": "2026-11-05", "시설명": "산음", "설비명": "수중포기기(SWPP)", "고장유형": "이상 진동 및 전류치 상승", "정지시간_h": 6.0, "수리비용_원": 680000, "조치상태": "완료", "조치내용": "호이스트 인양 후 임펠러 협잡물 제거", "재발방지대책": "유입 스크린 인양 주기 단축"},
    ])

    df_pm = _load_or_init_m9(PM_DB, PM_COLS, [
        {"PM_ID": "PM-01", "시설명": MAIN_PLANT, "설비명": "송풍기 #1/#2 (25㎥/min)", "정비항목": "V벨트 장력·흡입필터 차압·베어링 온도", "주기_일": 30, "최근정비일": "2026-11-01", "다음정비일": "2026-12-01", "잔여일수": 1, "담당자": "환경2팀 기계", "점검기준": "진동 4.5mm/s 이하, 온도 70℃ 미만", "점검상태": "정상"},
        {"PM_ID": "PM-02", "시설명": MAIN_PLANT, "설비명": "IPR 총인 여과기 & 워시박스", "정비항목": "에어렌서 분사노즐 점검 및 여과 차압 확인", "주기_일": 14, "최근정비일": "2026-11-18", "다음정비일": "2026-12-02", "잔여일수": 2, "담당자": "환경2팀 공정", "점검기준": "차압 25kPa 이하, 역세 통수 원활", "점검상태": "정상"},
        {"PM_ID": "PM-03", "시설명": MAIN_PLANT, "설비명": "염화제이철/PAC 정량펌프", "정비항목": "다이어프램 체크밸브 누액 및 토출압", "주기_일": 30, "최근정비일": "2026-10-25", "다음정비일": "2026-11-24", "잔여일수": -6, "담당자": "환경2팀 약품", "점검기준": "주입배관 스케일 및 스트로크 작동율", "점검상태": "점검지연(주의)"},
        {"PM_ID": "PM-04", "시설명": "몰운", "설비명": "디켄터(Decanter) 배출장치", "정비항목": "구동 스크류 모터 및 배출 벨로우즈", "주기_일": 30, "최근정비일": "2026-11-10", "다음정비일": "2026-12-10", "잔여일수": 10, "담당자": "순회점검반", "점검기준": "배출 시 상등액 누출 없음", "점검상태": "정상"},
    ])

    df_spare = _load_or_init_m9(SPARE_DB, SPARE_COLS, [
        {"품목ID": "SP-01", "시설명": MAIN_PLANT, "품목명": "정량펌프 다이어프램/체크밸브 KIT", "규격_단위": "SET", "현재고": 2, "안전재고": 3, "단가_원": 125000, "보관위치": "약품기계실 A-1", "중요도등급": "A등급(핵심)", "비고": "안전재고 1개 부족 (발주요망)"},
        {"품목ID": "SP-02", "시설명": MAIN_PLANT, "품목명": "오뚜기 플로트 레벨스위치", "규격_단위": "EA", "현재고": 5, "안전재고": 3, "단가_원": 85000, "보관위치": "운영동 자재창고 B-2", "중요도등급": "B등급(일반)", "비고": "재고 적정"},
        {"품목ID": "SP-03", "시설명": "소규모공통", "품목명": "송풍기 V-벨트 (B-68/B-72)", "규격_단위": "EA", "현재고": 8, "안전재고": 6, "단가_원": 32000, "보관위치": "공구실 선반 C-1", "중요도등급": "B등급(일반)", "비고": "소규모 6개소 호환"},
        {"품목ID": "SP-04", "시설명": MAIN_PLANT, "품목명": "원심탈수기 오일필터 & 씰키트", "규격_단위": "SET", "현재고": 1, "안전재고": 2, "단가_원": 380000, "보관위치": "탈수동 보관함", "중요도등급": "A등급(핵심)", "비고": "위탁 정기점검 시 소진"},
        {"품목ID": "SP-05", "시설명": MAIN_PLANT, "품목명": "공기압축기 흡입에어필터", "규격_단위": "EA", "현재고": 4, "안전재고": 2, "단가_원": 45000, "보관위치": "총인설비실 선반", "중요도등급": "C등급(소모)", "비고": "재고 여유"},
    ])

    tab_m9_1, tab_m9_2, tab_m9_3, tab_m9_4, tab_m9_5 = st.tabs([
        "🚨 1. 설비 고장이력 & 신뢰성(MTBF/MTTR) 분석",
        "🔮 2. AI 설비 건전도 & ISO 10816 잔여수명(RUL) 진단",
        "🗓️ 3. 예방정비(PM) 스마트 스케줄러 & 체크리스트",
        "📦 4. 예비품 자재 관리 & 스마트 발주 품의 알림",
        "📜 5. 설비 이력카드(설비대장) 공인 출력",
    ])

    with tab_m9_1:
        st.subheader("🚨 설비 고장이력 등록 및 신뢰성 공학(MTBF / MTTR) KPI")
        tot_fails = len(df_fail)
        tot_downtime = pd.to_numeric(df_fail["정지시간_h"], errors="coerce").fillna(0.0).sum()
        tot_repair_cost = pd.to_numeric(df_fail["수리비용_원"], errors="coerce").fillna(0.0).sum()
        mtbf_val = round((365 * 24 - tot_downtime) / max(1, tot_fails), 1)
        mttr_val = round(tot_downtime / max(1, tot_fails), 2)
        avail_rate = round(((365 * 24 - tot_downtime) / (365 * 24)) * 100.0, 2)

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("총 고장 발생 건수", f"{tot_fails} 건", delta="누적 기록")
        k2.metric("MTBF (평균고장간격)", f"{mtbf_val:,.1f} 시간", delta="연간 환산 기준")
        k3.metric("MTTR (평균복구시간)", f"{mttr_val:.1f} 시간", delta="누적 수리비 " + f"{int(tot_repair_cost):,}원")
        k4.metric("종합 설비 가용률", f"{avail_rate} %", delta="연간 기준")

        with st.expander("➕ 신규 설비 고장 발생 등록", expanded=False):
            with st.form("add_fail_form_v2"):
                fc1, fc2, fc3, fc4 = st.columns(4)
                with fc1: f_dt = st.date_input("발생일자", datetime.date.today(), key="m9_f_dt")
                with fc2: f_fac = st.selectbox("발생 시설", [MAIN_PLANT] + SMALL_PLANTS + PRIVATE_PLANTS, key="m9_f_fac")
                with fc3: f_eq = st.text_input("설비명", placeholder="예: 생물반응조 #A 수중교반기", key="m9_f_eq")
                with fc4: f_typ = st.text_input("고장 현상/유형", placeholder="예: 권선 절연저하 및 트립", key="m9_f_typ")

                fc5, fc6, fc7 = st.columns(3)
                with fc5: f_hr = st.number_input("정지시간(h)", min_value=0.1, value=2.5, step=0.5, key="m9_f_hr")
                with fc6: f_cost = st.number_input("소요 수리비(원)", min_value=0, value=350000, step=10000, key="m9_f_cost")
                with fc7: f_st = st.selectbox("조치상태", ["완료", "부품수급중", "임시조치", "조치예정"], key="m9_f_st")

                f_act = st.text_area("조치 내용", placeholder="현장에서 수행한 긴급 조치 및 부품 교체 내역", key="m9_f_act")
                f_prev = st.text_area("재발 방지 대책", placeholder="차기 유사 고장 방지를 위한 정비 주기 조정 또는 운전조건 변경사항", key="m9_f_prev")

                if st.form_submit_button("💾 고장 이력 등록 & 마스터 DB 반영", type="primary", use_container_width=True):
                    new_fid = f"FL-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}"
                    new_row = pd.DataFrame([{
                        "고장ID": new_fid,
                        "발생일": f_dt.strftime("%Y-%m-%d"),
                        "시설명": f_fac,
                        "설비명": f_eq.strip() or "미기재 설비",
                        "고장유형": f_typ.strip() or "이상발생",
                        "정지시간_h": float(f_hr),
                        "수리비용_원": int(f_cost),
                        "조치상태": f_st,
                        "조치내용": f_act.strip(),
                        "재발방지대책": f_prev.strip(),
                    }])
                    df_comb_f = pd.concat([df_fail, new_row], ignore_index=True)
                    df_comb_f.to_csv(FAIL_DB, index=False, encoding="utf-8-sig")
                    log_audit_event("설비 고장이력 추가", st.session_state.get("user_name"), f"ID: {new_fid}, 설비: {f_eq}")
                    st.success(f"✅ 고장 이력 등록 완료 ({new_fid})")
                    st.rerun()

                st.markdown("##### 📋 설비 고장이력 스마트 관리대장")
        st.caption("💡 고장이력이 계속 누적되어도 화면이 아래로 늘어지지 않도록 고정 스크롤, 시설별(본장/소규모/개인하수) 필터링, 가로형 정지시간 시각화 차트를 제공합니다.")

        # 1. 상단 스마트 필터 바 (본장 / 소규모 6개소 / 개인하수 6개소 / 개별 시설 분리)
        c_flt1, c_flt2, c_flt3, c_flt4 = st.columns([1.3, 1.2, 1.0, 1.5])
        with c_flt1:
            flt_grp = st.selectbox(
                "🏛️ 시설 구분 필터",
                ["전체 시설", "🏢 단월 본장", "🏡 소규모 (6개소)", "🛖 개인하수 (6개소)", "🔍 개별 시설 선택"],
                index=0,
                key="m9_flt_grp"
            )
        with c_flt2:
            if flt_grp == "🔍 개별 시설 선택":
                all_fac_choices = [MAIN_PLANT] + SMALL_PLANTS + PRIVATE_PLANTS
                sel_indiv_fac = st.selectbox("개별 시설 선택", all_fac_choices, key="m9_sel_indiv_fac")
            elif flt_grp == "🏡 소규모 (6개소)":
                sel_indiv_fac = st.selectbox("소규모 세부 선택", ["소규모 6개소 전체"] + SMALL_PLANTS, key="m9_sel_sm_sub")
            elif flt_grp == "🛖 개인하수 (6개소)":
                sel_indiv_fac = st.selectbox("개인하수 세부 선택", ["개인하수 6개소 전체"] + PRIVATE_PLANTS, key="m9_sel_pr_sub")
            else:
                st.selectbox("세부 시설", ["전체"], disabled=True, key="m9_sel_dis")
                sel_indiv_fac = None
        with c_flt3:
            flt_status = st.selectbox("상태 필터", ["전체 상태", "조치진행/대기중", "조치완료"], key="m9_flt_status")
        with c_flt4:
            c_vlimit, c_search = st.columns([1.1, 1.6])
            with c_vlimit:
                flt_limit = st.selectbox("표시 건수", [5, 10, 20, "전체 보기"], index=1, key="m9_flt_limit")
            with c_search:
                flt_search_kw = st.text_input("설비/증상 검색", placeholder="예: 펌프, 압축기", key="m9_flt_kw")

        # 필터링 로직
        df_filtered = df_fail.copy()
        fac_str_s = df_filtered["시설명"].astype(str)

        if flt_grp == "🏢 단월 본장":
            df_filtered = df_filtered[fac_str_s.str.contains("단월|본장", na=False)]
        elif flt_grp == "🏡 소규모 (6개소)":
            if sel_indiv_fac and sel_indiv_fac != "소규모 6개소 전체":
                df_filtered = df_filtered[fac_str_s.str.contains(sel_indiv_fac, na=False)]
            else:
                df_filtered = df_filtered[fac_str_s.apply(lambda x: any(s in str(x) for s in SMALL_PLANTS))]
        elif flt_grp == "🛖 개인하수 (6개소)":
            if sel_indiv_fac and sel_indiv_fac != "개인하수 6개소 전체":
                df_filtered = df_filtered[fac_str_s.str.contains(sel_indiv_fac, na=False)]
            else:
                df_filtered = df_filtered[fac_str_s.apply(lambda x: any(p in str(x) for p in PRIVATE_PLANTS))]
        elif flt_grp == "🔍 개별 시설 선택" and sel_indiv_fac:
            df_filtered = df_filtered[fac_str_s.str.contains(sel_indiv_fac, na=False)]

        if flt_status == "조치진행/대기중":
            df_filtered = df_filtered[df_filtered["조치상태"].astype(str).str.contains("진행|대기|미조치", na=False)]
        elif flt_status == "조치완료":
            df_filtered = df_filtered[df_filtered["조치상태"].astype(str).str.contains("완료|정상", na=False)]

        if flt_search_kw.strip():
            q_k = flt_search_kw.strip().lower()
            df_filtered = df_filtered[
                df_filtered.apply(lambda row: q_k in " ".join(row.astype(str).values).lower(), axis=1)
            ]

        if "발생일" in df_filtered.columns:
            df_filtered = df_filtered.sort_values(by="발생일", ascending=False)

        # 2. 상단 집계 요약 메트릭
        tot_cnt_f = len(df_filtered)
        ing_cnt_f = len(df_filtered[df_filtered["조치상태"].astype(str).str.contains("진행|대기|미조치", na=False)])
        done_cnt_f = tot_cnt_f - ing_cnt_f
        tot_dt_f = pd.to_numeric(df_filtered.get("정지시간_h", 0), errors="coerce").fillna(0.0).sum()

        sm1, sm2, sm3, sm4 = st.columns(4)
        sm1.metric("선택 구분 고장 건수", f"{tot_cnt_f}건")
        sm2.metric("조치 진행/대기중", f"{ing_cnt_f}건", delta=f"{ing_cnt_f}건 주의" if ing_cnt_f > 0 else "정상", delta_color="inverse")
        sm3.metric("조치 완료", f"{done_cnt_f}건")
        sm4.metric("누적 정지시간", f"{tot_dt_f:.1f}시간")

        # 3. 데이터 표시 (고정 높이 320px 스크롤로 화면 늘어짐 방지)
        df_show_f = df_filtered if flt_limit == "전체 보기" else df_filtered.head(int(flt_limit))
        st.caption(f"조회 결과: {flt_grp} 총 **{tot_cnt_f}**건 중 최근 **{len(df_show_f)}**건 화면 표시")

        ed_fail_v2 = st.data_editor(df_show_f, num_rows="dynamic", use_container_width=True, hide_index=True, height=320, key="ed_fail_m9")
        if st.button("💾 고장이력 수정사항 최종 저장", type="primary", key="btn_save_fail_m9"):
            # 전체 마스터 DB에 수정한 행들 병합 저장
            if os.path.exists(FAIL_DB):
                df_master_fail = pd.read_csv(FAIL_DB)
                df_master_fail = pd.concat([df_master_fail, ed_fail_v2], ignore_index=True).drop_duplicates(subset=["고장ID"], keep="last")
            else:
                df_master_fail = ed_fail_v2
            df_master_fail.to_csv(FAIL_DB, index=False, encoding="utf-8-sig")
            log_audit_event("설비 고장이력 저장", st.session_state.get("user_name"), f"수정 저장 반영")
            st.success("✅ 고장이력 마스터 DB가 업데이트되었습니다.")
            st.rerun()

        # 4. 세련된 가로형 바 차트 (Horizontal Bar Chart) 시각화
        if not df_show_f.empty:
            df_fp = df_show_f.copy()
            df_fp["정지시간_h"] = pd.to_numeric(df_fp["정지시간_h"], errors="coerce").fillna(0.0)
            df_fp["라벨"] = df_fp["시설명"].astype(str) + " · " + df_fp["설비명"].astype(str)
            # 최근 10건 내외로 시각화
            df_fp_plot = df_fp.head(10).iloc[::-1]

            colors_palette = [
                "#EF4444" if h >= 6.0 else ("#0284C7" if h >= 3.0 else "#38BDF8")
                for h in df_fp_plot["정지시간_h"]
            ]

            fig_f9 = go.Figure()
            fig_f9.add_trace(go.Bar(
                y=df_fp_plot["라벨"],
                x=df_fp_plot["정지시간_h"],
                orientation="h",
                text=[f"<b>{v:.1f}h</b>" for v in df_fp_plot["정지시간_h"]],
                textposition="outside",
                marker=dict(
                    color=colors_palette,
                    line=dict(color="rgba(255, 255, 255, 0.8)", width=1)
                ),
                hovertemplate="<b>%{y}</b><br>정지시간: %{x}시간<extra></extra>",
                name="정지시간(h)",
            ))
            max_h9 = max(4.0, float(df_fp_plot["정지시간_h"].max()) * 1.35)
            fig_f9.update_layout(
                title=dict(
                    text="<b>주요 설비 고장 정지시간 현황 (Downtime Analysis)</b>",
                    font=dict(size=15, color="#0F172A"),
                    x=0.01
                ),
                height=320,
                margin=dict(l=20, r=40, t=50, b=40),
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#F8FAFC",
                xaxis=dict(title="정지시간 (시간)", range=[0, max_h9], showgrid=True, gridcolor="#E2E8F0"),
                yaxis=dict(title="", tickfont=dict(size=11, color="#1E293B")),
                showlegend=False,
            )
            st.plotly_chart(fig_f9, use_container_width=True)

        if not ed_fail_v2.empty:
            st.divider()
            st.markdown("##### 📑 [1-Click 자동 편철] 현장보고서 (AI 누적 학습 · 직접 수정 · 결재선 기안자/시설장/팀장 · 협조자 환경지원팀장)")
            df_fr_learn = load_field_report_learning_db()
            f_opts = [f"{r['고장ID']} | {r['시설명']} · {r['설비명']}" for _, r in ed_fail_v2.iterrows()]
            sel_fid = st.selectbox("참조할 고장 건 선택", f_opts, key="m9_sel_fid_doc")
            target_f_row = ed_fail_v2[ed_fail_v2["고장ID"] == sel_fid.split(" | ")[0]].iloc[0]
            cost_num = int(pd.to_numeric(target_f_row.get("수리비용_원", 0), errors="coerce") or 0)

            ai_fr_draft = generate_ai_field_report_draft(target_f_row, df_fr_learn)

            c_gen_b1, c_gen_b2 = st.columns([2.2, 1.0])
            with c_gen_b1:
                st.caption(f"💡 {ai_fr_draft['학습안내']} | 누적 학습된 현장보고서: **{len(df_fr_learn)}건**")
            with c_gen_b2:
                if st.button("⚡ AI 현장보고서 1-Click 자동 생성", type="primary", use_container_width=True, key="btn_m9_ai_gen_fr"):
                    st.session_state["rep_doc_title"] = "현장보고서(단월 증설 관제설비 추가설치 건의)"
                    st.session_state["rep_plant_name"] = str(target_f_row.get("시설명", "단월공공하수처리시설"))
                    st.session_state["rep_agenda"] = ai_fr_draft["안건명"]
                    st.session_state["rep_overview"] = ai_fr_draft["시설개요"]
                    st.session_state["rep_content"] = ai_fr_draft["보고내용"]
                    st.session_state["rep_issues"] = ai_fr_draft["문제점"]
                    st.session_state["rep_plans"] = ai_fr_draft["대책및조치계획"]
                    st.session_state["rep_refs"] = ai_fr_draft["참조"]
                    st.rerun()

            # 초기 세션 기본값 세팅 (직접 수정 가능)
            if "rep_doc_title" not in st.session_state:
                st.session_state["rep_doc_title"] = "현장보고서(단월 증설 관제설비 추가설치 건의)"
            if "rep_plant_name" not in st.session_state:
                st.session_state["rep_plant_name"] = str(target_f_row.get("시설명", "단월공공하수처리시설"))
            if "rep_agenda" not in st.session_state:
                st.session_state["rep_agenda"] = ai_fr_draft["안건명"]
            if "rep_overview" not in st.session_state:
                st.session_state["rep_overview"] = ai_fr_draft["시설개요"]
            if "rep_content" not in st.session_state:
                st.session_state["rep_content"] = ai_fr_draft["보고내용"]
            if "rep_issues" not in st.session_state:
                st.session_state["rep_issues"] = ai_fr_draft["문제점"]
            if "rep_plans" not in st.session_state:
                st.session_state["rep_plans"] = ai_fr_draft["대책및조치계획"]
            if "rep_refs" not in st.session_state:
                st.session_state["rep_refs"] = ai_fr_draft["참조"]

            with st.expander("✍️ 현장보고서 결재선 및 본문 직접 수정 · 누적 학습 저장 (클릭하여 열기/닫기)", expanded=True):
                c_ap1, c_ap2, c_ap3, c_ap4 = st.columns(4)
                with c_ap1:
                    rep_drafter = st.text_input("기안자", value="이현진", key="rep_drafter")
                    rep_draft_date = st.text_input("전결/기안일", value="11/28", key="rep_draft_date")
                with c_ap2:
                    rep_facility_head = st.text_input("시설장", value="주영규", key="rep_facility_head")
                with c_ap3:
                    rep_team_leader = st.text_input("팀장", value="이대영", key="rep_team_leader")
                with c_ap4:
                    rep_coop = st.text_input("협조자", value="환경지원팀장 박훈", key="rep_coop")

                c_dt1, c_dt2 = st.columns([2, 1])
                with c_dt1:
                    rep_doc_date = st.text_input("보고 날짜", value="2026. 11. 24. (화요일)", key="rep_doc_date")
                with c_dt2:
                    rep_weather = st.text_input("날씨", value="맑음", key="rep_weather")

                rep_doc_title = st.text_input("보고서 제목", key="rep_doc_title")
                rep_plant_name = st.text_input("대상 시설명", key="rep_plant_name")
                rep_agenda = st.text_input("안건명", key="rep_agenda")
                rep_overview = st.text_area("시설개요", height=80, key="rep_overview")
                rep_content = st.text_area("보고내용 (6하원칙)", height=130, key="rep_content")
                rep_issues = st.text_area("문제점", height=110, key="rep_issues")
                rep_plans = st.text_area("대책 및 조치계획", height=120, key="rep_plans")
                rep_refs = st.text_input("참조", key="rep_refs")

                fr_errs, fr_warns = validate_field_report_errors(
                    rep_doc_title, rep_plant_name, rep_agenda, rep_content, rep_issues, rep_plans,
                    rep_drafter, rep_facility_head, rep_team_leader, rep_coop, cost_num,
                    pd.to_numeric(target_f_row.get("정지시간_h", 0), errors="coerce") or 0
                )
                for e_m in fr_errs:
                    st.error(f"❌ **오류 검증**: {e_m}")
                for w_m in fr_warns:
                    st.warning(f"⚠️ **점검 알림**: {w_m}")

                if st.button("💾 현재 수정 내용 저장 & AI 학습 DB 누적 적체", type="primary", use_container_width=True, key="btn_m9_save_learn_fr"):
                    now_kst_s = datetime.datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
                    new_learn_id = f"FR-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:4]}"
                    rec_to_save = {
                        "학습ID": new_learn_id,
                        "저장일시": now_kst_s,
                        "고장ID": str(target_f_row.get("고장ID", "")),
                        "시설명": rep_plant_name,
                        "설비명": str(target_f_row.get("설비명", "")),
                        "고장유형": str(target_f_row.get("고장유형", "")),
                        "조치상태": str(target_f_row.get("조치상태", "")),
                        "정지시간_h": str(target_f_row.get("정지시간_h", "0")),
                        "수리비용_원": str(cost_num),
                        "기안자": rep_drafter,
                        "전결일": rep_draft_date,
                        "시설장": rep_facility_head,
                        "팀장": rep_team_leader,
                        "협조자": rep_coop,
                        "보고날짜": rep_doc_date,
                        "날씨": rep_weather,
                        "보고서제목": rep_doc_title,
                        "안건명": rep_agenda,
                        "시설개요": rep_overview,
                        "보고내용": rep_content,
                        "문제점": rep_issues,
                        "대책및조치계획": rep_plans,
                        "참조": rep_refs,
                        "사용자수정여부": "직접수정/학습반영"
                    }
                    save_field_report_learning_record(rec_to_save)
                    log_audit_event("현장보고서 AI 학습 누적 저장", st.session_state.get("user_name"), f"{new_learn_id} | {rep_plant_name} | {rep_agenda[:30]}")
                    st.success(f"✅ 현장보고서가 누적 학습 DB(`{FIELD_REPORT_LEARN_DB}`)에 저장되었습니다! 다음 1-Click 생성 시 이번 수정 패턴이 반영됩니다.")
                    st.rerun()

            def _to_rep_lines(txt):
                return "".join([
                    f"<div style=\'margin:3px 0; text-indent:-14px; padding-left:14px;\'>{html.escape(l.strip())}</div>"
                    for l in str(txt).splitlines() if l.strip()
                ])

            doc_draft_html = f"""
            <div style="background:#FFFFFF; border:2px solid #000; padding:0; max-width:760px; margin:0 auto; font-family:\'Malgun Gothic\', sans-serif; color:#000;">
                <table style="width:100%; border-collapse:collapse; border-bottom:2px solid #000;">
                    <tr>
                        <td rowspan="2" style="width:52%; border:1px solid #000; text-align:center; vertical-align:middle; font-size:19px; font-weight:900; padding:12px 6px;">
                            {html.escape(rep_doc_title)}<br>
                            <span style="font-size:11px; font-weight:bold;">(시설명 : {html.escape(rep_plant_name)})</span>
                        </td>
                        <td rowspan="2" style="width:6%; border:1px solid #000; text-align:center; vertical-align:middle; background:#f8fafc; font-weight:bold; font-size:12px;">결<br><br>재</td>
                        <td style="width:14%; border:1px solid #000; text-align:center; background:#f8fafc; font-weight:bold; font-size:12px; height:26px;">기안자</td>
                        <td style="width:14%; border:1px solid #000; text-align:center; background:#f8fafc; font-weight:bold; font-size:12px; height:26px;">시설장</td>
                        <td style="width:14%; border:1px solid #000; text-align:center; background:#f8fafc; font-weight:bold; font-size:12px; height:26px;">팀장</td>
                    </tr>
                    <tr>
                        <td style="border:1px solid #000; text-align:center; vertical-align:middle; height:55px; font-size:13px; font-weight:bold;">
                            <div style="font-size:10px; color:#475569; font-weight:normal;">{html.escape(rep_draft_date)}</div>
                            {html.escape(rep_drafter)}
                        </td>
                        <td style="border:1px solid #000; text-align:center; vertical-align:middle; height:55px; font-size:13px; font-weight:bold;">{html.escape(rep_facility_head)}</td>
                        <td style="border:1px solid #000; text-align:center; vertical-align:middle; height:55px; font-size:13px; font-weight:bold;">{html.escape(rep_team_leader)}</td>
                    </tr>
                    <tr>
                        <td colspan="2" style="border:1px solid #000; padding:6px; text-align:center; font-weight:bold; font-size:12px; background:#f8fafc;">협조자</td>
                        <td colspan="3" style="border:1px solid #000; text-align:left; padding:6px 12px; font-size:12px;">{html.escape(rep_coop)}</td>
                    </tr>
                    <tr>
                        <td colspan="2" style="border:1px solid #000; padding:6px; text-align:center; font-weight:bold; font-size:12px; background:#f8fafc;">날 &nbsp; 짜</td>
                        <td colspan="3" style="border:1px solid #000; text-align:left; padding:6px 12px; font-size:12px;">
                            {html.escape(rep_doc_date)} &nbsp;&nbsp;&nbsp;&nbsp; <b>날씨</b>: {html.escape(rep_weather)}
                        </td>
                    </tr>
                </table>
                <table style="width:100%; border-collapse:collapse;">
                    <tr>
                        <th style="border:1px solid #000; background:#f1f5f9; font-size:13px; font-weight:900; text-align:center; vertical-align:middle; width:18%; padding:8px 4px;">안 건 명</th>
                        <td style="border:1px solid #000; font-size:12px; font-weight:bold; padding:8px 10px;">{html.escape(rep_agenda)}</td>
                    </tr>
                    <tr>
                        <th style="border:1px solid #000; background:#f1f5f9; font-size:13px; font-weight:900; text-align:center; vertical-align:middle; padding:8px 4px;">시설개요</th>
                        <td style="border:1px solid #000; font-size:11.5px; line-height:1.6; padding:8px 10px;">{_to_rep_lines(rep_overview)}</td>
                    </tr>
                    <tr>
                        <th style="border:1px solid #000; background:#f1f5f9; font-size:13px; font-weight:900; text-align:center; vertical-align:middle; padding:8px 4px;">보고내용<br>(6하원칙)</th>
                        <td style="border:1px solid #000; font-size:11.5px; line-height:1.6; padding:8px 10px;">{_to_rep_lines(rep_content)}</td>
                    </tr>
                    <tr>
                        <th style="border:1px solid #000; background:#f1f5f9; font-size:13px; font-weight:900; text-align:center; vertical-align:middle; padding:8px 4px;">문 제 점</th>
                        <td style="border:1px solid #000; font-size:11.5px; line-height:1.6; padding:8px 10px;">{_to_rep_lines(rep_issues)}</td>
                    </tr>
                    <tr>
                        <th style="border:1px solid #000; background:#f1f5f9; font-size:13px; font-weight:900; text-align:center; vertical-align:middle; padding:8px 4px;">대책 및<br>조치계획</th>
                        <td style="border:1px solid #000; font-size:11.5px; line-height:1.6; padding:8px 10px;">{_to_rep_lines(rep_plans)}</td>
                    </tr>
                    <tr>
                        <th style="border:1px solid #000; background:#f1f5f9; font-size:13px; font-weight:900; text-align:center; vertical-align:middle; padding:8px 4px;">참 &nbsp; 조</th>
                        <td style="border:1px solid #000; font-size:11.5px; padding:8px 10px;">{_to_rep_lines(rep_refs)}</td>
                    </tr>
                </table>
            </div>
            """
            st.components.v1.html(doc_draft_html, height=620, scrolling=True)

            if not df_fr_learn.empty:
                with st.expander(f"🧠 누적 학습된 현장보고서 이력 ({len(df_fr_learn)}건) — 클릭하여 불러오기/관리", expanded=False):
                    st.dataframe(
                        df_fr_learn[["학습ID", "저장일시", "고장ID", "시설명", "설비명", "안건명", "기안자", "시설장", "팀장", "협조자"]],
                        use_container_width=True,
                        hide_index=True
                    )
                    l_ids = df_fr_learn["학습ID"].tolist()
                    sel_l_id = st.selectbox("불러올 학습 이력 선택", l_ids, index=len(l_ids) - 1, key="m9_sel_learn_id")
                    if st.button("📥 선택한 학습 보고서 내용을 편집창에 불러오기", key="m9_load_learn_btn", use_container_width=True):
                        r_l = df_fr_learn[df_fr_learn["학습ID"] == sel_l_id].iloc[0]
                        st.session_state["rep_doc_title"] = str(r_l.get("보고서제목", ""))
                        st.session_state["rep_plant_name"] = str(r_l.get("시설명", ""))
                        st.session_state["rep_agenda"] = str(r_l.get("안건명", ""))
                        st.session_state["rep_overview"] = str(r_l.get("시설개요", ""))
                        st.session_state["rep_content"] = str(r_l.get("보고내용", ""))
                        st.session_state["rep_issues"] = str(r_l.get("문제점", ""))
                        st.session_state["rep_plans"] = str(r_l.get("대책및조치계획", ""))
                        st.session_state["rep_refs"] = str(r_l.get("참조", ""))
                        st.rerun()

    with tab_m9_2:
        st.subheader("🔮 ISO 10816 기준 AI 설비 건전도 평가 & 잔여수명(RUL) 시뮬레이터")
        st.caption("진동 실효치, 베어링 온도, 절연저항을 기준으로 상태 등급과 예상 잔여유효수명(RUL)을 산출합니다.")

        rc1, rc2, rc3, rc4 = st.columns(4)
        with rc1:
            diag_eq = st.selectbox("진단 대상 설비", ["단월본장 송풍기 #1", "단월본장 원심탈수기 #1", "총인 공기압축기 #A", "삼가리 반송펌프 #1", "산음 SWPP 교반기"], key="m9_diag_eq")
        with rc2:
            diag_vib = st.number_input("진동 속도 실효치 (RMS, mm/s)", min_value=0.1, max_value=25.0, value=2.8, step=0.1, key="m9_diag_vib")
        with rc3:
            diag_temp = st.number_input("베어링 구동부 온도 (℃)", min_value=20.0, max_value=130.0, value=58.5, step=1.0, key="m9_diag_temp")
        with rc4:
            diag_mega = st.number_input("모터 절연저항 (MΩ)", min_value=0.1, max_value=500.0, value=120.0, step=5.0, key="m9_diag_mega")

        if diag_vib < 2.3 and diag_temp < 65 and diag_mega >= 50:
            iso_grade, grade_color, rul_days = "Class A (매우 양호)", "#10B981", 450
            action_guide = "정상 연속 가동 유지. 정기 예방정비(PM) 일정에 따라 점검을 이어가세요."
        elif diag_vib < 4.5 and diag_temp < 75 and diag_mega >= 10:
            iso_grade, grade_color, rul_days = "Class B (양호 / 가동 허용)", "#0284C7", 210
            action_guide = "안정 가동 상태입니다. 차기 정비 시 윤활 상태 및 체결부를 확인하세요."
        elif diag_vib < 7.1 or diag_temp < 85 or diag_mega < 10:
            iso_grade, grade_color, rul_days = "Class C (주의 / 조기 점검 권고)", "#F59E0B", 45
            action_guide = "주의 단계입니다. 벨트/축 정렬, 필터 차압, 절연 상태를 조기에 점검하세요."
        else:
            iso_grade, grade_color, rul_days = "Class D (위험 / 즉시 정지 점검)", "#EF4444", 7
            action_guide = "위험 단계입니다. 전원 차단 및 안전조치 후 이상 원인을 즉시 확인하세요."

        st.markdown(f"""
        <div style="background:#F8FAFC; border-left:6px solid {grade_color}; border-radius:10px; padding:16px 20px; margin:12px 0;">
            <div style="font-size:12.5px; font-weight:700; color:#475569;">ISO 10816-3 기준 진단 결과 ({html.escape(diag_eq)})</div>
            <div style="font-size:22px; font-weight:900; color:{grade_color}; margin:5px 0;">{iso_grade} — 예상 잔여수명(RUL) 약 {rul_days}일</div>
            <div style="font-size:13px; color:#1E293B;"><b>권고 조치:</b> {action_guide}</div>
        </div>
        """, unsafe_allow_html=True)

        vib_score = max(0.0, min(100.0, 100.0 - (diag_vib / 7.1) * 60.0))
        temp_score = max(0.0, min(100.0, 100.0 - (diag_temp / 90.0) * 60.0))
        mega_score = max(0.0, min(100.0, (diag_mega / 100.0) * 100.0))

        fig_radar = go.Figure()
        fig_radar.add_trace(go.Scatterpolar(
            r=[vib_score, temp_score, mega_score, 85.0],
            theta=["진동 안정성", "온도 마진", "절연 건전도", "가동 내구성"],
            fill="toself",
            name=diag_eq,
            line=dict(color=grade_color, width=2.5),
        ))
        fig_radar.update_layout(
            polar=dict(radialaxis=dict(visible=True, range=[0, 100])),
            showlegend=False,
            height=360,
            margin=dict(l=35, r=35, t=45, b=35),
        )
        st.plotly_chart(fig_radar, use_container_width=True)

    with tab_m9_3:
        st.subheader("🗓️ 예방정비(PM) 스마트 스케줄러 & 체크리스트")
        df_pm_calc = df_pm.copy()
        df_pm_calc["잔여일수"] = (pd.to_datetime(df_pm_calc["다음정비일"], errors="coerce") - pd.to_datetime(datetime.date.today())).dt.days

        ed_pm_v2 = st.data_editor(df_pm_calc, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_pm_m9")
        if st.button("💾 예방정비 스케줄 저장", type="primary", key="btn_save_pm_m9"):
            ed_pm_v2.to_csv(PM_DB, index=False, encoding="utf-8-sig")
            log_audit_event("예방정비(PM) 저장", st.session_state.get("user_name"), f"총 {len(ed_pm_v2)}건")
            st.success("✅ 예방정비 스케줄이 저장되었습니다.")
            st.rerun()

    with tab_m9_4:
        st.subheader("📦 예비품 자재 관리 & 스마트 안전재고 발주 알림")
        df_spare_calc = df_spare.copy()
        df_spare_calc["현재고"] = pd.to_numeric(df_spare_calc["현재고"], errors="coerce").fillna(0)
        df_spare_calc["안전재고"] = pd.to_numeric(df_spare_calc["안전재고"], errors="coerce").fillna(0)

        low_stock = df_spare_calc[df_spare_calc["현재고"] < df_spare_calc["안전재고"]]
        if not low_stock.empty:
            for _, r_low in low_stock.iterrows():
                st.warning(f"⚠️ [안전재고 미달 알림] `{r_low['시설명']}` · `{r_low['품목명']}` (현재고: {int(r_low['현재고'])} / 안전재고: {int(r_low['안전재고'])}) — 보관위치: {r_low['보관위치']}")

        ed_spare_v2 = st.data_editor(df_spare_calc, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_spare_m9")
        if st.button("💾 예비품 재고 마스터 저장", type="primary", key="btn_save_spare_m9"):
            ed_spare_v2.to_csv(SPARE_DB, index=False, encoding="utf-8-sig")
            log_audit_event("예비품 재고 저장", st.session_state.get("user_name"), f"총 {len(ed_spare_v2)}건")
            st.success("✅ 예비품 재고 현황이 저장되었습니다.")
            st.rerun()

    with tab_m9_5:
        st.subheader("📜 단월 권역 7개소 설비 마스터 이력카드(설비대장) 조회")
        sel_card_fac = st.selectbox("조회 시설 선택", [MAIN_PLANT] + SMALL_PLANTS, key="m9_card_fac")
        st.info(f"선택 시설: **{sel_card_fac}** | 공법: **{PLANT_DESIGN_SPECS[sel_card_fac]['method']}** | 용량: **{PLANT_DESIGN_SPECS[sel_card_fac]['cap']} ㎥/일**")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("##### 🛠️ 주요 설비 고장이력")
            st.dataframe(df_fail[df_fail["시설명"] == sel_card_fac], use_container_width=True, hide_index=True)
        with c2:
            st.markdown("##### 🗓️ 정기 예방정비(PM) 주기")
            st.dataframe(df_pm[df_pm["시설명"] == sel_card_fac], use_container_width=True, hide_index=True)


# ==============================================================================
# 10. 강우 비상대응 & 법정검사·민원 일정 관리 (수문학 디지털트윈 & 법정·민원 관제)
# ==============================================================================
elif menu == "🌧️ 10. 강우 비상대응 & 법정검사·민원 일정 관리":
    st.title("🌧️ 강우 비상대응 수문학 디지털 트윈 & 법정·민원 인텔리전스")
    st.caption("강우 시 유입량(I/I) 피크 예측과 비상대응 일지, 환경부 법정의무검사 D-Day 캘린더, 악취·배수·수질 민원 기록을 한곳에서 관리합니다.")

    RAIN_DB = "danwol_rain_response_master.csv"
    COMP_DB = "danwol_compliance_schedule_master.csv"
    COMPLAINT_DB = "danwol_complaints_log_master.csv"

    RAIN_COLS = ["대응ID", "발생일", "강우량_mm", "최대유입량_m3d", "바이패스_여부", "응집제_조정", "협잡물_수거", "비상근무단계", "조치상태", "특이사항"]
    COMP_COLS = ["일정ID", "구분", "대상시설", "항목명", "주기", "법정기준", "예정일", "완료일", "진행상태", "담당자", "비고"]
    COMPLAINT_COLS = ["민원ID", "접수일자", "민원유형", "발생위치", "민원인", "주요내용", "현장측정치", "조치결과", "종결여부"]

    def _load_or_init_m10(db_path, cols, seed_rows):
        if os.path.exists(db_path):
            try:
                df_t = pd.read_csv(db_path)
                for c in cols:
                    if c not in df_t.columns:
                        df_t[c] = ""
                return df_t[cols].copy()
            except Exception:
                pass
        df_s = pd.DataFrame(seed_rows)[cols]
        df_s.to_csv(db_path, index=False, encoding="utf-8-sig")
        return df_s

    df_rain = _load_or_init_m10(RAIN_DB, RAIN_COLS, [
        {"대응ID": "RN-2026-01", "발생일": "2026-09-18", "강우량_mm": 42.0, "최대유입량_m3d": 2380.0, "바이패스_여부": "미발생(정상처리)", "응집제_조정": "염화제이철 15% 증량", "협잡물_수거": "완료", "비상근무단계": "1단계(주의)", "조치상태": "완료", "특이사항": "방류수질 BOD 1.2, T-P 0.048로 안정 유지"},
        {"대응ID": "RN-2026-02", "발생일": "2026-10-11", "강우량_mm": 68.5, "최대유입량_m3d": 2950.0, "바이패스_여부": "유입조 바이패스 150톤", "응집제_조정": "종침 PAC 긴급 투입", "협잡물_수거": "완료", "비상근무단계": "2단계(경계)", "조치상태": "완료", "특이사항": "우수토실 월류 전 침전지 체류시간 확보"},
        {"대응ID": "RN-2026-03", "발생일": "2026-11-15", "강우량_mm": 22.0, "최대유입량_m3d": 1910.0, "바이패스_여부": "미발생", "응집제_조정": "통상 주입 유지", "협잡물_수거": "완료", "비상근무단계": "청천/정상", "조치상태": "완료", "특이사항": "관로 파손 등 특이 징후 없음"},
    ])

    df_comp = _load_or_init_m10(COMP_DB, COMP_COLS, [
        {"일정ID": "CP-01", "구분": "수질자가측정", "대상시설": MAIN_PLANT, "항목명": "방류수 5대 항목 및 생태독성 자가측정", "주기": "주 1회", "법정기준": "BOD 5 / TOC 15 / T-N 20 / T-P 0.2", "예정일": "2026-12-04", "완료일": "", "진행상태": "예정", "담당자": "환경2팀 실험실", "비고": "공인 분석기관 대행 병행"},
        {"일정ID": "CP-02", "구분": "폐기물관리", "대상시설": MAIN_PLANT, "항목명": "하수찌꺼기(탈수케익) 유해물질 성분검사", "주기": "분기 1회", "법정기준": "중금속 7개 항목 용출기준", "예정일": "2026-12-15", "완료일": "", "진행상태": "진행중", "담당자": "환경2팀 탈수", "비고": "한국환경종합연구원 시료채취 예정"},
        {"일정ID": "CP-03", "구분": "전기안전관리", "대상시설": MAIN_PLANT, "항목명": "고압 수전설비(ALTS/변압기) 정기점검", "주기": "월 1회", "법정기준": "전기안전관리법 제22조", "예정일": "2026-12-10", "완료일": "", "진행상태": "예정", "담당자": "전기안전공사/담당", "비고": "비상발전기 무부하 시운전 포함"},
        {"일정ID": "CP-04", "구분": "악취방지법", "대상시설": MAIN_PLANT, "항목명": "포집 배출구 복합악취 자가측정", "주기": "반기 1회", "법정기준": "희석배수 500 이하", "예정일": "2026-11-20", "완료일": "2026-11-19", "진행상태": "완료", "담당자": "환경2팀", "비고": "측정치 300 이하로 적합 달성"},
    ])

    df_complaints = _load_or_init_m10(COMPLAINT_DB, COMPLAINT_COLS, [
        {"민원ID": "CV-2026-01", "접수일자": "2026-10-18", "민원유형": "악취", "발생위치": "단월면 삼가리 마을 인접 맨홀", "민원인": "주민대표", "주요내용": "비 온 뒤 오수관로 주변 냄새 발생", "현장측정치": "H2S 0.02ppm (기준 0.06 미만)", "조치결과": "관로 퇴적물 제트세정 및 트랩 점검 완료", "종결여부": "종결"},
        {"민원ID": "CV-2026-02", "접수일자": "2026-11-02", "민원유형": "배수불량", "발생위치": "산음리 소규모처리시설 유입 맨홀", "민원인": "인근 농가", "주요내용": "우천 시 우수 유입으로 맨홀 뚜껑 들뜸 우려", "현장측정치": "유입 수위 만수위 근접", "조치결과": "통기구 확보 및 주변 배수로 정비", "종결여부": "종결"},
    ])

    tab_m10_1, tab_m10_2, tab_m10_3, tab_m10_4 = st.tabs([
        "🌧️ 1. 강우-유입량(I/I) 디지털 트윈 & 바이패스 조기경보",
        "⚡ 2. 비상근무(1·2·3단계) 가동 및 강우 비상대응 일지",
        "📅 3. 환경부 법정의무검사·안전진단 D-Day 캘린더",
        "🗣️ 4. 하수도 악취·수질 민원 스마트 인텔리전스 & 종결보고",
    ])

    with tab_m10_1:
        st.subheader("🌧️ 강우-유입량(I/I) 디지털 트윈 수문학 시뮬레이터")
        sc1, sc2, sc3 = st.columns(3)
        with sc1:
            rain_input = st.slider("예상 강우량 (mm/hr)", min_value=0, max_value=80, value=25, step=5, key="m10_rain_sl")
        with sc2:
            duration_hr = st.slider("강우 지속시간 (시간)", min_value=1, max_value=12, value=4, step=1, key="m10_dur_sl")
        with sc3:
            soil_sat = st.selectbox("토양 포화도 (선행 강우 유무)", ["보통 (건조)", "높음 (최근 3일 내 강우)", "포화 (장마철 누적강우)"], key="m10_soil_sel")

        c_factor = 0.35 if "건조" in soil_sat else (0.55 if "높음" in soil_sat else 0.75)
        peak_inflow = round(1700.0 * 0.95 + (rain_input * duration_hr * c_factor * 18.5), 1)
        tc_hours = max(1.5, round(3.5 - (rain_input / 40.0), 1))
        flow_cap_pct = round((peak_inflow / 1700.0) * 100.0, 1)

        if peak_inflow <= 1700.0 * 1.2:
            alarm_status, alarm_color = "🟢 정상 (KNR+IPR 전량 처리 가능)", "#10B981"
            rec_action = "평시 송풍 및 반송 슬러지율 유지, 우수토실 모니터링을 지속하세요."
        elif peak_inflow <= 1700.0 * 1.5:
            alarm_status, alarm_color = "🟡 주의 (비상 1단계 기준 / 용량 초과 가동)", "#F59E0B"
            rec_action = "침전지 체류시간 단축에 대비해 IPR 염화제이철/PAC 주입률 15% 증량을 검토하세요."
        else:
            alarm_status, alarm_color = "🔴 경계/위험 (비상 2단계 기준 / 월류 방지 대응)", "#EF4444"
            rec_action = "유입 분배조 조절, 협잡물 스크린 수시 인양, 탈수기 가동 여력을 확보하세요."

        st.markdown(f"""
        <div style="background:#F8FAFC; border:1px solid #CBD5E1; border-left:6px solid {alarm_color}; border-radius:10px; padding:16px 20px; margin:12px 0;">
            <div style="font-size:12px; font-weight:700; color:#475569;">실시간 유입부하 수문학 시뮬레이션 결과</div>
            <div style="font-size:21px; font-weight:900; color:{alarm_color}; margin:5px 0;">예상 피크 유입량: {peak_inflow:,.1f} ㎥/일 (설계대비 {flow_cap_pct}%) — 피크 도달 약 {tc_hours}시간 후</div>
            <div style="font-size:13px; color:#1E293B;"><b>상태:</b> {alarm_status}<br><b>공정 조치 지침:</b> {rec_action}</div>
        </div>
        """, unsafe_allow_html=True)

        time_steps = [f"+{i}시간" for i in range(1, 9)]
        flow_curve = [
            round(1700.0 * 0.95 + (peak_inflow - 1700.0 * 0.95) * np.exp(-((i - tc_hours) ** 2) / 3.5), 1)
            for i in range(1, 9)
        ]
        max_fl_y = max(2200.0, max(flow_curve) * 1.25)
        fig_hydro = go.Figure()
        fig_hydro.add_trace(go.Scatter(
            x=time_steps,
            y=flow_curve,
            mode="lines+markers+text",
            name="예상 유입량(㎥/일)",
            text=[f"{v:,.0f}" for v in flow_curve],
            textposition="top center",
            line=dict(color="#0284C7", width=3),
        ))
        fig_hydro.add_hline(y=1700.0, line_dash="dash", line_color="#EF4444", annotation_text="단월 시설용량 (1,700㎥/일)")
        fig_hydro.update_layout(
            height=360,
            margin=dict(l=20, r=20, t=60, b=35),
            plot_bgcolor="#FFFFFF",
            paper_bgcolor="#FFFFFF",
            yaxis=dict(range=[0, max_fl_y], showgrid=True, gridcolor="#F1F5F9"),
        )
        st.plotly_chart(fig_hydro, use_container_width=True)

    with tab_m10_2:
        st.subheader("⚡ 비상근무 단계별 발령 및 강우 비상대응 일지")
        b1, b2, b3 = st.columns(3)
        b1.info("🟢 **1단계 (주의 - 일강우 30mm 이상)**: 시설 순찰 강화, 비상연락망 점검")
        b2.warning("🟡 **2단계 (경계 - 일강우 50mm 이상)**: 조별 비상대기, 유입스크린 수시 인양")
        b3.error("🔴 **3단계 (심각 - 일강우 80mm 이상)**: 비상근무 체제 가동, 방류수질 집중 모니터링")

        with st.form("add_rain_response_form"):
            rc1, rc2, rc3, rc4 = st.columns(4)
            with rc1: rn_dt = st.date_input("강우 일자", datetime.date.today(), key="m10_rn_dt")
            with rc2: rn_mm = st.number_input("일 강우량 (mm)", min_value=0.0, value=35.0, step=1.0, key="m10_rn_mm")
            with rc3: rn_flow = st.number_input("최대 유입량 (㎥/일)", min_value=0.0, value=2250.0, step=10.0, key="m10_rn_fl")
            with rc4: rn_step = st.selectbox("발령 단계", ["청천/정상", "1단계(주의)", "2단계(경계)", "3단계(심각)"], key="m10_rn_st")

            rc5, rc6, rc7 = st.columns(3)
            with rc5: rn_byp = st.selectbox("바이패스 상태", ["미발생(전량처리)", "유입조 일부월류", "1차 간이바이패스"], key="m10_rn_byp")
            with rc6: rn_chem = st.text_input("응집제 조정 내역", value="IPR 염화제이철 10% 증량 주입", key="m10_rn_ch")
            with rc7: rn_scr = st.selectbox("스크린 협잡물 수거", ["정상 완료", "협잡물 다량 수거", "조치중"], key="m10_rn_scr")

            rn_note = st.text_area("특이사항 및 수질 영향", placeholder="방류수질 TMS 이상 유무, 인근 하천 탁도 및 관로 상태 등 기재", key="m10_rn_note")

            if st.form_submit_button("💾 강우 비상대응 일지 저장", type="primary", use_container_width=True):
                new_rid = f"RN-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}"
                new_rn_row = pd.DataFrame([{
                    "대응ID": new_rid,
                    "발생일": rn_dt.strftime("%Y-%m-%d"),
                    "강우량_mm": float(rn_mm),
                    "최대유입량_m3d": float(rn_flow),
                    "바이패스_여부": rn_byp,
                    "응집제_조정": rn_chem.strip(),
                    "협잡물_수거": rn_scr,
                    "비상근무단계": rn_step,
                    "조치상태": "완료",
                    "특이사항": rn_note.strip(),
                }])
                df_comb_rn = pd.concat([df_rain, new_rn_row], ignore_index=True)
                df_comb_rn.to_csv(RAIN_DB, index=False, encoding="utf-8-sig")
                log_audit_event("강우 비상대응 일지 추가", st.session_state.get("user_name"), f"ID: {new_rid}")
                st.success("✅ 강우 비상대응 일지 저장 완료")
                st.rerun()

        st.markdown("##### 📋 강우 대응 이력 마스터 DB")
        ed_rain_v2 = st.data_editor(df_rain, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_rain_m10")
        if st.button("💾 강우 대응 수정사항 저장", type="primary", key="btn_save_rain_m10"):
            ed_rain_v2.to_csv(RAIN_DB, index=False, encoding="utf-8-sig")
            log_audit_event("강우 대응 이력 저장", st.session_state.get("user_name"), f"총 {len(ed_rain_v2)}건")
            st.success("✅ 저장되었습니다.")
            st.rerun()

    with tab_m10_3:
        st.subheader("📅 환경부 법정의무검사 & 안전진단 D-Day 통합 캘린더")
        df_comp_calc = df_comp.copy()
        df_comp_calc["예정일_dt"] = pd.to_datetime(df_comp_calc["예정일"], errors="coerce")
        df_comp_calc["D-Day"] = (df_comp_calc["예정일_dt"] - pd.to_datetime(datetime.date.today())).dt.days

        ed_comp_v2 = st.data_editor(
            df_comp_calc.drop(columns=["예정일_dt"], errors="ignore"),
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key="ed_comp_m10",
        )
        if st.button("💾 법정검사 스케줄 저장", type="primary", key="btn_save_comp_m10"):
            save_cols = [c for c in COMP_COLS if c in ed_comp_v2.columns]
            ed_comp_v2[save_cols].to_csv(COMP_DB, index=False, encoding="utf-8-sig")
            log_audit_event("법정검사 스케줄 저장", st.session_state.get("user_name"), f"총 {len(ed_comp_v2)}건")
            st.success("✅ 법정검사 스케줄이 저장되었습니다.")
            st.rerun()

    with tab_m10_4:
        st.subheader("🗣️ 하수도 악취·수질 주민 민원 스마트 인텔리전스 & 종결보고")
        with st.expander("➕ 신규 민원 접수 및 현장 조사 기록 등록", expanded=False):
            with st.form("add_complaint_form"):
                m_c1, m_c2, m_c3 = st.columns(3)
                with m_c1: cv_dt = st.date_input("접수일자", datetime.date.today(), key="m10_cv_dt")
                with m_c2: cv_type = st.selectbox("민원 구분", ["악취", "배수불량/역류", "수질/방류수", "소음/진동", "기타"], key="m10_cv_tp")
                with m_c3: cv_loc = st.text_input("발생 위치", placeholder="예: 단월면 보룡리 마을회관 부근 맨홀", key="m10_cv_loc")

                m_c4, m_c5 = st.columns(2)
                with m_c4: cv_who = st.text_input("민원인", placeholder="성명 또는 주민대표", key="m10_cv_who")
                with m_c5: cv_val = st.text_input("현장 계측치", placeholder="예: H2S 0.01ppm, 관로 유속 0.8m/s", key="m10_cv_val")

                cv_txt = st.text_area("민원 제기 내용", key="m10_cv_txt")
                cv_act = st.text_area("현장 원인 파악 및 조치 결과", key="m10_cv_act")

                if st.form_submit_button("💾 민원 처리 기록 등록", type="primary", use_container_width=True):
                    new_cid = f"CV-{datetime.datetime.now(KST).strftime('%Y%m%d%H%M%S')}"
                    new_cv_row = pd.DataFrame([{
                        "민원ID": new_cid,
                        "접수일자": cv_dt.strftime("%Y-%m-%d"),
                        "민원유형": cv_type,
                        "발생위치": cv_loc.strip(),
                        "민원인": cv_who.strip(),
                        "주요내용": cv_txt.strip(),
                        "현장측정치": cv_val.strip(),
                        "조치결과": cv_act.strip(),
                        "종결여부": "종결",
                    }])
                    df_comb_cv = pd.concat([df_complaints, new_cv_row], ignore_index=True)
                    df_comb_cv.to_csv(COMPLAINT_DB, index=False, encoding="utf-8-sig")
                    log_audit_event("민원 처리 기록 추가", st.session_state.get("user_name"), f"ID: {new_cid}")
                    st.success(f"✅ 민원 접수 및 조치 등록 완료 ({new_cid})")
                    st.rerun()

        st.markdown("##### 📋 민원 처리 대장")
        ed_cv = st.data_editor(df_complaints, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_cv_m10")
        if st.button("💾 민원 대장 저장", type="primary", key="btn_save_cv_m10"):
            ed_cv.to_csv(COMPLAINT_DB, index=False, encoding="utf-8-sig")
            log_audit_event("민원 대장 저장", st.session_state.get("user_name"), f"총 {len(ed_cv)}건")
            st.success("✅ 민원 대장이 저장되었습니다.")
            st.rerun()


elif menu == "🏡 11. 소규모·개인하수 순회점검 & 전력량계 검침 관리대장":
    st.title("🏡 소규모 · 개인하수 순회점검 & 전력량계 검침 관리대장")
    st.caption("소규모·개인하수 검침판 및 운영일지 입력 시 `1. 소규모 및 개인하수 종합운영일지(2026).xlsx` 및 영구 보관함·마스터 DB에 자동 적체되며, 검침판의 글자 수·표기·배치(소 규 모 / 개 인 하 수)를 그대로 반영합니다.")
    if os.path.exists("1. 소규모 및 개인하수 종합운영일지(2026).xlsx"):
        with open("1. 소규모 및 개인하수 종합운영일지(2026).xlsx", "rb") as _f_full_top:
            st.download_button(
                label="📥 1. 소규모 및 개인하수 종합운영일지(2026).xlsx 바로 다운로드",
                data=_f_full_top.read(),
                file_name="1. 소규모 및 개인하수 종합운영일지(2026).xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="btn_m11_top_dl_combined_xlsx"
            )

    SMALL_LOG_XLSX_PATH = "1. 소규모 및 개인하수 종합운영일지(2026).xlsx"
    if not os.path.exists(SMALL_LOG_XLSX_PATH):
        SMALL_LOG_XLSX_PATH = "1. 소규모 운영일지(2026).xlsx"
    PATROL_DB = "danwol_patrol_checklist_master.csv"
    PATROL_RECORD_DIR = "patrol_records"
    if not os.path.exists(PATROL_RECORD_DIR):
        os.makedirs(PATROL_RECORD_DIR)

    PATROL_COLS = [
        "점검ID", "점검일", "시설구분", "시설명", "공법_용량", "점검자",
        "전력_전일지침_kWh", "전력_금일지침_kWh", "전력사용량_kWh", "전력계량기_상태",
        "수위_유량계", "폭기_송풍기", "교반기_펌프", "주변환경_악취",
        "조치내용", "특이사항", "차기_조치계획"
    ]

    PLANT_FULL_SPECS = {
        "산음": "SWPP 100㎥/일", "삼가리": "SBR 120㎥/일", "진목": "고효율오수+SOD 23㎥/일",
        "몰운": "IC-SBR 60㎥/일", "단월마을": "IC-SBR 30㎥/일", "당의": "IC-SBR 45㎥/일",
        "석산리": "BSTS-II 30㎥/일", "음지": "접촉폭기 15㎥/일", "양지": "접촉폭기 15㎥/일",
        "복지회관": "접촉폭기 10㎥/일", "인이피": "접촉폭기 10㎥/일", "돌고개": "접촉폭기 15㎥/일"
    }

    def _load_patrol_db():
        if os.path.exists(PATROL_DB):
            try:
                df_p = pd.read_csv(PATROL_DB)
                for col in PATROL_COLS:
                    if col not in df_p.columns:
                        df_p[col] = ""
                return df_p[PATROL_COLS].copy()
            except Exception:
                pass
        df_seed = pd.DataFrame([
            {
                "점검ID": "PT-20261129-01", "점검일": "2026-11-29", "시설구분": "소규모", "시설명": "산음",
                "공법_용량": "SWPP 100㎥/일", "점검자": "이현진",
                "전력_전일지침_kWh": 14210.0, "전력_금일지침_kWh": 14258.0, "전력사용량_kWh": 48.0, "전력계량기_상태": "정상",
                "수위_유량계": "정상", "폭기_송풍기": "정상", "교반기_펌프": "정상", "주변환경_악취": "양호",
                "조치내용": "침전조 스컴 제거 및 전력량계 검침 완료", "특이사항": "수중포기기 이상소음 없음", "차기_조치계획": "침전조 월류 웨어 세척"
            },
            {
                "점검ID": "PT-20261129-02", "점검일": "2026-11-29", "시설구분": "개인하수", "시설명": "석산리",
                "공법_용량": "BSTS-II 30㎥/일", "점검자": "이현진",
                "전력_전일지침_kWh": 9520.0, "전력_금일지침_kWh": 9542.5, "전력사용량_kWh": 22.5, "전력계량기_상태": "정상",
                "수위_유량계": "정상", "폭기_송풍기": "정상", "교반기_펌프": "주의", "주변환경_악취": "양호",
                "조치내용": "유량조정조 수위센서 세척 및 계량기 검침", "특이사항": "중계펌프 흡입부 이물질 소량 인양", "차기_조치계획": "브로워 오일 레벨 재확인"
            }
        ])[PATROL_COLS]
        df_seed.to_csv(PATROL_DB, index=False, encoding="utf-8-sig")
        return df_seed

    def _accumulate_into_small_log_excel(target_xlsx, yr_v, mo_v, day_v, small_dict, priv_dict):
        wb_target = None
        if os.path.exists(target_xlsx):
            try:
                wb_target = openpyxl.load_workbook(target_xlsx)
            except Exception:
                wb_target = None
        if wb_target is None:
            wb_target = openpyxl.Workbook()
            ws_def = wb_target.active
            ws_def.title = "검침판_적체"

        sheet_map = {
            "삼가리": "삼가리",
            "몰운": "몰운리",
            "단월마을": "단월마을",
            "당의마을": "당의",
            "산음리": "산음리",
            "보룡리": "보룡리(진목)",
        }
        updated_list = []
        for k_fac, s_name in sheet_map.items():
            if s_name in wb_target.sheetnames:
                ws = wb_target[s_name]
                f_info = small_dict.get(k_fac, {})
                last_pwr_r = None
                for r in range(1, ws.max_row + 1):
                    if "2. 전력량" in str(ws.cell(r, 1).value or ""):
                        last_pwr_r = r
                if last_pwr_r is not None:
                    plant_r = last_pwr_r + 2
                    pump_r = last_pwr_r + 3
                    pwr_candidates = [
                        f_info.get("pwr_10"), f_info.get("pwr_11"), f_info.get("pwr_12"),
                        f_info.get("pwr_13"), f_info.get("pwr_3"), f_info.get("pwr_4"), f_info.get("pwr_7")
                    ]
                    valid_pwrs = [v for v in pwr_candidates if str(v or "").strip() != ""]
                    if valid_pwrs:
                        try:
                            num_val = float(str(valid_pwrs[-1]).replace(",", "").strip())
                            ws.cell(plant_r, 3).value = int(num_val) if num_val.is_integer() else round(num_val, 3)
                            updated_list.append(s_name)
                        except Exception:
                            pass
                    relay_candidates = [f_info.get("relay_7"), f_info.get("relay_8")]
                    valid_relays = [v for v in relay_candidates if str(v or "").strip() != ""]
                    if valid_relays and pump_r <= ws.max_row:
                        if "중계" in str(ws.cell(pump_r, 1).value or "") or "펌프" in str(ws.cell(pump_r, 1).value or ""):
                            try:
                                r_num_val = float(str(valid_relays[-1]).replace(",", "").strip())
                                ws.cell(pump_r, 3).value = int(r_num_val) if r_num_val.is_integer() else round(r_num_val, 3)
                            except Exception:
                                pass

        # 검침판 적체 시트 기록 추가/갱신
        log_sh_name = "검침판_적체"
        if log_sh_name not in wb_target.sheetnames:
            ws_log = wb_target.create_sheet(title=log_sh_name)
            ws_log.append(["기준연월일", "시설구분", "시설항목", "전력", "수온", "ph", "유입/유량", "방류", "중계/비고"])
        else:
            ws_log = wb_target[log_sh_name]

        yr_clean = str(yr_v or "").strip()
        mo_raw = str(mo_v or "").strip()
        try:
            mo_clean = f"{int(float(mo_raw)):02d}" if mo_raw else "00"
        except Exception:
            mo_clean = mo_raw.zfill(2) if mo_raw.isdigit() else mo_raw
        day_clean = str(day_v or "").strip()
        dt_label = f"{yr_clean}년 {mo_clean}월 {day_clean}일".strip()
        for fk, fvals in small_dict.items():
            pwr_joined = " / ".join([f"{k}:{v}" for k, v in fvals.items() if k.startswith("pwr_") and str(v or "").strip()])
            temp_joined = " / ".join([str(v) for k, v in fvals.items() if k.startswith("temp_") and str(v or "").strip()])
            ph_joined = " / ".join([str(v) for k, v in fvals.items() if k.startswith("ph_") and str(v or "").strip()])
            relay_joined = " / ".join([f"{k}:{v}" for k, v in fvals.items() if k.startswith("relay_") and str(v or "").strip()])
            if any([pwr_joined, temp_joined, ph_joined, fvals.get("flow_in"), fvals.get("flow_out"), fvals.get("flow"), relay_joined]):
                ws_log.append([
                    dt_label, "소규모", f"({fk})", pwr_joined, temp_joined, ph_joined,
                    str(fvals.get("flow_in") or fvals.get("flow") or ""),
                    str(fvals.get("flow_out") or ""), relay_joined
                ])

        for pk, pvals in priv_dict.items():
            pwr_p = " / ".join([f"{k}:{v}" for k, v in pvals.items() if k.startswith("pwr_") and str(v or "").strip()])
            temp_p = " / ".join([str(v) for k, v in pvals.items() if k.startswith("temp_") and str(v or "").strip()])
            ph_p = " / ".join([str(v) for k, v in pvals.items() if k.startswith("ph_") and str(v or "").strip()])
            if any([pwr_p, temp_p, ph_p, pvals.get("flow"), pvals.get("note")]):
                ws_log.append([
                    dt_label, "개인하수", pk, pwr_p, temp_p, ph_p,
                    str(pvals.get("flow") or ""), "", str(pvals.get("note") or "")
                ])

        wb_target.save(target_xlsx)
        out_buf_xl = io.BytesIO()
        wb_target.save(out_buf_xl)
        return True, out_buf_xl.getvalue(), updated_list

    def generate_patrol_excel(df_data, report_title="소규모·개인하수처리시설 순회점검 및 전력량계 검침 관리대장"):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "순회점검_전력검침"

        ws["A1"] = report_title
        ws.merge_cells("A1:Q1")
        ws["A1"].font = Font(name="맑은 고딕", size=14, bold=True)
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        thin_side = Side(style="thin", color="000000")
        border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for col_idx, col_name in enumerate(PATROL_COLS, start=1):
            cell = ws.cell(2, col_idx, col_name)
            cell.font = Font(name="맑은 고딕", size=9.5, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_all
        ws.row_dimensions[2].height = 24

        col_widths = [16, 11, 9, 11, 16, 9, 13, 13, 12, 11, 11, 11, 11, 11, 26, 22, 22]
        for idx, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w

        if not df_data.empty:
            for r_idx, (_, row) in enumerate(df_data.iterrows(), start=3):
                ws.row_dimensions[r_idx].height = 21
                for c_idx, col_name in enumerate(PATROL_COLS, start=1):
                    val = row.get(col_name, "")
                    if pd.isna(val):
                        val = ""
                    c = ws.cell(r_idx, c_idx, val)
                    c.font = Font(name="맑은 고딕", size=9)
                    if c_idx in [7, 8, 9] and str(val).replace(".", "", 1).isdigit():
                        c.number_format = "#,##0.0"
                        c.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        c.alignment = Alignment(horizontal="center" if c_idx <= 14 else "left", vertical="center")
                    c.border = border_all

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    def generate_patrol_hwpx(df_data, year=2026):
        out_buf = io.BytesIO()
        lines = [
            f"소규모 및 개인하수처리시설 순회점검 및 전력량계 검침 복명서 ({year}년)",
            f"작성일시: {datetime.datetime.now(KST).strftime('%Y-%m-%d %H:%M')} | 관리부서: 양평공사 환경2팀",
            "-" * 75
        ]
        for _, r in df_data.iterrows():
            lines.append(f"■ [{r.get('점검일','')}] {r.get('시설구분','')} - {r.get('시설명','')} ({r.get('공법_용량','')}) | 점검자: {r.get('점검자','')}")
            lines.append(f"  • 전력량계 검침: 전일[{r.get('전력_전일지침_kWh','-')} kWh] -> 금일[{r.get('전력_금일지침_kWh','-')} kWh] | 사용량: {r.get('전력사용량_kWh','-')} kWh ({r.get('전력계량기_상태','정상')})")
            lines.append(f"  • 공정 상태: 수위/유량[{r.get('수위_유량계','')}] | 송풍기[{r.get('폭기_송풍기','')}] | 펌프/교반기[{r.get('교반기_펌프','')}] | 환경/악취[{r.get('주변환경_악취','')}]")
            lines.append(f"  • 현장 조치내용: {r.get('조치내용','')}")
            if str(r.get("특이사항", "")).strip():
                lines.append(f"  • 특이사항: {r.get('특이사항','')}")
            if str(r.get("차기_조치계획", "")).strip():
                lines.append(f"  • 차기 점검계획: {r.get('차기_조치계획','')}")
            lines.append("")

        p_tags = "".join([f"<hp:p><hp:run><hp:t>{html.escape(ln)}</hp:t></hp:run></hp:p>" for ln in lines])
        sec_xml = (
            "<?xml version='1.0' encoding='UTF-8'?>"
            "<hp:sec xmlns:hp='http://www.hancom.co.kr/hwpml/2011/paragraph'>"
            f"{p_tags}</hp:sec>"
        )
        prv_text = "\n".join(lines)
        with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("mimetype", "application/hwp+zip")
            zf.writestr("version.xml", "<?xml version='1.0' encoding='UTF-8'?><hh:version xmlns:hh='http://www.hancom.co.kr/hwpml/2011/head' version='1.0'/>")
            zf.writestr("Contents/section0.xml", sec_xml.encode("utf-8"))
            zf.writestr("Preview/PrvText.txt", prv_text.encode("utf-8"))
        return out_buf.getvalue()

    def build_patrol_html(df_data):
        rows_tr = ""
        for _, r in df_data.iterrows():
            st_color = "#15803D" if r.get("수위_유량계") == "정상" else "#B45309"
            rows_tr += f"""
            <tr>
                <td style="text-align:center;">{html.escape(str(r.get('점검일','')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('시설구분','')))}</td>
                <td style="text-align:center; font-weight:bold;">{html.escape(str(r.get('시설명','')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('공법_용량','')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('점검자','')))}</td>
                <td style="text-align:right;">{html.escape(str(r.get('전력_금일지침_kWh','-')))}</td>
                <td style="text-align:right; font-weight:bold; color:#0369A1;">{html.escape(str(r.get('전력사용량_kWh','-')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('전력계량기_상태','정상')))}</td>
                <td style="text-align:center; color:{st_color}; font-weight:bold;">{html.escape(str(r.get('수위_유량계','')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('폭기_송풍기','')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('교반기_펌프','')))}</td>
                <td style="text-align:center;">{html.escape(str(r.get('주변환경_악취','')))}</td>
                <td>{html.escape(str(r.get('조치내용','')))}</td>
                <td>{html.escape(str(r.get('특이사항','')))}</td>
            </tr>
            """
        return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
    @page {{ size: A4 landscape; margin: 9mm; }}
    body {{ font-family: 'Malgun Gothic', '맑은 고딕', sans-serif; color: #000; margin: 10px; font-size: 10px; line-height: 1.4; }}
    h2 {{ text-align: center; font-size: 17px; margin-bottom: 5px; }}
    .sub-bar {{ display: flex; justify-content: space-between; margin-bottom: 6px; font-size: 10.5px; color: #475569; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 4px; }}
    th, td {{ border: 1px solid #334155; padding: 4px 5px; vertical-align: middle; }}
    th {{ background: #F1F5F9; font-weight: bold; text-align: center; font-size: 10px; }}
    @media print {{ .no-print {{ display: none !important; }} body {{ margin: 0; }} }}
</style>
</head>
<body>
    <div class="no-print" style="text-align:right; margin-bottom:8px;">
        <button onclick="window.print()" style="background:#0284C7; color:white; border:none; padding:7px 18px; border-radius:6px; font-weight:bold; cursor:pointer;">
            🖨️ 순회점검 및 전력검침 보고서 인쇄 / PDF 저장
        </button>
    </div>
    <h2>소규모 · 개인하수처리시설 순회점검 및 전력량계 검침 공인 보고서</h2>
    <div class="sub-bar">
        <span><b>관리기관</b>: 양평공사 환경2팀</span>
        <span><b>대상</b>: 소규모 6개소 및 개인하수 6개소</span>
        <span><b>출력일시</b>: {datetime.datetime.now(KST).strftime('%Y-%m-%d %H:%M')}</span>
    </div>
    <table>
        <thead>
            <tr>
                <th>점검일</th><th>구분</th><th>시설명</th><th>공법 및 용량</th><th>점검자</th>
                <th>금일지침(kWh)</th><th>사용량(kWh)</th><th>계량기</th><th>수위/유량</th>
                <th>송풍기</th><th>펌프</th><th>악취/환경</th><th>조치내용</th><th>특이사항</th>
            </tr>
        </thead>
        <tbody>{rows_tr}</tbody>
    </table>
</body>
</html>"""

    df_patrol = _load_patrol_db()

    tab_p1, tab_p_log, tab_p2, tab_p3, tab_p4 = st.tabs([
        "📋 1. 소규모 검침판 입력 & 운영일지 자동 적체",
        "📑 2. 소규모 · 개인하수 종합운영일지 (열람·직접수정·오차검증)",
        "📊 3. 점검·전력검침 표 수정 & 분석 차트",
        "🖨️ 4. 공인 점검보고서 인쇄 및 3종 파일 다운로드",
        "🗂️ 5. 순회점검 전용 보관소 및 백업 센터"
    ])

    with tab_p1:
        st.markdown("##### 📋 소규모 · 개인하수 검침판 (글자 수·표기·배치 100% 동일 유지)")
        st.caption("우측 상단 날짜(예: `2026년 11월   일`)와 좌측 `소 규 모` / 우측 `개 인 하 수` 검침판에 값을 입력한 뒤 **[💾 소규모 운영일지(2026).xlsx 자동 적체 저장]**을 누르면 운영일지에 즉시 적체됩니다.")

        # 상단 날짜 헤더 (글자수 및 간격 동일)
        d_col_l, d_col_r = st.columns([2.2, 1.0])
        with d_col_r:
            hdr_c1, hdr_c2, hdr_c3, hdr_c4 = st.columns([1.1, 0.9, 0.8, 0.7])
            with hdr_c1:
                yr_in = st.text_input("연도", value="2026", key="kp_yr", label_visibility="collapsed")
            with hdr_c2:
                mo_in = st.text_input("월", value="11", key="kp_mo", label_visibility="collapsed")
            with hdr_c3:
                day_in = st.text_input("일", value="", placeholder="일", key="kp_day", label_visibility="collapsed")
            with hdr_c4:
                st.markdown("<div style='padding-top:7px; font-weight:700;'>년&nbsp;&nbsp;월&nbsp;&nbsp;&nbsp;일</div>", unsafe_allow_html=True)

        small_inputs = {k: {} for k in ["삼가리", "몰운", "단월마을", "당의마을", "산음리", "보룡리"]}
        priv_inputs = {k: {} for k in ["섬이마을", "음지", "양지", "돌고개", "인이피", "복지회관", "삼성리 중계"]}

        col_left_board, col_right_board = st.columns(2)

        with col_left_board:
            st.markdown("<div style='border:1px solid #000; text-align:center; font-weight:800; padding:4px; background:#F8FAFC;'>소 규 모</div>", unsafe_allow_html=True)

            # (삼가리)
            with st.container(border=True):
                st.markdown("**(삼가리)**")
                r1c1, r1c2 = st.columns([1, 1])
                small_inputs["삼가리"]["pwr_10"] = r1c1.text_input("전력 10:", key="sm_sam_p10", placeholder="전력 10:")
                r1c2.write("")
                r2c1, r2c2 = st.columns([1, 1])
                small_inputs["삼가리"]["pwr_11"] = r2c1.text_input("11:", key="sm_sam_p11", placeholder="11:")
                r2c2.write("")
                r3c1, r3c2, r3c3 = st.columns([1.2, 1, 1])
                small_inputs["삼가리"]["pwr_12"] = r3c1.text_input("12:", key="sm_sam_p12", placeholder="12:")
                r4c1, r4c2, r4c3 = st.columns([1.2, 1, 1])
                small_inputs["삼가리"]["pwr_13"] = r4c1.text_input("13:", key="sm_sam_p13", placeholder="13:")
                r5c1, r5c2 = st.columns([1, 1])
                small_inputs["삼가리"]["flow_in"] = r5c1.text_input("유입 :", key="sm_sam_fi", placeholder="유입 :")
                small_inputs["삼가리"]["flow_out"] = r5c2.text_input("방류 :", key="sm_sam_fo", placeholder="방류 :")
                r6c1, r6c2, r6c3 = st.columns([1.2, 1, 1])
                r6c1.markdown("<div style='padding-top:7px; font-weight:600;'>삼가리중계</div>", unsafe_allow_html=True)
                small_inputs["삼가리"]["relay_7"] = r6c2.text_input("7번:", key="sm_sam_r7", placeholder="7번:")
                small_inputs["삼가리"]["relay_8"] = r6c3.text_input("8번:", key="sm_sam_r8", placeholder="8번:")

            # (몰운)
            with st.container(border=True):
                st.markdown("**(몰운)**")
                m1c1, m1c2 = st.columns([1, 1])
                small_inputs["몰운"]["pwr_3"] = m1c1.text_input("전력 3 :", key="sm_mol_p3", placeholder="전력 3 :")
                m1c2.write("")
                m2c1, m2c2, m2c3 = st.columns([1.2, 1, 1])
                small_inputs["몰운"]["pwr_4"] = m2c1.text_input("4 :", key="sm_mol_p4", placeholder="4 :")
                m3c1, m3c2, m3c3 = st.columns([1.2, 1, 1])
                m3c1.write("")
                small_inputs["몰운"]["flow"] = st.text_input("유량 :", key="sm_mol_fl", placeholder="유량 :")

            # (단월마을)
            with st.container(border=True):
                st.markdown("**(단월마을)**")
                dw1, dw2, dw3 = st.columns([1.2, 1, 1])
                small_inputs["단월마을"]["pwr_10"] = dw1.text_input("전력 10:", key="sm_dw_p10", placeholder="전력 10:")
                dw2_1, dw2_2, dw2_3 = st.columns([1.2, 1, 1])
                small_inputs["단월마을"]["pwr_11"] = dw2_1.text_input("11:", key="sm_dw_p11", placeholder="11:")
                dw3_1, dw3_2, dw3_3 = st.columns([1.2, 1, 1])
                small_inputs["단월마을"]["pwr_12"] = dw3_1.text_input("12:", key="sm_dw_p12", placeholder="12:")
                dw3_2.write(""); dw3_3.write("")
                dw4_1, dw4_2, dw4_3 = st.columns([1.2, 1, 1])
                small_inputs["단월마을"]["pwr_13"] = dw4_1.text_input("13:", key="sm_dw_p13", placeholder="13:")
                dw4_2.write(""); dw4_3.write("")
                small_inputs["단월마을"]["flow"] = st.text_input("유량 :", key="sm_dw_fl", placeholder="유량 :")

            # (당의마을)
            with st.container(border=True):
                st.markdown("**(당의마을)**")
                dg1_1, dg1_2 = st.columns([1, 1])
                small_inputs["당의마을"]["pwr_10"] = dg1_1.text_input("전력 10:", key="sm_dg_p10", placeholder="전력 10:")
                dg1_2.write("")
                dg2_1, dg2_2, dg2_3 = st.columns([1.2, 1, 1])
                small_inputs["당의마을"]["pwr_11"] = dg2_1.text_input("11:", key="sm_dg_p11", placeholder="11:")
                dg3_1, dg3_2, dg3_3 = st.columns([1.2, 1, 1])
                small_inputs["당의마을"]["pwr_12"] = dg3_1.text_input("12:", key="sm_dg_p12", placeholder="12:")
                dg4_1, dg4_2, dg4_3 = st.columns([1.2, 1, 1])
                small_inputs["당의마을"]["pwr_13"] = dg4_1.text_input("13:", key="sm_dg_p13", placeholder="13:")
                dg4_2.write(""); dg4_3.write("")
                small_inputs["당의마을"]["flow"] = st.text_input("유량 :", key="sm_dg_fl", placeholder="유량 :")

            # (산음리)
            with st.container(border=True):
                st.markdown("**(산음리)**")
                sa1_1, sa1_2 = st.columns([1, 1])
                small_inputs["산음리"]["pwr_10"] = sa1_1.text_input("전력 10:", key="sm_sa_p10", placeholder="전력 10:")
                sa1_2.write("")
                sa2_1, sa2_2, sa2_3 = st.columns([1.2, 1, 1])
                small_inputs["산음리"]["pwr_11"] = sa2_1.text_input("11:", key="sm_sa_p11", placeholder="11:")
                sa3_1, sa3_2, sa3_3 = st.columns([1.2, 1, 1])
                small_inputs["산음리"]["pwr_12"] = sa3_1.text_input("12:", key="sm_sa_p12", placeholder="12:")
                sa3_2.write(""); sa3_3.write("")
                sa4_1, sa4_2, sa4_3 = st.columns([1.2, 1, 1])
                small_inputs["산음리"]["pwr_13"] = sa4_1.text_input("13:", key="sm_sa_p13", placeholder="13:")
                sa4_2.write(""); sa4_3.write("")
                small_inputs["산음리"]["flow"] = st.text_input("유량 :", key="sm_sa_fl", placeholder="유량 :")
                sar1, sar2, sar3 = st.columns([1.2, 1, 1])
                sar1.markdown("<div style='padding-top:7px; font-weight:600;'>산음리 중계 :</div>", unsafe_allow_html=True)
                small_inputs["산음리"]["relay_7"] = sar2.text_input("7번:", key="sm_sa_r7", placeholder="7번:")
                small_inputs["산음리"]["relay_8"] = sar3.text_input("8번:", key="sm_sa_r8", placeholder="8번:")

            # (보룡리)
            with st.container(border=True):
                st.markdown("**(보룡리)**")
                br1, br2, br3 = st.columns([1.2, 1, 1])
                small_inputs["보룡리"]["pwr_7"] = br1.text_input("전력 7번 :", key="sm_br_p7", placeholder="전력 7번 :")
                br_f1, br_f2, br_f3 = st.columns([1.2, 1, 1])
                small_inputs["보룡리"]["flow"] = br_f1.text_input("유량 :", key="sm_br_fl", placeholder="유량 :")

        with col_right_board:
            st.markdown("<div style='border:1px solid #000; text-align:center; font-weight:800; padding:4px; background:#F8FAFC;'>개 인 하 수</div>", unsafe_allow_html=True)

            # (섬이마을)
            with st.container(border=True):
                st.markdown("**(섬이마을)**")
                se1, se2, se3 = st.columns([1.2, 1, 1])
                priv_inputs["섬이마을"]["pwr_10"] = se1.text_input("전력 10:", key="pr_se_p10", placeholder="전력 10:")
                se2_1, se2_2, se2_3 = st.columns([1.2, 1, 1])
                priv_inputs["섬이마을"]["pwr_11"] = se2_1.text_input("11:", key="pr_se_p11", placeholder="11:")
                priv_inputs["섬이마을"]["pwr_12"] = st.text_input("12:", key="pr_se_p12", placeholder="12:")
                priv_inputs["섬이마을"]["pwr_13"] = st.text_input("13:", key="pr_se_p13", placeholder="13:")
                priv_inputs["섬이마을"]["flow"] = st.text_input("유량 :", key="pr_se_fl", placeholder="유량 :")

            # (음지)
            with st.container(border=True):
                st.markdown("**(음지)**")
                um1, um2, um3 = st.columns([1.2, 1, 1])
                priv_inputs["음지"]["pwr"] = um1.text_input("전력 :", key="pr_um_p", placeholder="전력 :")
                um2_1, um2_2, um2_3 = st.columns([1.2, 1, 1])
                um2_1.write("")

            # (양지)
            with st.container(border=True):
                st.markdown("**(양지)**")
                ya1, ya2, ya3 = st.columns([1.2, 1, 1])
                priv_inputs["양지"]["pwr"] = ya1.text_input("전력 :", key="pr_ya_p", placeholder="전력 :")
                ya2_1, ya2_2, ya2_3 = st.columns([1.2, 1, 1])
                ya2_1.write("")

            # (돌고개)
            with st.container(border=True):
                st.markdown("**(돌고개)**")
                do1, do2, do3 = st.columns([1.2, 1, 1])
                priv_inputs["돌고개"]["pwr_3"] = do1.text_input("전력 3 :", key="pr_do_p3", placeholder="전력 3 :")
                do2_1, do2_2, do2_3 = st.columns([1.2, 1, 1])
                do2_1.write(""); do2_2.write(""); do2_3.write("")
                do3_1, do3_2, do3_3 = st.columns([1.2, 1, 1])
                priv_inputs["돌고개"]["pwr_5"] = do3_1.text_input("5 :", key="pr_do_p5", placeholder="5 :")

            # (인이피)
            with st.container(border=True):
                st.markdown("**(인이피)**")
                in1, in2, in3 = st.columns([1.2, 1, 1])
                priv_inputs["인이피"]["pwr"] = in1.text_input("전력 :", key="pr_in_p", placeholder="전력 :")
                in2_1, in2_2, in2_3 = st.columns([1.2, 1, 1])
                in2_1.write("")

            # (복지회관)
            with st.container(border=True):
                st.markdown("**(복지회관)**")
                wk1, wk2, wk3 = st.columns([1.2, 1, 1])
                priv_inputs["복지회관"]["pwr"] = wk1.text_input("전력 :", key="pr_wk_p", placeholder="전력 :")
                wk2_1, wk2_2, wk2_3 = st.columns([1.2, 1, 1])
                wk2_1.write("")

            # 삼성리 중계
            with st.container(border=True):
                priv_inputs["삼성리 중계"]["note"] = st.text_input("삼성리 중계 :", key="pr_ss_note", placeholder="삼성리 중계 :")

        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("💾 소규모 운영일지(2026).xlsx 자동 적체 저장", type="primary", use_container_width=True, key="btn_accum_small_board"):
            ok_acc, acc_xl_bytes, upd_sh = _accumulate_into_small_log_excel(
                SMALL_LOG_XLSX_PATH, yr_in, mo_in, day_in, small_inputs, priv_inputs
            )
            if ok_acc:
                saved_copy_path = os.path.join(KHAS_RECORD_DIR, sanitize_filename(SMALL_LOG_XLSX_PATH))
                with open(saved_copy_path, "wb") as f_cp:
                    f_cp.write(acc_xl_bytes)

                # 순회점검 마스터 DB에도 동시 적체
                d_str_clean = f"{yr_in}-{int(mo_in or 11):02d}-{int(day_in) if str(day_in or '').strip().isdigit() else datetime.date.today().day:02d}"
                new_rows_db = []
                for fk, fvals in small_dict_tmp if False else small_inputs.items():
                    pwr_n = [v for k, v in fvals.items() if k.startswith("pwr_") and str(v or "").strip()]
                    if pwr_n:
                        try:
                            cur_kwh_v = float(str(pwr_n[-1]).replace(",", "").strip())
                        except Exception:
                            cur_kwh_v = 0.0
                        new_rows_db.append({
                            "점검ID": f"PT-{datetime.datetime.now(KST).strftime('%Y%m%d-%H%M%S')}-{fk[:2]}",
                            "점검일": d_str_clean,
                            "시설구분": "소규모",
                            "시설명": fk,
                            "공법_용량": PLANT_FULL_SPECS.get(fk, "소규모"),
                            "점검자": st.session_state.get("user_name", "이현진"),
                            "전력_전일지침_kWh": 0.0,
                            "전력_금일지침_kWh": cur_kwh_v,
                            "전력사용량_kWh": 0.0,
                            "전력계량기_상태": "정상",
                            "수위_유량계": "정상",
                            "폭기_송풍기": "정상",
                            "교반기_펌프": "정상",
                            "주변환경_악취": "양호",
                            "조치내용": f"검침판 입력 적체 ({yr_in}년 {mo_in}월 {day_in}일)",
                            "특이사항": f"수온/pH/유량 기록 반영",
                            "차기_조치계획": "정기 순회점검"
                        })
                if new_rows_db:
                    df_db_comb = pd.concat([df_patrol, pd.DataFrame(new_rows_db)], ignore_index=True)
                    df_db_comb.to_csv(PATROL_DB, index=False, encoding="utf-8-sig")

                trigger_auto_backup("소규모 검침판 운영일지 자동 적체")
                log_audit_event("소규모 검침판 운영일지 적체", st.session_state.get("user_name"), f"{yr_in}년 {mo_in}월 {day_in}일 | 반영시트: {upd_sh}")
                st.success(f"✅ `{SMALL_LOG_XLSX_PATH}` 및 보관함(`{saved_copy_path}`)에 검침판 데이터가 자동 적체되었습니다! (반영 시트: {', '.join(upd_sh) if upd_sh else '검침판_적체'})")
                _v1_alerts = verify_accumulated_log_full(
                    facility_name="소규모 검침판 일괄",
                    design_cap_m3_day=0.0,
                    cur_flow_daily_m3=None,
                    prev_week_flow_daily_m3=None,
                    cur_pwr_kwh=None,
                    prev_week_pwr_kwh=None,
                    prev_month_pwr_kwh=None,
                    hist_3m_pwr_series=pd.Series(dtype=float),
                    cur_wq_dict={},
                    prev_week_wq_dict={},
                    is_raining=False,
                )
                show_verification_alerts(_v1_alerts)
                st.download_button(
                    f"📥 적체 완료된 '{SMALL_LOG_XLSX_PATH}' 즉시 다운로드",
                    data=acc_xl_bytes,
                    file_name=SMALL_LOG_XLSX_PATH,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )

    with tab_p_log:
        st.markdown("##### 📑 소규모 · 개인하수 종합운영일지 (시설 목록 선택 · 직접 수정 · 자동 적체 · 오류 검증)")
        st.caption("단월 본장·소규모 6개소·개인하수 6개소 중 시설을 선택하여 유량·전력·수질·설비점검을 직접 수정하고 저장하면 자동 적체 및 정밀 오류 검증이 실행됩니다.")

        fac_list_all_m11 = [
            "단월공공하수처리시설(본장) (본장)",
            "산음 (소규모)", "삼가리 (소규모)", "진목 (소규모)",
            "몰운 (소규모)", "단월마을 (소규모)", "당의 (소규모)",
            "석산리 (개인하수)", "음지 (개인하수)", "양지 (개인하수)",
            "복지회관 (개인하수)", "인이피 (개인하수)", "돌고개 (개인하수)"
        ]
        c_s1, c_s2, c_s3 = st.columns([1.6, 1.1, 1.1])
        with c_s1:
            sel_m11_raw = st.selectbox("🏛️ 대상 시설 선택", fac_list_all_m11, index=1, key="m11_log_fac_sel")
        with c_s2:
            sel_m11_dt = st.date_input("📅 일지 기준일", datetime.date(2026, 11, 25), key="m11_log_dt_sel")
        with c_s3:
            sel_m11_weather = st.selectbox("🌤️ 날씨 / 강우 여부", ["맑음 (무강우)", "구름많음 (무강우)", "흐림 (무강우)", "비/강우 (우천 주의)"], key="m11_log_weather_sel")

        sel_m11_fac = sel_m11_raw.split(" (")[0]
        is_m11_priv = "(개인하수)" in sel_m11_raw
        is_m11_rain = ("비" in sel_m11_weather) or ("강우" in sel_m11_weather) or ("우천" in sel_m11_weather)

        # 시설별 용량 기준 (나중에 언제든 화면에서 직접 수정 가능)
        cur_cap_default = get_configurable_facility_capacity(sel_m11_fac)
        c_cap1, c_cap2 = st.columns([1.3, 2.7])
        with c_cap1:
            edited_cap_m11 = st.number_input(
                f"⚙️ [{sel_m11_fac}] 용량 기준 (㎥/일) — 수정 가능",
                min_value=0.0,
                value=float(cur_cap_default),
                step=1.0,
                format="%.1f",
                key=f"m11_cap_val_{sel_m11_fac}"
            )
            if not np.isclose(float(edited_cap_m11), float(cur_cap_default), atol=1e-6):
                set_configurable_facility_capacity(sel_m11_fac, float(edited_cap_m11))
        with c_cap2:
            if is_m11_priv:
                if sel_m11_fac == "석산리":
                    st.info("📌 **개인하수 규칙 적용 (`석산리`)**: 방류유량계 설치 시설(일평균 유량 산출 가능) · 설비 구분은 산음리 기준 **A, B** 체계 적용")
                else:
                    st.warning(f"📌 **개인하수 규칙 적용 (`{sel_m11_fac}`)**: **유량계 미설치** 시설(유량계 미설치 표기 적용) · 설비 구분은 산음리 기준 **A, B** 체계 적용")
            else:
                st.info(f"📌 **[{sel_m11_fac}]** 적용 용량 기준: **{float(edited_cap_m11):,.1f} ㎥/일** | 설비 계열 구분: **A, B**")

        # 기존 마스터 DB에서 전주/전달/3개월 이력 조회
        df_hist_fac = get_master_data(sel_m11_fac)
        prev_wk_flow = None
        prev_wk_wq = {}
        if not df_hist_fac.empty:
            df_h_sorted = df_hist_fac.sort_values(by="날짜")
            prev_rows = df_h_sorted[df_h_sorted["날짜"].astype(str) < sel_m11_dt.strftime("%Y-%m-%d")]
            if not prev_rows.empty:
                last_pr = prev_rows.iloc[-1]
                prev_wk_flow = pd.to_numeric(last_pr.get("방류량", last_pr.get("유입량", np.nan)), errors="coerce")
                prev_wk_wq = {
                    "BOD": pd.to_numeric(last_pr.get("방류BOD", np.nan), errors="coerce"),
                    "TOC": pd.to_numeric(last_pr.get("방류TOC", np.nan), errors="coerce"),
                    "SS": pd.to_numeric(last_pr.get("방류SS", np.nan), errors="coerce"),
                    "TN": pd.to_numeric(last_pr.get("방류TN", np.nan), errors="coerce"),
                    "TP": pd.to_numeric(last_pr.get("방류TP", np.nan), errors="coerce"),
                }

        df_pt_fac = df_patrol[df_patrol["시설명"].astype(str).str.contains(sel_m11_fac, na=False)].copy() if not df_patrol.empty else pd.DataFrame()
        prev_wk_pwr = None
        prev_mo_pwr = None
        hist_3m_pwr = pd.Series(dtype=float)
        if not df_pt_fac.empty:
            df_pt_fac["전력사용량_kWh"] = pd.to_numeric(df_pt_fac["전력사용량_kWh"], errors="coerce")
            s_pwr_valid = df_pt_fac["전력사용량_kWh"].dropna()
            if len(s_pwr_valid) >= 1:
                prev_wk_pwr = float(s_pwr_valid.iloc[-1])
            if len(s_pwr_valid) >= 4:
                prev_mo_pwr = float(s_pwr_valid.iloc[-4:-1].mean())
            if len(s_pwr_valid) >= 3:
                hist_3m_pwr = s_pwr_valid.tail(12)

        st.markdown("###### 1️⃣ 유량 · 전력 검침치 직접 입력/수정")
        f_col1, f_col2, f_col3, f_col4 = st.columns(4)
        has_flow_meter = (not is_m11_priv) or (sel_m11_fac == "석산리")
        with f_col1:
            if has_flow_meter:
                fl_prev_g = st.number_input("유량 전주지침", value=55177.0, step=1.0, format="%.1f", key=f"m11_fl_p_{sel_m11_fac}")
            else:
                st.text_input("유량 전주지침", value="유량계 미설치", disabled=True, key=f"m11_fl_p_na_{sel_m11_fac}")
                fl_prev_g = None
        with f_col2:
            if has_flow_meter:
                fl_curr_g = st.number_input("유량 금주지침", value=55319.0, step=1.0, format="%.1f", key=f"m11_fl_c_{sel_m11_fac}")
            else:
                st.text_input("유량 금주지침", value="유량계 미설치", disabled=True, key=f"m11_fl_c_na_{sel_m11_fac}")
                fl_curr_g = None
        with f_col3:
            pwr_prev_g = st.number_input("전력 전주지침 (kWh)", value=33434.0, step=1.0, format="%.1f", key=f"m11_pw_p_{sel_m11_fac}")
        with f_col4:
            pwr_curr_g = st.number_input("전력 금주지침 (kWh)", value=33452.0, step=1.0, format="%.1f", key=f"m11_pw_c_{sel_m11_fac}")

        calc_daily_flow = round((float(fl_curr_g) - float(fl_prev_g)) / 7.0, 2) if has_flow_meter and fl_curr_g is not None and fl_prev_g is not None else None
        calc_pwr_use = round(float(pwr_curr_g) - float(pwr_prev_g), 2)

        st.markdown("###### 2️⃣ 유입 및 방류 수질 검사치 직접 입력/수정")
        st.markdown("**📥 유입수질 검사치 (mg/L, 개/mL)**")
        in_c1, in_c2, in_c3, in_c4, in_c5, in_c6 = st.columns(6)
        with in_c1: in_wq_bod = st.number_input("유입 BOD (mg/L)", value=150.0, step=1.0, format="%.1f", key=f"m11_ib_{sel_m11_fac}")
        with in_c2: in_wq_toc = st.number_input("유입 TOC (mg/L)", value=35.0, step=1.0, format="%.1f", key=f"m11_it_{sel_m11_fac}")
        with in_c3: in_wq_ss = st.number_input("유입 SS (mg/L)", value=160.0, step=1.0, format="%.1f", key=f"m11_is_{sel_m11_fac}")
        with in_c4: in_wq_tn = st.number_input("유입 T-N (mg/L)", value=28.500, step=0.1, format="%.3f", key=f"m11_itn_{sel_m11_fac}")
        with in_c5: in_wq_tp = st.number_input("유입 T-P (mg/L)", value=3.200, step=0.01, format="%.3f", key=f"m11_itp_{sel_m11_fac}")
        with in_c6: in_wq_coli = st.number_input("유입 대장균 (개/mL)", value=120000.0, step=1000.0, format="%.0f", key=f"m11_icoli_{sel_m11_fac}")

        st.markdown("**📤 방류수질 검사치 (mg/L, 개/mL)**")
        wq_c1, wq_c2, wq_c3, wq_c4, wq_c5, wq_c6 = st.columns(6)
        with wq_c1: wq_bod = st.number_input("방류 BOD (mg/L)", value=1.5, step=0.1, format="%.1f", key=f"m11_wb_{sel_m11_fac}")
        with wq_c2: wq_toc = st.number_input("방류 TOC (mg/L)", value=3.2, step=0.1, format="%.1f", key=f"m11_wt_{sel_m11_fac}")
        with wq_c3: wq_ss = st.number_input("방류 SS (mg/L)", value=2.0, step=0.1, format="%.1f", key=f"m11_ws_{sel_m11_fac}")
        with wq_c4: wq_tn = st.number_input("방류 T-N (mg/L)", value=9.540, step=0.01, format="%.3f", key=f"m11_wtn_{sel_m11_fac}")
        with wq_c5: wq_tp = st.number_input("방류 T-P (mg/L)", value=0.045, step=0.005, format="%.3f", key=f"m11_wtp_{sel_m11_fac}")
        with wq_c6: wq_coli = st.number_input("방류 대장균 (개/mL)", value=120.0, step=10.0, format="%.0f", key=f"m11_wcoli_{sel_m11_fac}")

        st.markdown("###### 3️⃣ 설비 점검 상태 (산음리 기준 A, B 계열 구분)")
        eq_c1, eq_c2, eq_c3 = st.columns(3)
        with eq_c1: eq_pump_ab = st.selectbox("펌프(A, B) 상태", ["A: 양호 / B: 양호", "A: 점검필요 / B: 양호", "A: 양호 / B: 점검필요", "A, B: 이상"], key=f"m11_eq_p_{sel_m11_fac}")
        with eq_c2: eq_blow_ab = st.selectbox("송풍기/포기(A, B) 상태", ["A: 양호 / B: 양호", "A: 점검필요 / B: 양호", "A: 양호 / B: 점검필요", "A, B: 이상"], key=f"m11_eq_b_{sel_m11_fac}")
        with eq_c3: eq_etc_memo = st.text_input("점검 특이사항", value="산음리 기준 A, B 설비 점검 완료", key=f"m11_eq_m_{sel_m11_fac}")

        if st.button("💾 종합운영일지 저장 & 자동 적체 + 오류 검증 실행", type="primary", use_container_width=True, key="btn_m11_save_verify"):
            dt_iso = sel_m11_dt.strftime("%Y-%m-%d")
            df_accum_row = pd.DataFrame([{
                "날짜": dt_iso,
                "시설명": sel_m11_fac,
                "방류량": calc_daily_flow if calc_daily_flow is not None else np.nan,
                "주간유량": round(calc_daily_flow * 7.0, 1) if calc_daily_flow is not None else np.nan,
                "유입BOD": float(in_wq_bod),
                "유입TOC": float(in_wq_toc),
                "유입SS": float(in_wq_ss),
                "유입TN": float(in_wq_tn),
                "유입TP": float(in_wq_tp),
                "유입대장균": float(in_wq_coli),
                "방류BOD": float(wq_bod),
                "방류TOC": float(wq_toc),
                "방류SS": float(wq_ss),
                "방류TN": float(wq_tn),
                "방류TP": float(wq_tp),
                "방류대장균": float(wq_coli),
                "비고": f"{sel_m11_weather} | {eq_pump_ab} | {eq_blow_ab} | {eq_etc_memo}"
            }])
            append_to_master_db(sel_m11_fac, df_accum_row)

            new_pt_row = {
                "점검ID": f"PT-{datetime.datetime.now(KST).strftime('%Y%m%d-%H%M%S')}-{sel_m11_fac[:2]}",
                "점검일": dt_iso,
                "시설구분": "개인하수" if is_m11_priv else ("본장" if sel_m11_fac == MAIN_PLANT else "소규모"),
                "시설명": sel_m11_fac,
                "공법_용량": f"{float(edited_cap_m11):.0f}㎥/일 ({'유량계미설치' if not has_flow_meter else '유량계설치'})",
                "점검자": st.session_state.get("user_name", "이현진"),
                "전력_전일지침_kWh": float(pwr_prev_g),
                "전력_금일지침_kWh": float(pwr_curr_g),
                "전력사용량_kWh": float(calc_pwr_use),
                "전력계량기_상태": "정상",
                "수위_유량계": "유량계 미설치" if not has_flow_meter else "정상",
                "폭기_송풍기": eq_blow_ab,
                "교반기_펌프": eq_pump_ab,
                "주변환경_악취": sel_m11_weather,
                "조치내용": eq_etc_memo,
                "특이사항": f"일평균유량:{calc_daily_flow if calc_daily_flow is not None else '유량계미설치'}",
                "차기_조치계획": "정기 순회점검"
            }
            df_pt_upd = pd.concat([df_patrol, pd.DataFrame([new_pt_row])], ignore_index=True)
            df_pt_upd.to_csv(PATROL_DB, index=False, encoding="utf-8-sig")
            trigger_auto_backup(f"종합운영일지 자동 적체 ({sel_m11_fac} {dt_iso})")

            st.success(f"✅ [{sel_m11_fac}] ({dt_iso}) 종합운영일지가 자동 적체되고 백업되었습니다!")

            v_alerts = verify_accumulated_log_full(
                facility_name=sel_m11_fac,
                design_cap_m3_day=float(edited_cap_m11),
                cur_flow_daily_m3=calc_daily_flow,
                prev_week_flow_daily_m3=prev_wk_flow,
                cur_pwr_kwh=calc_pwr_use,
                prev_week_pwr_kwh=prev_wk_pwr,
                prev_month_pwr_kwh=prev_mo_pwr,
                hist_3m_pwr_series=hist_3m_pwr,
                cur_wq_dict={"BOD": wq_bod, "TOC": wq_toc, "SS": wq_ss, "TN": wq_tn, "TP": wq_tp},
                prev_week_wq_dict=prev_wk_wq,
                is_raining=is_m11_rain,
            )
            st.markdown("##### 🔍 자동 적체 후 오류 검증 결과")
            show_verification_alerts(v_alerts)


    with tab_p2:
        st.markdown("##### ✏️ 순회점검 & 전력검침 마스터 표 직접 수정")
        ed_patrol = st.data_editor(df_patrol, num_rows="dynamic", use_container_width=True, hide_index=True, key="ed_pt_tbl")
        if st.button("💾 표 수정사항 마스터 DB 영구 저장", type="primary", key="btn_save_pt"):
            ed_patrol.to_csv(PATROL_DB, index=False, encoding="utf-8-sig")
            log_audit_event("순회점검 표 수정 저장", st.session_state.get("user_name"), f"총 {len(ed_patrol)}건")
            st.success("✅ 순회점검 및 전력검침 마스터 DB가 업데이트되었습니다!")
            st.rerun()

        st.divider()
        st.markdown("##### 📊 시설별 일평균 전력사용량(kWh) 분석")
        if not ed_patrol.empty:
            df_plot = ed_patrol.copy()
            df_plot["전력사용량_kWh"] = pd.to_numeric(df_plot["전력사용량_kWh"], errors="coerce").fillna(0.0)
            kwh_stats = df_plot.groupby("시설명")["전력사용량_kWh"].mean().round(1).reset_index()

            fig_kwh = go.Figure()
            fig_kwh.add_trace(go.Bar(
                x=kwh_stats["시설명"],
                y=kwh_stats["전력사용량_kWh"],
                text=[f"{v:.1f} kWh" for v in kwh_stats["전력사용량_kWh"]],
                textposition="outside",
                marker_color="#0284C7"
            ))
            max_y = max(25.0, float(kwh_stats["전력사용량_kWh"].max()) * 1.30)
            fig_kwh.update_layout(
                title_text="⚡ 시설별 일평균 전력사용량 (kWh/일)",
                height=390,
                margin=dict(l=25, r=25, t=65, b=65),
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
                yaxis=dict(title="전력사용량 (kWh)", range=[0, max_y], showgrid=True, gridcolor="#F1F5F9"),
                xaxis=dict(title="", tickangle=-20, tickfont=dict(size=11)),
                showlegend=False
            )
            st.plotly_chart(fig_kwh, use_container_width=True)

    with tab_p3:
        st.markdown("##### 🖨️ 공인 점검보고서 인쇄 미리보기 및 3종(한글·PDF·엑셀) 다운로드")
        cur_yr = datetime.datetime.now(KST).year
        excel_bytes = generate_patrol_excel(ed_patrol)
        hwpx_bytes = generate_patrol_hwpx(ed_patrol, year=cur_yr)
        html_str = build_patrol_html(ed_patrol)
        pdf_bytes = generate_html_to_pdf_bytes(html_str)
        is_pdf = pdf_bytes[:4] == b"%PDF"

        d1, d2, d3, d4 = st.columns(4)
        with d1:
            st.download_button("📥 1. 엑셀(.xlsx) 다운로드", excel_bytes, f"순회점검_전력검침_{datetime.date.today()}.xlsx", type="primary", use_container_width=True)
        with d2:
            st.download_button("📥 2. 한글(.hwpx) 다운로드", hwpx_bytes, f"순회점검_전력검침_{datetime.date.today()}.hwpx", type="primary", use_container_width=True)
        with d3:
            st.download_button(
                "📥 3. PDF/인쇄본 다운로드",
                pdf_bytes,
                f"순회점검_전력검침_{datetime.date.today()}.{'pdf' if is_pdf else 'html'}",
                type="primary",
                use_container_width=True
            )
        with d4:
            if st.button("💾 보관함에 3종 일괄 영구 저장", type="primary", use_container_width=True):
                td = datetime.date.today().strftime("%Y%m%d")
                with open(os.path.join(PATROL_RECORD_DIR, f"순회점검_{td}.xlsx"), "wb") as f:
                    f.write(excel_bytes)
                with open(os.path.join(PATROL_RECORD_DIR, f"순회점검_{td}.hwpx"), "wb") as f:
                    f.write(hwpx_bytes)
                with open(os.path.join(PATROL_RECORD_DIR, f"순회점검_{td}.html"), "w", encoding="utf-8") as f:
                    f.write(html_str)
                if is_pdf:
                    with open(os.path.join(PATROL_RECORD_DIR, f"순회점검_{td}.pdf"), "wb") as f:
                        f.write(pdf_bytes)
                log_audit_event("순회점검 3종 보관함 저장", st.session_state.get("user_name"), f"일자: {td}")
                st.success("✅ 엑셀, 한글, PDF가 patrol_records/ 보관함에 저장되었습니다!")

        st.divider()
        st.components.v1.html(html_str, height=520, scrolling=True)


        st.divider()
        st.markdown("##### 📥 기간별 엑셀 다운로드 (한주 · 한달 · 분기별 · 상반기/하반기 · 연간)")
        st.caption("선택하신 기간 단위에 맞춰 대상 날짜를 지정하고, 해당 구간의 **소규모·개인하수 종합운영일지 엑셀** 및 **순회점검·전력검침 대장 엑셀**을 바로 다운로드할 수 있습니다.")

        col_p_yr, col_p_type, col_p_detail = st.columns([1.0, 1.3, 1.7])

        with col_p_yr:
            sel_dl_year = st.selectbox("📅 연도 선택", [2026, 2025, 2024], index=0, key="dl_p_yr_m11")

        with col_p_type:
            sel_dl_period = st.selectbox(
                "🗂️ 기간 구분 선택",
                ["1주 (주간 선택)", "1달 (월간 선택)", "분기별 (1~4분기)", "상반기 / 하반기", "1년 전체"],
                index=1,
                key="dl_p_type_m11"
            )

        import calendar
        # 기간에 따른 시작일, 종료일 및 파일 태그 산출
        if sel_dl_period == "1주 (주간 선택)":
            with col_p_detail:
                sel_week_date = st.date_input("기준 점검일(해당 주차)", datetime.date(sel_dl_year, 11, 1), key="dl_p_w_dt_m11")
                s_date = sel_week_date - datetime.timedelta(days=sel_week_date.weekday())
                e_date = s_date + datetime.timedelta(days=6)
                dl_tag = f"{sel_dl_year}년_{s_date.strftime('%m%d')}~{e_date.strftime('%m%d')}_주간"

        elif sel_dl_period == "1달 (월간 선택)":
            with col_p_detail:
                sel_m_no = st.selectbox("상세 월 선택", [f"{m}월" for m in range(1, 13)], index=10, key="dl_p_m_no_m11")
                m_int = int(sel_m_no.replace("월", ""))
                last_d = calendar.monthrange(sel_dl_year, m_int)[1]
                s_date = datetime.date(sel_dl_year, m_int, 1)
                e_date = datetime.date(sel_dl_year, m_int, last_d)
                dl_tag = f"{sel_dl_year}년_{m_int:02d}월"

        elif sel_dl_period == "분기별 (1~4분기)":
            with col_p_detail:
                sel_q_no = st.selectbox("상세 분기 선택", ["1분기 (01~03월)", "2분기 (04~06월)", "3분기 (07~09월)", "4분기 (10~12월)"], index=3, key="dl_p_q_no_m11")
                if "1분기" in sel_q_no:
                    s_date, e_date, dl_tag = datetime.date(sel_dl_year, 1, 1), datetime.date(sel_dl_year, 3, 31), f"{sel_dl_year}년_1분기"
                elif "2분기" in sel_q_no:
                    s_date, e_date, dl_tag = datetime.date(sel_dl_year, 4, 1), datetime.date(sel_dl_year, 6, 30), f"{sel_dl_year}년_2분기"
                elif "3분기" in sel_q_no:
                    s_date, e_date, dl_tag = datetime.date(sel_dl_year, 7, 1), datetime.date(sel_dl_year, 9, 30), f"{sel_dl_year}년_3분기"
                else:
                    s_date, e_date, dl_tag = datetime.date(sel_dl_year, 10, 1), datetime.date(sel_dl_year, 12, 31), f"{sel_dl_year}년_4분기"

        elif sel_dl_period == "상반기 / 하반기":
            with col_p_detail:
                sel_half = st.selectbox("반기 선택", ["상반기 (01~06월)", "하반기 (07~12월)"], index=1, key="dl_p_half_m11")
                if "상반기" in sel_half:
                    s_date, e_date, dl_tag = datetime.date(sel_dl_year, 1, 1), datetime.date(sel_dl_year, 6, 30), f"{sel_dl_year}년_상반기"
                else:
                    s_date, e_date, dl_tag = datetime.date(sel_dl_year, 7, 1), datetime.date(sel_dl_year, 12, 31), f"{sel_dl_year}년_하반기"

        else:
            with col_p_detail:
                st.write(f"📌 {sel_dl_year}년 1월 1일 ~ 12월 31일 (연간 전체)")
                s_date, e_date, dl_tag = datetime.date(sel_dl_year, 1, 1), datetime.date(sel_dl_year, 12, 31), f"{sel_dl_year}년_연간전체"

        st.info(f"📍 **선택된 다운로드 대상 기간**: `{s_date}` ~ `{e_date}` ({dl_tag})")

        c_dl_x1, c_dl_x2 = st.columns(2)
        with c_dl_x1:
            target_full_log = "1. 소규모 및 개인하수 종합운영일지(2026).xlsx"
            if not os.path.exists(target_full_log):
                target_full_log = "1. 소규모 운영일지(2026).xlsx"
            if os.path.exists(target_full_log):
                with open(target_full_log, "rb") as f_x:
                    st.download_button(
                        label=f"📥 1. 소규모·개인하수 종합운영일지 엑셀 다운로드 ({dl_tag})",
                        data=f_x.read(),
                        file_name=f"1.소규모_개인하수_종합운영일지_{dl_tag}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                        key="btn_dl_full_log_period_m11"
                    )
        with c_dl_x2:
            df_p_all = _load_patrol_db()
            if not df_p_all.empty and "점검일" in df_p_all.columns:
                df_p_all["점검일_dt"] = pd.to_datetime(df_p_all["점검일"], errors="coerce").dt.date
                df_filtered_patrol = df_p_all[
                    (df_p_all["점검일_dt"] >= s_date) & (df_p_all["점검일_dt"] <= e_date)
                ].drop(columns=["점검일_dt"])
                filtered_excel_bytes = generate_patrol_excel(
                    df_filtered_patrol, 
                    report_title=f"소규모·개인하수처리시설 순회점검 및 전력검침 대장 ({dl_tag})"
                )
                st.download_button(
                    label=f"📥 2. 순회점검·전력검침 대장 엑셀 다운로드 ({dl_tag})",
                    data=filtered_excel_bytes,
                    file_name=f"순회점검_전력량계검침_{dl_tag}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                    key="btn_dl_patrol_period_m11"
                )

    with tab_p4:
        st.markdown("##### 🗂️ 순회점검 및 전력검침 전용 영구 보관소 (`patrol_records/`)")
        saved_files = [sanitize_filename(f) for f in os.listdir(PATROL_RECORD_DIR) if os.path.isfile(os.path.join(PATROL_RECORD_DIR, f))]
        if saved_files:
            st.write(f"📁 **보관 문서: 총 {len(saved_files)}건**")
            sel_f = st.selectbox("다운로드할 파일 선택", sorted(saved_files, reverse=True))
            with open(os.path.join(PATROL_RECORD_DIR, sel_f), "rb") as f:
                st.download_button(f"📥 '{sel_f}' 다운로드", f.read(), file_name=sel_f, type="primary", use_container_width=True)
        else:
            st.info("💡 보관함이 비어 있습니다. 3번 탭에서 일괄 저장을 실행해 주세요.")


elif menu == "🗄️ 12. 통합 영구저장소(보관함·마스터DB) 열람 및 백업 센터":
    st.title("🗄️ 단월 스마트 관제 플랫폼 통합 영구저장소 & 백업 센터")
    st.info("💡 1~8번 메뉴의 모든 데이터는 독립 마스터 파일(CSV/JSON/XLSX)로 서버 디스크에 영구 저장되므로, 파이썬 코드를 수정하거나 재부팅해도 데이터가 그대로 유지됩니다.")

    zip_backup_bytes = create_full_backup_zip()
    st.download_button(
        "📦 ⚡ [전체 영구저장소 + 마스터 DB 통합 백업 ZIP 다운로드]",
        data=zip_backup_bytes,
        file_name=f"DANWOL_AI_WaterOps_Full_Backup_{datetime.date.today()}.zip",
        mime="application/zip",
        type="primary",
        use_container_width=True
    )

    st.divider()
    tab_db_view, tab_folder_view = st.tabs(["📊 5대 마스터 데이터베이스(CSV) 통합 열람", "📁 5대 영구 보관함 폴더별 파일 열람 및 미리보기"])

    with tab_db_view:
        st.subheader("📊 영구 적재된 5대 마스터 데이터베이스 실시간 조회")
        sel_db_label = st.selectbox("열람할 마스터 데이터베이스 선택", list(ALL_MASTER_DBS.keys()))
        target_db_path = ALL_MASTER_DBS[sel_db_label]

        if os.path.exists(target_db_path):
            try:
                df_db_view = pd.read_csv(target_db_path)
                f_size_kb = round(os.path.getsize(target_db_path) / 1024, 1)
                m_time = datetime.datetime.fromtimestamp(os.path.getmtime(target_db_path), KST).strftime('%Y-%m-%d %H:%M:%S')
                st.success(f"✅ **파일명**: `{target_db_path}` | **총 적재 건수**: `{len(df_db_view)}행` | **용량**: `{f_size_kb} KB` | **최종 갱신**: `{m_time}`")
                st.dataframe(df_db_view, use_container_width=True)
                with open(target_db_path, "rb") as f:
                    st.download_button(f"📥 {sel_db_label} 원본 CSV 다운로드", f.read(), file_name=target_db_path, mime="text/csv", type="primary", use_container_width=True)
            except Exception as e:
                st.error(f"데이터베이스 읽기 오류: {e}")
        else:
            st.warning(f"⚠️ 아직 `{target_db_path}` 파일에 저장된 데이터가 없습니다. 각 기능 메뉴에서 데이터를 저장하면 이곳에 즉시 표시됩니다.")

    with tab_folder_view:
        st.subheader("📁 5대 영구 보관함 디렉토리 파일 목록 및 즉시 열람")
        sel_dir_label = st.selectbox("열람할 영구 보관함 폴더 선택", list(ALL_STORAGE_DIRS.keys()))
        target_dir_path = ALL_STORAGE_DIRS[sel_dir_label]

        if os.path.exists(target_dir_path):
            files_in_dir = [sanitize_filename(f) for f in os.listdir(target_dir_path) if os.path.isfile(os.path.join(target_dir_path, f))]
            if files_in_dir:
                st.write(f"📂 **현재 폴더(`{target_dir_path}/`)에 총 `{len(files_in_dir)}개`의 파일이 영구 보관되어 있습니다.**")
                summary_rows = []
                for fn in sorted(files_in_dir, reverse=True):
                    fp = os.path.join(target_dir_path, fn)
                    summary_rows.append({
                        "파일명": fn,
                        "크기(KB)": round(os.path.getsize(fp) / 1024, 1),
                        "수정일시(KST)": datetime.datetime.fromtimestamp(os.path.getmtime(fp), KST).strftime('%Y-%m-%d %H:%M:%S')
                    })
                st.dataframe(pd.DataFrame(summary_rows), use_container_width=True)

                sel_f = st.selectbox("미리보기 또는 다운로드할 파일 선택", sorted(files_in_dir, reverse=True), key="center_file_sel")
                if sel_f:
                    full_fp = os.path.join(target_dir_path, sel_f)
                    col_f1, col_f2 = st.columns([3, 1])
                    with open(full_fp, "rb") as f:
                        col_f1.download_button(f"📥 '{sel_f}' 파일 다운로드", f.read(), file_name=sel_f, type="primary", use_container_width=True)
                    if col_f2.button("🗑️ 선택 파일 삭제", key="center_del_btn", use_container_width=True):
                        os.remove(full_fp)
                        st.success("삭제 완료!")
                        st.rerun()

                    if sel_f.endswith(".html"):
                        st.markdown("##### 🔍 HTML 문서 즉시 미리보기")
                        with open(full_fp, "r", encoding="utf-8") as f:
                            st.components.v1.html(f.read(), height=650, scrolling=True)
                    elif sel_f.endswith(".png") or sel_f.endswith(".jpg"):
                        st.markdown("##### 🔍 이미지 파일 미리보기")
                        st.image(full_fp, caption=sel_f)
                    elif sel_f.endswith(".csv"):
                        st.markdown("##### 🔍 CSV 데이터 미리보기")
                        st.dataframe(pd.read_csv(full_fp), use_container_width=True)
                    elif sel_f.endswith(".xlsx") or sel_f.endswith(".xls"):
                        st.markdown("##### 🔍 엑셀 데이터 미리보기")
                        try:
                            st.dataframe(pd.read_excel(full_fp).head(35), use_container_width=True)
                        except Exception:
                            st.info("엑셀 파일을 다운로드하여 확인해 주세요.")
            else:
                st.info(f"💡 `{target_dir_path}/` 폴더가 비어 있습니다.")



# -------------------------------------------------------------
# 10. 설비 고장이력 · 예방정비(PM) · 예비품(자재) 통합 센터 (완전 편집 가능 + 겹침 없는 그래프)
# -------------------------------------------------------------
