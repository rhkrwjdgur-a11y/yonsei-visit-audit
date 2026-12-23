# ==============================================================================
# [api/index.py]
# 연세유업 협력업체 방문점검 AX 통합 백엔드 엔진 (v2.0 - 블라인드 포털 & 현장 동선 통합)
# - 협력업체 포털 블라인드 모드(점수·AI판정 완전 비노출) & 현장마감 후 사전포털 자동 잠금
# - 사전서류 다중 파일 업로드·AI 통합 교차판독 & 현장 사진 촬영 즉시 개별 업로드/삭제
# - 문구 3원화: 업체용 제출안내 / 심사원 모바일 3단 족보 / 엑셀 D열 전임자 세부기준 원문
# - STEP 1(회의실 미제출+AI결함 통합 확인) & STEP 2(공장 이동 동선순 정렬) + 중간 임시저장
# - 병렬 이미지 다운로드 & 다중 사진 세로 병합 삽입 7시트 .xlsx 보고서 2종(초기/개선대책)
# ==============================================================================
import base64
from concurrent.futures import ThreadPoolExecutor
import io
import json
import os
import re
import smtplib
import threading
import time
import uuid
from datetime import datetime, timezone, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import formataddr
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import parse_qsl, quote, urlencode

import gspread
import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PilImage, ImageOps
import requests
from fastapi import Depends, FastAPI, Header, HTTPException, Request as FastAPIRequest
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from google.auth.transport.requests import Request as GoogleAuthRequest
from google.oauth2.credentials import Credentials as OAuthCredentials
from google.oauth2.service_account import Credentials as ServiceAccountCredentials
from pydantic import BaseModel

try:
    from api.checklist_config import (
        AUDIT_SECTIONS,
        CHECKLIST_SCHEMA_VERSION,
        CONDITION_SWITCHES,
        COVER_PROFILE_FIELDS,
        GRADE_CRITERIA_TEXT,
        MASTER_CHECKLIST,
        PARTNER_TYPES,
        build_preaudit_ai_prompt,
        evaluate_audit_grade,
        get_active_checklist_for_partner,
    )
except ImportError:
    from checklist_config import (
        AUDIT_SECTIONS,
        CHECKLIST_SCHEMA_VERSION,
        CONDITION_SWITCHES,
        COVER_PROFILE_FIELDS,
        GRADE_CRITERIA_TEXT,
        MASTER_CHECKLIST,
        PARTNER_TYPES,
        build_preaudit_ai_prompt,
        evaluate_audit_grade,
        get_active_checklist_for_partner,
    )

# ==============================================================================
# 0. FastAPI 앱 & Vercel 경로 복원 미들웨어
# ==============================================================================
app = FastAPI(title="Yonsei Visit Pre-Audit AX API", version="2.0.0")


class VercelPathRestoreMiddleware:
    def __init__(self, app_inner):
        self.app = app_inner

    async def __call__(self, scope, receive, send):
        if scope.get("type") == "http":
            raw_qs = (scope.get("query_string") or b"").decode("utf-8", errors="ignore")
            if "__vc_path=" in raw_qs:
                pairs = parse_qsl(raw_qs, keep_blank_values=True)
                vc_path = ""
                kept_pairs = []
                for k, v in pairs:
                    if k == "__vc_path":
                        vc_path = v
                    else:
                        kept_pairs.append((k, v))
                if vc_path:
                    if not vc_path.startswith("/"):
                        vc_path = "/" + vc_path
                    scope = dict(scope)
                    scope["path"] = vc_path
                    scope["raw_path"] = vc_path.encode("utf-8")
                    scope["query_string"] = urlencode(kept_pairs).encode("utf-8")
        await self.app(scope, receive, send)


app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
)
app.add_middleware(VercelPathRestoreMiddleware)

KST_TZ = timezone(timedelta(hours=9))


def now_kst() -> datetime:
    return datetime.now(KST_TZ).replace(tzinfo=None)


GEMINI_MODEL_VISION = os.environ.get("GEMINI_MODEL_VISION", "gemini-3.8-flash").strip()
GEMINI_MODEL_TEXT = os.environ.get("GEMINI_MODEL_TEXT", "gemini-3.8-flash").strip()
DEFAULT_ADMIN_EMAIL = os.environ.get("ADMIN_NOTIFY_EMAIL", "rhkrwjdgur@yonseidairy.com")
DRIVE_ROOT_FOLDER_NAME = "방문심사_사전서류_DB"

TAB_SCHEDULE = "방문일정_마스터"
TAB_DOC_LOGS = "사전서류_상세로그"
TAB_ONSITE = "현장방문_인터뷰"
TAB_ITEMS_CFG = "항목마스터_설정"

SCHEDULE_COLS = [
    "방문ID", "거래처코드", "업체명", "업체유형", "점검목적",
    "방문예정일", "서류제출기한", "평가자", "담당자이메일", "접속토큰",
    "드라이브폴더ID", "설비스위치JSON", "제외항목JSON", "표지프로필JSON",
    "진행상태", "초기안내발송일시", "최근독촉발송일시", "사전알람건수",
    "자동부적합여부", "종합점수_퍼센트", "최종등급", "종합의견", "생성일시", "수정일시"
]

DOC_LOG_COLS = [
    "로그키", "방문ID", "업체명", "영역코드", "항목ID", "항목명", "배점",
    "제출회차", "파일명", "드라이브파일ID", "드라이브뷰어URL", "이미지직접URL",
    "AI판정코드", "AI알람배지", "AI점수", "문서확인일자", "AI판독사유", "보고서지적문구",
    "1차결함이력", "관리자확정점수", "관리자확정지적문구", "감점확정여부",
    "개선조치내용", "개선완료일", "개선사진파일ID", "개선사진URL", "업로드일시"
]

ONSITE_COLS = [
    "현장키", "방문ID", "업체명", "영역코드", "항목ID", "항목명", "배점",
    "현장득점", "현장간편메모", "보고서정식지적문구", "근거사진파일ID목록", "근거사진URL목록",
    "개선조치내용", "개선완료일", "개선사진파일ID", "개선사진URL", "점검일시"
]

ITEMS_CFG_COLS = [
    "항목ID", "영역코드", "단계(PRE_DOC/ON_SITE)", "번호", "항목명", "배점",
    "TYPE_A(식품원료OEM)", "TYPE_B(직접부자재)", "TYPE_C(외포장세제)", "TYPE_D(수입유통)",
    "조건스위치키", "스위치반전여부", "상시필수유형", "업체안내문구", "AI채점체크포인트",
    "현장동선순서", "심사원3단족보", "보고서세부확인기준", "스키마버전"
]

_TOKEN_LOCK = threading.Lock()
_OAUTH_CACHE: Dict[str, Any] = {"access_token": "", "exp_ts": 0.0}
_SHEET_WRITE_LOCK = threading.RLock()
_DRIVE_FOLDER_CACHE: Dict[str, str] = {"root_id": ""}
_ITEMS_MASTER_CACHE: Dict[str, Any] = {"ts": 0.0, "items": None}


def get_env_health_status() -> Dict[str, bool]:
    has_creds = bool(os.environ.get("GOOGLE_CREDENTIALS_JSON", "").strip())
    has_sheet = bool(os.environ.get("VISIT_AUDIT_SHEET_ID", "").strip())
    has_gemini = bool(os.environ.get("GEMINI_API_KEY", "").strip())
    has_mail = bool(
        ((os.environ.get("SMTP_EMAIL") or os.environ.get("PATIENT_TRACE_SMTP_USER"))
         and (os.environ.get("SMTP_PASSWORD") or os.environ.get("PATIENT_TRACE_SMTP_PASS")))
        or os.environ.get("GAS_MAIL_WEBHOOK_URL")
        or os.environ.get("PATIENT_TRACE_GAS_URL")
    )
    return {
        "GOOGLE_CREDENTIALS_JSON": has_creds,
        "VISIT_AUDIT_SHEET_ID": has_sheet,
        "GEMINI_API_KEY": has_gemini,
        "MAIL_SENDER": has_mail,
    }


# ==============================================================================
# 0-1. 다중 파일 파싱/패킹 · 사전포털 마감잠금 · 업체 블라인드 데이터 정제 헬퍼
# ==============================================================================
def is_preaudit_locked(status_str: str) -> bool:
    s = str(status_str or "").strip()
    if s in ("현장점검완료", "개선대책회신대기", "개선조치회신완료"):
        return True
    if "개선대책" in s or "개선조치" in s:
        return True
    return False


def parse_multi_files_from_doc_row(d_row: Dict[str, str]) -> List[Dict[str, str]]:
    if not d_row:
        return []
    raw_fids = [x.strip() for x in (d_row.get("드라이브파일ID") or "").split(",") if x.strip()]
    raw_names_str = (d_row.get("파일명") or "").strip()
    if "||" in raw_names_str:
        raw_names = [x.strip() for x in raw_names_str.split("||") if x.strip()]
    elif raw_names_str:
        raw_names = [raw_names_str]
    else:
        raw_names = []

    raw_views = [x.strip() for x in (d_row.get("드라이브뷰어URL") or "").split(",") if x.strip()]
    raw_directs = [x.strip() for x in (d_row.get("이미지직접URL") or "").split(",") if x.strip()]

    if not raw_fids:
        return []

    files_out: List[Dict[str, str]] = []
    for idx, fid in enumerate(raw_fids):
        fn = raw_names[idx] if idx < len(raw_names) else (raw_names[0] if len(raw_names) == 1 and len(raw_fids) == 1 else f"첨부파일_{idx + 1}")
        vu = raw_views[idx] if idx < len(raw_views) else f"https://drive.google.com/file/d/{fid}/view?usp=drivesdk"
        du = raw_directs[idx] if idx < len(raw_directs) else f"https://lh3.googleusercontent.com/d/{fid}=w1600"
        files_out.append({
            "file_id": fid,
            "file_name": fn,
            "view_url": vu,
            "direct_url": du,
        })
    return files_out


def pack_multi_files_to_doc_fields(files_list: List[Dict[str, str]]) -> Dict[str, str]:
    if not files_list:
        return {
            "파일명": "",
            "드라이브파일ID": "",
            "드라이브뷰어URL": "",
            "이미지직접URL": "",
        }
    return {
        "파일명": " || ".join(f.get("file_name", "첨부파일") for f in files_list),
        "드라이브파일ID": ",".join(f.get("file_id", "") for f in files_list if f.get("file_id")),
        "드라이브뷰어URL": ",".join(f.get("view_url", "") for f in files_list if f.get("view_url")),
        "이미지직접URL": ",".join(f.get("direct_url", "") for f in files_list if f.get("direct_url")),
    }


def sanitize_item_for_partner(it: Dict[str, Any]) -> Dict[str, Any]:
    """협력업체 브라우저로 내려보내는 항목 정보에서 배점·AI채점기준·심사원족보를 원천 제거"""
    return {
        "id": it.get("id", ""),
        "section": it.get("section", ""),
        "stage": it.get("stage", "PRE_DOC"),
        "no": it.get("no", 1),
        "title": it.get("title", ""),
        "guide": it.get("guide", ""),
    }


def sanitize_doc_log_for_partner(d_row: Dict[str, str]) -> Optional[Dict[str, Any]]:
    """협력업체 브라우저로 내려보내는 업로드 로그에서 AI점수·판정배지·판독사유·지적문구 원천 제거"""
    if not d_row:
        return None
    files_list = parse_multi_files_from_doc_row(d_row)
    if not files_list:
        return None
    car_urls = [x.strip() for x in (d_row.get("개선사진URL") or "").split(",") if x.strip()]
    return {
        "항목ID": d_row.get("항목ID", ""),
        "항목명": d_row.get("항목명", ""),
        "파일개수": len(files_list),
        "파일목록": files_list,
        "업로드일시": d_row.get("업로드일시", ""),
        "개선조치내용": d_row.get("개선조치내용", ""),
        "개선완료일": d_row.get("개선완료일", ""),
        "개선사진목록": car_urls,
    }


def sanitize_deduction_for_partner(ded: Dict[str, Any]) -> Dict[str, Any]:
    """사후 개선대책(CAR) 회신 화면에서도 배점·득점을 숨기고 개선요청 사항만 전달"""
    return {
        "section": ded.get("section", ""),
        "stage": ded.get("stage", ""),
        "item_id": ded.get("item_id", ""),
        "title": ded.get("title", ""),
        "note": ded.get("note", ""),
        "car_action": ded.get("car_action", ""),
        "car_date": ded.get("car_date", ""),
        "car_photo_urls": ded.get("car_photo_urls", []),
    }


# ==============================================================================
# 1. Google Sheets / Drive 인증 및 공통 재시도 유틸리티
# ==============================================================================
def api_call_with_retry(func, *args, **kwargs):
    for attempt in range(4):
        try:
            return func(*args, **kwargs)
        except Exception as exc:
            msg = str(exc)
            if any(k in msg for k in ("429", "Quota", "RESOURCE_EXHAUSTED", "500", "503", "SSL", "Connection")):
                time.sleep(1.3 * (attempt + 1))
                continue
            raise
    return func(*args, **kwargs)


def create_google_credentials():
    raw_cred = os.environ.get("GOOGLE_CREDENTIALS_JSON", "").strip()
    if not raw_cred:
        raise RuntimeError("환경변수 GOOGLE_CREDENTIALS_JSON 이 아직 설정되지 않았습니다.")
    info = json.loads(raw_cred)
    if "refresh_token" in info and "client_id" in info:
        with _TOKEN_LOCK:
            now_ts = time.time()
            if not _OAUTH_CACHE["access_token"] or now_ts >= _OAUTH_CACHE["exp_ts"]:
                seed = OAuthCredentials(
                    token=None,
                    refresh_token=info["refresh_token"],
                    token_uri=info.get("token_uri", "https://oauth2.googleapis.com/token"),
                    client_id=info["client_id"],
                    client_secret=info["client_secret"],
                )
                seed.refresh(GoogleAuthRequest())
                _OAUTH_CACHE["access_token"] = seed.token
                _OAUTH_CACHE["exp_ts"] = now_ts + 2400.0
            tok = _OAUTH_CACHE["access_token"]
        return OAuthCredentials(
            token=tok,
            refresh_token=info["refresh_token"],
            token_uri=info.get("token_uri", "https://oauth2.googleapis.com/token"),
            client_id=info["client_id"],
            client_secret=info["client_secret"],
        )
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    return ServiceAccountCredentials.from_service_account_info(info, scopes=scopes)


def get_drive_bearer_token() -> str:
    creds = create_google_credentials()
    if not getattr(creds, "token", None) or not getattr(creds, "valid", True):
        creds.refresh(GoogleAuthRequest())
    return str(creds.token)


def open_visit_spreadsheet():
    raw_id = os.environ.get("VISIT_AUDIT_SHEET_ID", "").strip()
    if not raw_id:
        raise HTTPException(status_code=500, detail="Vercel 환경변수 VISIT_AUDIT_SHEET_ID 를 먼저 설정해 주세요.")
    if not os.environ.get("GOOGLE_CREDENTIALS_JSON", "").strip():
        raise HTTPException(status_code=500, detail="Vercel 환경변수 GOOGLE_CREDENTIALS_JSON 을 먼저 설정해 주세요.")
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9\-_]+)", raw_id)
    sheet_id = m.group(1) if m else raw_id
    creds = create_google_credentials()
    client = gspread.authorize(creds)
    return api_call_with_retry(client.open_by_key, sheet_id)


def safe_ws_update(ws, matrix: List[List[Any]], range_name: str = "A1"):
    try:
        api_call_with_retry(ws.update, values=matrix, range_name=range_name, value_input_option="USER_ENTERED")
    except TypeError:
        api_call_with_retry(ws.update, range_name, matrix, value_input_option="USER_ENTERED")


def _build_master_seed_rows(src_items: List[Dict[str, Any]]) -> List[List[str]]:
    seed_rows = [ITEMS_CFG_COLS]
    for it in src_items:
        t_set = set(it.get("types", []))
        seed_rows.append([
            it["id"],
            it["section"],
            it["stage"],
            str(it["no"]),
            it["title"],
            str(it["weight"]),
            "Y" if "TYPE_A" in t_set else "N",
            "Y" if "TYPE_B" in t_set else "N",
            "Y" if "TYPE_C" in t_set else "N",
            "Y" if "TYPE_D" in t_set else "N",
            it.get("switch_key", ""),
            "Y" if it.get("reverse_switch") else "N",
            ",".join(it.get("always_on_types", [])),
            it.get("guide", ""),
            it.get("ai_criteria", ""),
            str(it.get("onsite_order", 0)),
            it.get("auditor_guide", ""),
            it.get("detail_criteria", ""),
            CHECKLIST_SCHEMA_VERSION,
        ])
    return seed_rows


def ensure_all_tabs_initialized(sh) -> Dict[str, Any]:
    ws_list = api_call_with_retry(sh.worksheets)
    by_title = {w.title.strip(): w for w in ws_list}

    def _get_or_create(title: str, headers: List[str], rows_n: int = 1000):
        if title in by_title:
            ws = by_title[title]
            first_r = api_call_with_retry(ws.row_values, 1)
            if not first_r:
                safe_ws_update(ws, [headers])
            elif any(h not in first_r for h in headers):
                merged_h = first_r + [h for h in headers if h not in first_r]
                if ws.col_count < len(merged_h) + 1:
                    api_call_with_retry(ws.add_cols, len(merged_h) + 2 - ws.col_count)
                safe_ws_update(ws, [merged_h])
            return ws
        ws = api_call_with_retry(sh.add_worksheet, title=title, rows=rows_n, cols=len(headers) + 2)
        safe_ws_update(ws, [headers])
        by_title[title] = ws
        return ws

    ws_sched = _get_or_create(TAB_SCHEDULE, SCHEDULE_COLS, 600)
    ws_docs = _get_or_create(TAB_DOC_LOGS, DOC_LOG_COLS, 3000)
    ws_site = _get_or_create(TAB_ONSITE, ONSITE_COLS, 1500)

    if TAB_ITEMS_CFG not in by_title:
        ws_cfg = _get_or_create(TAB_ITEMS_CFG, ITEMS_CFG_COLS, 200)
        safe_ws_update(ws_cfg, _build_master_seed_rows(MASTER_CHECKLIST))
    else:
        ws_cfg = _get_or_create(TAB_ITEMS_CFG, ITEMS_CFG_COLS, 200)

    return {"sched": ws_sched, "docs": ws_docs, "site": ws_site, "cfg": ws_cfg}


def rows_to_records(rows: List[List[Any]]) -> List[Dict[str, str]]:
    if not rows or len(rows) < 2:
        return []
    hdr = [str(h).strip() for h in rows[0]]
    out: List[Dict[str, str]] = []
    for r in rows[1:]:
        if not any(str(x).strip() for x in r):
            continue
        padded = [str(x).strip() for x in r] + [""] * max(0, len(hdr) - len(r))
        out.append(dict(zip(hdr, padded[:len(hdr)])))
    return out


def save_records_to_ws(ws, cols: List[str], records: List[Dict[str, Any]], prev_row_cnt: int = 0):
    matrix: List[List[str]] = [cols]
    for rec in records:
        matrix.append([str(rec.get(c, "")) if rec.get(c) is not None else "" for c in cols])
    if ws.row_count < len(matrix) + 10:
        api_call_with_retry(ws.add_rows, max(200, len(matrix) + 50 - ws.row_count))
    if prev_row_cnt > len(matrix):
        pad = [[""] * len(cols) for _ in range(prev_row_cnt - len(matrix))]
        safe_ws_update(ws, matrix + pad)
    else:
        safe_ws_update(ws, matrix)


def sync_master_checklist_to_sheet(sh) -> List[Dict[str, Any]]:
    """코드의 최신 MASTER_CHECKLIST(v3)로 구글 시트 [항목마스터_설정] 탭을 덮어쓰고 캐시 갱신"""
    tabs = ensure_all_tabs_initialized(sh)
    raw_rows = api_call_with_retry(tabs["cfg"].get_all_values)
    seed_matrix = _build_master_seed_rows(MASTER_CHECKLIST)
    if tabs["cfg"].col_count < len(ITEMS_CFG_COLS) + 1:
        api_call_with_retry(tabs["cfg"].add_cols, len(ITEMS_CFG_COLS) + 2 - tabs["cfg"].col_count)
    if len(raw_rows) > len(seed_matrix):
        pad = [[""] * len(ITEMS_CFG_COLS) for _ in range(len(raw_rows) - len(seed_matrix))]
        safe_ws_update(tabs["cfg"], seed_matrix + pad)
    else:
        safe_ws_update(tabs["cfg"], seed_matrix)
    _ITEMS_MASTER_CACHE["items"] = [dict(x) for x in MASTER_CHECKLIST]
    _ITEMS_MASTER_CACHE["ts"] = time.time()
    return _ITEMS_MASTER_CACHE["items"]


def load_custom_master_checklist(sh, force: bool = False) -> List[Dict[str, Any]]:
    now_ts = time.time()
    if not force and _ITEMS_MASTER_CACHE["items"] is not None and (now_ts - _ITEMS_MASTER_CACHE["ts"] < 600.0):
        return _ITEMS_MASTER_CACHE["items"]

    tabs = ensure_all_tabs_initialized(sh)
    raw_rows = api_call_with_retry(tabs["cfg"].get_all_values)
    recs = rows_to_records(raw_rows)
    if not recs:
        return sync_master_checklist_to_sheet(sh)

    # 스키마 버전이 다르거나 구버전 시드인 경우 최신 기준표로 자동 마이그레이션
    sheet_versions = {r.get("스키마버전", "").strip() for r in recs if r.get("항목ID", "").strip()}
    if CHECKLIST_SCHEMA_VERSION not in sheet_versions:
        return sync_master_checklist_to_sheet(sh)

    default_by_id = {x["id"]: x for x in MASTER_CHECKLIST}
    loaded: List[Dict[str, Any]] = []
    for r in recs:
        iid = r.get("항목ID", "").strip()
        if not iid:
            continue
        types_list = []
        if r.get("TYPE_A(식품원료OEM)", "N").upper() == "Y":
            types_list.append("TYPE_A")
        if r.get("TYPE_B(직접부자재)", "N").upper() == "Y":
            types_list.append("TYPE_B")
        if r.get("TYPE_C(외포장세제)", "N").upper() == "Y":
            types_list.append("TYPE_C")
        if r.get("TYPE_D(수입유통)", "N").upper() == "Y":
            types_list.append("TYPE_D")

        always_on = [x.strip() for x in r.get("상시필수유형", "").split(",") if x.strip()]
        base_def = default_by_id.get(iid, {})
        try:
            w_int = int(float(r.get("배점", "10") or 10))
        except ValueError:
            w_int = 10
        try:
            no_int = int(float(r.get("번호", "1") or 1))
        except ValueError:
            no_int = 1
        try:
            ord_int = int(float(r.get("현장동선순서", "") or base_def.get("onsite_order", 0) or 0))
        except ValueError:
            ord_int = int(base_def.get("onsite_order", 0) or 0)

        loaded.append({
            "id": iid,
            "section": r.get("영역코드", "SEC1").strip() or "SEC1",
            "stage": r.get("단계(PRE_DOC/ON_SITE)", "PRE_DOC").strip() or "PRE_DOC",
            "no": no_int,
            "onsite_order": ord_int,
            "title": r.get("항목명", "").strip() or base_def.get("title", iid),
            "weight": w_int,
            "types": types_list,
            "switch_key": r.get("조건스위치키", "").strip(),
            "reverse_switch": r.get("스위치반전여부", "N").strip().upper() == "Y",
            "always_on_types": always_on,
            "guide": r.get("업체안내문구", "").strip() or base_def.get("guide", ""),
            "auditor_guide": r.get("심사원3단족보", "").strip() or base_def.get("auditor_guide", ""),
            "detail_criteria": r.get("보고서세부확인기준", "").strip() or base_def.get("detail_criteria", ""),
            "ai_criteria": r.get("AI채점체크포인트", "").strip() or base_def.get("ai_criteria", ""),
            "critical_auto_fail_check": bool(base_def.get("critical_auto_fail_check", False)),
        })

    if loaded:
        _ITEMS_MASTER_CACHE["items"] = loaded
        _ITEMS_MASTER_CACHE["ts"] = now_ts
        return loaded
    return MASTER_CHECKLIST


# ==============================================================================
# 2. 관리자 인증 & Google Drive 폴더 생성 / 파일 업로드 / 이미지 다운로드
# ==============================================================================
def verify_admin_pw(x_admin_password: Optional[str] = Header(default=None)):
    expected = os.environ.get("ADMIN_PASSWORD", "2082").strip()
    if not x_admin_password or x_admin_password.strip() != expected:
        raise HTTPException(status_code=401, detail="관리자 비밀번호가 일치하지 않습니다.")
    return True


def ensure_drive_folder(folder_name: str, parent_id: str = "") -> str:
    token = get_drive_bearer_token()
    headers = {"Authorization": f"Bearer {token}"}
    safe_q_name = folder_name.replace("'", "\\'")
    q_parts = [
        "mimeType='application/vnd.google-apps.folder'",
        f"name='{safe_q_name}'",
        "trashed=false",
    ]
    if parent_id:
        q_parts.append(f"'{parent_id}' in parents")

    r_search = requests.get(
        "https://www.googleapis.com/drive/v3/files",
        headers=headers,
        params={"q": " and ".join(q_parts), "fields": "files(id,name)", "pageSize": 5, "supportsAllDrives": "true", "includeItemsFromAllDrives": "true"},
        timeout=12,
    )
    if r_search.status_code == 200:
        files = (r_search.json() or {}).get("files") or []
        if files and files[0].get("id"):
            return str(files[0]["id"]).strip()

    meta: Dict[str, Any] = {"name": folder_name, "mimeType": "application/vnd.google-apps.folder"}
    if parent_id:
        meta["parents"] = [parent_id]

    r_create = requests.post(
        "https://www.googleapis.com/drive/v3/files?supportsAllDrives=true&fields=id",
        headers={**headers, "Content-Type": "application/json"},
        json=meta,
        timeout=12,
    )
    if r_create.status_code not in (200, 201):
        raise RuntimeError(f"Drive 폴더 생성 실패 (HTTP {r_create.status_code}): {r_create.text[:180]}")
    return str((r_create.json() or {}).get("id") or "").strip()


def ensure_partner_visit_drive_folder(visit_date: str, company_name: str, vendor_code: str = "") -> str:
    env_root = os.environ.get("DRIVE_ROOT_FOLDER_ID", "").strip()
    if env_root:
        root_id = env_root
    elif _DRIVE_FOLDER_CACHE.get("root_id"):
        root_id = _DRIVE_FOLDER_CACHE["root_id"]
    else:
        root_id = ensure_drive_folder(DRIVE_ROOT_FOLDER_NAME)
        _DRIVE_FOLDER_CACHE["root_id"] = root_id

    clean_comp = re.sub(r'[\\/:*?"<>|]+', "_", company_name.strip())
    clean_dt = re.sub(r"[^0-9]", "", visit_date or now_kst().strftime("%Y%m%d"))[:8] or now_kst().strftime("%Y%m%d")
    code_sfx = f"_{vendor_code.strip()}" if vendor_code and vendor_code.strip() else ""
    sub_name = f"{clean_dt}_{clean_comp}{code_sfx}"
    return ensure_drive_folder(sub_name, parent_id=root_id)


def upload_bytes_to_drive(raw_bytes: bytes, mime_type: str, file_name: str, folder_id: str) -> Dict[str, str]:
    token = get_drive_bearer_token()
    meta: Dict[str, Any] = {"name": file_name}
    if folder_id:
        meta["parents"] = [folder_id]

    boundary = f"yonsei_visit_{uuid.uuid4().hex}"
    body = (
        f"--{boundary}\r\n"
        f"Content-Type: application/json; charset=UTF-8\r\n\r\n"
        f"{json.dumps(meta, ensure_ascii=False)}\r\n"
        f"--{boundary}\r\n"
        f"Content-Type: {mime_type or 'application/octet-stream'}\r\n\r\n"
    ).encode("utf-8") + raw_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")

    resp = requests.post(
        "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true&fields=id,webViewLink",
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": f"multipart/related; boundary={boundary}",
        },
        data=body,
        timeout=25,
    )
    if resp.status_code not in (200, 201):
        raise RuntimeError(f"Drive 파일 업로드 실패 (HTTP {resp.status_code}): {resp.text[:200]}")

    rj = resp.json() or {}
    fid = str(rj.get("id") or "").strip()
    try:
        requests.post(
            f"https://www.googleapis.com/drive/v3/files/{fid}/permissions?supportsAllDrives=true",
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
            json={"role": "reader", "type": "anyone"},
            timeout=6,
        )
    except Exception:
        pass

    return {
        "file_id": fid,
        "view_url": str(rj.get("webViewLink") or f"https://drive.google.com/file/d/{fid}/view?usp=drivesdk"),
        "direct_url": f"https://lh3.googleusercontent.com/d/{fid}=w1600",
    }


def create_drive_resumable_upload_session(
    file_name: str,
    mime_type: str,
    folder_id: str,
    origin_url: str = "",
    file_size: int = 0,
) -> str:
    """3MB 초과 대용량 단일 PDF용 Google Drive 1회용 Resumable 직전송 URL 발급 (CORS Origin 연동)"""
    token = get_drive_bearer_token()
    meta: Dict[str, Any] = {"name": file_name}
    if folder_id:
        meta["parents"] = [folder_id]

    headers: Dict[str, str] = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json; charset=UTF-8",
        "X-Upload-Content-Type": mime_type or "application/pdf",
    }
    if file_size and int(file_size) > 0:
        headers["X-Upload-Content-Length"] = str(int(file_size))
    if origin_url:
        headers["Origin"] = origin_url.rstrip("/")

    resp = requests.post(
        "https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true&fields=id,webViewLink",
        headers=headers,
        json=meta,
        timeout=15,
    )
    if resp.status_code not in (200, 201):
        raise RuntimeError(f"대용량 업로드 세션 생성 실패 (HTTP {resp.status_code}): {resp.text[:180]}")

    upload_url = (resp.headers.get("Location") or "").strip()
    if not upload_url:
        raise RuntimeError("Google Drive 업로드 세션 URL(Location)을 받지 못했습니다.")
    return upload_url


def finalize_drive_resumable_file(file_id: str, expected_drive_name: str = "", folder_id: str = "") -> Dict[str, str]:
    """브라우저 직전송 완료 후 파일 ID 확인 및 읽기 권한 부여"""
    token = get_drive_bearer_token()
    headers = {"Authorization": f"Bearer {token}"}
    fid = (file_id or "").strip()

    if not fid and expected_drive_name:
        safe_q_name = expected_drive_name.replace("'", "\\'")
        q_parts = [f"name='{safe_q_name}'", "trashed=false"]
        if folder_id:
            q_parts.append(f"'{folder_id}' in parents")
        r_find = requests.get(
            "https://www.googleapis.com/drive/v3/files",
            headers=headers,
            params={
                "q": " and ".join(q_parts),
                "fields": "files(id,webViewLink,createdTime)",
                "orderBy": "createdTime desc",
                "pageSize": 3,
                "supportsAllDrives": "true",
                "includeItemsFromAllDrives": "true",
            },
            timeout=10,
        )
        if r_find.status_code == 200:
            found = (r_find.json() or {}).get("files") or []
            if found and found[0].get("id"):
                fid = str(found[0]["id"]).strip()

    if not fid:
        raise RuntimeError("업로드된 드라이브 파일 ID를 확인할 수 없습니다.")

    try:
        requests.post(
            f"https://www.googleapis.com/drive/v3/files/{fid}/permissions?supportsAllDrives=true",
            headers={**headers, "Content-Type": "application/json"},
            json={"role": "reader", "type": "anyone"},
            timeout=6,
        )
    except Exception:
        pass

    return {
        "file_id": fid,
        "view_url": f"https://drive.google.com/file/d/{fid}/view?usp=drivesdk",
        "direct_url": f"https://lh3.googleusercontent.com/d/{fid}=w1600",
    }


def download_drive_file_bytes_with_mime(
    file_id: str,
    bearer_token: str = "",
    max_bytes: int = 45 * 1024 * 1024,
) -> Tuple[Optional[bytes], str]:
    if not file_id:
        return None, ""
    try:
        token = bearer_token or get_drive_bearer_token()
        with requests.get(
            f"https://www.googleapis.com/drive/v3/files/{file_id}?alt=media&supportsAllDrives=true",
            headers={"Authorization": f"Bearer {token}"},
            stream=True,
            timeout=25,
        ) as r:
            if r.status_code != 200:
                return None, ""
            cl = r.headers.get("Content-Length")
            if cl and cl.isdigit() and int(cl) > max_bytes:
                return None, "OVERSIZE"
            ct = (r.headers.get("Content-Type") or "application/octet-stream").split(";")[0].strip()
            chunks: List[bytes] = []
            tot = 0
            for chunk in r.iter_content(chunk_size=262144):
                if not chunk:
                    continue
                tot += len(chunk)
                if tot > max_bytes:
                    return None, "OVERSIZE"
                chunks.append(chunk)
            data = b"".join(chunks)
            return (data, ct) if data else (None, "")
    except Exception:
        pass
    return None, ""


def download_drive_file_bytes(file_id: str, bearer_token: str = "") -> Optional[bytes]:
    b, _ = download_drive_file_bytes_with_mime(file_id, bearer_token=bearer_token)
    return b



# ==============================================================================
# 3. Gemini AI 호출 엔진 (사전서류 다중 파일 통합 판독 + 현장메모 보고서 문장화)
# ==============================================================================
_RESOLVED_MODEL_CACHE: Dict[str, str] = {}


def _clean_gemini_api_key() -> str:
    raw_k = os.environ.get("GEMINI_API_KEY", "").strip().strip('"').strip("'")
    if "=" in raw_k and not raw_k.startswith("AIza"):
        raw_k = raw_k.split("=", 1)[1].strip().strip('"').strip("'")
    return re.sub(r"\s+", "", raw_k)


def _normalize_model_slug(raw_model: str, default_slug: str = "gemini-3.8-flash") -> str:
    s = (raw_model or "").strip().strip('"').strip("'").strip()
    if not s:
        return default_slug
    s = (
        s.replace("제미나이", "gemini")
        .replace("플래쉬", "flash")
        .replace("플래시", "flash")
        .replace("프로", "pro")
        .replace("라이트", "lite")
    )
    s = s.lower()
    if s.startswith("models/"):
        s = s[len("models/"):].strip()
    s = re.sub(r"[\s_]+", "-", s)
    s = re.sub(r"-+", "-", s).strip("-")
    if s and not s.startswith("gemini-"):
        s = f"gemini-{s}"
    return s or default_slug


def _extract_google_error_detail(resp_text: str) -> str:
    try:
        err = (json.loads(resp_text) or {}).get("error") or {}
        msg = str(err.get("message") or "").strip()
        status = str(err.get("status") or "").strip()
        if msg:
            return f"{status} - {msg}" if status else msg
    except Exception:
        pass
    return re.sub(r"\s+", " ", resp_text).strip()[:220]


def _find_matching_server_models(api_key: str, target_slug: str) -> List[str]:
    matched: List[str] = []
    all_supported: List[str] = []
    try:
        r = requests.get(
            f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}",
            timeout=10,
        )
        if r.status_code == 200:
            for m in (r.json() or {}).get("models") or []:
                methods = m.get("supportedGenerationMethods") or []
                name = str(m.get("name") or "").replace("models/", "").strip()
                if "generateContent" not in methods or not name.startswith("gemini"):
                    continue
                if any(k in name for k in ("embedding", "tts", "image", "robotics", "aqa", "veo", "imagen")):
                    continue
                all_supported.append(name)
    except Exception:
        return []

    ver_tokens = re.findall(r"\d+(?:\.\d+)?", target_slug)
    want_ver = ver_tokens[0] if ver_tokens else ""
    want_tier = "flash" if "flash" in target_slug else ("pro" if "pro" in target_slug else "")

    for name in all_supported:
        if name == target_slug or name.startswith(target_slug):
            matched.append(name)
    for name in all_supported:
        if want_ver and want_ver in name and (not want_tier or want_tier in name) and name not in matched:
            matched.append(name)

    for name in sorted(all_supported, reverse=True):
        if "flash" in name and "lite" not in name and name not in matched:
            matched.append(name)
    for name in sorted(all_supported, reverse=True):
        if name not in matched:
            matched.append(name)

    return matched


def _post_gemini_generate(api_key: str, raw_model_env: str, payload: Dict[str, Any], timeout_sec: int = 40) -> Dict[str, Any]:
    target_slug = _normalize_model_slug(raw_model_env, "gemini-3.8-flash")
    first_try = _RESOLVED_MODEL_CACHE.get(target_slug, target_slug)

    url = f"https://generativelanguage.googleapis.com/v1beta/models/{first_try}:generateContent?key={api_key}"
    resp = requests.post(url, json=payload, timeout=timeout_sec)
    if resp.status_code == 200:
        _RESOLVED_MODEL_CACHE[target_slug] = first_try
        return resp.json() or {}

    last_code = resp.status_code
    last_detail = _extract_google_error_detail(resp.text)

    if resp.status_code == 404:
        server_candidates = _find_matching_server_models(api_key, target_slug)
        for cand in server_candidates:
            if cand == first_try:
                continue
            r2 = requests.post(
                f"https://generativelanguage.googleapis.com/v1beta/models/{cand}:generateContent?key={api_key}",
                json=payload,
                timeout=timeout_sec,
            )
            if r2.status_code == 200:
                _RESOLVED_MODEL_CACHE[target_slug] = cand
                return r2.json() or {}
            last_code = r2.status_code
            last_detail = _extract_google_error_detail(r2.text)
            if r2.status_code not in (404, 400):
                break

    raise RuntimeError(f"Gemini API 오류 (HTTP {last_code}, 요청모델={first_try}): {last_detail}")


def _upload_temp_file_to_gemini(api_key: str, raw_b: bytes, mime_type: str) -> Tuple[str, str]:
    """10MB 초과 대용량 PDF를 Gemini File API에 임시 업로드하고 (file_name, file_uri) 반환"""
    start_resp = requests.post(
        f"https://generativelanguage.googleapis.com/upload/v1beta/files?key={api_key}",
        headers={
            "X-Goog-Upload-Protocol": "resumable",
            "X-Goog-Upload-Command": "start",
            "X-Goog-Upload-Header-Content-Length": str(len(raw_b)),
            "X-Goog-Upload-Header-Content-Type": mime_type,
            "Content-Type": "application/json",
        },
        json={"file": {"display_name": f"audit_doc_{uuid.uuid4().hex[:8]}"}},
        timeout=15,
    )
    if start_resp.status_code not in (200, 201):
        raise RuntimeError(f"Gemini File API 세션 시작 실패 (HTTP {start_resp.status_code})")

    up_url = (start_resp.headers.get("X-Goog-Upload-URL") or "").strip()
    if not up_url:
        raise RuntimeError("Gemini File API 업로드 URL 누락")

    fin_resp = requests.post(
        up_url,
        headers={
            "Content-Length": str(len(raw_b)),
            "X-Goog-Upload-Offset": "0",
            "X-Goog-Upload-Command": "upload, finalize",
        },
        data=raw_b,
        timeout=35,
    )
    if fin_resp.status_code not in (200, 201):
        raise RuntimeError(f"Gemini File API 전송 실패 (HTTP {fin_resp.status_code})")

    f_info = (fin_resp.json() or {}).get("file") or {}
    f_name = str(f_info.get("name") or "").strip()
    f_uri = str(f_info.get("uri") or "").strip()
    state = str(f_info.get("state") or "").upper()

    for _ in range(6):
        if state != "PROCESSING" or not f_name:
            break
        time.sleep(1.5)
        chk = requests.get(
            f"https://generativelanguage.googleapis.com/v1beta/{f_name}?key={api_key}",
            timeout=8,
        )
        if chk.status_code == 200:
            cj = chk.json() or {}
            state = str(cj.get("state") or "").upper()
            f_uri = str(cj.get("uri") or f_uri).strip()

    if not f_uri:
        raise RuntimeError("Gemini File API URI 획득 실패")
    return f_name, f_uri


def _delete_temp_file_from_gemini(api_key: str, gemini_file_name: str):
    if not gemini_file_name:
        return
    try:
        requests.delete(
            f"https://generativelanguage.googleapis.com/v1beta/{gemini_file_name}?key={api_key}",
            timeout=6,
        )
    except Exception:
        pass


def analyze_uploaded_files_with_gemini(prompt_text: str, files_payload: List[Tuple[bytes, str]]) -> Dict[str, Any]:
    api_key = _clean_gemini_api_key()
    if not api_key:
        return {
            "status_code": "WARN_PARTIAL",
            "alert_badge": "육안확인필요",
            "earned_score": 0,
            "max_score": 10,
            "detected_doc_date": "미확인",
            "summary_reason": "GEMINI_API_KEY 미설정으로 자동 채점이 보류되었습니다. 담당자 육안 확인이 필요합니다.",
            "audit_deduction_note": "",
        }

    valid_files = [(b, m) for b, m in (files_payload or []) if b]
    if not valid_files:
        return {
            "status_code": "WARN_PARTIAL",
            "alert_badge": "대용량육안확인",
            "earned_score": 10,
            "max_score": 10,
            "detected_doc_date": "원본참조",
            "summary_reason": "드라이브에 대용량 원본 파일이 정상 저장되었습니다 (45MB 초과 대용량 문서 — 심사원 직접 열람 확인 대상).",
            "audit_deduction_note": "",
        }

    parts: List[Dict[str, Any]] = [{"text": prompt_text}]
    temp_gemini_names: List[str] = []
    acc_inline_bytes = 0

    try:
        for raw_b, mime_t in valid_files[:6]:
            eff_mime = mime_t or "image/jpeg"
            if eff_mime == "application/octet-stream":
                eff_mime = "application/pdf" if raw_b[:4] == b"%PDF" else "image/jpeg"
            if not (eff_mime.startswith("image/") or eff_mime == "application/pdf"):
                continue

            if len(raw_b) <= 10 * 1024 * 1024 and (acc_inline_bytes + len(raw_b) <= 12 * 1024 * 1024):
                parts.append({
                    "inline_data": {
                        "mime_type": eff_mime,
                        "data": base64.b64encode(raw_b).decode("ascii"),
                    }
                })
                acc_inline_bytes += len(raw_b)
            elif len(raw_b) <= 45 * 1024 * 1024:
                g_name, g_uri = _upload_temp_file_to_gemini(api_key, raw_b, eff_mime)
                temp_gemini_names.append(g_name)
                parts.append({
                    "file_data": {
                        "mime_type": eff_mime,
                        "file_uri": g_uri,
                    }
                })

        raw_vision_model = os.environ.get("GEMINI_MODEL_VISION", GEMINI_MODEL_VISION)
        res_json = _post_gemini_generate(
            api_key,
            raw_vision_model,
            {
                "contents": [{"role": "user", "parts": parts}],
                "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"},
            },
            timeout_sec=50,
        )

        cands = res_json.get("candidates") or []
        raw_txt = cands[0].get("content", {}).get("parts", [{}])[0].get("text", "{}") if cands else "{}"
        cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_txt.strip(), flags=re.IGNORECASE).strip()
        return json.loads(cleaned)
    finally:
        for g_nm in temp_gemini_names:
            _delete_temp_file_from_gemini(api_key, g_nm)



def polish_audit_summary_with_gemini(
    company_name: str,
    supplied_items: str,
    doc_deductions: List[Dict[str, str]],
    onsite_notes: List[Dict[str, str]],
    interview_memo: str,
    best_practices: str = "",
    process_ccp_memo: str = "",
) -> Dict[str, Any]:
    api_key = _clean_gemini_api_key()
    input_pack = {
        "company_name": company_name,
        "supplied_items": supplied_items,
        "best_practices": best_practices,
        "process_ccp_memo": process_ccp_memo,
        "interview_memo": interview_memo,
        "pre_doc_issues": doc_deductions,
        "onsite_memos": onsite_notes,
    }
    if not api_key:
        lines = []
        idx = 1
        if best_practices.strip():
            lines.append(f"{idx}. [우수사례/특기] {best_practices.strip()}")
            idx += 1
        if process_ccp_memo.strip():
            lines.append(f"{idx}. [설비/CCP 현황] {process_ccp_memo.strip()}")
            idx += 1
        if interview_memo.strip():
            lines.append(f"{idx}. {interview_memo.strip()}")
            idx += 1
        for o in onsite_notes:
            if o.get("memo"):
                prefix = "[점수 미반영] " if o.get("is_recommend") and not str(o["memo"]).startswith("[점수 미반영]") else ""
                lines.append(f"{idx}. [{o.get('title', '')}] {prefix}{o['memo']}")
                idx += 1
        for d in doc_deductions:
            if d.get("note"):
                lines.append(f"{idx}. [사전서류] {d['note']}")
                idx += 1
        return {"overall_opinion": "\n".join(lines), "polished_onsite": {}}

    prompt = (
        "당신은 연세유업 아산공장 식품안전팀 심사원입니다. 아래 입력 데이터를 바탕으로 방문점검 결과보고서 문구를 작성하십시오.\n\n"
        "[작성 규칙 - 절대 축약·창작 금지]\n"
        "1. `polished_onsite`: `onsite_memos`의 각 항목(`item_id`)별 간편 메모를 보고서 세부 시트의 '개선요청(지적사항)' 란에 들어갈 정중하고 명확한 개조식 지적 문구로 다듬으십시오.\n"
        "   - 만약 해당 항목의 `is_recommend` 값이 true이거나 원문이 `[점수 미반영]`으로 시작하면, 다듬은 문장 맨 앞에도 반드시 `[점수 미반영] ` 머리말을 유지하십시오.\n"
        "2. `overall_opinion`: 전자결재 기안문('심사결과보고서' 표지 하단)의 '종합의견' 란에 들어갈 1~10번 이내 번호 매긴 개조식 요약문을 아래 순서로 작성하십시오.\n"
        "   - 앞 번호: `best_practices`(우수사례/특기사항) 또는 `interview_memo`에 기재된 업체 운영 특징·우수 관리 사항(ERP/MES 전산 관리, 신규 설비 투자, 원료사 변경 테스트 현황 등 입력된 사실이 있을 때만 기재)\n"
        "   - 중간 번호: `process_ccp_memo` 또는 `interview_memo`에 기재된 주요 공정 설비 현황(여과망 Mesh, 포장기 Capa, CIP 운영 기준 등) 및 핵심 CCP 한계기준(온도·시간·검출감도 등 입력된 사실이 있을 때만 기재)\n"
        "   - 뒷 번호: `pre_doc_issues`(확정된 사전서류 결함) 및 `onsite_memos`(현장 지적·권고 사항)의 핵심 개선 필요사항을 빠짐없이 번호별로 요약\n"
        "3. 입력 데이터에 없는 수치(온도, 시간, 농도, 일자, Capa)나 설비명을 절대 추정하거나 창작하지 말고 오직 입력된 팩트만 기재하십시오.\n"
        "4. 반드시 아래 순수 JSON 형식으로만 반환하십시오:\n"
        '{"polished_onsite": {"항목ID": "정식 개선요청 문구"}, "overall_opinion": "1. ...\\n2. ...\\n3. ..."}\n\n'
        f"[입력 데이터]\n{json.dumps(input_pack, ensure_ascii=False)}"
    )
    raw_text_model = os.environ.get("GEMINI_MODEL_TEXT", GEMINI_MODEL_TEXT)
    try:
        res_json = _post_gemini_generate(
            api_key,
            raw_text_model,
            {
                "contents": [{"role": "user", "parts": [{"text": prompt}]}],
                "generationConfig": {"temperature": 0.15, "responseMimeType": "application/json"},
            },
            timeout_sec=28,
        )
        cands = res_json.get("candidates") or []
        raw_txt = cands[0].get("content", {}).get("parts", [{}])[0].get("text", "{}") if cands else "{}"
        cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_txt.strip(), flags=re.IGNORECASE).strip()
        parsed = json.loads(cleaned)
        if isinstance(parsed, dict):
            return parsed
    except Exception:
        pass
    return {"overall_opinion": interview_memo, "polished_onsite": {}}


# ==============================================================================
# 4. 이메일 발송 엔진 (SMTP 직접 발송 + GAS 웹앱 폴백)
# ==============================================================================
def send_system_email(to_emails_csv: str, subject: str, html_body: str) -> Tuple[bool, str]:
    recipients = [e.strip() for e in re.split(r"[,;]+", str(to_emails_csv or "")) if e.strip() and "@" in e]
    if not recipients:
        return False, "수신자 이메일 주소가 없습니다."

    smtp_user = (os.environ.get("SMTP_EMAIL") or os.environ.get("PATIENT_TRACE_SMTP_USER") or "").strip()
    smtp_pass = (os.environ.get("SMTP_PASSWORD") or os.environ.get("PATIENT_TRACE_SMTP_PASS") or "").strip()
    smtp_host = os.environ.get("SMTP_HOST", "smtp.gmail.com").strip()
    smtp_port = int(os.environ.get("SMTP_PORT", "587") or "587")

    if smtp_user and smtp_pass:
        try:
            msg = MIMEMultipart("alternative")
            msg["Subject"] = subject
            msg["From"] = formataddr(("연세유업 식품안전팀", smtp_user))
            msg["To"] = ", ".join(recipients)
            msg.attach(MIMEText(html_body, "html", "utf-8"))

            if smtp_port == 465:
                with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=15) as server:
                    server.login(smtp_user, smtp_pass)
                    server.sendmail(smtp_user, recipients, msg.as_string())
            else:
                with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
                    server.starttls()
                    server.login(smtp_user, smtp_pass)
                    server.sendmail(smtp_user, recipients, msg.as_string())
            return True, f"SMTP 발송 성공 ({len(recipients)}명)"
        except Exception as exc:
            smtp_err = str(exc)
    else:
        smtp_err = "SMTP 환경변수 미설정"

    gas_url = (os.environ.get("GAS_MAIL_WEBHOOK_URL") or os.environ.get("PATIENT_TRACE_GAS_URL") or "").strip()
    if gas_url:
        try:
            r = requests.post(
                gas_url,
                json={"action": "send_email", "to": ",".join(recipients), "subject": subject, "html_body": html_body},
                timeout=15,
            )
            if r.status_code == 200:
                return True, "GAS 웹앱 발송 성공"
        except Exception as g_exc:
            return False, f"{smtp_err} / GAS 오류: {g_exc}"

    return False, smtp_err


# ==============================================================================
# 5. 6대 영역(부자재 5대 영역) 100% 환산 점수 및 종합 등급 자동 계산기
#    - 해당없음(NA) 선택 시 배점 분모 자동 제외
#    - STEP 1 회의실 확인 목록(step1_doc_items): 사전 미제출 + AI 결함 알람 통합 제공
#    - [점수 미반영] 권고 항목: 만점 유지 + CAR 회신 목록 편입 지원
# ==============================================================================
def _is_na_marker(val: Any) -> bool:
    return str(val or "").strip().upper() in ("NA", "N/A", "해당없음", "NA_EXCLUDED")


def _safe_num(val: Any, default: float = 0.0) -> float:
    try:
        s = str(val or "").strip()
        return float(s) if s != "" else default
    except Exception:
        return default


def compute_visit_scorecard(
    sched_rec: Dict[str, str],
    doc_logs: List[Dict[str, str]],
    onsite_logs: List[Dict[str, str]],
    custom_master: List[Dict[str, Any]],
) -> Dict[str, Any]:
    p_type = sched_rec.get("업체유형", "TYPE_A") or "TYPE_A"
    try:
        switches = json.loads(sched_rec.get("설비스위치JSON") or "{}")
    except Exception:
        switches = {}
    try:
        excl_ids = json.loads(sched_rec.get("제외항목JSON") or "[]")
    except Exception:
        excl_ids = []

    active_items = get_active_checklist_for_partner(p_type, switches, excl_ids, custom_master)
    active_secs = PARTNER_TYPES.get(p_type, PARTNER_TYPES["TYPE_A"])["active_sections"]

    doc_by_id = {r["항목ID"]: r for r in doc_logs if r.get("방문ID") == sched_rec.get("방문ID")}
    site_by_id = {r["항목ID"]: r for r in onsite_logs if r.get("방문ID") == sched_rec.get("방문ID")}

    section_scores: Dict[str, Optional[float]] = {}
    section_details: Dict[str, List[Dict[str, Any]]] = {s["code"]: [] for s in AUDIT_SECTIONS}
    alert_items: List[Dict[str, Any]] = []
    deduction_items: List[Dict[str, Any]] = []
    unsubmitted_pre_items: List[Dict[str, Any]] = []
    step1_doc_items: List[Dict[str, Any]] = []

    eff_pre_total_cnt = 0
    eff_pre_submitted_cnt = 0

    for sec in AUDIT_SECTIONS:
        scode = sec["code"]
        if scode not in active_secs:
            section_scores[scode] = None
            continue

        sec_items = [it for it in active_items if it["section"] == scode]
        if not sec_items:
            section_scores[scode] = None
            continue

        tot_weight = 0.0
        earned_weight = 0.0

        for it in sec_items:
            iid = it["id"]
            w = float(it["weight"])
            aud_g = it.get("auditor_guide", "")
            det_c = it.get("detail_criteria", "") or it.get("guide", "")
            ord_no = int(it.get("onsite_order", 0) or 0)

            if it["stage"] == "PRE_DOC":
                d_row = doc_by_id.get(iid)
                if d_row:
                    adm_s = d_row.get("관리자확정점수", "").strip()
                    st_code = d_row.get("AI판정코드", "").strip()
                    ded_flag = d_row.get("감점확정여부", "").strip().upper()
                    files_list = parse_multi_files_from_doc_row(d_row)
                    car_urls = [x.strip() for x in (d_row.get("개선사진URL") or "").split(",") if x.strip()]

                    # 1) 해당없음(N/A) 확정 시 배점 분모 및 CAR 완전 제외
                    if _is_na_marker(adm_s) or _is_na_marker(st_code) or _is_na_marker(ded_flag):
                        na_pack = {
                            "item_id": iid,
                            "section": scode,
                            "no": it["no"],
                            "onsite_order": ord_no,
                            "stage": "PRE_DOC",
                            "title": it["title"],
                            "guide": it["guide"],
                            "auditor_guide": aud_g,
                            "detail_criteria": det_c,
                            "max": w,
                            "earned": 0.0,
                            "is_na": True,
                            "is_recommend": False,
                            "is_unsubmitted": False,
                            "step1_type": "RESOLVED_NA",
                            "files_list": files_list,
                            "log": d_row,
                        }
                        section_details[scode].append(na_pack)
                        step1_doc_items.append(na_pack)
                        continue

                    eff_pre_total_cnt += 1
                    if files_list or d_row.get("제출회차") == "현장확인":
                        eff_pre_submitted_cnt += 1
                    tot_weight += w

                    ai_s = d_row.get("AI점수", "0").strip()
                    raw_earned = _safe_num(adm_s, _safe_num(ai_s, 0.0)) if adm_s != "" else _safe_num(ai_s, 0.0)
                    earned = max(0.0, min(w, raw_earned))
                    badge = d_row.get("AI알람배지", "확인필요")
                    raw_note = d_row.get("관리자확정지적문구", "").strip() or d_row.get("보고서지적문구", "").strip()
                    is_recommend = (ded_flag == "RECOMMEND") or raw_note.startswith("[점수 미반영]")

                    if is_recommend and raw_note and not raw_note.startswith("[점수 미반영]"):
                        note = f"[점수 미반영] {raw_note}"
                    else:
                        note = raw_note

                    has_ai_issue = (st_code in ("ALERT_EXPIRED", "ALERT_MISMATCH", "WARN_PARTIAL") and adm_s == "") or earned < w
                    if has_ai_issue:
                        alert_items.append({
                            "item_id": iid,
                            "section": scode,
                            "title": it["title"],
                            "badge": badge,
                            "earned": earned,
                            "max": w,
                            "reason": note or d_row.get("AI판독사유", ""),
                            "first_defect": d_row.get("1차결함이력", ""),
                            "deduction_note": note,
                        })

                    if earned < w or is_recommend:
                        p_fids = [f["file_id"] for f in files_list]
                        deduction_items.append({
                            "section": scode,
                            "stage": "PRE_DOC",
                            "item_id": iid,
                            "title": it["title"],
                            "earned": earned,
                            "max": w,
                            "is_recommend": is_recommend and earned >= w,
                            "note": note or d_row.get("AI판독사유", f"{it['title']} 서류 보완 필요"),
                            "photo_ids": p_fids,
                            "car_action": d_row.get("개선조치내용", ""),
                            "car_date": d_row.get("개선완료일", ""),
                            "car_photo_url": car_urls[0] if car_urls else "",
                            "car_photo_urls": car_urls,
                        })

                    earned_weight += earned
                    item_pack = {
                        "item_id": iid,
                        "section": scode,
                        "no": it["no"],
                        "onsite_order": ord_no,
                        "stage": "PRE_DOC",
                        "title": it["title"],
                        "guide": it["guide"],
                        "auditor_guide": aud_g,
                        "detail_criteria": det_c,
                        "max": w,
                        "earned": earned,
                        "is_na": False,
                        "is_recommend": is_recommend,
                        "is_unsubmitted": False,
                        "step1_type": "AI_ALERT" if has_ai_issue else ("RESOLVED" if (d_row.get("제출회차") in ("현장확인", "관리자확정") or adm_s != "" or is_recommend) else "CLEAN_PASS"),
                        "files_list": files_list,
                        "log": d_row,
                    }
                    section_details[scode].append(item_pack)
                    if item_pack["step1_type"] != "CLEAN_PASS":
                        step1_doc_items.append(item_pack)

                else:
                    # 2) 사전 미제출 상태 -> CAR 자동 편입 대신 STEP 1 회의실 현장 확인 목록으로 전달
                    eff_pre_total_cnt += 1
                    tot_weight += w
                    earned = 0.0
                    wait_note = f"{it['title']} 사전 미제출 (회의실/현장 확인 대기)"
                    alert_items.append({
                        "item_id": iid,
                        "section": scode,
                        "title": it["title"],
                        "badge": "미제출(현장확인)",
                        "earned": 0.0,
                        "max": w,
                        "reason": "사전 미제출 — 회의실 확인 대기",
                        "first_defect": "",
                        "deduction_note": wait_note,
                    })
                    unsubmitted_item_pack = {
                        "item_id": iid,
                        "section": scode,
                        "no": it["no"],
                        "onsite_order": ord_no,
                        "stage": "PRE_DOC",
                        "title": it["title"],
                        "guide": it["guide"],
                        "auditor_guide": aud_g,
                        "detail_criteria": det_c,
                        "max": w,
                        "earned": 0.0,
                        "is_na": False,
                        "is_recommend": False,
                        "is_unsubmitted": True,
                        "step1_type": "UNSUBMITTED",
                        "files_list": [],
                        "log": {},
                    }
                    unsubmitted_pre_items.append(unsubmitted_item_pack)
                    step1_doc_items.append(unsubmitted_item_pack)
                    section_details[scode].append(unsubmitted_item_pack)

            else:
                s_row = site_by_id.get(iid)
                raw_site_sc = s_row.get("현장득점", "").strip() if s_row else ""

                if s_row and _is_na_marker(raw_site_sc):
                    section_details[scode].append({
                        "item_id": iid,
                        "section": scode,
                        "no": it["no"],
                        "onsite_order": ord_no,
                        "stage": "ON_SITE",
                        "title": it["title"],
                        "guide": it["guide"],
                        "auditor_guide": aud_g,
                        "detail_criteria": det_c,
                        "max": w,
                        "earned": 0.0,
                        "is_na": True,
                        "is_recommend": False,
                        "is_unsubmitted": False,
                        "log": s_row,
                    })
                    continue

                tot_weight += w
                is_recommend = False
                if s_row and raw_site_sc != "":
                    earned = max(0.0, min(w, _safe_num(raw_site_sc, w)))
                    raw_note = s_row.get("보고서정식지적문구", "").strip() or s_row.get("현장간편메모", "").strip()
                    is_recommend = raw_note.startswith("[점수 미반영]") or (
                        s_row.get("현장간편메모", "").strip().startswith("[점수 미반영]")
                    )
                    if is_recommend and raw_note and not raw_note.startswith("[점수 미반영]"):
                        note = f"[점수 미반영] {raw_note}"
                    else:
                        note = raw_note
                    p_ids = [x.strip() for x in (s_row.get("근거사진파일ID목록") or "").split(",") if x.strip()]
                    car_urls = [x.strip() for x in (s_row.get("개선사진URL") or "").split(",") if x.strip()]

                    if earned < w or (is_recommend and note):
                        deduction_items.append({
                            "section": scode,
                            "stage": "ON_SITE",
                            "item_id": iid,
                            "title": it["title"],
                            "earned": earned,
                            "max": w,
                            "is_recommend": is_recommend and earned >= w,
                            "note": note or f"{it['title']} 현장 관리 미흡",
                            "photo_ids": p_ids,
                            "car_action": s_row.get("개선조치내용", ""),
                            "car_date": s_row.get("개선완료일", ""),
                            "car_photo_url": car_urls[0] if car_urls else "",
                            "car_photo_urls": car_urls,
                        })
                else:
                    earned = w

                earned_weight += earned
                section_details[scode].append({
                    "item_id": iid,
                    "section": scode,
                    "no": it["no"],
                    "onsite_order": ord_no,
                    "stage": "ON_SITE",
                    "title": it["title"],
                    "guide": it["guide"],
                    "auditor_guide": aud_g,
                    "detail_criteria": det_c,
                    "max": w,
                    "earned": earned,
                    "is_na": False,
                    "is_recommend": is_recommend,
                    "is_unsubmitted": False,
                    "log": s_row or {},
                })

        section_scores[scode] = round((earned_weight / tot_weight) * 100.0, 1) if tot_weight > 0 else None

    valid_pcts = [v for v in section_scores.values() if v is not None]
    avg_pct = round(sum(valid_pcts) / len(valid_pcts), 1) if valid_pcts else 0.0
    auto_fail = str(sched_rec.get("자동부적합여부", "N")).upper() == "Y"
    grade = evaluate_audit_grade(avg_pct, auto_fail=auto_fail)
    car_replied_cnt = sum(1 for d in deduction_items if str(d.get("car_action") or "").strip() != "")

    return {
        "section_scores": section_scores,
        "avg_pct": avg_pct,
        "grade": grade,
        "auto_fail": auto_fail,
        "pre_total_cnt": eff_pre_total_cnt,
        "pre_submitted_cnt": eff_pre_submitted_cnt,
        "unsubmitted_pre_cnt": len(unsubmitted_pre_items),
        "unsubmitted_pre_items": unsubmitted_pre_items,
        "step1_doc_cnt": len(step1_doc_items),
        "step1_doc_items": step1_doc_items,
        "alert_cnt": len(alert_items),
        "alerts": alert_items,
        "deductions": deduction_items,
        "car_replied_cnt": car_replied_cnt,
        "section_details": section_details,
        "active_items": active_items,
    }


# ==============================================================================
# 6. 기존 양식 100% 호환 7시트 엑셀(.xlsx) 보고서 자동 생성기
#    - D열: 전임자 '세부 확인 기준(detail_criteria)' 원문 무축약 출력
#    - H열/J열: 다중 사진 세로 병합 삽입(겹침 방지) + EXIF 회전 보정 + 병렬 다운로드
# ==============================================================================
def _build_vertical_collage_jpeg(raw_bytes_list: List[bytes]) -> Tuple[Optional[io.BytesIO], int]:
    """셀 하나에 여러 장의 근거사진/개선사진을 겹침 없이 세로로 깔끔하게 합쳐 반환"""
    thumbs: List[PilImage.Image] = []
    for rb in raw_bytes_list[:6]:
        if not rb:
            continue
        try:
            im = PilImage.open(io.BytesIO(rb))
            im = ImageOps.exif_transpose(im).convert("RGB")
            im.thumbnail((224, 152))
            thumbs.append(im)
        except Exception:
            continue

    if not thumbs:
        return None, 0

    gap = 6
    max_w = max(t.width for t in thumbs) + 4
    tot_h = sum(t.height for t in thumbs) + gap * (len(thumbs) - 1) + 4
    canvas = PilImage.new("RGB", (max_w, tot_h), (255, 255, 255))

    cur_y = 2
    for t in thumbs:
        x_off = (max_w - t.width) // 2
        canvas.paste(t, (x_off, cur_y))
        cur_y += t.height + gap

    buf = io.BytesIO()
    canvas.save(buf, format="JPEG", quality=84)
    buf.seek(0)
    # 엑셀 행 높이(pt) 계산: 1px ≈ 0.78pt + 여백
    row_pt = max(124, int(tot_h * 0.80) + 12)
    return buf, row_pt


def build_visit_report_xlsx_bytes(
    sched_rec: Dict[str, str],
    scorecard: Dict[str, Any],
    report_mode: str = "audit",
) -> bytes:
    wb = openpyxl.Workbook()
    ws_cover = wb.active
    ws_cover.title = "심사결과보고서"

    thin_side = Side(border_style="thin", color="94A3B8")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    fill_hdr = PatternFill("solid", fgColor="D9E1F2")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_warn = PatternFill("solid", fgColor="FEF2F2")
    fill_rec = PatternFill("solid", fgColor="FFFBEB")
    fill_na = PatternFill("solid", fgColor="F8FAFC")

    font_title = Font(name="맑은 고딕", size=18, bold=True, color="002659")
    font_sec = Font(name="맑은 고딕", size=11, bold=True, color="0F172A")
    font_lbl = Font(name="맑은 고딕", size=10, bold=True, color="1E293B")
    font_val = Font(name="맑은 고딕", size=9.5, bold=False, color="0F172A")
    font_na = Font(name="맑은 고딕", size=9, bold=False, color="64748B")
    font_score = Font(name="맑은 고딕", size=11, bold=True, color="003378")

    try:
        profile = json.loads(sched_rec.get("표지프로필JSON") or "{}")
    except Exception:
        profile = {}

    ws_cover.merge_cells("A1:D1")
    ws_cover["A1"] = "협력업체 방문 점검 개선대책 보고서" if report_mode == "car" else "협력업체 방문 점검 보고서"
    ws_cover["A1"].font = font_title
    ws_cover["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_cover.row_dimensions[1].height = 36

    def _style_range(ws, cell_range: str, fill=None, font=None, align=None):
        for row in ws[cell_range]:
            for c in row:
                c.border = border_all
                if fill:
                    c.fill = fill
                if font:
                    c.font = font
                if align:
                    c.alignment = align

    ws_cover.merge_cells("A3:D3")
    ws_cover["A3"] = "점검 현황"
    _style_range(ws_cover, "A3:D3", fill=fill_hdr, font=font_sec, align=Alignment(horizontal="center", vertical="center"))
    ws_cover.row_dimensions[3].height = 24

    top_rows = [
        ("평가일", sched_rec.get("방문예정일", "-"), "평가자", sched_rec.get("평가자", "식품안전팀")),
        ("협력사명", sched_rec.get("업체명", "-"), "점검 목적", sched_rec.get("점검목적", "정기심사")),
        ("공장 주소", profile.get("factory_address", "-"), "Tel/Fax", profile.get("tel_fax", "-")),
        ("대표자명", profile.get("ceo_name", "-"), "Audit 관계자", profile.get("audit_attendees", "-")),
    ]
    for idx, (l1, v1, l2, v2) in enumerate(top_rows, start=4):
        ws_cover.row_dimensions[idx].height = 22
        ws_cover[f"A{idx}"], ws_cover[f"B{idx}"], ws_cover[f"C{idx}"], ws_cover[f"D{idx}"] = l1, v1, l2, v2
        _style_range(ws_cover, f"A{idx}:D{idx}", font=font_val, align=Alignment(horizontal="center", vertical="center", wrap_text=True))
        ws_cover[f"A{idx}"].fill = fill_sub
        ws_cover[f"C{idx}"].fill = fill_sub
        ws_cover[f"A{idx}"].font = font_lbl
        ws_cover[f"C{idx}"].font = font_lbl

    ws_cover.merge_cells("A9:D9")
    ws_cover["A9"] = "점검 결과"
    _style_range(ws_cover, "A9:D9", fill=fill_hdr, font=font_sec, align=Alignment(horizontal="center", vertical="center"))
    ws_cover.row_dimensions[9].height = 24

    sec_scores = scorecard["section_scores"]

    def _fmt_sc(code: str) -> str:
        val = sec_scores.get(code)
        return f"{val:.0f}%" if val is not None else "-"

    score_grid = [
        ("법규관리", _fmt_sc("SEC1"), "위생관리", _fmt_sc("SEC4")),
        ("HACCP", _fmt_sc("SEC2"), "검사관리", _fmt_sc("SEC5")),
        ("작업장 관리", _fmt_sc("SEC3"), "품질시스템", _fmt_sc("SEC6")),
    ]
    for idx, (s1, sv1, s2, sv2) in enumerate(score_grid, start=10):
        ws_cover.row_dimensions[idx].height = 22
        ws_cover[f"A{idx}"], ws_cover[f"B{idx}"], ws_cover[f"C{idx}"], ws_cover[f"D{idx}"] = s1, sv1, s2, sv2
        _style_range(ws_cover, f"A{idx}:D{idx}", font=font_score, align=Alignment(horizontal="center", vertical="center"))
        ws_cover[f"A{idx}"].fill = fill_sub
        ws_cover[f"C{idx}"].fill = fill_sub
        ws_cover[f"A{idx}"].font = font_lbl
        ws_cover[f"C{idx}"].font = font_lbl

    ws_cover.row_dimensions[13].height = 25
    ws_cover["A13"] = "종합 점수"
    ws_cover.merge_cells("B13:D13")
    grade_disp = "(자동부적합)" if scorecard["auto_fail"] else f"{scorecard['grade']}등급"
    ws_cover["B13"] = f"{scorecard['avg_pct']:.1f}% ({grade_disp})"
    _style_range(ws_cover, "A13:D13", font=Font(name="맑은 고딕", size=12, bold=True, color="B91C1C" if scorecard["auto_fail"] else "002659"), align=Alignment(horizontal="center", vertical="center"))
    ws_cover["A13"].fill = fill_sub
    ws_cover["A13"].font = font_lbl

    ws_cover.row_dimensions[14].height = 21
    ws_cover["A14"] = "등급 기준"
    ws_cover.merge_cells("B14:D14")
    ws_cover["B14"] = GRADE_CRITERIA_TEXT
    _style_range(ws_cover, "A14:D14", font=font_val, align=Alignment(horizontal="center", vertical="center"))
    ws_cover["A14"].fill = fill_sub
    ws_cover["A14"].font = font_lbl

    ws_cover.merge_cells("A16:D16")
    ws_cover["A16"] = "협력회사 주요 정보"
    _style_range(ws_cover, "A16:D16", fill=fill_hdr, font=font_sec, align=Alignment(horizontal="center", vertical="center"))
    ws_cover.row_dimensions[16].height = 24

    info_rows = [
        ("영업현황", profile.get("annual_sales", "-"), "공급 제품", profile.get("supplied_items", "-")),
        ("OEM(ODM)", profile.get("biz_category", "-"), "제품 유형", profile.get("product_type", "-")),
        ("종업원수", profile.get("employee_count", "-"), "주요 거래처", profile.get("major_clients", "-")),
        ("담당자명", profile.get("manager_name", "-"), "이메일", profile.get("manager_email", sched_rec.get("담당자이메일", "-"))),
        ("직책/부서", profile.get("manager_dept", "-"), "연락처(HP)", profile.get("manager_phone", "-")),
        ("대외인증", profile.get("certifications", "-"), "사용 용수", profile.get("water_source", "-")),
        ("우수사례/특기", profile.get("best_practices", "-"), "주요 설비/CCP", profile.get("process_ccp_memo", "-")),
    ]
    for idx, (l1, v1, l2, v2) in enumerate(info_rows, start=17):
        ws_cover.row_dimensions[idx].height = 24 if idx == 23 else 22
        ws_cover[f"A{idx}"], ws_cover[f"B{idx}"], ws_cover[f"C{idx}"], ws_cover[f"D{idx}"] = l1, v1, l2, v2
        _style_range(ws_cover, f"A{idx}:D{idx}", font=font_val, align=Alignment(horizontal="center", vertical="center", wrap_text=True))
        ws_cover[f"A{idx}"].fill = fill_sub
        ws_cover[f"C{idx}"].fill = fill_sub
        ws_cover[f"A{idx}"].font = font_lbl
        ws_cover[f"C{idx}"].font = font_lbl

    ws_cover.merge_cells("A25:D25")
    ws_cover["A25"] = "종합의견"
    _style_range(ws_cover, "A25:D25", fill=fill_hdr, font=font_sec, align=Alignment(horizontal="center", vertical="center"))
    ws_cover.row_dimensions[25].height = 24

    ws_cover.merge_cells("A26:D26")
    opinion_txt = sched_rec.get("종합의견", "").strip()
    if not opinion_txt:
        auto_lines = [f"{i}. [{d['title']}] {d['note']}" for i, d in enumerate(scorecard["deductions"], start=1)]
        opinion_txt = "\n".join(auto_lines) if auto_lines else "1. 사전 제출 서류 및 현장 위생·공정 관리 상태 전반적으로 양호함."
    ws_cover["A26"] = opinion_txt
    _style_range(ws_cover, "A26:D26", font=font_val, align=Alignment(horizontal="left", vertical="top", wrap_text=True))
    ws_cover.row_dimensions[26].height = max(115, 20 * (opinion_txt.count("\n") + 2))

    ws_cover.column_dimensions["A"].width = 18
    ws_cover.column_dimensions["B"].width = 34
    ws_cover.column_dimensions["C"].width = 18
    ws_cover.column_dimensions["D"].width = 36

    # 삽입 대상 Drive 이미지 파일 ID 전체 수집 후 병렬 다운로드 (타임아웃 원천 방지)
    needed_fids: List[str] = []
    for sec in AUDIT_SECTIONS:
        scode = sec["code"]
        if sec_scores.get(scode) is None:
            continue
        for it in scorecard["section_details"].get(scode, []):
            if it.get("is_na"):
                continue
            log_d = it["log"]
            if it["stage"] == "PRE_DOC":
                if log_d.get("제출회차") == "현장확인" and log_d.get("드라이브파일ID"):
                    needed_fids.extend([x.strip() for x in log_d["드라이브파일ID"].split(",") if x.strip()][:6])
            else:
                needed_fids.extend([x.strip() for x in (log_d.get("근거사진파일ID목록") or "").split(",") if x.strip()][:6])
            needed_fids.extend([x.strip() for x in (log_d.get("개선사진파일ID") or "").split(",") if x.strip()][:6])

    unique_fids = list(dict.fromkeys(needed_fids))
    downloaded_map: Dict[str, bytes] = {}
    if unique_fids:
        try:
            shared_tok = get_drive_bearer_token()
            with ThreadPoolExecutor(max_workers=8) as pool:
                futs = {fid: pool.submit(download_drive_file_bytes, fid, shared_tok) for fid in unique_fids}
                for fid, fut in futs.items():
                    res_b = fut.result()
                    if res_b:
                        downloaded_map[fid] = res_b
        except Exception:
            pass

    for sec in AUDIT_SECTIONS:
        scode = sec["code"]
        if sec_scores.get(scode) is None:
            continue

        ws_s = wb.create_sheet(title=sec["sheet_name"])
        headers_s = ["번호", "구분", "점검 항목", "세부 확인 기준", "배점", "득점", "개선요청 (지적사항)", "근거사진", "개선사항 (업체 회신)", "개선사진"]
        ws_s.append(headers_s)
        ws_s.row_dimensions[1].height = 26
        _style_range(ws_s, "A1:J1", fill=fill_hdr, font=font_lbl, align=Alignment(horizontal="center", vertical="center"))

        col_widths = [7, 11, 26, 46, 8, 9, 36, 28, 34, 28]
        for ci, w_val in enumerate(col_widths, start=1):
            ws_s.column_dimensions[get_column_letter(ci)].width = w_val

        sec_items = scorecard["section_details"].get(scode, [])
        tot_max, tot_earn = 0.0, 0.0

        for r_idx, it in enumerate(sec_items, start=2):
            log_d = it["log"]
            is_pre = it["stage"] == "PRE_DOC"
            full_criteria_txt = it.get("detail_criteria") or it["guide"]

            if it.get("is_na"):
                na_memo = log_d.get("관리자확정지적문구") or log_d.get("현장간편메모") or "해당없음 (평가 모수 제외)"
                ws_s.append([
                    it["no"],
                    "사전서류" if is_pre else "현장점검",
                    it["title"],
                    full_criteria_txt,
                    "-",
                    "해당없음",
                    na_memo,
                    "-",
                    "-",
                    "",
                ])
                ws_s.row_dimensions[r_idx].height = max(36, 14 * (full_criteria_txt.count("\n") + 2))
                _style_range(ws_s, f"A{r_idx}:J{r_idx}", fill=fill_na, font=font_na, align=Alignment(horizontal="left", vertical="center", wrap_text=True))
                for center_col in ("A", "B", "E", "F", "H", "I"):
                    ws_s[f"{center_col}{r_idx}"].alignment = Alignment(horizontal="center", vertical="center")
                continue

            tot_max += it["max"]
            tot_earn += it["earned"]

            if is_pre:
                if it.get("is_unsubmitted"):
                    req_note = "사전 미제출 (현장 확인 대기)"
                    photo_fids = []
                else:
                    req_note = (
                        log_d.get("관리자확정지적문구")
                        or log_d.get("보고서지적문구")
                        or ("" if it["earned"] >= it["max"] else log_d.get("AI판독사유", ""))
                    )
                    if it.get("is_recommend") and req_note and not req_note.startswith("[점수 미반영]"):
                        req_note = f"[점수 미반영] {req_note}"
                    if log_d.get("제출회차") == "현장확인" and log_d.get("드라이브파일ID"):
                        photo_fids = [x.strip() for x in log_d["드라이브파일ID"].split(",") if x.strip()]
                    else:
                        photo_fids = []
            else:
                req_note = log_d.get("보고서정식지적문구") or log_d.get("현장간편메모") or ""
                if it.get("is_recommend") and req_note and not req_note.startswith("[점수 미반영]"):
                    req_note = f"[점수 미반영] {req_note}"
                photo_fids = [x.strip() for x in (log_d.get("근거사진파일ID목록") or "").split(",") if x.strip()]
                if it["earned"] >= it["max"] and not it.get("is_recommend"):
                    req_note = ""

            car_act = log_d.get("개선조치내용", "")
            car_dt = log_d.get("개선완료일", "")
            car_full = f"{car_act}\n(완료일: {car_dt})" if (car_act and car_dt) else car_act
            car_pfids = [x.strip() for x in (log_d.get("개선사진파일ID") or "").split(",") if x.strip()]

            ev_raw_imgs = [downloaded_map[fid] for fid in photo_fids if fid in downloaded_map]
            ev_buf, ev_h = _build_vertical_collage_jpeg(ev_raw_imgs)

            car_raw_imgs = [downloaded_map[fid] for fid in car_pfids if fid in downloaded_map]
            car_buf, car_h = _build_vertical_collage_jpeg(car_raw_imgs)

            ws_s.append([
                it["no"],
                "사전서류" if is_pre else "현장점검",
                it["title"],
                full_criteria_txt,
                it["max"],
                it["earned"],
                req_note,
                "" if ev_buf else ("사전서류 참조" if is_pre and log_d.get("드라이브뷰어URL") else ""),
                car_full,
                "",
            ])

            if ev_buf:
                ws_s.add_image(OpenpyxlImage(ev_buf), f"H{r_idx}")
            if car_buf:
                ws_s.add_image(OpenpyxlImage(car_buf), f"J{r_idx}")

            text_line_cnt = max(req_note.count("\n"), full_criteria_txt.count("\n"), car_full.count("\n")) + 2
            text_pt_h = max(42, 14 * text_line_cnt)
            ws_s.row_dimensions[r_idx].height = max(text_pt_h, ev_h, car_h)

            row_fill = fill_warn if (it["earned"] < it["max"] and not it.get("is_unsubmitted")) else (fill_rec if it.get("is_recommend") else None)
            _style_range(ws_s, f"A{r_idx}:J{r_idx}", fill=row_fill, font=font_val, align=Alignment(horizontal="left", vertical="center", wrap_text=True))
            for center_col in ("A", "B", "E", "F"):
                ws_s[f"{center_col}{r_idx}"].alignment = Alignment(horizontal="center", vertical="center")

        sum_r = len(sec_items) + 2
        pct_s = round((tot_earn / tot_max) * 100.0, 1) if tot_max > 0 else 0.0
        ws_s.append(["합계", "", f"영역 환산 점수 : {pct_s:.1f}%", "", tot_max, tot_earn, "", "", "", ""])
        ws_s.row_dimensions[sum_r].height = 26
        _style_range(ws_s, f"A{sum_r}:J{sum_r}", fill=fill_sub, font=font_lbl, align=Alignment(horizontal="center", vertical="center"))

    out_stream = io.BytesIO()
    wb.save(out_stream)
    return out_stream.getvalue()



# ==============================================================================
# 7. FastAPI 요청 모델 및 엔드포인트 구현
# ==============================================================================
class AdminLoginPayload(BaseModel):
    password: str


class PartnerLookupPayload(BaseModel):
    access_code: Optional[str] = ""
    company_name: Optional[str] = ""
    manager_email: Optional[str] = ""


class CreateSchedulePayload(BaseModel):
    vendor_code: Optional[str] = ""
    company_name: str
    partner_type: str = "TYPE_A"
    audit_purpose: str = "정기심사"
    visit_date: str
    due_date: str
    auditor_name: str = "식품안전팀 곽정혁 주임"
    manager_email: str
    switches: Dict[str, bool] = {}
    excluded_item_ids: List[str] = []


class UpdateScheduleConfigPayload(BaseModel):
    visit_id: str
    vendor_code: Optional[str] = None
    company_name: Optional[str] = None
    audit_purpose: Optional[str] = None
    partner_type: Optional[str] = None
    visit_date: Optional[str] = None
    due_date: Optional[str] = None
    auditor_name: Optional[str] = None
    manager_email: Optional[str] = None
    switches: Optional[Dict[str, bool]] = None
    excluded_item_ids: Optional[List[str]] = None
    auto_fail: Optional[bool] = None
    overall_opinion: Optional[str] = None
    status: Optional[str] = None


class DeleteSchedulePayload(BaseModel):
    visit_id: str


class SendMailActionPayload(BaseModel):
    visit_id: str
    mail_type: str  # INIT_INVITE | REMIND | SUPPLEMENT_REQ | CAR_REQ | CAR_RE_REQ
    custom_message: Optional[str] = ""
    target_item_ids: Optional[List[str]] = None


class PartnerProfileSavePayload(BaseModel):
    token: str
    profile: Dict[str, str]
    switches: Optional[Dict[str, bool]] = None


class PartnerDocUploadPayload(BaseModel):
    token: str
    item_id: str
    file_name: Optional[str] = ""
    mime_type: Optional[str] = ""
    base64_data: Optional[str] = ""
    files: Optional[List[Dict[str, str]]] = None
    append_mode: bool = True


class PartnerResumableInitPayload(BaseModel):
    token: str
    item_id: str
    file_name: str
    mime_type: str = "application/pdf"
    file_size: int = 0


class PartnerResumableFinalizePayload(BaseModel):
    token: str
    item_id: str
    file_id: Optional[str] = ""
    file_name: str
    drive_file_name: Optional[str] = ""
    append_mode: bool = True



class PartnerDocDeleteFilePayload(BaseModel):
    token: str
    item_id: str
    file_id: str


class AdminDocOverridePayload(BaseModel):
    visit_id: str
    item_id: str
    override_score: float = 0.0
    override_note: str = ""
    is_na: bool = False
    is_recommend: bool = False


class AdminInstantPhotoUploadPayload(BaseModel):
    visit_id: str
    item_id: str
    stage: str = "ON_SITE"  # PRE_DOC | ON_SITE
    file_name: str
    mime_type: str
    base64_data: str


class AdminInstantPhotoDeletePayload(BaseModel):
    visit_id: str
    item_id: str
    stage: str = "ON_SITE"  # PRE_DOC | ON_SITE
    file_id: Optional[str] = ""
    photo_url: Optional[str] = ""


class OnsiteSavePayload(BaseModel):
    visit_id: str
    items: List[Dict[str, Any]]
    pre_doc_items: List[Dict[str, Any]] = []
    auto_fail: bool = False
    best_practices: Optional[str] = None
    process_ccp_memo: Optional[str] = None
    interview_memo: str = ""
    run_ai_polish: bool = True
    is_draft: bool = False


class PartnerCarSubmitPayload(BaseModel):
    token: str
    item_id: str
    stage: str  # PRE_DOC | ON_SITE
    car_action: str
    car_date: str
    photo_file_name: Optional[str] = ""
    photo_mime_type: Optional[str] = ""
    photo_base64: Optional[str] = ""
    photos: Optional[List[Dict[str, str]]] = None
    append_photos: bool = True


class PartnerCarDeletePhotoPayload(BaseModel):
    token: str
    item_id: str
    stage: str  # PRE_DOC | ON_SITE
    photo_url: str


class TokenOnlyPayload(BaseModel):
    token: str


def _resolve_base_url(req: FastAPIRequest) -> str:
    env_u = os.environ.get("PUBLIC_BASE_URL", "").strip().rstrip("/")
    if env_u:
        return env_u
    proto = req.headers.get("x-forwarded-proto", "https").split(",")[0].strip()
    host = req.headers.get("x-forwarded-host") or req.headers.get("host") or "localhost:8000"
    return f"{proto}://{host}"


@app.get("/api/meta/config")
def api_get_meta_config():
    env_st = get_env_health_status()
    custom_master = MASTER_CHECKLIST
    if env_st["GOOGLE_CREDENTIALS_JSON"] and env_st["VISIT_AUDIT_SHEET_ID"]:
        try:
            sh = open_visit_spreadsheet()
            custom_master = load_custom_master_checklist(sh, force=False)
        except Exception:
            custom_master = MASTER_CHECKLIST
    return {
        "ok": True,
        "schema_version": CHECKLIST_SCHEMA_VERSION,
        "sections": AUDIT_SECTIONS,
        "partner_types": PARTNER_TYPES,
        "switches": CONDITION_SWITCHES,
        "cover_fields": COVER_PROFILE_FIELDS,
        "grade_criteria": GRADE_CRITERIA_TEXT,
        "master_checklist": custom_master,
        "env_status": env_st,
    }


@app.post("/api/admin/login")
def api_admin_login(body: AdminLoginPayload):
    expected = os.environ.get("ADMIN_PASSWORD", "2082").strip()
    if not body.password or body.password.strip() != expected:
        raise HTTPException(status_code=401, detail="관리자 비밀번호가 일치하지 않습니다.")
    return {"ok": True, "env_status": get_env_health_status()}


@app.post("/api/admin/checklist/sync")
def api_admin_sync_checklist(_adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        synced = sync_master_checklist_to_sheet(sh)
    return {
        "ok": True,
        "schema_version": CHECKLIST_SCHEMA_VERSION,
        "count": len(synced),
        "master_checklist": synced,
        "message": f"구글 시트 [항목마스터_설정] 탭이 최신 기준표({CHECKLIST_SCHEMA_VERSION}, 총 {len(synced)}개 항목)로 동기화되었습니다.",
    }


@app.get("/api/admin/dashboard")
def api_admin_dashboard(_adm: bool = Depends(verify_admin_pw)):
    env_st = get_env_health_status()
    if not env_st["GOOGLE_CREDENTIALS_JSON"] or not env_st["VISIT_AUDIT_SHEET_ID"]:
        return {
            "ok": True,
            "db_ready": False,
            "db_error": "아직 Vercel 환경변수(GOOGLE_CREDENTIALS_JSON, VISIT_AUDIT_SHEET_ID)가 설정되지 않았습니다. 환경변수 등록 전에도 UI 및 항목 구성을 미리 확인하실 수 있습니다.",
            "env_status": env_st,
            "visits": [],
        }

    try:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)

        sched_rows = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
        doc_rows = rows_to_records(api_call_with_retry(tabs["docs"].get_all_values))
        site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))
    except Exception as exc:
        return {
            "ok": True,
            "db_ready": False,
            "db_error": f"구글 시트 DB 연결 실패 (시트 ID 및 편집자 공유 권한을 확인해 주세요): {exc}",
            "env_status": env_st,
            "visits": [],
        }

    enriched_list = []
    for s in sched_rows:
        vid = s.get("방문ID", "")
        if not vid:
            continue
        sc = compute_visit_scorecard(s, doc_rows, site_rows, custom_master)
        try:
            prof = json.loads(s.get("표지프로필JSON") or "{}")
        except Exception:
            prof = {}
        try:
            sw = json.loads(s.get("설비스위치JSON") or "{}")
        except Exception:
            sw = {}
        try:
            excl = json.loads(s.get("제외항목JSON") or "[]")
        except Exception:
            excl = []

        enriched_list.append({
            "schedule": s,
            "profile": prof,
            "switches": sw,
            "excluded_item_ids": excl,
            "scorecard": sc,
        })

    enriched_list.sort(key=lambda x: x["schedule"].get("방문예정일", ""), reverse=True)
    return {
        "ok": True,
        "db_ready": True,
        "db_error": "",
        "schema_version": CHECKLIST_SCHEMA_VERSION,
        "master_checklist": custom_master,
        "env_status": env_st,
        "visits": enriched_list,
    }


@app.post("/api/partner/lookup")
def api_partner_lookup(body: PartnerLookupPayload):
    env_st = get_env_health_status()
    if not env_st["GOOGLE_CREDENTIALS_JSON"] or not env_st["VISIT_AUDIT_SHEET_ID"]:
        raise HTTPException(status_code=503, detail="현재 시스템 초기 설정 중입니다. 안내 메일에 포함된 전용 링크로 접속해 주십시오.")

    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    sched_rows = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))

    code_in = (body.access_code or "").strip()
    if code_in:
        if "token=" in code_in:
            m = re.search(r"token=([a-zA-Z0-9]+)", code_in)
            if m:
                code_in = m.group(1)
        hit = next(
            (r for r in sched_rows if r.get("접속토큰") == code_in or (len(code_in) >= 6 and r.get("접속토큰", "").startswith(code_in.lower()))),
            None,
        )
        if hit:
            return {"ok": True, "token": hit["접속토큰"], "company_name": hit["업체명"]}
        raise HTTPException(status_code=404, detail="일치하는 접속코드를 찾을 수 없습니다. 안내 메일의 링크 또는 코드를 다시 확인해 주세요.")

    comp_in = re.sub(r"[\s()㈜주식회사유한회사]+", "", (body.company_name or "")).lower()
    email_in = (body.manager_email or "").strip().lower()
    if not comp_in or not email_in:
        raise HTTPException(status_code=400, detail="접속코드를 입력하거나, 업체명과 안내받은 담당자 이메일을 모두 입력해 주세요.")

    candidates = []
    for r in sched_rows:
        r_comp = re.sub(r"[\s()㈜주식회사유한회사]+", "", r.get("업체명", "")).lower()
        r_emails = [e.strip().lower() for e in re.split(r"[,;]+", r.get("담당자이메일", "")) if e.strip()]
        if (comp_in in r_comp or r_comp in comp_in) and email_in in r_emails:
            candidates.append(r)

    if not candidates:
        raise HTTPException(status_code=404, detail="등록된 방문점검 일정과 일치하는 업체명·담당자 이메일 정보가 없습니다.")

    candidates.sort(key=lambda x: x.get("방문예정일", ""), reverse=True)
    return {"ok": True, "token": candidates[0]["접속토큰"], "company_name": candidates[0]["업체명"]}


@app.post("/api/admin/schedule/create")
def api_admin_create_schedule(body: CreateSchedulePayload, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        cur_list = rows_to_records(raw_sched)

        vid = f"V{now_kst().strftime('%y%m%d')}_{uuid.uuid4().hex[:6].upper()}"
        token = uuid.uuid4().hex

        p_type = body.partner_type if body.partner_type in PARTNER_TYPES else "TYPE_A"
        default_sw = {
            k: CONDITION_SWITCHES[k]["default"]
            for k in PARTNER_TYPES[p_type]["available_switches"]
        }
        default_sw.update(body.switches or {})

        folder_id = ""
        try:
            folder_id = ensure_partner_visit_drive_folder(body.visit_date, body.company_name, body.vendor_code or "")
        except Exception:
            folder_id = ""

        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        new_rec = {
            "방문ID": vid,
            "거래처코드": (body.vendor_code or "").strip(),
            "업체명": body.company_name.strip(),
            "업체유형": p_type,
            "점검목적": body.audit_purpose.strip() or "정기심사",
            "방문예정일": body.visit_date.strip(),
            "서류제출기한": body.due_date.strip(),
            "평가자": body.auditor_name.strip(),
            "담당자이메일": body.manager_email.strip(),
            "접속토큰": token,
            "드라이브폴더ID": folder_id,
            "설비스위치JSON": json.dumps(default_sw, ensure_ascii=False),
            "제외항목JSON": json.dumps(body.excluded_item_ids or [], ensure_ascii=False),
            "표지프로필JSON": "{}",
            "진행상태": "안내발송대기",
            "초기안내발송일시": "",
            "최근독촉발송일시": "",
            "사전알람건수": "0",
            "자동부적합여부": "N",
            "종합점수_퍼센트": "0",
            "최종등급": "-",
            "종합의견": "",
            "생성일시": now_s,
            "수정일시": now_s,
        }
        cur_list.append(new_rec)
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, cur_list, prev_row_cnt=len(raw_sched))
        preview_items = get_active_checklist_for_partner(p_type, default_sw, body.excluded_item_ids, custom_master)

    return {
        "ok": True,
        "message": f"[{body.company_name}] 방문점검 일정 및 적용 항목({len(preview_items)}개)이 생성되었습니다. 항목을 확인한 뒤 [안내 메일 발송]을 눌러 개시해 주세요.",
        "visit_id": vid,
        "token": token,
        "active_items_preview": preview_items,
    }


@app.post("/api/admin/schedule/update")
def api_admin_update_schedule(body: UpdateScheduleConfigPayload, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        cur_list = rows_to_records(raw_sched)

        target = next((r for r in cur_list if r.get("방문ID") == body.visit_id), None)
        if not target:
            raise HTTPException(status_code=404, detail="방문일정을 찾을 수 없습니다.")

        if body.vendor_code is not None:
            target["거래처코드"] = body.vendor_code.strip()
        if body.company_name is not None and body.company_name.strip():
            target["업체명"] = body.company_name.strip()
        if body.audit_purpose is not None and body.audit_purpose.strip():
            target["점검목적"] = body.audit_purpose.strip()
        if body.partner_type and body.partner_type in PARTNER_TYPES:
            if target.get("업체유형") != body.partner_type and body.switches is None:
                new_sw = {
                    k: CONDITION_SWITCHES[k]["default"]
                    for k in PARTNER_TYPES[body.partner_type]["available_switches"]
                }
                target["설비스위치JSON"] = json.dumps(new_sw, ensure_ascii=False)
            target["업체유형"] = body.partner_type
        if body.visit_date is not None:
            target["방문예정일"] = body.visit_date.strip()
        if body.due_date is not None:
            target["서류제출기한"] = body.due_date.strip()
        if body.auditor_name is not None:
            target["평가자"] = body.auditor_name.strip()
        if body.manager_email is not None:
            target["담당자이메일"] = body.manager_email.strip()
        if body.switches is not None:
            target["설비스위치JSON"] = json.dumps(body.switches, ensure_ascii=False)
        if body.excluded_item_ids is not None:
            target["제외항목JSON"] = json.dumps(body.excluded_item_ids, ensure_ascii=False)
        if body.auto_fail is not None:
            target["자동부적합여부"] = "Y" if body.auto_fail else "N"
        if body.overall_opinion is not None:
            target["종합의견"] = body.overall_opinion.strip()
        if body.status is not None and body.status.strip():
            target["진행상태"] = body.status.strip()

        target["수정일시"] = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, cur_list, prev_row_cnt=len(raw_sched))

    return {"ok": True, "message": "점검 일정 및 설정 정보가 업데이트되었습니다."}


@app.post("/api/admin/schedule/delete")
def api_admin_delete_schedule(body: DeleteSchedulePayload, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        target = next((r for r in sched_list if r.get("방문ID") == body.visit_id), None)
        if not target:
            raise HTTPException(status_code=404, detail="삭제할 방문일정을 찾을 수 없습니다.")

        comp_nm = target.get("업체명", "")
        new_sched = [r for r in sched_list if r.get("방문ID") != body.visit_id]
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, new_sched, prev_row_cnt=len(raw_sched))

        raw_docs = api_call_with_retry(tabs["docs"].get_all_values)
        doc_list = rows_to_records(raw_docs)
        new_docs = [r for r in doc_list if r.get("방문ID") != body.visit_id]
        if len(new_docs) != len(doc_list):
            save_records_to_ws(tabs["docs"], DOC_LOG_COLS, new_docs, prev_row_cnt=len(raw_docs))

        raw_site = api_call_with_retry(tabs["site"].get_all_values)
        site_list = rows_to_records(raw_site)
        new_site = [r for r in site_list if r.get("방문ID") != body.visit_id]
        if len(new_site) != len(site_list):
            save_records_to_ws(tabs["site"], ONSITE_COLS, new_site, prev_row_cnt=len(raw_site))

    return {"ok": True, "message": f"[{comp_nm}] 방문점검 일정 및 하위 로그가 삭제되었습니다."}


@app.post("/api/admin/send-mail")
def api_admin_send_mail(body: SendMailActionPayload, req: FastAPIRequest, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        doc_rows = rows_to_records(api_call_with_retry(tabs["docs"].get_all_values))
        site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))

        target = next((r for r in sched_list if r.get("방문ID") == body.visit_id), None)
        if not target:
            raise HTTPException(status_code=404, detail="방문일정을 찾을 수 없습니다.")

        base_url = _resolve_base_url(req)
        tok = target["접속토큰"]
        short_code = tok[:8].upper()
        portal_link = f"{base_url}/?token={tok}"
        car_link = f"{base_url}/?token={tok}&mode=car"
        comp_nm = target["업체명"]
        to_email = target["담당자이메일"]
        sc = compute_visit_scorecard(target, doc_rows, site_rows, custom_master)
        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        filter_ids = set(body.target_item_ids or [])

        mtype = body.mail_type.upper()
        if mtype == "INIT_INVITE":
            pre_items = [it for it in sc["active_items"] if it["stage"] == "PRE_DOC"]
            li_html = "".join([f"<li style='margin-bottom:6px;'><b>{it['title']}</b><br><span style='color:#475569;font-size:12.5px;'>{it['guide']}</span></li>" for it in pre_items])
            subject = f"[연세유업 식품안전팀] {comp_nm} 방문점검 사전 확인서류 온라인 등록 안내 (기한: {target['서류제출기한']})"
            html_body = f"""
            <div style="font-family:Pretendard,'Malgun Gothic',sans-serif;max-width:680px;color:#0F172A;line-height:1.6;">
              <div style="background:#002659;color:#FFFFFF;padding:16px 20px;border-radius:8px 8px 0 0;">
                <div style="font-size:12px;opacity:0.85;">연세유업 아산공장 품질안전부문 식품안전팀</div>
                <div style="font-size:18px;font-weight:800;margin-top:4px;">협력업체 방문점검 사전 서류 등록 안내</div>
              </div>
              <div style="border:1px solid #CBD5E1;border-top:none;padding:20px;border-radius:0 0 8px 8px;">
                <p>안녕하십니까, 연세유업 식품안전팀입니다.<br>
                귀사의 현장 방문점검(예정일: <b>{target['방문예정일']}</b>)을 신속하고 원활하게 진행하기 위해, 기본 확인 서류를 사전에 온라인 포털로 접수받고 있습니다.</p>
                {f"<p style='background:#FFFBEB;padding:10px 12px;border-left:4px solid #D97706;'>{body.custom_message}</p>" if body.custom_message else ""}
                <p>■ <b>사전 서류 등록 기한:</b> <span style="color:#B91C1C;font-weight:800;">{target['서류제출기한']}까지</span><br>
                ■ <b>전용 업로드 포털 바로가기:</b> <a href="{portal_link}" style="color:#0052B4;font-weight:800;">여기를 클릭하여 사전점검 포털 접속하기</a><br>
                ■ <b>메인 포털 직접 입장 시 접속코드:</b> <code>{short_code}</code></p>
                <div style="background:#F8FAFC;border:1px solid #E2E8F0;padding:14px;border-radius:8px;margin-top:14px;">
                  <div style="font-weight:800;margin-bottom:8px;color:#002659;">[귀사 맞춤 사전 제출 대상 항목 ({len(pre_items)}개)]</div>
                  <ul style="margin:0;padding-left:18px;font-size:13px;">{li_html}</ul>
                </div>
                <p style="margin-top:16px;font-size:13px;color:#475569;">※ 귀사 공정·설비에 해당하지 않는 항목은 포털 상단의 설비 스위치 해제 시 자동으로 제외되며, 항목별로 여러 개의 파일을 함께 첨부하실 수 있습니다.</p>
              </div>
            </div>
            """
            ok_mail, mail_msg = send_system_email(to_email, subject, html_body)
            if not ok_mail:
                raise HTTPException(status_code=500, detail=f"메일 발송 실패: {mail_msg}")
            target["초기안내발송일시"] = now_s
            if target["진행상태"] == "안내발송대기":
                target["진행상태"] = "사전제출진행중"

        elif mtype == "REMIND":
            missing_cnt = max(0, sc["pre_total_cnt"] - sc["pre_submitted_cnt"])
            subject = f"[리마인드] {comp_nm} 연세유업 방문점검 사전 서류 등록 기한 안내 (미등록 {missing_cnt}건)"
            html_body = f"""
            <div style="font-family:Pretendard,'Malgun Gothic',sans-serif;max-width:650px;color:#0F172A;line-height:1.6;">
              <h3 style="color:#002659;">[리마인드] 방문점검 사전 서류 등록 기한 안내</h3>
              <p>안녕하십니까, 연세유업 식품안전팀입니다.<br>
              예정된 현장 방문점검(<b>{target['방문예정일']}</b>)을 위한 사전 서류 등록 기한 안내 메일 드립니다.</p>
              <p>• <b>현재 등록 현황:</b> 전체 {sc['pre_total_cnt']}개 항목 중 <b>{sc['pre_submitted_cnt']}개 등록 완료 (미등록 {missing_cnt}개)</b><br>
              • <b>등록 기한:</b> <b>{target['서류제출기한']}</b><br>
              • <b>전용 포털 바로가기:</b> <a href="{portal_link}" style="color:#0052B4;font-weight:800;">{portal_link}</a> (접속코드: <code>{short_code}</code>)</p>
              <p>원활한 현장 방문점검 진행을 위해 기한 내 서류 등록 협조 부탁드립니다.</p>
            </div>
            """
            ok_mail, mail_msg = send_system_email(to_email, subject, html_body)
            if not ok_mail:
                raise HTTPException(status_code=500, detail=f"리마인드 발송 실패: {mail_msg}")
            target["최근독촉발송일시"] = now_s

        elif mtype == "SUPPLEMENT_REQ":
            target_alerts = [al for al in sc["alerts"] if (not filter_ids or al["item_id"] in filter_ids)]
            if not target_alerts:
                raise HTTPException(status_code=400, detail="보완 요청을 발송할 대상 서류 항목이 없습니다.")
            rows_tr = "".join([
                f"<tr><td style='border:1px solid #CBD5E1;padding:8px;font-weight:700;'>{al['title']}</td>"
                f"<td style='border:1px solid #CBD5E1;padding:8px;'>{al['reason']}</td></tr>"
                for al in target_alerts
            ])
            subject = f"[서류보완요청] {comp_nm} 연세유업 방문점검 사전 제출 서류 추가 확인 요청 ({len(target_alerts)}건)"
            html_body = f"""
            <div style="font-family:Pretendard,'Malgun Gothic',sans-serif;max-width:680px;color:#0F172A;line-height:1.6;">
              <h3 style="color:#002659;">사전 제출 서류 검토에 따른 추가 보완(재업로드) 요청</h3>
              <p>안녕하십니까, 연세유업 식품안전팀입니다.<br>
              사전 등록해 주신 서류 확인 중 아래 항목에 대해 추가 자료 또는 최신본 보완이 필요하여 안내드립니다.</p>
              {f"<p style='background:#FFFBEB;padding:10px 12px;border-left:4px solid #D97706;'>{body.custom_message}</p>" if body.custom_message else ""}
              <table style="width:100%;border-collapse:collapse;font-size:13px;margin:12px 0;">
                <thead><tr style="background:#F1F5F9;">
                  <th style="border:1px solid #CBD5E1;padding:8px;width:36%;">점검 항목</th>
                  <th style="border:1px solid #CBD5E1;padding:8px;">확인 및 보완 요청 내용</th>
                </tr></thead>
                <tbody>{rows_tr}</tbody>
              </table>
              <p>👉 <a href="{portal_link}" style="color:#0052B4;font-weight:800;">사전점검 포털 접속하여 파일 추가·교체 등록하기</a></p>
            </div>
            """
            ok_mail, mail_msg = send_system_email(to_email, subject, html_body)
            if not ok_mail:
                raise HTTPException(status_code=500, detail=f"보완 메일 발송 실패: {mail_msg}")
            target["진행상태"] = "서류보완요청중"

        elif mtype == "CAR_REQ":
            if not sc["deductions"]:
                raise HTTPException(status_code=400, detail="확정된 개선요청(CAR) 대상 항목이 없습니다.")
            ded_tr = "".join([
                f"<tr><td style='border:1px solid #CBD5E1;padding:8px;font-weight:700;'>{d['title']}</td>"
                f"<td style='border:1px solid #CBD5E1;padding:8px;'>{d['note']}</td></tr>"
                for d in sc["deductions"]
            ])
            subject = f"[연세유업 식품안전팀] {comp_nm} 방문점검 결과 개선대책(조치내역·사진) 등록 요청"
            html_body = f"""
            <div style="font-family:Pretendard,'Malgun Gothic',sans-serif;max-width:680px;color:#0F172A;line-height:1.6;">
              <h3 style="color:#002659;">현장 방문점검 개선 요청사항(CAR) 회신 안내</h3>
              <p>안녕하십니까, 연세유업 식품안전팀입니다. 현장 방문점검 협조에 감사드립니다.<br>
              점검 결과 도출된 아래 개선 필요 사항에 대하여 <b>개선 조치 내용, 완료(예정)일 및 개선 후 증빙 사진</b>을 아래 전용 링크에 등록해 주시기 바랍니다.</p>
              {f"<p style='background:#FFFBEB;padding:10px 12px;border-left:4px solid #D97706;'>{body.custom_message}</p>" if body.custom_message else ""}
              <table style="width:100%;border-collapse:collapse;font-size:13px;margin:12px 0;">
                <thead><tr style="background:#F1F5F9;">
                  <th style="border:1px solid #CBD5E1;padding:8px;width:34%;">항목명</th>
                  <th style="border:1px solid #CBD5E1;padding:8px;">연세유업 개선 요청 사항</th>
                </tr></thead>
                <tbody>{ded_tr}</tbody>
              </table>
              <p>👉 <a href="{car_link}" style="color:#047857;font-weight:800;">온라인 개선대책(CAR) 회신 페이지 바로가기</a></p>
            </div>
            """
            ok_mail, mail_msg = send_system_email(to_email, subject, html_body)
            if not ok_mail:
                raise HTTPException(status_code=500, detail=f"CAR 요청 발송 실패: {mail_msg}")
            target["진행상태"] = "개선대책회신대기"

        elif mtype == "CAR_RE_REQ":
            re_deds = [d for d in sc["deductions"] if (not filter_ids or d["item_id"] in filter_ids)]
            if not re_deds:
                raise HTTPException(status_code=400, detail="재보완을 요청할 CAR 항목을 선택해 주세요.")
            ded_tr = "".join([
                f"<tr><td style='border:1px solid #CBD5E1;padding:8px;font-weight:700;'>{d['title']}</td>"
                f"<td style='border:1px solid #CBD5E1;padding:8px;'>{d['note']}</td>"
                f"<td style='border:1px solid #CBD5E1;padding:8px;color:#475569;'>{d.get('car_action') or '(미입력)'}</td></tr>"
                for d in re_deds
            ])
            subject = f"[개선대책 보완요청] {comp_nm} 연세유업 방문점검 개선조치 증빙(사진·세부내용) 추가 등록 요청 ({len(re_deds)}건)"
            html_body = f"""
            <div style="font-family:Pretendard,'Malgun Gothic',sans-serif;max-width:700px;color:#0F172A;line-height:1.6;">
              <h3 style="color:#B45309;">개선대책(CAR) 회신 내용 추가 보완 요청</h3>
              <p>안녕하십니까, 연세유업 식품안전팀입니다.<br>
              등록해 주신 개선대책 회신 내역 중 아래 항목에 대해 <b>구체적인 조치 근거(개선 후 현장 사진 또는 개정 문서 캡처 등)</b> 보완이 필요하여 재안내드립니다.</p>
              {f"<p style='background:#FFFBEB;padding:10px 12px;border-left:4px solid #D97706;font-weight:700;'>[식품안전팀 보완 요청 코멘트]<br>{body.custom_message}</p>" if body.custom_message else ""}
              <table style="width:100%;border-collapse:collapse;font-size:13px;margin:12px 0;">
                <thead><tr style="background:#F1F5F9;">
                  <th style="border:1px solid #CBD5E1;padding:8px;width:28%;">항목명</th>
                  <th style="border:1px solid #CBD5E1;padding:8px;width:38%;">당초 개선 요청 사항</th>
                  <th style="border:1px solid #CBD5E1;padding:8px;">기존 회신 내용</th>
                </tr></thead>
                <tbody>{ded_tr}</tbody>
              </table>
              <p>👉 <a href="{car_link}" style="color:#047857;font-weight:800;">온라인 개선대책(CAR) 페이지에서 보완 등록 후 [최종 회신 완료] 클릭하기</a></p>
            </div>
            """
            ok_mail, mail_msg = send_system_email(to_email, subject, html_body)
            if not ok_mail:
                raise HTTPException(status_code=500, detail=f"CAR 재보완 요청 발송 실패: {mail_msg}")
            target["진행상태"] = "개선대책재보완요청중"

        else:
            raise HTTPException(status_code=400, detail="지원하지 않는 메일 유형입니다.")

        target["수정일시"] = now_s
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    return {"ok": True, "message": f"[{comp_nm}] 메일 발송이 완료되었습니다 ({mail_msg})."}


# ==============================================================================
# 8. Vercel Cron 일일 자동 독촉 엔드포인트 (초기 안내 수동 개시 건만 작동)
# ==============================================================================
@app.get("/api/cron/daily-remind")
def api_cron_daily_remind(req: FastAPIRequest):
    env_st = get_env_health_status()
    if not env_st["GOOGLE_CREDENTIALS_JSON"] or not env_st["VISIT_AUDIT_SHEET_ID"]:
        return {"ok": True, "skipped": True, "reason": "환경변수 미설정"}

    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
    sched_list = rows_to_records(raw_sched)
    doc_rows = rows_to_records(api_call_with_retry(tabs["docs"].get_all_values))
    site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))

    today_d = now_kst().date()
    today_iso = today_d.strftime("%Y-%m-%d")
    now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    base_url = _resolve_base_url(req)
    sent_companies = []

    for s in sched_list:
        if not s.get("초기안내발송일시", "").strip():
            continue
        if s.get("진행상태") not in ("사전제출진행중", "서류보완요청중"):
            continue
        if s.get("최근독촉발송일시", "").startswith(today_iso):
            continue

        due_str = s.get("서류제출기한", "").strip()
        try:
            due_d = datetime.strptime(due_str[:10], "%Y-%m-%d").date()
        except Exception:
            continue

        days_left = (due_d - today_d).days
        if days_left not in (3, 1, 0, -1, -3):
            continue

        sc = compute_visit_scorecard(s, doc_rows, site_rows, custom_master)
        missing_cnt = max(0, sc["pre_total_cnt"] - sc["pre_submitted_cnt"])
        if missing_cnt == 0:
            continue

        portal_link = f"{base_url}/?token={s['접속토큰']}"
        d_tag = f"D-{days_left}" if days_left > 0 else ("금일 마감" if days_left == 0 else f"기한 +{abs(days_left)}일 경과")
        subj = f"[자동알림/{d_tag}] {s['업체명']} 연세유업 방문점검 사전 서류 등록 안내"
        body_html = (
            f"<p>안녕하십니까, 연세유업 식품안전팀입니다.<br>"
            f"귀사의 방문점검(<b>{s['방문예정일']}</b>) 사전 서류 등록 기한(<b>{due_str}</b>, {d_tag}) 안내드립니다.</p>"
            f"<p>• 현재 미등록 항목: <b>{missing_cnt}건</b> (전체 {sc['pre_total_cnt']}건 중 {sc['pre_submitted_cnt']}건 등록)<br>"
            f"• 전용 포털: <a href='{portal_link}'>{portal_link}</a></p>"
        )
        ok_m, _ = send_system_email(s.get("담당자이메일", ""), subj, body_html)
        if ok_m:
            s["최근독촉발송일시"] = now_s
            sent_companies.append(s["업체명"])

    if sent_companies:
        with _SHEET_WRITE_LOCK:
            save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    return {"ok": True, "reminded_count": len(sent_companies), "companies": sent_companies}


# ==============================================================================
# 9. 협력업체 토큰 접속 포털 API (완전 블라인드 모드 + 다중 파일 + 마감 후 자동 잠금)
# ==============================================================================
@app.get("/api/partner/session")
def api_partner_get_session(token: str):
    if not token or len(token.strip()) < 6:
        raise HTTPException(status_code=400, detail="유효하지 않은 접속 토큰입니다.")

    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    sched_list = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
    tok_clean = token.strip()
    target = next(
        (r for r in sched_list if r.get("접속토큰") == tok_clean or (len(tok_clean) >= 6 and r.get("접속토큰", "").startswith(tok_clean.lower()))),
        None,
    )
    if not target:
        raise HTTPException(status_code=404, detail="접속 링크가 만료되었거나 존재하지 않는 점검 일정입니다.")

    doc_rows = [r for r in rows_to_records(api_call_with_retry(tabs["docs"].get_all_values)) if r.get("방문ID") == target["방문ID"]]
    site_rows = [r for r in rows_to_records(api_call_with_retry(tabs["site"].get_all_values)) if r.get("방문ID") == target["방문ID"]]

    sc = compute_visit_scorecard(target, doc_rows, site_rows, custom_master)
    p_type = target.get("업체유형", "TYPE_A")
    try:
        raw_profile = json.loads(target.get("표지프로필JSON") or "{}")
    except Exception:
        raw_profile = {}
    # 심사원 내부 인터뷰 메모 등은 업체 프로필 응답에서 제외
    allowed_prof_keys = {f["key"] for f in COVER_PROFILE_FIELDS}
    clean_profile = {k: v for k, v in raw_profile.items() if k in allowed_prof_keys}

    try:
        switches = json.loads(target.get("설비스위치JSON") or "{}")
    except Exception:
        switches = {}

    avail_sw = [CONDITION_SWITCHES[k] for k in PARTNER_TYPES.get(p_type, PARTNER_TYPES["TYPE_A"])["available_switches"] if k in CONDITION_SWITCHES]
    pre_items_blind = [sanitize_item_for_partner(it) for it in sc["active_items"] if it["stage"] == "PRE_DOC"]

    blind_uploaded_map: Dict[str, Any] = {}
    for r in doc_rows:
        san = sanitize_doc_log_for_partner(r)
        if san:
            blind_uploaded_map[r["항목ID"]] = san

    blind_car_list = [sanitize_deduction_for_partner(d) for d in sc["deductions"]]
    locked = is_preaudit_locked(target.get("진행상태", ""))
    pub_status = "사전서류 접수 완료" if "사전" in target.get("진행상태", "") and "완료" in target.get("진행상태", "") else target.get("진행상태", "")

    return {
        "ok": True,
        "token": target["접속토큰"],
        "visit_id": target["방문ID"],
        "company_name": target["업체명"],
        "partner_type": p_type,
        "partner_type_label": PARTNER_TYPES.get(p_type, {}).get("label", ""),
        "visit_date": target["방문예정일"],
        "due_date": target["서류제출기한"],
        "status": pub_status,
        "is_locked": locked,
        "profile": clean_profile,
        "cover_fields": COVER_PROFILE_FIELDS,
        "available_switches": avail_sw,
        "switches": switches,
        "pre_doc_items": pre_items_blind,
        "uploaded_docs": blind_uploaded_map,
        "car_deductions": blind_car_list,
    }


@app.post("/api/partner/save-profile")
def api_partner_save_profile(body: PartnerProfileSavePayload):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)

        target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
        if not target:
            raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")
        if is_preaudit_locked(target.get("진행상태", "")):
            raise HTTPException(status_code=403, detail="현장 방문점검이 마감되어 사전 정보 및 설비 스위치를 변경할 수 없습니다.")

        try:
            exist_prof = json.loads(target.get("표지프로필JSON") or "{}")
        except Exception:
            exist_prof = {}
        # 심사원이 저장한 내부 필드(best_practices, process_ccp_memo, raw_interview_memo) 보존
        exist_prof.update(body.profile or {})
        target["표지프로필JSON"] = json.dumps(exist_prof, ensure_ascii=False)
        if body.switches is not None:
            target["설비스위치JSON"] = json.dumps(body.switches, ensure_ascii=False)
        target["수정일시"] = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    return {"ok": True, "message": "업체 기본 정보 및 설비 조건이 저장되었습니다."}


def _run_ai_for_doc_files(
    target_sched: Dict[str, str],
    item_obj: Dict[str, Any],
    all_files_meta: List[Dict[str, str]],
    fresh_bytes_by_fid: Dict[str, Tuple[bytes, str]],
) -> Dict[str, Any]:
    """항목에 첨부된 전체 파일(기존 첨부 + 신규 첨부)을 모아 백그라운드 AI 통합 판독 실행"""
    files_payload: List[Tuple[bytes, str]] = []
    missing_fids = [f["file_id"] for f in all_files_meta if f.get("file_id") and f["file_id"] not in fresh_bytes_by_fid]
    fetched_map: Dict[str, Tuple[bytes, str]] = {}
    if missing_fids:
        try:
            tok = get_drive_bearer_token()
            with ThreadPoolExecutor(max_workers=4) as pool:
                futs = {fid: pool.submit(download_drive_file_bytes_with_mime, fid, tok) for fid in missing_fids[:5]}
                for fid, fut in futs.items():
                    rb, ct = fut.result()
                    if rb:
                        fetched_map[fid] = (rb, ct)
        except Exception:
            pass

    for f in all_files_meta[:6]:
        fid = f.get("file_id", "")
        if fid in fresh_bytes_by_fid:
            files_payload.append(fresh_bytes_by_fid[fid])
        elif fid in fetched_map:
            files_payload.append(fetched_map[fid])

    try:
        prof = json.loads(target_sched.get("표지프로필JSON") or "{}")
    except Exception:
        prof = {}

    prompt = build_preaudit_ai_prompt(
        company_name=target_sched["업체명"],
        partner_type_label=PARTNER_TYPES.get(target_sched["업체유형"], {}).get("label", ""),
        supplied_items=prof.get("supplied_items", ""),
        ceo_name=prof.get("ceo_name", ""),
        visit_date=target_sched["방문예정일"],
        item_obj=item_obj,
        file_names=[f.get("file_name", "") for f in all_files_meta],
    )
    try:
        return analyze_uploaded_files_with_gemini(prompt, files_payload)
    except Exception as ai_exc:
        return {
            "status_code": "WARN_PARTIAL",
            "alert_badge": "AI판독보류",
            "earned_score": int(item_obj["weight"]),
            "max_score": int(item_obj["weight"]),
            "detected_doc_date": "미확인",
            "summary_reason": f"드라이브 저장 완료 (자동 판독 지연 — 심사원 육안 확인 대상: {str(ai_exc)[:220]})",
            "audit_deduction_note": "",
        }


@app.post("/api/partner/upload-doc")
def api_partner_upload_doc(body: PartnerDocUploadPayload):
    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    sched_list = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
    target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
    if not target:
        raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")
    if is_preaudit_locked(target.get("진행상태", "")):
        raise HTTPException(status_code=403, detail="현장 방문점검이 마감되어 사전 서류를 변경할 수 없습니다. 개선조치 자료는 개선대책(CAR) 회신 링크로 제출해 주세요.")

    item_obj = next((it for it in custom_master if it["id"] == body.item_id and it["stage"] == "PRE_DOC"), None)
    if not item_obj:
        raise HTTPException(status_code=400, detail="유효하지 않은 사전서류 항목입니다.")

    incoming_files: List[Dict[str, str]] = []
    if body.files:
        incoming_files.extend(body.files)
    elif body.base64_data:
        incoming_files.append({
            "file_name": body.file_name or "document.pdf",
            "mime_type": body.mime_type or "application/octet-stream",
            "base64_data": body.base64_data,
        })
    if not incoming_files:
        raise HTTPException(status_code=400, detail="업로드할 파일 데이터가 없습니다.")

    folder_id = target.get("드라이브폴더ID", "").strip()
    if not folder_id:
        folder_id = ensure_partner_visit_drive_folder(target["방문예정일"], target["업체명"], target.get("거래처코드", ""))

    uploaded_new_meta: List[Dict[str, str]] = []
    fresh_bytes_by_fid: Dict[str, Tuple[bytes, str]] = {}
    for f_in in incoming_files:
        b64_str = str(f_in.get("base64_data") or "")
        if not b64_str:
            continue
        clean_b64 = b64_str.split(",", 1)[1] if "," in b64_str[:80] else b64_str
        raw_bytes = base64.b64decode(clean_b64)
        mime_t = str(f_in.get("mime_type") or "application/octet-stream")
        safe_fn = re.sub(r'[\\/:*?"<>|]+', "_", str(f_in.get("file_name") or "document.pdf").strip())
        drive_fn = f"[{item_obj['id']}_{item_obj['title'][:14]}]_{safe_fn}"
        up_res = upload_bytes_to_drive(raw_bytes, mime_t, drive_fn, folder_id)
        uploaded_new_meta.append({
            "file_id": up_res["file_id"],
            "file_name": safe_fn,
            "view_url": up_res["view_url"],
            "direct_url": up_res["direct_url"],
        })
        fresh_bytes_by_fid[up_res["file_id"]] = (raw_bytes, mime_t)

    raw_docs_pre = api_call_with_retry(tabs["docs"].get_all_values)
    doc_list_pre = rows_to_records(raw_docs_pre)
    log_key = f"{target['방문ID']}|{body.item_id}"
    exist_pre = next((r for r in doc_list_pre if r.get("로그키") == log_key), None)
    prev_files = parse_multi_files_from_doc_row(exist_pre) if (exist_pre and body.append_mode) else []
    combined_files = prev_files + uploaded_new_meta

    # 내부 심사원 전용 백그라운드 AI 판독 (결과는 시트에만 저장하고 업체 응답에는 절대 내보내지 않음)
    ai_res = _run_ai_for_doc_files(target, item_obj, combined_files, fresh_bytes_by_fid)

    with _SHEET_WRITE_LOCK:
        raw_docs = api_call_with_retry(tabs["docs"].get_all_values)
        doc_list = rows_to_records(raw_docs)
        exist = next((r for r in doc_list if r.get("로그키") == log_key), None)

        cur_prev_files = parse_multi_files_from_doc_row(exist) if (exist and body.append_mode) else []
        final_files = cur_prev_files + uploaded_new_meta
        packed_fields = pack_multi_files_to_doc_fields(final_files)

        round_no = 1
        first_defect_history = ""
        if exist:
            try:
                round_no = int(float(exist.get("제출회차", "1") or 1)) + 1
            except ValueError:
                round_no = 2
            prev_first = exist.get("1차결함이력", "").strip()
            if prev_first:
                first_defect_history = prev_first
            elif exist.get("AI판정코드") in ("ALERT_EXPIRED", "ALERT_MISMATCH", "WARN_PARTIAL"):
                first_defect_history = f"[1차 {exist.get('AI알람배지', '')}] {exist.get('AI판독사유', '')}"

        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        new_doc_row = {
            "로그키": log_key,
            "방문ID": target["방문ID"],
            "업체명": target["업체명"],
            "영역코드": item_obj["section"],
            "항목ID": item_obj["id"],
            "항목명": item_obj["title"],
            "배점": str(item_obj["weight"]),
            "제출회차": str(round_no),
            "파일명": packed_fields["파일명"],
            "드라이브파일ID": packed_fields["드라이브파일ID"],
            "드라이브뷰어URL": packed_fields["드라이브뷰어URL"],
            "이미지직접URL": packed_fields["이미지직접URL"],
            "AI판정코드": str(ai_res.get("status_code", "PASS")),
            "AI알람배지": str(ai_res.get("alert_badge", "적합")),
            "AI점수": str(ai_res.get("earned_score", item_obj["weight"])),
            "문서확인일자": str(ai_res.get("detected_doc_date", "미확인")),
            "AI판독사유": str(ai_res.get("summary_reason", "")),
            "보고서지적문구": str(ai_res.get("audit_deduction_note", "")),
            "1차결함이력": first_defect_history,
            "관리자확정점수": "",
            "관리자확정지적문구": "",
            "감점확정여부": "N",
            "개선조치내용": exist.get("개선조치내용", "") if exist else "",
            "개선완료일": exist.get("개선완료일", "") if exist else "",
            "개선사진파일ID": exist.get("개선사진파일ID", "") if exist else "",
            "개선사진URL": exist.get("개선사진URL", "") if exist else "",
            "업로드일시": now_s,
        }

        if exist:
            exist.update(new_doc_row)
        else:
            doc_list.append(new_doc_row)

                save_records_to_ws(tabs["docs"], DOC_LOG_COLS, doc_list, prev_row_cnt=len(raw_docs))

    return {"ok": True, "doc_log": sanitize_doc_log_for_partner(new_doc_row)}


@app.post("/api/partner/init-resumable-upload")
def api_partner_init_resumable_upload(body: PartnerResumableInitPayload, req: FastAPIRequest):
    """3MB 초과 대용량 단일 PDF 전용 1단계: Google Drive Resumable 업로드 세션 URL 발급"""
    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
    sched_list = rows_to_records(raw_sched)
    target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
    if not target:
        raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")
    if is_preaudit_locked(target.get("진행상태", "")):
        raise HTTPException(status_code=403, detail="현장 방문점검이 마감되어 사전 서류를 변경할 수 없습니다.")

    item_obj = next((it for it in custom_master if it["id"] == body.item_id and it["stage"] == "PRE_DOC"), None)
    if not item_obj:
        raise HTTPException(status_code=400, detail="유효하지 않은 사전서류 항목입니다.")

    folder_id = target.get("드라이브폴더ID", "").strip()
    if not folder_id:
        folder_id = ensure_partner_visit_drive_folder(target["방문예정일"], target["업체명"], target.get("거래처코드", ""))
        with _SHEET_WRITE_LOCK:
            target["드라이브폴더ID"] = folder_id
            save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    safe_fn = re.sub(r'[\\/:*?"<>|]+', "_", str(body.file_name or "document.pdf").strip())
    drive_fn = f"[{item_obj['id']}_{item_obj['title'][:14]}_{now_kst().strftime('%H%M%S')}]_{safe_fn}"
    origin_hdr = (req.headers.get("origin") or _resolve_base_url(req)).strip()

    upload_url = create_drive_resumable_upload_session(
        file_name=drive_fn,
        mime_type=body.mime_type or "application/pdf",
        folder_id=folder_id,
        origin_url=origin_hdr,
        file_size=body.file_size,
    )
    return {
        "ok": True,
        "upload_url": upload_url,
        "safe_file_name": safe_fn,
        "drive_file_name": drive_fn,
    }


@app.post("/api/partner/finalize-resumable-upload")
def api_partner_finalize_resumable_upload(body: PartnerResumableFinalizePayload):
    """3MB 초과 대용량 단일 PDF 전용 2단계: 직전송된 드라이브 파일 권한 설정, AI 판독 및 시트 기록"""
    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    sched_list = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
    target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
    if not target:
        raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")
    if is_preaudit_locked(target.get("진행상태", "")):
        raise HTTPException(status_code=403, detail="현장 방문점검이 마감되어 사전 서류를 변경할 수 없습니다.")

    item_obj = next((it for it in custom_master if it["id"] == body.item_id and it["stage"] == "PRE_DOC"), None)
    if not item_obj:
        raise HTTPException(status_code=400, detail="유효하지 않은 사전서류 항목입니다.")

    folder_id = target.get("드라이브폴더ID", "").strip()
    up_res = finalize_drive_resumable_file(
        file_id=body.file_id or "",
        expected_drive_name=body.drive_file_name or "",
        folder_id=folder_id,
    )
    safe_fn = re.sub(r'[\\/:*?"<>|]+', "_", str(body.file_name or "document.pdf").strip())
    new_meta = {
        "file_id": up_res["file_id"],
        "file_name": safe_fn,
        "view_url": up_res["view_url"],
        "direct_url": up_res["direct_url"],
    }

    raw_docs_pre = api_call_with_retry(tabs["docs"].get_all_values)
    doc_list_pre = rows_to_records(raw_docs_pre)
    log_key = f"{target['방문ID']}|{body.item_id}"
    exist_pre = next((r for r in doc_list_pre if r.get("로그키") == log_key), None)
    prev_files = parse_multi_files_from_doc_row(exist_pre) if (exist_pre and body.append_mode) else []
    combined_files = prev_files + [new_meta]

    ai_res = _run_ai_for_doc_files(target, item_obj, combined_files, {})

    with _SHEET_WRITE_LOCK:
        raw_docs = api_call_with_retry(tabs["docs"].get_all_values)
        doc_list = rows_to_records(raw_docs)
        exist = next((r for r in doc_list if r.get("로그키") == log_key), None)

        cur_prev_files = parse_multi_files_from_doc_row(exist) if (exist and body.append_mode) else []
        final_files = cur_prev_files + [new_meta]
        packed_fields = pack_multi_files_to_doc_fields(final_files)

        round_no = 1
        first_defect_history = ""
        if exist:
            try:
                round_no = int(float(exist.get("제출회차", "1") or 1)) + 1
            except ValueError:
                round_no = 2
            prev_first = exist.get("1차결함이력", "").strip()
            if prev_first:
                first_defect_history = prev_first
            elif exist.get("AI판정코드") in ("ALERT_EXPIRED", "ALERT_MISMATCH", "WARN_PARTIAL"):
                first_defect_history = f"[1차 {exist.get('AI알람배지', '')}] {exist.get('AI판독사유', '')}"

        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        new_doc_row = {
            "로그키": log_key,
            "방문ID": target["방문ID"],
            "업체명": target["업체명"],
            "영역코드": item_obj["section"],
            "항목ID": item_obj["id"],
            "항목명": item_obj["title"],
            "배점": str(item_obj["weight"]),
            "제출회차": str(round_no),
            "파일명": packed_fields["파일명"],
            "드라이브파일ID": packed_fields["드라이브파일ID"],
            "드라이브뷰어URL": packed_fields["드라이브뷰어URL"],
            "이미지직접URL": packed_fields["이미지직접URL"],
            "AI판정코드": str(ai_res.get("status_code", "PASS")),
            "AI알람배지": str(ai_res.get("alert_badge", "적합")),
            "AI점수": str(ai_res.get("earned_score", item_obj["weight"])),
            "문서확인일자": str(ai_res.get("detected_doc_date", "미확인")),
            "AI판독사유": str(ai_res.get("summary_reason", "")),
            "보고서지적문구": str(ai_res.get("audit_deduction_note", "")),
            "1차결함이력": first_defect_history,
            "관리자확정점수": "",
            "관리자확정지적문구": "",
            "감점확정여부": "N",
            "개선조치내용": exist.get("개선조치내용", "") if exist else "",
            "개선완료일": exist.get("개선완료일", "") if exist else "",
            "개선사진파일ID": exist.get("개선사진파일ID", "") if exist else "",
            "개선사진URL": exist.get("개선사진URL", "") if exist else "",
            "업로드일시": now_s,
        }

        if exist:
            exist.update(new_doc_row)
        else:
            doc_list.append(new_doc_row)

        save_records_to_ws(tabs["docs"], DOC_LOG_COLS, doc_list, prev_row_cnt=len(raw_docs))

    return {"ok": True, "doc_log": sanitize_doc_log_for_partner(new_doc_row)}


@app.post("/api/partner/delete-doc-file")
def api_partner_delete_doc_file(body: PartnerDocDeleteFilePayload):
    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    sched_list = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
    target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
    if not target:
        raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")
    if is_preaudit_locked(target.get("진행상태", "")):
        raise HTTPException(status_code=403, detail="현장 방문점검이 마감되어 첨부파일을 삭제할 수 없습니다.")

    item_obj = next((it for it in custom_master if it["id"] == body.item_id), None)

    with _SHEET_WRITE_LOCK:
        raw_docs = api_call_with_retry(tabs["docs"].get_all_values)
        doc_list = rows_to_records(raw_docs)
        log_key = f"{target['방문ID']}|{body.item_id}"
        exist = next((r for r in doc_list if r.get("로그키") == log_key), None)
        if not exist:
            return {"ok": True, "doc_log": None}

        cur_files = parse_multi_files_from_doc_row(exist)
        rem_files = [f for f in cur_files if f.get("file_id") != body.file_id.strip()]

        if not rem_files:
            new_docs = [r for r in doc_list if r.get("로그키") != log_key]
            save_records_to_ws(tabs["docs"], DOC_LOG_COLS, new_docs, prev_row_cnt=len(raw_docs))
            return {"ok": True, "doc_log": None}

        packed = pack_multi_files_to_doc_fields(rem_files)
        exist.update(packed)
        if item_obj:
            ai_res = _run_ai_for_doc_files(target, item_obj, rem_files, {})
            exist["AI판정코드"] = str(ai_res.get("status_code", "PASS"))
            exist["AI알람배지"] = str(ai_res.get("alert_badge", "적합"))
            exist["AI점수"] = str(ai_res.get("earned_score", item_obj["weight"]))
            exist["문서확인일자"] = str(ai_res.get("detected_doc_date", "미확인"))
            exist["AI판독사유"] = str(ai_res.get("summary_reason", ""))
            exist["보고서지적문구"] = str(ai_res.get("audit_deduction_note", ""))
        exist["업로드일시"] = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        save_records_to_ws(tabs["docs"], DOC_LOG_COLS, doc_list, prev_row_cnt=len(raw_docs))

    return {"ok": True, "doc_log": sanitize_doc_log_for_partner(exist)}


@app.post("/api/partner/complete-preaudit")
def api_partner_complete_preaudit(body: TokenOnlyPayload):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        doc_rows = rows_to_records(api_call_with_retry(tabs["docs"].get_all_values))
        site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))

        target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
        if not target:
            raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")
        if is_preaudit_locked(target.get("진행상태", "")):
            raise HTTPException(status_code=403, detail="이미 현장 방문점검이 마감된 일정입니다.")

        sc = compute_visit_scorecard(target, doc_rows, site_rows, custom_master)
        target["사전알람건수"] = str(sc["alert_cnt"])
        target["종합점수_퍼센트"] = str(sc["avg_pct"])
        target["최종등급"] = sc["grade"]
        target["진행상태"] = "사전완료(방문가능)" if sc["alert_cnt"] == 0 else "사전제출완료(알람확인필요)"
        target["수정일시"] = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

        if DEFAULT_ADMIN_EMAIL:
            subj = f"[사전서류 등록완료] {target['업체명']} — 등록 {sc['pre_submitted_cnt']}/{sc['pre_total_cnt']}건 (내부확인 {sc['alert_cnt']}건) / 방문일 {target['방문예정일']}"
            al_html = "".join([f"<li><b>[{a['badge']}] {a['title']}</b>: {a['reason']}</li>" for a in sc["alerts"]]) or "<li>전 항목 AI 적합 통과 (즉시 현장 방문 가능)</li>"
            send_system_email(
                DEFAULT_ADMIN_EMAIL,
                subj,
                f"<h3>[{target['업체명']}] 사전 서류 최종 등록이 접수되었습니다.</h3><ul>{al_html}</ul>",
            )

    return {
        "ok": True,
        "status": "사전서류 접수 완료",
        "message": "사전 확인 서류 등록이 최종 완료되었습니다. 귀사 협조에 감사드리며 예정된 방문일에 뵙겠습니다.",
    }


@app.post("/api/partner/submit-car")
def api_partner_submit_car(body: PartnerCarSubmitPayload):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)
        item_meta = next((it for it in custom_master if it["id"] == body.item_id), None)

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
        if not target:
            raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")

        folder_id = target.get("드라이브폴더ID", "") or ensure_partner_visit_drive_folder(target["방문예정일"], target["업체명"])
        incoming_photos: List[Dict[str, str]] = []
        if body.photos:
            incoming_photos.extend(body.photos)
        elif body.photo_base64:
            incoming_photos.append({
                "file_name": body.photo_file_name or "car.jpg",
                "mime_type": body.photo_mime_type or "image/jpeg",
                "base64_data": body.photo_base64,
            })

        new_car_fids: List[str] = []
        new_car_urls: List[str] = []
        for idx_p, p_in in enumerate(incoming_photos, start=1):
            b64_s = str(p_in.get("base64_data") or "")
            if not b64_s:
                continue
            clean_b64 = b64_s.split(",", 1)[1] if "," in b64_s[:80] else b64_s
            up_c = upload_bytes_to_drive(
                base64.b64decode(clean_b64),
                p_in.get("mime_type") or "image/jpeg",
                f"[개선사진_{body.item_id}_{idx_p}]_{p_in.get('file_name') or 'car.jpg'}",
                folder_id,
            )
            new_car_fids.append(up_c["file_id"])
            new_car_urls.append(up_c["direct_url"])

        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        raw_d = api_call_with_retry(tabs["docs"].get_all_values)
        d_list = rows_to_records(raw_d)
        raw_s = api_call_with_retry(tabs["site"].get_all_values)
        s_list = rows_to_records(raw_s)

        if body.stage == "PRE_DOC":
            row = next((r for r in d_list if r.get("방문ID") == target["방문ID"] and r.get("항목ID") == body.item_id), None)
            if row:
                row["개선조치내용"] = body.car_action.strip()
                row["개선완료일"] = body.car_date.strip()
                if new_car_fids:
                    prev_fids = [x.strip() for x in (row.get("개선사진파일ID") or "").split(",") if x.strip()] if body.append_photos else []
                    prev_urls = [x.strip() for x in (row.get("개선사진URL") or "").split(",") if x.strip()] if body.append_photos else []
                    row["개선사진파일ID"] = ",".join(prev_fids + new_car_fids)
                    row["개선사진URL"] = ",".join(prev_urls + new_car_urls)
            else:
                title_s = item_meta["title"] if item_meta else body.item_id
                d_list.append({
                    "로그키": f"{target['방문ID']}|{body.item_id}",
                    "방문ID": target["방문ID"],
                    "업체명": target["업체명"],
                    "영역코드": item_meta["section"] if item_meta else "SEC1",
                    "항목ID": body.item_id,
                    "항목명": title_s,
                    "배점": str(item_meta["weight"] if item_meta else 10),
                    "제출회차": "현장확인",
                    "파일명": "현장미구비(CAR회신)",
                    "드라이브파일ID": "",
                    "드라이브뷰어URL": "",
                    "이미지직접URL": "",
                    "AI판정코드": "ALERT_MISMATCH",
                    "AI알람배지": "현장미구비",
                    "AI점수": "0",
                    "문서확인일자": "-",
                    "AI판독사유": "현장 확인 결과 미구비",
                    "보고서지적문구": f"{title_s} 증빙자료 미구비 — 보완 제출 필요",
                    "1차결함이력": "[현장미구비]",
                    "관리자확정점수": "0",
                    "관리자확정지적문구": "",
                    "감점확정여부": "Y",
                    "개선조치내용": body.car_action.strip(),
                    "개선완료일": body.car_date.strip(),
                    "개선사진파일ID": ",".join(new_car_fids),
                    "개선사진URL": ",".join(new_car_urls),
                    "업로드일시": now_s,
                })
            save_records_to_ws(tabs["docs"], DOC_LOG_COLS, d_list, prev_row_cnt=len(raw_d))
        else:
            row = next((r for r in s_list if r.get("방문ID") == target["방문ID"] and r.get("항목ID") == body.item_id), None)
            if row:
                row["개선조치내용"] = body.car_action.strip()
                row["개선완료일"] = body.car_date.strip()
                if new_car_fids:
                    prev_fids = [x.strip() for x in (row.get("개선사진파일ID") or "").split(",") if x.strip()] if body.append_photos else []
                    prev_urls = [x.strip() for x in (row.get("개선사진URL") or "").split(",") if x.strip()] if body.append_photos else []
                    row["개선사진파일ID"] = ",".join(prev_fids + new_car_fids)
                    row["개선사진URL"] = ",".join(prev_urls + new_car_urls)
            else:
                title_s = item_meta["title"] if item_meta else body.item_id
                s_list.append({
                    "현장키": f"{target['방문ID']}|{body.item_id}",
                    "방문ID": target["방문ID"],
                    "업체명": target["업체명"],
                    "영역코드": item_meta["section"] if item_meta else "SEC3",
                    "항목ID": body.item_id,
                    "항목명": title_s,
                    "배점": str(item_meta["weight"] if item_meta else 10),
                    "현장득점": "0",
                    "현장간편메모": "",
                    "보고서정식지적문구": f"{title_s} 개선 필요",
                    "근거사진파일ID목록": "",
                    "근거사진URL목록": "",
                    "개선조치내용": body.car_action.strip(),
                    "개선완료일": body.car_date.strip(),
                    "개선사진파일ID": ",".join(new_car_fids),
                    "개선사진URL": ",".join(new_car_urls),
                    "점검일시": now_s,
                })
            save_records_to_ws(tabs["site"], ONSITE_COLS, s_list, prev_row_cnt=len(raw_s))

        sc_after = compute_visit_scorecard(target, d_list, s_list, custom_master)
        tot_deds = len(sc_after["deductions"])
        rep_deds = sc_after["car_replied_cnt"]
        if tot_deds > 0 and target.get("진행상태") != "개선조치회신완료":
            target["진행상태"] = f"개선대책회신중({rep_deds}/{tot_deds})"
            target["수정일시"] = now_s
            save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    return {"ok": True, "message": "해당 항목의 개선조치 내역 및 사진이 저장되었습니다."}


@app.post("/api/partner/delete-car-photo")
def api_partner_delete_car_photo(body: PartnerCarDeletePhotoPayload):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        sched_list = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
        target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
        if not target:
            raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")

        ws_key = "docs" if body.stage == "PRE_DOC" else "site"
        cols = DOC_LOG_COLS if body.stage == "PRE_DOC" else ONSITE_COLS
        raw_rows = api_call_with_retry(tabs[ws_key].get_all_values)
        rec_list = rows_to_records(raw_rows)
        row = next((r for r in rec_list if r.get("방문ID") == target["방문ID"] and r.get("항목ID") == body.item_id), None)
        if row:
            fids = [x.strip() for x in (row.get("개선사진파일ID") or "").split(",") if x.strip()]
            urls = [x.strip() for x in (row.get("개선사진URL") or "").split(",") if x.strip()]
            kept_fids, kept_urls = [], []
            for idx, u in enumerate(urls):
                if u == body.photo_url.strip():
                    continue
                kept_urls.append(u)
                if idx < len(fids):
                    kept_fids.append(fids[idx])
            row["개선사진파일ID"] = ",".join(kept_fids)
            row["개선사진URL"] = ",".join(kept_urls)
            save_records_to_ws(tabs[ws_key], cols, rec_list, prev_row_cnt=len(raw_rows))

    return {"ok": True, "message": "선택한 개선 사진이 삭제되었습니다."}


@app.post("/api/partner/complete-car")
def api_partner_complete_car(body: TokenOnlyPayload, req: FastAPIRequest):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        doc_rows = rows_to_records(api_call_with_retry(tabs["docs"].get_all_values))
        site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))

        target = next((r for r in sched_list if r.get("접속토큰") == body.token.strip()), None)
        if not target:
            raise HTTPException(status_code=404, detail="유효하지 않은 토큰입니다.")

        sc = compute_visit_scorecard(target, doc_rows, site_rows, custom_master)
        tot_deds = len(sc["deductions"])
        rep_deds = sc["car_replied_cnt"]

        target["진행상태"] = "개선조치회신완료" if rep_deds >= tot_deds else f"개선대책회신중({rep_deds}/{tot_deds})"
        target["수정일시"] = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

        if DEFAULT_ADMIN_EMAIL:
            base_url = _resolve_base_url(req)
            admin_link = f"{base_url}/admin"
            li_car = "".join([
                f"<li><b>{d['title']}</b>: {d.get('car_action') or '(미입력)'} (완료일: {d.get('car_date') or '-'}, 사진 {len(d.get('car_photo_urls') or [])}장)</li>"
                for d in sc["deductions"]
            ])
            send_system_email(
                DEFAULT_ADMIN_EMAIL,
                f"[개선대책(CAR) 회신완료] {target['업체명']} — {rep_deds}/{tot_deds}건 조치 등록 접수",
                f"<h3>[{target['업체명']}] 방문점검 개선대책(CAR) 최종 회신이 접수되었습니다.</h3>"
                f"<p>관리자 화면의 [결재복사 · 보고서] 탭에서 회신 내역 검토 및 <b>개선대책보고서(.xlsx)</b> 완결본 다운로드가 가능합니다.</p>"
                f"<ul>{li_car}</ul><p><a href='{admin_link}'>관리자 관제 화면 바로가기</a></p>",
            )

    return {
        "ok": True,
        "message": "개선대책(CAR) 최종 회신이 연세유업 식품안전팀으로 제출 완료되었습니다. 협조에 감사드립니다.",
    }


# ==============================================================================
# 10. 심사원 관제: 사전서류 판정 + 현장 사진 즉시 업로드/삭제 + 중간저장/마감 + 엑셀 2종
# ==============================================================================
@app.post("/api/admin/doc/override")
def api_admin_override_doc(body: AdminDocOverridePayload, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)
        item_meta = next((it for it in custom_master if it["id"] == body.item_id), None)
        if not item_meta:
            raise HTTPException(status_code=404, detail="점검 항목 정보를 찾을 수 없습니다.")

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        target = next((r for r in sched_list if r.get("방문ID") == body.visit_id), None)
        if not target:
            raise HTTPException(status_code=404, detail="방문일정을 찾을 수 없습니다.")

        raw_docs = api_call_with_retry(tabs["docs"].get_all_values)
        doc_list = rows_to_records(raw_docs)
        site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))

        key = f"{body.visit_id}|{body.item_id}"
        row = next((r for r in doc_list if r.get("로그키") == key), None)
        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        max_w = float(item_meta.get("weight", 10))
        note_clean = body.override_note.strip()

        if body.is_na:
            adm_sc_str = "NA"
            ded_flag = "NA"
            badge_str = "해당없음"
            code_str = "NA"
            if not note_clean:
                note_clean = "해당없음 (평가 모수 제외)"
        elif body.is_recommend:
            adm_sc_str = str(int(max_w))
            ded_flag = "RECOMMEND"
            badge_str = "점수미반영권고"
            code_str = "WARN_PARTIAL"
            if note_clean and not note_clean.startswith("[점수 미반영]"):
                note_clean = f"[점수 미반영] {note_clean}"
            elif not note_clean:
                note_clean = f"[점수 미반영] {item_meta['title']} 관련 보완 권고"
        else:
            adm_sc_str = str(body.override_score)
            is_ded = float(body.override_score) < max_w
            ded_flag = "Y" if is_ded else "N"
            badge_str = "관리자감점확정" if is_ded else "적합확정"
            code_str = "WARN_PARTIAL" if is_ded else "PASS"

        if row:
            row["관리자확정점수"] = adm_sc_str
            row["관리자확정지적문구"] = note_clean
            row["감점확정여부"] = ded_flag
            if body.is_na:
                row["AI알람배지"] = "해당없음"
        else:
            doc_list.append({
                "로그키": key,
                "방문ID": body.visit_id,
                "업체명": target["업체명"],
                "영역코드": item_meta["section"],
                "항목ID": body.item_id,
                "항목명": item_meta["title"],
                "배점": str(int(max_w)),
                "제출회차": "관리자확정",
                "파일명": "해당없음(모수제외)" if body.is_na else "사전미제출(관리자판정)",
                "드라이브파일ID": "",
                "드라이브뷰어URL": "",
                "이미지직접URL": "",
                "AI판정코드": code_str,
                "AI알람배지": badge_str,
                "AI점수": "0" if (body.is_na or float(body.override_score) == 0) else adm_sc_str,
                "문서확인일자": "-",
                "AI판독사유": note_clean,
                "보고서지적문구": "" if body.is_na else note_clean,
                "1차결함이력": "",
                "관리자확정점수": adm_sc_str,
                "관리자확정지적문구": note_clean,
                "감점확정여부": ded_flag,
                "개선조치내용": "",
                "개선완료일": "",
                "개선사진파일ID": "",
                "개선사진URL": "",
                "업로드일시": now_s,
            })

        save_records_to_ws(tabs["docs"], DOC_LOG_COLS, doc_list, prev_row_cnt=len(raw_docs))

        sc = compute_visit_scorecard(target, doc_list, site_rows, custom_master)
        target["사전알람건수"] = str(sc["alert_cnt"])
        target["종합점수_퍼센트"] = str(sc["avg_pct"])
        target["최종등급"] = sc["grade"]
        target["수정일시"] = now_s
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    return {"ok": True, "message": "사전서류 판정(점수·해당없음·지적문구)이 반영되었습니다."}


@app.post("/api/admin/onsite/upload-photo")
def api_admin_instant_upload_photo(body: AdminInstantPhotoUploadPayload, _adm: bool = Depends(verify_admin_pw)):
    """현장 모바일 촬영 즉시 1장씩 드라이브 업로드 및 시트 저장 (4.5MB 제한 및 새로고침 증발 방지)"""
    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)
    item_meta = next((it for it in custom_master if it["id"] == body.item_id), None)
    if not item_meta:
        raise HTTPException(status_code=404, detail="점검 항목을 찾을 수 없습니다.")

    raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
    sched_list = rows_to_records(raw_sched)
    target = next((r for r in sched_list if r.get("방문ID") == body.visit_id), None)
    if not target:
        raise HTTPException(status_code=404, detail="방문일정을 찾을 수 없습니다.")

    folder_id = target.get("드라이브폴더ID", "").strip()
    if not folder_id:
        folder_id = ensure_partner_visit_drive_folder(target["방문예정일"], target["업체명"], target.get("거래처코드", ""))
        with _SHEET_WRITE_LOCK:
            target["드라이브폴더ID"] = folder_id
            save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    clean_b64 = body.base64_data.split(",", 1)[1] if "," in body.base64_data[:80] else body.base64_data
    raw_bytes = base64.b64decode(clean_b64)
    safe_fn = re.sub(r'[\\/:*?"<>|]+', "_", body.file_name.strip() or "site.jpg")
    prefix = "현장서류확인" if body.stage == "PRE_DOC" else "현장사진"
    up_p = upload_bytes_to_drive(
        raw_bytes,
        body.mime_type or "image/jpeg",
        f"[{prefix}_{body.item_id}_{now_kst().strftime('%H%M%S')}]_{safe_fn}",
        folder_id,
    )

    now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
    with _SHEET_WRITE_LOCK:
        if body.stage == "PRE_DOC":
            raw_d = api_call_with_retry(tabs["docs"].get_all_values)
            d_list = rows_to_records(raw_d)
            dkey = f"{body.visit_id}|{body.item_id}"
            d_exist = next((r for r in d_list if r.get("로그키") == dkey), None)
            cur_files = parse_multi_files_from_doc_row(d_exist) if d_exist else []
            cur_files.append({
                "file_id": up_p["file_id"],
                "file_name": f"현장촬영_{safe_fn}",
                "view_url": up_p["view_url"],
                "direct_url": up_p["direct_url"],
            })
            packed = pack_multi_files_to_doc_fields(cur_files)
            w_str = str(int(item_meta["weight"]))
            if d_exist:
                d_exist.update(packed)
                d_exist["제출회차"] = "현장확인"
                if not d_exist.get("관리자확정점수") or d_exist.get("관리자확정점수") == "0":
                    d_exist["관리자확정점수"] = w_str
                    d_exist["감점확정여부"] = "N"
                    d_exist["AI판정코드"] = "PASS"
                    d_exist["AI알람배지"] = "현장확인적합"
                d_exist["업로드일시"] = now_s
            else:
                d_list.append({
                    "로그키": dkey,
                    "방문ID": body.visit_id,
                    "업체명": target["업체명"],
                    "영역코드": item_meta["section"],
                    "항목ID": body.item_id,
                    "항목명": item_meta["title"],
                    "배점": w_str,
                    "제출회차": "현장확인",
                    "파일명": packed["파일명"],
                    "드라이브파일ID": packed["드라이브파일ID"],
                    "드라이브뷰어URL": packed["드라이브뷰어URL"],
                    "이미지직접URL": packed["이미지직접URL"],
                    "AI판정코드": "PASS",
                    "AI알람배지": "현장확인적합",
                    "AI점수": w_str,
                    "문서확인일자": now_kst().strftime("%Y-%m-%d"),
                    "AI판독사유": "현장 실물 촬영 확인 완료",
                    "보고서지적문구": "",
                    "1차결함이력": "[사전미제출→현장촬영확인]",
                    "관리자확정점수": w_str,
                    "관리자확정지적문구": "",
                    "감점확정여부": "N",
                    "개선조치내용": "",
                    "개선완료일": "",
                    "개선사진파일ID": "",
                    "개선사진URL": "",
                    "업로드일시": now_s,
                })
            save_records_to_ws(tabs["docs"], DOC_LOG_COLS, d_list, prev_row_cnt=len(raw_d))
            onsite_only = [f for f in cur_files if str(f.get("file_name", "")).startswith("현장촬영_")]
            return {
                "ok": True,
                "file_id": up_p["file_id"],
                "photo_url": up_p["direct_url"],
                "view_url": up_p["view_url"],
                "all_urls": [f["direct_url"] for f in onsite_only],
                "all_fids": [f["file_id"] for f in onsite_only],
            }
        else:
            raw_s = api_call_with_retry(tabs["site"].get_all_values)
            s_list = rows_to_records(raw_s)
            skey = f"{body.visit_id}|{body.item_id}"
            s_exist = next((r for r in s_list if r.get("현장키") == skey), None)
            fids = [x.strip() for x in (s_exist.get("근거사진파일ID목록", "").split(",") if s_exist else []) if x.strip()]
            urls = [x.strip() for x in (s_exist.get("근거사진URL목록", "").split(",") if s_exist else []) if x.strip()]
            fids.append(up_p["file_id"])
            urls.append(up_p["direct_url"])
            if s_exist:
                s_exist["근거사진파일ID목록"] = ",".join(fids)
                s_exist["근거사진URL목록"] = ",".join(urls)
                s_exist["점검일시"] = now_s
            else:
                s_list.append({
                    "현장키": skey,
                    "방문ID": body.visit_id,
                    "업체명": target["업체명"],
                    "영역코드": item_meta["section"],
                    "항목ID": body.item_id,
                    "항목명": item_meta["title"],
                    "배점": str(item_meta["weight"]),
                    "현장득점": str(item_meta["weight"]),
                    "현장간편메모": "",
                    "보고서정식지적문구": "",
                    "근거사진파일ID목록": ",".join(fids),
                    "근거사진URL목록": ",".join(urls),
                    "개선조치내용": "",
                    "개선완료일": "",
                    "개선사진파일ID": "",
                    "개선사진URL": "",
                    "점검일시": now_s,
                })
            save_records_to_ws(tabs["site"], ONSITE_COLS, s_list, prev_row_cnt=len(raw_s))
            return {
                "ok": True,
                "file_id": up_p["file_id"],
                "photo_url": up_p["direct_url"],
                "all_urls": urls,
                "all_fids": fids,
            }


@app.post("/api/admin/onsite/delete-photo")
def api_admin_instant_delete_photo(body: AdminInstantPhotoDeletePayload, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        target_fid = (body.file_id or "").strip()
        target_url = (body.photo_url or "").strip()

        if body.stage == "PRE_DOC":
            raw_d = api_call_with_retry(tabs["docs"].get_all_values)
            d_list = rows_to_records(raw_d)
            dkey = f"{body.visit_id}|{body.item_id}"
            d_exist = next((r for r in d_list if r.get("로그키") == dkey), None)
            if not d_exist:
                return {"ok": True, "all_urls": [], "all_fids": []}
            cur_files = parse_multi_files_from_doc_row(d_exist)
            rem = [
                f for f in cur_files
                if (not target_fid or f.get("file_id") != target_fid)
                and (not target_url or f.get("direct_url") != target_url)
            ]
            packed = pack_multi_files_to_doc_fields(rem)
            d_exist.update(packed)
            save_records_to_ws(tabs["docs"], DOC_LOG_COLS, d_list, prev_row_cnt=len(raw_d))
            onsite_rem = [f for f in rem if str(f.get("file_name", "")).startswith("현장촬영_")]
            return {
                "ok": True,
                "all_urls": [f["direct_url"] for f in onsite_rem],
                "all_fids": [f["file_id"] for f in onsite_rem],
            }
        else:
            raw_s = api_call_with_retry(tabs["site"].get_all_values)
            s_list = rows_to_records(raw_s)
            skey = f"{body.visit_id}|{body.item_id}"
            s_exist = next((r for r in s_list if r.get("현장키") == skey), None)
            if not s_exist:
                return {"ok": True, "all_urls": [], "all_fids": []}
            fids = [x.strip() for x in (s_exist.get("근거사진파일ID목록") or "").split(",") if x.strip()]
            urls = [x.strip() for x in (s_exist.get("근거사진URL목록") or "").split(",") if x.strip()]
            kept_fids, kept_urls = [], []
            max_len = max(len(fids), len(urls))
            for idx in range(max_len):
                fid_i = fids[idx] if idx < len(fids) else ""
                url_i = urls[idx] if idx < len(urls) else ""
                if (target_fid and fid_i == target_fid) or (target_url and url_i == target_url):
                    continue
                if fid_i:
                    kept_fids.append(fid_i)
                if url_i:
                    kept_urls.append(url_i)
            s_exist["근거사진파일ID목록"] = ",".join(kept_fids)
            s_exist["근거사진URL목록"] = ",".join(kept_urls)
            save_records_to_ws(tabs["site"], ONSITE_COLS, s_list, prev_row_cnt=len(raw_s))
            return {"ok": True, "all_urls": kept_urls, "all_fids": kept_fids}


@app.post("/api/admin/onsite/save")
def api_admin_save_onsite(body: OnsiteSavePayload, _adm: bool = Depends(verify_admin_pw)):
    with _SHEET_WRITE_LOCK:
        sh = open_visit_spreadsheet()
        tabs = ensure_all_tabs_initialized(sh)
        custom_master = load_custom_master_checklist(sh, force=False)
        item_by_id = {it["id"]: it for it in custom_master}

        raw_sched = api_call_with_retry(tabs["sched"].get_all_values)
        sched_list = rows_to_records(raw_sched)
        target = next((r for r in sched_list if r.get("방문ID") == body.visit_id), None)
        if not target:
            raise HTTPException(status_code=404, detail="방문일정을 찾을 수 없습니다.")

        folder_id = target.get("드라이브폴더ID", "").strip() or ensure_partner_visit_drive_folder(target["방문예정일"], target["업체명"])
        if not target.get("드라이브폴더ID", "").strip() and folder_id:
            target["드라이브폴더ID"] = folder_id

        raw_site = api_call_with_retry(tabs["site"].get_all_values)
        site_list = rows_to_records(raw_site)
        raw_docs = api_call_with_retry(tabs["docs"].get_all_values)
        doc_list = rows_to_records(raw_docs)

        now_s = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        onsite_for_ai: List[Dict[str, Any]] = []
        docs_modified = False

        # 1) STEP 1 회의실 확인 서류(미제출 + AI결함 알람) 분기 처리
        for p_entry in body.pre_doc_items or []:
            piid = str(p_entry.get("item_id") or "").strip()
            pmeta = item_by_id.get(piid)
            if not pmeta or pmeta.get("stage") != "PRE_DOC":
                continue

            resolution = str(p_entry.get("resolution") or "KEEP").strip().upper()
            pmemo = str(p_entry.get("memo") or "").strip()
            p_new_photos = p_entry.get("new_photos") or []

            if resolution == "KEEP" and p_new_photos:
                resolution = "PASS"
            if resolution == "KEEP":
                dkey_keep = f"{body.visit_id}|{piid}"
                d_keep = next((r for r in doc_list if r.get("로그키") == dkey_keep), None)
                if d_keep and pmemo:
                    is_rec_keep = d_keep.get("감점확정여부", "").strip().upper() == "RECOMMEND"
                    upd_note = (pmemo if pmemo.startswith("[점수 미반영]") else f"[점수 미반영] {pmemo}") if is_rec_keep else pmemo
                    if d_keep.get("관리자확정지적문구") != upd_note:
                        d_keep["관리자확정지적문구"] = upd_note
                        if d_keep.get("감점확정여부") != "NA":
                            d_keep["보고서지적문구"] = upd_note
                        docs_modified = True
                continue


            docs_modified = True
            dkey = f"{body.visit_id}|{piid}"
            d_exist = next((r for r in doc_list if r.get("로그키") == dkey), None)
            cur_files = parse_multi_files_from_doc_row(d_exist) if d_exist else []

            for idx_p, p_obj in enumerate(p_new_photos, start=1):
                b64_s = str(p_obj.get("base64_data") or "")
                if not b64_s:
                    continue
                clean_b64 = b64_s.split(",", 1)[1] if "," in b64_s[:80] else b64_s
                up_p = upload_bytes_to_drive(
                    base64.b64decode(clean_b64),
                    p_obj.get("mime_type") or "image/jpeg",
                    f"[현장서류확인_{piid}_{idx_p}]_{p_obj.get('file_name') or 'doc_site.jpg'}",
                    folder_id,
                )
                cur_files.append({
                    "file_id": up_p["file_id"],
                    "file_name": f"현장촬영_{p_obj.get('file_name') or 'doc_site.jpg'}",
                    "view_url": up_p["view_url"],
                    "direct_url": up_p["direct_url"],
                })

            packed = pack_multi_files_to_doc_fields(cur_files)
            w_int = int(pmeta["weight"])
            half_int = int(round(w_int * 0.5))

            if resolution == "NA":
                adm_sc, ded_fg, st_cd, bdg = "NA", "NA", "NA", "해당없음"
                final_pnote = pmemo or "현장 확인 결과 해당없음 (평가 모수 제외)"
            elif resolution == "PASS":
                adm_sc, ded_fg, st_cd, bdg = str(w_int), "N", "PASS", "현장확인적합"
                final_pnote = ""
            elif resolution == "RECOMMEND":
                adm_sc, ded_fg, st_cd, bdg = str(w_int), "RECOMMEND", "WARN_PARTIAL", "점수미반영권고"
                raw_rn = pmemo or (d_exist.get("보고서지적문구", "") if d_exist else "") or f"{pmeta['title']} 관련 보완 권고"
                final_pnote = raw_rn if raw_rn.startswith("[점수 미반영]") else f"[점수 미반영] {raw_rn}"
                onsite_for_ai.append({"item_id": piid, "title": pmeta["title"], "memo": final_pnote, "is_recommend": True})
            elif resolution == "PARTIAL":
                adm_sc, ded_fg, st_cd, bdg = str(half_int), "Y", "WARN_PARTIAL", "현장일부미흡"
                final_pnote = pmemo or (d_exist.get("보고서지적문구", "") if d_exist else "") or f"{pmeta['title']} 일부 미흡 — 보완 필요"
                onsite_for_ai.append({"item_id": piid, "title": pmeta["title"], "memo": final_pnote, "is_recommend": False})
            else:  # FAIL
                adm_sc, ded_fg, st_cd, bdg = "0", "Y", "ALERT_MISMATCH", "현장미구비(부적합)"
                final_pnote = pmemo or (d_exist.get("보고서지적문구", "") if d_exist else "") or f"{pmeta['title']} 미구비·부적합 확인 — 보완 제출 필요"
                onsite_for_ai.append({"item_id": piid, "title": pmeta["title"], "memo": final_pnote, "is_recommend": False})

            was_partner_upload = bool(d_exist and d_exist.get("제출회차") not in ("", "현장확인", "관리자확정") and not p_new_photos)
            doc_payload = {
                "로그키": dkey,
                "방문ID": body.visit_id,
                "업체명": target["업체명"],
                "영역코드": pmeta["section"],
                "항목ID": piid,
                "항목명": pmeta["title"],
                "배점": str(w_int),
                "제출회차": d_exist.get("제출회차", "1") if was_partner_upload else "현장확인",
                "파일명": packed["파일명"] or ("해당없음(모수제외)" if resolution == "NA" else "현장인터뷰확인"),
                "드라이브파일ID": packed["드라이브파일ID"],
                "드라이브뷰어URL": packed["드라이브뷰어URL"],
                "이미지직접URL": packed["이미지직접URL"],
                "AI판정코드": st_cd,
                "AI알람배지": bdg,
                "AI점수": d_exist.get("AI점수", "0") if was_partner_upload else ("0" if adm_sc == "NA" else adm_sc),
                "문서확인일자": d_exist.get("문서확인일자", now_kst().strftime("%Y-%m-%d")) if d_exist else now_kst().strftime("%Y-%m-%d"),
                "AI판독사유": (d_exist.get("AI판독사유") if (was_partner_upload and d_exist.get("AI판독사유")) else (final_pnote or "현장 실물 확인 적합")),
                "보고서지적문구": "" if resolution in ("NA", "PASS") else final_pnote,
                "1차결함이력": d_exist.get("1차결함이력", "") if d_exist else "[사전미제출→현장확인]",
                "관리자확정점수": adm_sc,
                "관리자확정지적문구": final_pnote,
                "감점확정여부": ded_fg,
                "개선조치내용": d_exist.get("개선조치내용", "") if d_exist else "",
                "개선완료일": d_exist.get("개선완료일", "") if d_exist else "",
                "개선사진파일ID": d_exist.get("개선사진파일ID", "") if d_exist else "",
                "개선사진URL": d_exist.get("개선사진URL", "") if d_exist else "",
                "업로드일시": now_s,
            }
            if d_exist:
                d_exist.update(doc_payload)
            else:
                doc_list.append(doc_payload)

        # 2) STEP 2 현장점검(ON_SITE) 항목 처리
        for entry in body.items:
            iid = str(entry.get("item_id") or "").strip()
            meta = item_by_id.get(iid)
            if not meta:
                continue

            skey = f"{body.visit_id}|{iid}"
            exist = next((r for r in site_list if r.get("현장키") == skey), None)

            fids = [x for x in (exist.get("근거사진파일ID목록", "").split(",") if exist else []) if x]
            urls = [x for x in (exist.get("근거사진URL목록", "").split(",") if exist else []) if x]

            for idx_p, p_obj in enumerate(entry.get("new_photos") or [], start=1):
                b64_s = str(p_obj.get("base64_data") or "")
                if not b64_s:
                    continue
                clean_b64 = b64_s.split(",", 1)[1] if "," in b64_s[:80] else b64_s
                up_p = upload_bytes_to_drive(
                    base64.b64decode(clean_b64),
                    p_obj.get("mime_type") or "image/jpeg",
                    f"[현장사진_{iid}_{idx_p}]_{p_obj.get('file_name') or 'site.jpg'}",
                    folder_id,
                )
                fids.append(up_p["file_id"])
                urls.append(up_p["direct_url"])

            memo_raw = str(entry.get("memo") or "").strip()
            formal_raw = str(entry.get("formal_note") or "").strip()
            is_na_item = bool(entry.get("is_na")) or str(entry.get("earned_score", "")).strip().upper() == "NA"
            is_rec_item = bool(entry.get("is_recommend")) or memo_raw.startswith("[점수 미반영]")

            if is_na_item:
                score_str = "NA"
                saved_memo = memo_raw or "해당없음 (평가 모수 제외)"
                saved_formal = ""
            else:
                earned_v = float(meta["weight"]) if is_rec_item else _safe_num(entry.get("earned_score"), float(meta["weight"]))
                score_str = str(earned_v)
                if is_rec_item:
                    base_m = memo_raw or formal_raw or f"{meta['title']} 관련 보완 권고"
                    saved_memo = base_m if base_m.startswith("[점수 미반영]") else f"[점수 미반영] {base_m}"
                    saved_formal = saved_memo
                    onsite_for_ai.append({"item_id": iid, "title": meta["title"], "memo": saved_memo, "is_recommend": True})
                elif earned_v < float(meta["weight"]):
                    saved_memo = memo_raw
                    saved_formal = formal_raw or memo_raw or f"{meta['title']} 현장 관리 미흡"
                    onsite_for_ai.append({"item_id": iid, "title": meta["title"], "memo": saved_formal, "is_recommend": False})
                else:
                    saved_memo = memo_raw.replace("[점수 미반영]", "").strip()
                    saved_formal = ""

            row_payload = {
                "현장키": skey,
                "방문ID": body.visit_id,
                "업체명": target["업체명"],
                "영역코드": meta["section"],
                "항목ID": iid,
                "항목명": meta["title"],
                "배점": str(meta["weight"]),
                "현장득점": score_str,
                "현장간편메모": saved_memo,
                "보고서정식지적문구": saved_formal,
                "근거사진파일ID목록": ",".join(fids),
                "근거사진URL목록": ",".join(urls),
                "개선조치내용": exist.get("개선조치내용", "") if exist else "",
                "개선완료일": exist.get("개선완료일", "") if exist else "",
                "개선사진파일ID": exist.get("개선사진파일ID", "") if exist else "",
                "개선사진URL": exist.get("개선사진URL", "") if exist else "",
                "점검일시": now_s,
            }
            if exist:
                exist.update(row_payload)
            else:
                site_list.append(row_payload)

        # 3) 인터뷰 원본 메모(raw_interview_memo)와 표지 완성 종합의견을 분리 저장하여 재마감 중복 원천 방지
        try:
            prof = json.loads(target.get("표지프로필JSON") or "{}")
        except Exception:
            prof = {}
        if body.best_practices is not None:
            prof["best_practices"] = body.best_practices.strip()
        if body.process_ccp_memo is not None:
            prof["process_ccp_memo"] = body.process_ccp_memo.strip()
        prof["raw_interview_memo"] = body.interview_memo.strip()
        target["표지프로필JSON"] = json.dumps(prof, ensure_ascii=False)

        # 4) 최종 마감(is_draft=False) 시에만 AI 문장 다듬기 및 상태 전환 수행
        if not body.is_draft:
            temp_sc = compute_visit_scorecard(target, doc_list, site_list, custom_master)
            onsite_ai_ids = {x["item_id"] for x in onsite_for_ai}
            doc_deds = [
                {"title": d["title"], "note": d["note"]}
                for d in temp_sc["deductions"]
                if d["stage"] == "PRE_DOC" and d["item_id"] not in onsite_ai_ids
            ]

            if body.run_ai_polish:
                ai_polished = polish_audit_summary_with_gemini(
                    company_name=target["업체명"],
                    supplied_items=prof.get("supplied_items", ""),
                    doc_deductions=doc_deds,
                    onsite_notes=onsite_for_ai,
                    interview_memo=prof.get("raw_interview_memo", ""),
                    best_practices=prof.get("best_practices", ""),
                    process_ccp_memo=prof.get("process_ccp_memo", ""),
                )
                p_map = ai_polished.get("polished_onsite") or {}
                for sr in site_list:
                    if sr.get("방문ID") == body.visit_id and sr.get("항목ID") in p_map:
                        polished_txt = str(p_map[sr["항목ID"]]).strip()
                        if sr.get("현장간편메모", "").startswith("[점수 미반영]") and not polished_txt.startswith("[점수 미반영]"):
                            polished_txt = f"[점수 미반영] {polished_txt}"
                        sr["보고서정식지적문구"] = polished_txt
                for dr in doc_list:
                    if dr.get("방문ID") == body.visit_id and dr.get("항목ID") in p_map:
                        polished_dtxt = str(p_map[dr["항목ID"]]).strip()
                        if dr.get("감점확정여부") == "RECOMMEND" and not polished_dtxt.startswith("[점수 미반영]"):
                            polished_dtxt = f"[점수 미반영] {polished_dtxt}"
                        dr["관리자확정지적문구"] = polished_dtxt
                        dr["보고서지적문구"] = polished_dtxt
                        docs_modified = True
                if ai_polished.get("overall_opinion"):
                    target["종합의견"] = str(ai_polished["overall_opinion"]).strip()
            elif not target.get("종합의견", "").strip() and prof.get("raw_interview_memo"):
                target["종합의견"] = prof["raw_interview_memo"]

        if docs_modified:
            save_records_to_ws(tabs["docs"], DOC_LOG_COLS, doc_list, prev_row_cnt=len(raw_docs))
        save_records_to_ws(tabs["site"], ONSITE_COLS, site_list, prev_row_cnt=len(raw_site))

        target["자동부적합여부"] = "Y" if body.auto_fail else "N"
        final_sc = compute_visit_scorecard(target, doc_list, site_list, custom_master)
        target["사전알람건수"] = str(final_sc["alert_cnt"])
        target["종합점수_퍼센트"] = str(final_sc["avg_pct"])
        target["최종등급"] = final_sc["grade"]
        if not body.is_draft:
            cur_st = target.get("진행상태", "")
            if "개선대책" not in cur_st and "개선조치" not in cur_st:
                target["진행상태"] = "현장점검완료"
        elif target.get("진행상태") in ("안내발송대기", "사전제출진행중", "사전완료(방문가능)", "사전제출완료(알람확인필요)"):
            target["진행상태"] = "현장점검진행중(임시저장)"
        target["수정일시"] = now_s
        save_records_to_ws(tabs["sched"], SCHEDULE_COLS, sched_list, prev_row_cnt=len(raw_sched))

    msg_s = (
        f"[{target['업체명']}] 현장 점검 내용이 중간 임시저장되었습니다. (현재 환산 {final_sc['avg_pct']}%)"
        if body.is_draft
        else f"[{target['업체명']}] 현장점검 마감 완료 — 종합 {final_sc['avg_pct']}% ({final_sc['grade']})"
    )
    return {
        "ok": True,
        "is_draft": body.is_draft,
        "message": msg_s,
        "scorecard": final_sc,
        "overall_opinion": target.get("종합의견", ""),
    }


@app.get("/api/admin/report/excel")
def api_admin_download_excel(visit_id: str, pw: str = "", mode: str = "audit"):
    expected = os.environ.get("ADMIN_PASSWORD", "2082").strip()
    if pw.strip() != expected:
        raise HTTPException(status_code=401, detail="비밀번호 오류")

    sh = open_visit_spreadsheet()
    tabs = ensure_all_tabs_initialized(sh)
    custom_master = load_custom_master_checklist(sh, force=False)

    sched_list = rows_to_records(api_call_with_retry(tabs["sched"].get_all_values))
    target = next((r for r in sched_list if r.get("방문ID") == visit_id), None)
    if not target:
        raise HTTPException(status_code=404, detail="방문일정을 찾을 수 없습니다.")

    doc_rows = rows_to_records(api_call_with_retry(tabs["docs"].get_all_values))
    site_rows = rows_to_records(api_call_with_retry(tabs["site"].get_all_values))
    sc = compute_visit_scorecard(target, doc_rows, site_rows, custom_master)

    rep_mode = "car" if str(mode or "").strip().lower() == "car" else "audit"
    xlsx_bytes = build_visit_report_xlsx_bytes(target, sc, report_mode=rep_mode)
    dt_short = re.sub(r"[^0-9]", "", target.get("방문예정일", ""))[2:8] or now_kst().strftime("%y%m%d")
    safe_comp = re.sub(r'[\\/:*?"<>|]+', "_", target["업체명"])
    if rep_mode == "car":
        filename_kr = f"{dt_short} (연세유업)개선대책보고서_{safe_comp}.xlsx"
    else:
        filename_kr = f"{dt_short} [연세유업]협력업체 방문 점검 보고서_{safe_comp}.xlsx"
    encoded_fn = quote(filename_kr)

    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded_fn}"},
    )


@app.get("/{full_path:path}")
def serve_spa_frontend(full_path: str):
    if full_path.startswith("api/"):
        raise HTTPException(status_code=404, detail=f"API endpoint not found: /{full_path}")
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    for cand in (
        os.path.join(base_dir, "public", "index.html"),
        os.path.join(os.getcwd(), "public", "index.html"),
    ):
        if os.path.isfile(cand):
            return FileResponse(cand, media_type="text/html")
    return HTMLResponse("<h3>public/index.html 파일을 배치해 주세요.</h3>", status_code=404)
