# ==============================================================================
# [api/checklist_config.py]
# 연세유업 협력업체 방문점검 AX 시스템 - 마스터 기준표 & AI 판독 프롬프트 엔진
# - 추후 구글 시트 [항목마스터_설정] 탭에서 수정 시 이 기본값을 오버라이드하여 동작함
# ==============================================================================
from typing import Any, Dict, List

# ------------------------------------------------------------------------------
# 1. 기존 방문점검 엑셀 보고서 표준 6대 평가 영역 및 등급 기준
# ------------------------------------------------------------------------------
AUDIT_SECTIONS: List[Dict[str, Any]] = [
    {"code": "SEC1", "sheet_name": "1. 법규관리",     "short_name": "법규관리",   "order": 1},
    {"code": "SEC2", "sheet_name": "2. HACCP",       "short_name": "HACCP",     "order": 2},
    {"code": "SEC3", "sheet_name": "3. 작업장 관리",  "short_name": "작업장 관리", "order": 3},
    {"code": "SEC4", "sheet_name": "4. 위생,방충방서", "short_name": "위생관리",   "order": 4},
    {"code": "SEC5", "sheet_name": "5. 검사관련",     "short_name": "검사관리",   "order": 5},
    {"code": "SEC6", "sheet_name": "6. 품질시스템",   "short_name": "품질시스템", "order": 6},
]

GRADE_CRITERIA_TEXT = "A : 85% 이상, B : 80~84%, C : 70~79%, D : 69점 이하"


def evaluate_audit_grade(avg_pct: float, auto_fail: bool = False) -> str:
    if auto_fail:
        return "자동부적합"
    if avg_pct >= 85.0:
        return "A"
    if avg_pct >= 80.0:
        return "B"
    if avg_pct >= 70.0:
        return "C"
    return "D"


# ------------------------------------------------------------------------------
# 2. 4대 협력업체 유형 정의 (관리자가 초기 안내 세팅 시 선택)
#   - TYPE_A : 식품 원재료 · OEM/ODM 제조 (6대 영역 전체, 설비 스위치 4종 적용)
#   - TYPE_B : 직접접촉 부자재 제조 (우유팩·리드지·필름·내캡·스트로우 등 / 2.HACCP 제외 5대 영역)
#   - TYPE_C : 비접촉 외포장 · 세제류 제조 (외박스·골판지·수축라벨·세척제 등 / 2.HACCP 제외 5대 영역)
#   - TYPE_D : 수입 · 국내 유통전문 (자체 물류창고 보유 스위치 적용 / 2.HACCP 제외 5대 영역)
# ------------------------------------------------------------------------------
PARTNER_TYPES: Dict[str, Dict[str, Any]] = {
    "TYPE_A": {
        "code": "TYPE_A",
        "label": "식품 원재료 · OEM 제조",
        "desc": "원재료(향료·당류·분말·농축액 등) 및 OEM/ODM 완제품 제조 공장",
        "active_sections": ["SEC1", "SEC2", "SEC3", "SEC4", "SEC5", "SEC6"],
        "available_switches": ["has_cold_storage", "has_water_tank", "has_cip", "has_haccp_cert"],
    },
    "TYPE_B": {
        "code": "TYPE_B",
        "label": "직접접촉 부자재 제조",
        "desc": "내용물 직접 접촉 용기·포장(카톤팩·멸균팩·리드지·내캡·필름·빨대 등)",
        "active_sections": ["SEC1", "SEC3", "SEC4", "SEC5", "SEC6"],
        "available_switches": ["has_metal_detector"],
    },
    "TYPE_C": {
        "code": "TYPE_C",
        "label": "비접촉 외포장 · 세제류 제조",
        "desc": "외박스·트레이·수축라벨·골판지 및 세척제·소독제 등 화학제품 제조",
        "active_sections": ["SEC1", "SEC3", "SEC4", "SEC5", "SEC6"],
        "available_switches": ["has_visual_inspection_lighting"],
    },
    "TYPE_D": {
        "code": "TYPE_D",
        "label": "수입 · 국내 유통업",
        "desc": "해외 원료 수입·판매업 및 국내 유통전문(보세/외주창고 또는 자체창고)",
        "active_sections": ["SEC1", "SEC3", "SEC4", "SEC5", "SEC6"],
        "available_switches": ["has_own_warehouse", "has_cold_storage", "is_importer"],
    },
}

# ------------------------------------------------------------------------------
# 3. 설비 · 운영 조건부 스위치 정의 (불필요한 억지 N/A 사유 입력을 원천 제거)
# ------------------------------------------------------------------------------
CONDITION_SWITCHES: Dict[str, Dict[str, Any]] = {
    "has_cold_storage": {
        "key": "has_cold_storage",
        "label": "냉장 · 냉동 보관창고(또는 온도관리 설비) 보유",
        "default": True,
        "off_reason": "전 품목 실온(상온) 취급 사업장으로 냉장·냉동 설비 미보유 (모수 자동 제외)",
    },
    "has_water_tank": {
        "key": "has_water_tank",
        "label": "저수조(물탱크) 보유 또는 지하수 사용",
        "default": False,
        "off_reason": "상수도 직수 사용 및 별도 저수시설 미보유 (모수 자동 제외)",
    },
    "has_cip": {
        "key": "has_cip",
        "label": "액상 배관 자동세척(CIP) 설비 운영",
        "default": True,
        "off_reason": "분말·건식 공정 또는 분해 수세척 공정으로 CIP 배관 설비 미보유 (일반 세척·청결일지로 대체)",
    },
    "has_haccp_cert": {
        "key": "has_haccp_cert",
        "label": "법정 HACCP 의무적용 또는 인증 보유",
        "default": True,
        "off_reason": "비(非)HACCP 의무 업종(향료·첨가물 등) — CCP 일지 대신 일반 제조공정 관리일지로 평가",
    },
    "has_metal_detector": {
        "key": "has_metal_detector",
        "label": "제조 라인 내 금속검출기 / 비전검출기 운영",
        "default": True,
        "off_reason": "알루미늄 증착·은박 재질 등 금속검출기 비적용 공정 (자석봉·에어세척 등 이물제어 일지로 대체)",
    },
    "has_visual_inspection_lighting": {
        "key": "has_visual_inspection_lighting",
        "label": "인쇄 · 외관 육안검수 공정 조도(Lux) 기록 운영",
        "default": True,
        "off_reason": "단순 골판지 외박스 등 별도 조도 측정 비대상 공정 (현장 조명 파손방지 육안 점검으로 대체)",
    },
    "has_own_warehouse": {
        "key": "has_own_warehouse",
        "label": "자체 물류창고 직접 운영 (외주 3PL·보세창고 직납 시 해제)",
        "default": True,
        "off_reason": "외주 보세/임대창고 보관 또는 제조사 직납 형태로 자체 창고 설비·방역 비대상",
    },
    "is_importer": {
        "key": "is_importer",
        "label": "해외 수입 원부자재 납품 (국내 제조품 단순 유통 시 해제)",
        "default": True,
        "off_reason": "국내 제조 제품 유통 업체로 수입신고필증 비대상 (국내 품목제조보고서로 대체)",
    },
}

# ------------------------------------------------------------------------------
# 4. 연세포털 결재 기안문('심사결과보고서' 표지) 사전 수집 프로필 필드
#   - 업체가 사전 서류 제출 시 직접 입력하여 심사원의 수기 타이핑을 없앰
# ------------------------------------------------------------------------------
COVER_PROFILE_FIELDS: List[Dict[str, Any]] = [
    {"key": "factory_address", "label": "공장 주소 (실제 제조·보관 소재지)", "placeholder": "예: 충북 진천군 광혜원면 진광로 1333", "required": True},
    {"key": "tel_fax",         "label": "대표 전화 / Fax",                  "placeholder": "예: 043-535-1001 / 043-535-1862", "required": False},
    {"key": "ceo_name",        "label": "대표자명 (영업신고증 일치 필수)",   "placeholder": "예: 홍길동", "required": True},
    {"key": "audit_attendees", "label": "현장 방문 시 참석 관계자 (성명/직급)", "placeholder": "예: 김현주 팀장, 안준용 차장", "required": True},
    {"key": "annual_sales",    "label": "영업현황 (최근 연 매출액)",         "placeholder": "예: 약 480억 (2025년 기준)", "required": True},
    {"key": "supplied_items",  "label": "연세유업 공급 제품명",              "placeholder": "예: 병발효유 시럽, 카톤팩 등", "required": True},
    {"key": "biz_category",    "label": "납품 형태 (원재료/OEM/ODM/부자재)", "placeholder": "예: 원재료 / OEM / 부자재", "required": True},
    {"key": "product_type",    "label": "식품(제품) 유형",                   "placeholder": "예: 기타잼, 가공유, 식품용 포장용기", "required": True},
    {"key": "employee_count",  "label": "총 종업원수 (품질 인원수 병기)",    "placeholder": "예: 82명 (품질관리 5명)", "required": True},
    {"key": "major_clients",   "label": "주요 거래처",                       "placeholder": "예: 한국야쿠르트, 동원F&B, 매일유업", "required": True},
    {"key": "manager_name",    "label": "품질 담당자 성명",                  "placeholder": "예: 김현주", "required": True},
    {"key": "manager_dept",    "label": "직책 / 부서",                       "placeholder": "예: 팀장 / 품질관리팀", "required": True},
    {"key": "manager_email",   "label": "담당자 이메일",                     "placeholder": "예: quality@company.co.kr", "required": True},
    {"key": "manager_phone",   "label": "담당자 연락처(HP)",                 "placeholder": "예: 010-1234-5678", "required": True},
    {"key": "certifications",  "label": "보유 대외인증 현황",                "placeholder": "예: HACCP, FSSC22000, ISO9001, HALAL", "required": True},
    {"key": "water_source",    "label": "제조 사용 용수",                    "placeholder": "상수도 / 지하수 / 미사용(건식)", "required": True},
]

# ------------------------------------------------------------------------------
# 5. 통합 점검 항목 마스터 (사전 서류 19개 + 현장 방문·인터뷰 12개 = 총 31개 정예)
#   - 전임자 7개사 엑셀 확인사항의 법적/수치 기준(조도 540Lux, 잔류염소/pH/탁도,
#     CIP 4대 기록, 알레르기 하부보관, 중대시민재해 반기점검, 대표자명 일치) 내재화
# ------------------------------------------------------------------------------
MASTER_CHECKLIST: List[Dict[str, Any]] = [
    # ==================== [1. 법규관리 (SEC1)] ====================
    {
        "id": "DOC_LEG_01",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 1,
        "title": "영업허가·신고증 및 사업자등록증",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "영업허가증(신고증·등록증) 및 사업자등록증 사본 제출. (신고면적 vs 공장등록면적 일치, 가설건축물 존치기간 확인)",
        "ai_criteria": "영업소 명칭·소재지·대표자 일치 여부 및 인허가 누락 여부 검증.",
        "critical_auto_fail_check": True,
    },
    {
        "id": "DOC_LEG_02",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "품목제조보고서 (연세유업 납품 대표품목)",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_D"],
        "switch_key": "is_importer",
        "reverse_switch": True,
        "always_on_types": ["TYPE_A"],
        "guide": "연세유업 납품 대표 품목 품목제조보고서 제출 (생산개시 후 7일 이내 보고·표시사항·소비기한 일치 확인).",
        "ai_criteria": "납품 품목명·소비기한 일치 및 타사/무관 품목 오제출 검증.",
    },
    {
        "id": "DOC_LEG_03",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 3,
        "title": "수입식품등 수입신고확인증(필증)",
        "weight": 20,
        "types": ["TYPE_D"],
        "switch_key": "is_importer",
        "reverse_switch": False,
        "guide": "수입 원부자재 최근 통관 수입신고확인증 사본 제출.",
        "ai_criteria": "품목명·제조국·소비기한·통관 적합 여부 검증.",
    },
    {
        "id": "DOC_LEG_04",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 4,
        "title": "식품안전 · 품질 인증서 (HACCP / FSSC22000 / ISO 등)",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "유효기간 내 HACCP·FSSC22000·ISO·유기가공 인증서 제출 (납품 품목 포함 여부 확인).",
        "ai_criteria": "2026년 기준 유효기간 경과 및 품목 범위 누락 여부 검증.",
    },
    {
        "id": "DOC_LEG_05",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 5,
        "title": "작업자 건강진단결과서 (보건증)",
        "weight": 20,
        "types": ["TYPE_A"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "작업장 출입 인원 최근 1년 이내 보건증 제출 (일반건강검진표·영수증 불가).",
        "ai_criteria": "식품위생 보건증 여부 및 1년(유예 포함 13개월) 이내 유효기간 검증.",
    },
    {
        "id": "DOC_LEG_06",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 6,
        "title": "법정 식품위생교육 수료증",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1년 이내 법정 위생교육 수료증 제출 (대표자 변경 시 수료증 대표자명 일치 필수).",
        "ai_criteria": "2025~2026년 이수 여부, 영업종류 적합성, 대표자명 일치 여부 검증.",
    },
    {
        "id": "DOC_LEG_07",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 7,
        "title": "원료수불부 및 생산·출고 거래이력 (LOT 추적)",
        "weight": 10,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1개월 내 원료수불부 또는 LOT/소비기한별 출고 이력 제출.",
        "ai_criteria": "최신성(2026년) 및 LOT/수량 추적 기록 포함 여부 검증.",
    },
    {
        "id": "SITE_LEG_08",
        "section": "SEC1",
        "stage": "ON_SITE",
        "no": 8,
        "title": "[현장/인터뷰] 행정처분·식중독균 이력, 허가면적 일치 및 중대시민재해 반기점검",
        "weight": 10,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1년 행정처분·회수 이력, 공장 허가면적·시설배치 일치, 중대시민재해(식품위생) 반기 1회 점검 여부 확인.",
        "ai_criteria": "",
    },

    # ==================== [2. HACCP 관리 (SEC2 - 식품 전용)] ====================
    {
        "id": "DOC_HAC_01",
        "section": "SEC2",
        "stage": "PRE_DOC",
        "no": 1,
        "title": "공정별 CCP 모니터링 일지 (또는 주요 제조공정 관리일지)",
        "weight": 40,
        "types": ["TYPE_A"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1개월 CCP/공정일지 제출 (한계기준 상·하한치, 주기별 기록, 작성자·승인자 결재 포함).",
        "ai_criteria": "한계기준 명시, 기록 누락, 결재 서명, 최신성 검증.",
    },
    {
        "id": "DOC_HAC_02",
        "section": "SEC2",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "HACCP 유효성 검증 결과서 (연간 검증 자료)",
        "weight": 20,
        "types": ["TYPE_A"],
        "switch_key": "has_haccp_cert",
        "reverse_switch": False,
        "guide": "최근 1년 내 CCP·HACCP 연간 유효성 검증 보고서 제출.",
        "ai_criteria": "검증일자·적합판정·결재 서명 확인.",
    },
    {
        "id": "SITE_HAC_03",
        "section": "SEC2",
        "stage": "ON_SITE",
        "no": 3,
        "title": "[현장/인터뷰] 공정흐름도 일치, CCP 설비 세팅값 및 이탈조치 숙지",
        "weight": 40,
        "types": ["TYPE_A"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "CCP 판넬 실측값·기록 대조, 금속검출 시편 리젝터 작동, 이탈 시 조치절차 인터뷰.",
        "ai_criteria": "",
    },

    # ==================== [3. 작업장 관리 (SEC3)] ====================
    {
        "id": "DOC_WRK_01",
        "section": "SEC3",
        "stage": "PRE_DOC",
        "no": 1,
        "title": "작업장 구획 평면도 (청결/일반구역 및 동선 표시)",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "청결·일반구역 및 물류/작업자 동선이 표시된 평면도 제출.",
        "ai_criteria": "공실 명칭 및 구역 구분 식별 가능 여부 확인.",
    },
    {
        "id": "DOC_WRK_02",
        "section": "SEC3",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "작업장 조도(조명) 점검 일지",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "has_visual_inspection_lighting",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B"],
        "guide": "조도 측정 일지 제출 (검사·계량구역 540Lux 권장, 일반 220Lux, 보관 110Lux 및 조명 비산방지 확인).",
        "ai_criteria": "조도 실측치·조명 점검일·결재 서명 확인.",
    },
    {
        "id": "DOC_WRK_03",
        "section": "SEC3",
        "stage": "PRE_DOC",
        "no": 3,
        "title": "작업장 공중낙하세균(청정도) · 공조 관리 성적서",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B"],
        "switch_key": "has_haccp_cert",
        "reverse_switch": False,
        "always_on_types": ["TYPE_B"],
        "guide": "낙하세균 성적서 제출 (TYPE_B는 용기미생물 성적서 또는 공조필터 교체표 인정).",
        "ai_criteria": "적합 판정·최신성·결재 서명 확인 (대기배출가스 기록부 오제출 알람).",
    },
    {
        "id": "DOC_WRK_04",
        "section": "SEC3",
        "stage": "PRE_DOC",
        "no": 4,
        "title": "이물제어 설비(자석·거름망·금속검출·에어세척) 점검 기록",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "금속검출·자석봉·여과망·에어세척 점검 일지 제출.",
        "ai_criteria": "주기 준수·이상 유무·결재 서명 확인.",
    },
    {
        "id": "SITE_WRK_05",
        "section": "SEC3",
        "stage": "ON_SITE",
        "no": 5,
        "title": "[현장촬영] 건물 내벽·바닥·배수로·공조/에어컨·밀폐 및 이격(10~15cm)",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "바닥·배수로·천장·에어컨/노즐 곰팡이, 출입문 밀폐, 5mm 틈새, 벽면 이격(10~15cm) 확인.",
        "ai_criteria": "",
    },
    {
        "id": "SITE_WRK_06",
        "section": "SEC3",
        "stage": "ON_SITE",
        "no": 6,
        "title": "[현장촬영] 공정 이물위험·여과망 상태·불용/테스트자재·분말 국소배기",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "여과망 파손, 반입 금지 도구, 부적합품·테스트 불용 샘플 덮개/식별, 분말 계량·투입 집진/배기 관리 확인.",
        "ai_criteria": "",
    },

    # ==================== [4. 위생, 방충방서 (SEC4)] ====================
    {
        "id": "DOC_HYG_01",
        "section": "SEC4",
        "stage": "PRE_DOC",
        "no": 1,
        "title": "일일 위생점검표 (작업장 청결 및 작업자 개인위생)",
        "weight": 25,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1개월 작업장·출입·위생복장 일일 점검표 제출.",
        "ai_criteria": "최근성·적부 표시·결재 서명 확인.",
    },
    {
        "id": "DOC_HYG_02",
        "section": "SEC4",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "사내 정기 위생교육 실시 일지 (참석자 서명 포함)",
        "weight": 25,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "자체 교육일지 제출 (위생 월1회·HACCP 분기1회·알레르기 연1회 주기, 야간/교대 2차 구분 및 결재 포함).",
        "ai_criteria": "일시·내용·참석자 서명·부서장/팀장 결재 누락 여부 검증.",
    },
    {
        "id": "DOC_HYG_03",
        "section": "SEC4",
        "stage": "PRE_DOC",
        "no": 3,
        "title": "방충 · 방서 소독증명서 및 모니터링 리포트",
        "weight": 25,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "최근 3개월 방역 소독증명서 또는 해충 모니터링 리포트 제출.",
        "ai_criteria": "소독일·구역/포획 현황·서명 확인.",
    },
    {
        "id": "SITE_HYG_04",
        "section": "SEC4",
        "stage": "ON_SITE",
        "no": 4,
        "title": "[현장촬영] 위생전실·탈의실 구분보관 및 포충등·쥐트랩 이동경로",
        "weight": 25,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "신발장·탈의실 개인물품 혼용, 손세척/소독 설비, 출입 건강설문, 포충등 가동 및 쥐트랩 양옆 개방 확인.",
        "ai_criteria": "",
    },

    # ==================== [5. 검사관련 (SEC5)] ====================
    {
        "id": "DOC_INS_01",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 1,
        "title": "자가품질검사 성적서 (또는 기구·용기포장 공인시험성적서)",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "납품 대표 품목 자가품질검사 또는 용기포장·COA 공인성적서 제출.",
        "ai_criteria": "품목 일치·주기/최신성·전 항목 적합 판정 검증.",
    },
    {
        "id": "DOC_INS_02",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "완제품 출하 검사일지 (Lot별 자체 품질검사 기록)",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1개월 LOT별 출하 검사일지 제출.",
        "ai_criteria": "최근성·실측치·적합 판정·최종 결재 서명 확인.",
    },
    {
        "id": "DOC_INS_03",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 3,
        "title": "원부재료 입고검사 일지 및 원료 성적서(COA / 원산지 등)",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "대표 원부재료 입고검수 일지 및 COA/원산지증명서 제출.",
        "ai_criteria": "검수 기록 및 성적서 구비·최신성 확인.",
    },
    {
        "id": "DOC_INS_04",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 4,
        "title": "계측기기 검교정 성적서 및 검교정 관리 리스트",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "온도계·저울·압력계 검교정 성적서 및 리스트 제출 (교정필증 일자 일치 확인).",
        "ai_criteria": "유효기간·교정범위·리스트 일자 일치 여부 검증.",
    },
    {
        "id": "DOC_INS_05",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 5,
        "title": "CIP 세척·소독 관리일지 (농도·온도·잔류세제 검증)",
        "weight": 15,
        "types": ["TYPE_A"],
        "switch_key": "has_cip",
        "reverse_switch": False,
        "guide": "CIP 관리일지 제출 (시간·세척온도·세제농도·잔류세제 pH 4대 기록 필수).",
        "ai_criteria": "4대 필수 기록 누락 여부 정밀 대조.",
    },
    {
        "id": "DOC_INS_06",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 6,
        "title": "용수 수질검사 성적서 및 저수조 청소필증",
        "weight": 10,
        "types": ["TYPE_A"],
        "switch_key": "has_water_tank",
        "reverse_switch": False,
        "guide": "지하수 수질성적서(음료 6개월/일반 1년) 및 저수조 반기 청소필증(잔류염소 0.1~4.0mg/L, pH 5.8~8.5, 탁도 0.5NTU 이하).",
        "ai_criteria": "채수일·기준 충족·폐수기록부 오제출 여부 검증.",
    },
    {
        "id": "SITE_INS_07",
        "section": "SEC5",
        "stage": "ON_SITE",
        "no": 7,
        "title": "[현장촬영] 교정필증 부착·보존샘플 및 기록 진위(허위기재/수정테이프/배양시간)",
        "weight": 10,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "현장 교정필증, 소비기한 보존샘플, 일지 수정테이프·사전작성 여부, 건조필름 24±2시간 판독 준수 확인.",
        "ai_criteria": "",
    },

    # ==================== [6. 품질시스템 (SEC6)] ====================
    {
        "id": "DOC_QMS_01",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 1,
        "title": "원부자재 · 완제품 보관관리 기준서 (선입선출 · 이격 기준)",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "보관조건·선입선출·이격·부적합품 구분 절차가 명시된 기준서 제출.",
        "ai_criteria": "승인본 여부 및 보관 기준 포함 확인.",
    },
    {
        "id": "DOC_QMS_02",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "냉장 · 냉동 창고(및 운송차량) 온도 모니터링 일지",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_D"],
        "switch_key": "has_cold_storage",
        "reverse_switch": False,
        "guide": "최근 1개월 냉장·냉동 창고/차량 온도 기록지 제출.",
        "ai_criteria": "기준 이탈 여부 및 실기록 존재 확인.",
    },
    {
        "id": "DOC_QMS_03",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 3,
        "title": "현장 화학물질(세척·소독·윤활제) MSDS 및 관리자료",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "세척·소독·윤활제 MSDS 또는 관리대장·비치 사진 제출.",
        "ai_criteria": "MSDS/관리대장 적정성 확인.",
    },
    {
        "id": "DOC_QMS_04",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 4,
        "title": "클레임 · 부적합품 처리 기준 및 모의회수(추적성) 기록",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "클레임·부적합 기준서 또는 회수매뉴얼(2025.03 개정) 반영 모의회수 기록 제출.",
        "ai_criteria": "절차서·대책보고서·모의회수 기록 중 1종 이상 확인.",
    },
    {
        "id": "DOC_QMS_05",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 5,
        "title": "하위 협력업체(원료·자재 공급사) 평가 · 점검 기록",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "공급사 선정·평가 기준서 또는 연간 점검 계획/평가표 제출.",
        "ai_criteria": "관리 규정 또는 평가 기록 확인.",
    },
    {
        "id": "SITE_QMS_06",
        "section": "SEC6",
        "stage": "ON_SITE",
        "no": 6,
        "title": "[현장촬영/인터뷰] 알레르기 하부보관·화학제 시건·개봉원료 기한 및 공급망 이슈",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "알레르기 원료/도구 하부 구분, 화학제 시건, 재냉동·개봉원료 기한, 원료사/설비 변경 인터뷰.",
        "ai_criteria": "",
    },
]


# ------------------------------------------------------------------------------
# 6. 업체 유형 + 설비 스위치 상태에 따른 활성 점검 항목 자동 필터링 함수
# ------------------------------------------------------------------------------
def get_active_checklist_for_partner(
    partner_type: str,
    switch_states: Dict[str, bool],
    excluded_item_ids: List[str] = None,
    custom_master: List[Dict[str, Any]] = None,
) -> List[Dict[str, Any]]:
    p_type = partner_type if partner_type in PARTNER_TYPES else "TYPE_A"
    p_meta = PARTNER_TYPES[p_type]
    active_secs = set(p_meta["active_sections"])
    manual_excl = set(excluded_item_ids or [])
    src_list = custom_master if custom_master is not None else MASTER_CHECKLIST

    filtered: List[Dict[str, Any]] = []
    for item in src_list:
        if item["id"] in manual_excl:
            continue
        if item["section"] not in active_secs:
            continue
        if p_type not in item.get("types", []):
            continue

        always_on = p_type in item.get("always_on_types", [])
        sw_key = item.get("switch_key", "")
        if sw_key and not always_on:
            default_sw = CONDITION_SWITCHES.get(sw_key, {}).get("default", True)
            sw_val = bool(switch_states.get(sw_key, default_sw))
            is_rev = bool(item.get("reverse_switch", False))
            if (not is_rev and not sw_val) or (is_rev and sw_val):
                continue

        filtered.append(dict(item))
    return filtered


# ------------------------------------------------------------------------------
# 7. 방문점검 사전 서류 전용 Gemini Vision 정밀 검증 프롬프트 빌더
# ------------------------------------------------------------------------------
def build_preaudit_ai_prompt(
    company_name: str,
    partner_type_label: str,
    supplied_items: str,
    ceo_name: str,
    visit_date: str,
    item_obj: Dict[str, Any],
) -> str:
    max_w = int(item_obj.get("weight", 10))
    half_w = int(round(max_w * 0.5))

    return f"""당신은 연세유업 아산공장 식품안전팀의 방문점검 사전 서류 정밀 검증 AI 심사원입니다.
제출된 파일(문서/이미지/PDF)을 팩트 기반으로 면밀히 스캔하여 엄격하게 판독하십시오.
추정이나 막연한 호의적 해석을 금지하며, 문서에서 실제로 확인되는 날짜·품목명·서명·수치만 인정합니다.

[점검 기준 시점 및 대상 업체 정보]
- 현재 기준 연도: 2026년 (예정 방문일: {visit_date or '2026년 하반기'})
- 협력업체명: {company_name} ({partner_type_label})
- 대표자명: {ceo_name or '미입력'}
- 연세유업 납품 품목: {supplied_items or '미입력'}

[현재 검증 항목]
- 소속 영역: {item_obj.get('section')} / 항목명: {item_obj.get('title')} (배점: {max_w}점)
- 업체 제출 안내 기준: {item_obj.get('guide')}
- 핵심 팩트 체크포인트: {item_obj.get('ai_criteria')}

[결함 분류 규칙]
1. 정상 적합 (PASS -> {max_w}점): 유효기간 내 최신 서류이며 필수 요건·결재 충족.
2. 일부 미흡 (WARN_PARTIAL -> {half_w}점): 결재 누락, 기준 일부 미기재, 대표자 변경 미반영 등 보완 필요.
3. 기한경과/구버전 (ALERT_EXPIRED -> 0점): 유효기간 만료 또는 과거 연도 자료.
4. 서류불일치 (ALERT_MISMATCH -> 0점): 요구 서류와 무관한 파일/타 품목/깨진 파일.

반드시 순수 JSON으로만 응답하십시오:
{{
  "status_code": "PASS 또는 WARN_PARTIAL 또는 ALERT_EXPIRED 또는 ALERT_MISMATCH",
  "alert_badge": "적합 또는 결재·기준누락 또는 기한경과(구버전) 또는 서류불일치",
  "earned_score": {max_w} 또는 {half_w} 또는 0,
  "max_score": {max_w},
  "detected_doc_date": "확인된 날짜 또는 '미확인'",
  "summary_reason": "1~2문장 팩트 판독 사유",
  "audit_deduction_note": "감점 시 보고서 개선요청 개조식 문구 (PASS면 빈 문자열)"
}}"""

