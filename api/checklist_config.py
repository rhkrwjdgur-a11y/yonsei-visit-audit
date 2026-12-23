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
# 5. 통합 점검 항목 마스터 (사전 서류 AX 항목 + 현장 방문·인터뷰 전용 항목)
#   - stage: "PRE_DOC" (업체 사전 업로드 + AI 정밀 채점)
#   - stage: "ON_SITE" (심사원 현장 사진 촬영 + 한 줄 메모/인터뷰)
#   - 각 영역(SEC1~SEC6) 내에서 활성화된 항목들의 배점 합계를 100%로 자동 환산하여 기존 보고서 수식과 일치시킴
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
        "guide": "영업허가증(신고증·등록증) 및 사업자등록증 사본을 함께 제출해 주십시오. (비접촉 외포장 등 영업신고 비대상 제조업은 공장등록증 + 사업자등록증 제출)",
        "ai_criteria": "영업소 명칭, 소재지, 대표자 성명이 일치하는지 확인. 사업자등록증만 내고 인허가증(영업신고증/공장등록증)이 누락되었으면 일부 미흡 지적.",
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
        "reverse_switch": True,  # TYPE_D의 경우 국내 유통(is_importer=False)일 때만 활성화, TYPE_A는 상시 활성화
        "always_on_types": ["TYPE_A"],
        "guide": "연세유업에 납품하시는 대표 품목(1종 이상)의 품목제조보고서 사본을 제출해 주십시오. (제품명, 원재료명 및 배합비율, 소비기한 확인용)",
        "ai_criteria": "납품 예정 품목명과 품목제조보고서 상의 제품명·소비기한 일치 여부 확인. 전혀 다른 타사 품목 보고서를 제출하면 서류불일치 판정.",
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
        "guide": "연세유업에 납품하시는 수입 원부자재의 최근 통관 수입신고확인증(수입신고필증) 사본 1부를 제출해 주십시오.",
        "ai_criteria": "수입신고확인증 내 품목명, 제조국, 소비기한(유통기한) 및 통관 적합 여부 확인.",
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
        "guide": "보유하고 계신 유효기간 내의 HACCP, FSSC22000, ISO9001/14001, 유기가공 등 인증서 사본을 제출해 주십시오.",
        "ai_criteria": "2026년 현재일 기준으로 인증서 유효기간이 만료되지 않았는지, 인증 유형·품목 범위가 납품 품목을 포함하는지 엄격 확인. 유효기간 경과 시 기한경과 부적합 알람.",
    },
    {
        "id": "DOC_LEG_05",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 5,
        "title": "작업자 건강진단결과서 (보건증)",
        "weight": 20,
        "types": ["TYPE_A"],  # 데이터 검증 반영: 부자재(TYPE_B/C)·유통(TYPE_D) 보건증 요구 폐지!
        "switch_key": "",
        "reverse_switch": False,
        "guide": "작업장 출입 근로자(대표 샘플 2~3명 또는 관리대장+개별 보건증)의 최근 1년 이내 발급된 건강진단결과서(보건증) 사본을 제출해 주십시오. (일반 직장인 건강검진표나 영수증은 인정되지 않습니다.)",
        "ai_criteria": "반드시 식품위생 분야 '건강진단결과서(보건증)'여야 하며, 검진일로부터 1년(유예 1개월 포함 13개월) 이내인지 날짜를 계산해 검증. 일반건강검진표·품의서·영수증 제출 시 서류불일치 감점, 1년 초과 시 기한경과 감점.",
    },
    {
        "id": "DOC_LEG_06",
        "section": "SEC1",
        "stage": "PRE_DOC",
        "no": 6,
        "title": "법정 식품위생교육 수료증",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_D"],  # 직접접촉 용기포장업(TYPE_B)은 살리고 외박스·세제(TYPE_C)는 제외
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1년 이내 이수한 해당 영업종류(식품제조가공업, 용기·포장지제조업, 수입식품등 수입판매업 등)의 법정 위생교육 수료증 사본을 제출해 주십시오.",
        "ai_criteria": "1) 수료증 연도가 최근 1년 이내(2025~2026년)인지, 2) 영업신고증 상의 대표자명/업종과 수료증 기재 내역이 일치하는지 확인(대표자 변경 미반영 주의). 산업안전보건교육 등 무관한 수료증 제출 시 서류불일치 판정.",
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
        "guide": "최근 1개월 이내의 원재료 입고·사용·재고 내역(원료수불부) 또는 Lot/소비기한별 출고 수불 관리 대장(ERP 캡처·엑셀 모두 가능)을 제출해 주십시오.",
        "ai_criteria": "최근(2026년 내) 날짜의 입출고 일자, 품목명, 수량 또는 LOT/소비기한 추적 기록이 포함되어 있는지 확인. 수년 전 과거 자료 제출 시 구버전 알람.",
    },
    {
        "id": "SITE_LEG_08",
        "section": "SEC1",
        "stage": "ON_SITE",
        "no": 8,
        "title": "[현장/인터뷰] 최근 1년 행정처분 · 식중독균 검출 이력 및 공장 허가면적 일치 확인",
        "weight": 10,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "최근 1년간 행정처분·회수 이력 유무 인터뷰 및 인허가 시설배치도와 실제 현장 구획 일치 확인 (식중독균 검출 등 중대 법적 위반 시 자동부적합 체크)",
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
        "guide": "최근 1개월 내 작성된 핵심 공정(살균·금속검출·여과 등) CCP 모니터링 일지를 제출해 주십시오. (비HACCP 업종은 배합·가열·여과 등 핵심 제조공정 일지 제출)",
        "ai_criteria": "1) 일지 양식 내 한계기준(상·하한치) 명시 여부, 2) 생산 시작·중간·종료 주기별 누락 없는 기록 여부, 3) 작성자 및 최종 승인자(결재란) 서명 완비 여부, 4) 최근 1개월 이내 작성본인지 정밀 검증.",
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
        "guide": "최근 1년 이내 실시한 CCP 및 HACCP 시스템 연간 유효성 검증 보고서(또는 한계기준 유효성 평가 자료)를 제출해 주십시오.",
        "ai_criteria": "연간 유효성 검증 실시 일자(최근 1년 내), 검증 항목 및 적합 판정, 결재 서명 유무 확인.",
    },
    {
        "id": "SITE_HAC_03",
        "section": "SEC2",
        "stage": "ON_SITE",
        "no": 3,
        "title": "[현장/인터뷰] 현장 공정흐름도 일치성 & CCP 설비 판넬 실제 세팅값 · 작업자 이탈조치 숙지",
        "weight": 40,
        "types": ["TYPE_A"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "① 사전 제출된 CCP 일지 기록 시간/온도와 현장 설비 판넬 실제 설정값 대조, ② 금속검출기 시편(Test Piece) 리젝터 정상 작동 테스트, ③ 현장 담당자 한계기준 이탈 시 조치절차 인터뷰",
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
        "guide": "교차오염 방지를 위해 청결구역(준청결)과 일반구역이 구분 표시된 작업장 평면도 또는 설비 배치도를 제출해 주십시오.",
        "ai_criteria": "작업장 도면 내 공실 명칭 및 구역 구분(청결/일반 또는 작업 구획)이 식별 가능한지 확인.",
    },
    {
        "id": "DOC_WRK_02",
        "section": "SEC3",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "작업장 조도(조명) 점검 일지",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],  # 사용자 피드백 반영: 부자재 조도 검수 유지!
        "switch_key": "has_visual_inspection_lighting",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B"],  # 식품·직접부자재는 상시 필수, 외박스(TYPE_C)만 스위치 연동
        "guide": "최근 실시한 작업실·검수구역 조도(Lux) 측정 일지 또는 조명·비산방지 커버 정기 점검표를 제출해 주십시오.",
        "ai_criteria": "각 작업 구역별 조도(Lux) 실측치(검사구역 540Lux 권장 등) 또는 조명 파손·비산방지 점검 기록과 최근 점검일자·결재 서명 확인.",
    },
    {
        "id": "DOC_WRK_03",
        "section": "SEC3",
        "stage": "PRE_DOC",
        "no": 3,
        "title": "작업장 공중낙하세균(청정도) · 공조 관리 성적서",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B"],  # 직접접촉 포장재(TYPE_B)는 용기미생물·공조점검까지 폭넓게 인정
        "switch_key": "has_haccp_cert",
        "reverse_switch": False,
        "always_on_types": ["TYPE_B"],
        "guide": "최근 실시한 작업장 공중낙하세균 검사 일지(성적서)를 제출해 주십시오. (직접접촉 포장재 제조사는 작업실 낙하균 성적서, 용기 내면 미생물 성적서, 공조필터 교체점검표 중 1종 제출 가능)",
        "ai_criteria": "낙하세균 측정 결과(적합 판정) 또는 포장용기 미생물/공조 청정도 관리 기록의 최신성(최근 1년 내) 및 승인 서명 확인. 대기오염 배출가스 측정부와 혼동 제출 시 서류불일치 판정.",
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
        "guide": "공정 중 이물 제어를 위한 금속검출기, 자석봉(가우스 측정), 여과망/체, 에어세척장치, 끈끈이매트 등 이물관리 설비의 최근 점검 일지를 제출해 주십시오.",
        "ai_criteria": "이물제어 장치 점검 주기 준수 여부(생산 중 주기적 점검 누락 여부), 이상 유무 판정 및 결재 서명 확인.",
    },
    {
        "id": "SITE_WRK_05",
        "section": "SEC3",
        "stage": "ON_SITE",
        "no": 5,
        "title": "[현장촬영] 작업장 건물 내벽·바닥·배수로·에어컨/공조기 청결 및 밀폐 상태",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "바닥 파손/물고임, 배수로 퇴적물, 천장 응축수, 에어컨·선풍기·노즐 곰팡이, 외부 연결 스피드도어/에어커튼 밀폐 및 벽면 이격(10~15cm) 보관 상태 육안 점검",
        "ai_criteria": "",
    },
    {
        "id": "SITE_WRK_06",
        "section": "SEC3",
        "stage": "ON_SITE",
        "no": 6,
        "title": "[현장촬영] 공정 중 이물 혼입 위험 (여과망 파손·부적절 도구·불용자재 방치)",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "배합/충진 라인 노출부 보호커버, 여과망 철사 벌어짐, 목재/철수세미/일반 커터칼 반입 여부, 부적합품·테스트 불용 샘플 식별·밀봉 상태 확인",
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
        "guide": "최근 1개월 내 작성된 작업장 환경 위생점검일지 또는 작업자 출입·위생복장 일일 점검표를 제출해 주십시오.",
        "ai_criteria": "최근 1개월 이내 점검 일자, 위생 점검 항목별 적부 표시 및 담당자·승인자 결재 서명 유무 확인.",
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
        "guide": "현장 작업자를 대상으로 자체 실시한 최근 정기 위생·품질 교육일지(교육일자, 교육내용, 참석자 자필 서명부 포함)를 제출해 주십시오.",
        "ai_criteria": "단순 연간 계획서나 외부 수료증이 아닌 '사내 자체 교육 실시 기록(일시·내용·참석자 서명·부서장 결재)'이 모두 포함되어 있는지 확인. 결재란 미서명 또는 서명부 누락 시 일부 미흡 알람.",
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
        "guide": "전문 방역업체 정기 소독증명서(또는 모니터링 결과 보고서)와 자체 방충·방서 점검일지 중 최근 자료를 제출해 주십시오.",
        "ai_criteria": "최근 3개월 이내 실시된 소독일자, 방역 구역/포획 현황 및 확인 서명 유무 검증.",
    },
    {
        "id": "SITE_HYG_04",
        "section": "SEC4",
        "stage": "ON_SITE",
        "no": 4,
        "title": "[현장촬영] 위생전실 · 탈의실 구분보관 및 현장 방충설비(포충등·쥐트랩) 작동 상태",
        "weight": 25,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "① 위생전실 신발장/탈의실 내 일상복·개인물품(로션·차키·음료)과 위생복 혼용 보관 여부, ② 손세척·소독 설비 및 외부인 출입 건강설문 기록, ③ 포충등 전원 가동·해충 과다 포집 방치 및 쥐트랩 양옆 이동경로 확보 상태 확인",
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
        "guide": "연세유업에 납품하시는 대표 품목의 가장 최근 법정 자가품질검사 성적서(부자재는 기구·용기포장 유해물질 시험성적서, 수입·유통 및 세제류는 제품 공인성적서/COA)를 제출해 주십시오.",
        "ai_criteria": "1) 성적서 품목명이 당사 납품 품목(또는 동일 식품유형/재질)과 일치하는지, 2) 검사일자가 법정 주기 및 최근 1년 이내인지, 3) 전 항목 '적합' 판정인지 확인. 타 품목 성적서나 수년 전 성적서 제출 시 즉시 알람.",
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
        "guide": "최근 1개월 내 자체 실시한 완제품 Lot별 출하(규격·관능·미생물·외관·치수 등) 검사일지를 제출해 주십시오.",
        "ai_criteria": "최근 1개월 내 검사일자, 검사항목별 실측치, 최종 적합 판정 및 최종 결재권자 승인 서명 누락 여부를 엄격 확인.",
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
        "guide": "대표 투입 원부재료(또는 입고 상품)의 ① 입고검수 일지 및 ② 공급사로부터 수취한 시험성적서(COA) 또는 원산지증명서 사본을 제출해 주십시오. (대표 1품목 기준 제출 시 인정)",
        "ai_criteria": "입고 시점의 검수 기록과 원부재료 COA(또는 원산지/규격 성적서)가 최소 1종 이상 최근 자료로 구비되어 있는지 확인.",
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
        "guide": "현장 및 실험실 계측기(온도계, 저울, 압력계 등)의 최신 검교정 성적서(차기 교정일 확인) 또는 연간 검교정 이력 리스트를 제출해 주십시오.",
        "ai_criteria": "교정 유효기간(통상 1년) 경과 여부, 사용 온도 범위에 맞는 교정 범위 설정 여부, 리스트와 성적서 일자 일치성 확인.",
    },
    {
        "id": "DOC_INS_05",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 5,
        "title": "CIP 세척·소독 관리일지 (농도·온도·잔류세제 검증)",
        "weight": 15,
        "types": ["TYPE_A"],  # 데이터 검증 반영: 부자재·세제·유통 CIP 완전 제외
        "switch_key": "has_cip",
        "reverse_switch": False,
        "guide": "최근 작성된 CIP 세척 관리일지(세척 시간, 세척수 온도, 세제 농도/전도도, 잔류세제 pH 검증 기록 포함)를 제출해 주십시오.",
        "ai_criteria": "CIP 일지 내에 ① 세척 온도, ② 세제 농도(또는 전도도), ③ 헹굼 후 잔류세제 확인 기록이 누락 없이 모두 기재되어 있는지 정밀 대조.",
    },
    {
        "id": "DOC_INS_06",
        "section": "SEC5",
        "stage": "PRE_DOC",
        "no": 6,
        "title": "용수 수질검사 성적서 및 저수조 청소필증",
        "weight": 10,
        "types": ["TYPE_A"],  # 데이터 검증 반영: 부자재·유통 수질/저수조 기본 제외, 식품 제조사 중 지하수/저수조 보유 시 활성화
        "switch_key": "has_water_tank",
        "reverse_switch": False,
        "guide": "지하수 사용 시 최근 수질검사 성적서(음료류 6개월, 일반 1년 이내), 저수조 보유 시 반기 1회 저수조 청소·소독필증(잔류염소·pH·탁도 점검 포함)을 제출해 주십시오.",
        "ai_criteria": "채수일자 명시 및 유효기간(6개월/1년) 준수 여부 확인. 폐수·오수 방류수 측정기록부를 잘못 제출한 경우 즉시 서류불일치 부적합 알람.",
    },
    {
        "id": "SITE_INS_07",
        "section": "SEC5",
        "stage": "ON_SITE",
        "no": 7,
        "title": "[현장촬영] 현장 계측기 교정필증 부착 · 보존샘플 관리 및 기록 진위(사전 허위기재/수정테이프) 확인",
        "weight": 10,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "has_own_warehouse",
        "reverse_switch": False,
        "always_on_types": ["TYPE_A", "TYPE_B", "TYPE_C"],
        "guide": "① 현장 온도계·저울 검교정 필증 업데이트 부착 상태, ② 소비기한 보존샘플실 관리, ③ 현장 작업일지 수정테이프 사용이나 작업 전 미리 적어둔 허위 기록·pH 페이퍼 재사용 여부 점검",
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
        "guide": "원부자재 및 완제품의 적정 보관조건, 선입선출, 벽면·바닥 이격, 부적합품 구분 보관 절차가 명시된 보관관리 기준서(또는 입고·보관 매뉴얼)를 제출해 주십시오.",
        "ai_criteria": "보관관리 기준서(절차서) 문서의 존재 및 승인본 여부 확인.",
    },
    {
        "id": "DOC_QMS_02",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 2,
        "title": "냉장 · 냉동 창고(및 운송차량) 온도 모니터링 일지",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_D"],  # 데이터 검증 반영: 상온 전용인 부자재·세제(TYPE_B/C) 완전 제외, 식품·유통도 스위치 연동
        "switch_key": "has_cold_storage",
        "reverse_switch": False,
        "guide": "최근 1개월 내 냉장·냉동 보관창고의 일일 온도 점검 일지(일 2회 이상) 또는 냉장·냉동 배송차량 타코메타 기록지를 제출해 주십시오.",
        "ai_criteria": "보관 온도 관리기준 명시 여부, 최근 1개월 내 실제 온도 기록치의 기준 이탈 여부 확인. 단순 기준서만 내고 실제 온도 기록지가 없으면 일부 미흡 판정.",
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
        "guide": "작업장 및 설비에 사용하는 세척제, 살균소독제, 식품등급 윤활제(H1) 등의 물질안전보건자료(MSDS) 또는 화학물질 관리대장·현장 비치 사진을 제출해 주십시오.",
        "ai_criteria": "사용 화학물질의 MSDS 문서 또는 화학물질 수불·비치 증빙 사진 적정성 확인.",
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
        "guide": "고객 클레임·부적합품 발생 시 처리 기준서(또는 실제 원인분석·개선 대장)나 연간 모의회수 훈련 기록 중 1종 이상을 제출해 주십시오.",
        "ai_criteria": "클레임/부적합 처리 절차서, 실제 클레임 대책 보고서, 또는 모의회수 훈련 기록 중 1개 이상 확인 시 적합 인정.",
    },
    {
        "id": "DOC_QMS_05",
        "section": "SEC6",
        "stage": "PRE_DOC",
        "no": 5,
        "title": "하위 협력업체(원료·자재 공급사) 평가 · 점검 기록",
        "weight": 15,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C"],  # 데이터 검증 반영: 유통 무역상(TYPE_D) 미보유율 73.7% 항목 제외
        "switch_key": "",
        "reverse_switch": False,
        "guide": "귀사에 원료·자재를 공급하는 협력업체를 선정·평가하는 기준서 또는 연간 협력사 점검 계획/평가표를 제출해 주십시오.",
        "ai_criteria": "협력업체 관리 규정(기준서) 또는 실제 공급사 평가표/점검 기록 존재 여부 확인.",
    },
    {
        "id": "SITE_QMS_06",
        "section": "SEC6",
        "stage": "ON_SITE",
        "no": 6,
        "title": "[현장촬영/인터뷰] 알레르기 구분보관 · 화학제 시건 · 냉장실 실측온도 및 원료/공급망 변동 인터뷰",
        "weight": 20,
        "types": ["TYPE_A", "TYPE_B", "TYPE_C", "TYPE_D"],
        "switch_key": "",
        "reverse_switch": False,
        "guide": "① 알레르기 유발 원료 하부 구분보관 및 전용 계량도구(스쿱) 분리 상태, ② 유해 화학제 별도 시건 보관, ③ 냉장/냉동창고 현장 실제 온도계 일치 확인, ④ 주요 원료사 변경·신규 설비·이슈사항 담당자 심층 인터뷰",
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
#   - 서류 불일치 / 유효기간 경과(구버전) / 결재·기준 누락을 명확히 구분해 알람 태그 생성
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
제출된 모든 파일(문서/이미지/PDF)을 팩트 기반으로 면밀히 스캔하여 아래 기준에 따라 엄격하게 판독하십시오.
추정이나 막연한 호의적 해석을 금지하며, 문서에서 실제로 눈으로 확인되는 날짜·품목명·서명·수치만 인정합니다.

[점검 기준 시점 및 대상 업체 정보]
- 현재 기준 연도: 2026년 (예정 방문일: {visit_date or '2026년 하반기'})
- 협력업체명: {company_name} ({partner_type_label})
- 대표자명(사전 등록값): {ceo_name or '미입력'}
- 연세유업 납품 품목: {supplied_items or '미입력'}

[현재 검증 항목]
- 소속 영역: {item_obj.get('section')} / 항목명: {item_obj.get('title')} (배점: {max_w}점)
- 업체 제출 안내 기준: {item_obj.get('guide')}
- 핵심 팩트 체크포인트: {item_obj.get('ai_criteria')}

[필수 결함 탐지 및 알람 분류 규칙]
1. 정상 적합 (`PASS` -> {max_w}점):
   - 항목 목적에 부합하는 유효기간 내의 최신 서류이며 필수 요건(품목·적합판정·서명 등)이 확인됨.
2. 일부 미흡 / 결재·기준 누락 (`WARN_PARTIAL` -> {half_w}점):
   - 관련 서류는 맞으나 최종 승인자 결재 서명 공란, 한계기준/채수일 미기재, 대표자 변경 미반영, 일부 부속 페이지 누락 등 보완 또는 현장 확인이 필요한 결함이 있음.
3. 유효기간 경과 / 구버전 서류 (`ALERT_EXPIRED` -> 0점):
   - 2026년 현재 기준으로 인증서·보건증(1년)·수질성적서 유효기간이 지났거나, 최근 기록이 아닌 과거 연도(예: 2019~2024년)의 오래된 일지/성적서를 제출함.
4. 서류 불일치 / 무관한 파일 (`ALERT_MISMATCH` -> 0점):
   - 요구한 항목과 다른 서류 제출 (예: 보건증 칸에 직장인 일반건강검진표/영수증, 수질검사 칸에 폐수·오수 측정기록부, 납품 품목과 전혀 무관한 타 품목 성적서, 백지/깨진 파일 등).

반드시 아래 JSON 형식으로만 응답하십시오 (마크다운 코드블록 없이 순수 JSON 문자열만 출력):
{{
  "status_code": "PASS 또는 WARN_PARTIAL 또는 ALERT_EXPIRED 또는 ALERT_MISMATCH",
  "alert_badge": "적합 또는 결재·기준누락 또는 기한경과(구버전) 또는 서류불일치",
  "earned_score": {max_w} 또는 {half_w} 또는 0,
  "max_score": {max_w},
  "detected_doc_date": "문서에서 확인된 발행일/점검일/유효기간 (없으면 '미확인')",
  "summary_reason": "업체 및 심사원이 즉시 이해할 수 있는 1~2문장 팩트 판독 사유 (구체적 날짜·누락 항목 명시)",
  "audit_deduction_note": "감점 시 최종 방문점검 결과보고서의 '개선요청(지적사항)' 란에 그대로 기재할 수 있는 개조식 지적 문구 (PASS일 경우 빈 문자열)"
}}"""
