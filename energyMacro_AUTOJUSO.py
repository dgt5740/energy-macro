import json
import re
import time
import datetime
import urllib.parse
import urllib.request
import pyautogui
import pyperclip
import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
from pynput import keyboard

pyautogui.PAUSE = 0.3
is_running = False

# 도로명주소 API 설정 (https://business.juso.go.kr)
JUSO_API_URL = "https://business.juso.go.kr/addrlink/addrLinkApi.do"
JUSO_API_KEY = "devU01TX0FVVEgyMDI2MTIyODIwMjkxMzEyMTkzNjU="
_zip_cache = {}

# 선택한 엑셀 파일 경로를 저장할 전역 변수
selected_excel_path = ""

# GUI에서 엑셀 파일을 탐색하여 선택하는 함수 (포커스 튐 방지 적용)
def select_excel_file():
    global selected_excel_path
    
    root.focus_force()
    filename = filedialog.askopenfilename(
        parent=root,
        title="매크로용 엑셀 파일 선택",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if filename:
        selected_excel_path = filename
        lbl_file.config(text=f"선택됨: {filename.split('/')[-1]}", fg="blue")
    
    root.focus_force()

# 날짜 값을 YYYY-MM-DD 형식의 문자열로 변환하는 헬퍼 함수
def fmt_date(val, default=""):
    if not val:
        return default
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip().split(' ')[0].replace('.', '-').replace('/', '-')
    if len(s) == 8 and s.isdigit():
        return f"{s[:4]}-{s[4:6]}-{s[6:8]}"
    return s if s else default

# 도로명주소 API로 키워드 검색 (결과 목록의 첫 번째 우편번호 반환)
def _query_juso_zip(keyword: str) -> str:
    params = urllib.parse.urlencode({
        "confmKey": JUSO_API_KEY,
        "currentPage": 1,
        "countPerPage": 5,
        "keyword": keyword,
        "resultType": "json",
    })
    with urllib.request.urlopen(f"{JUSO_API_URL}?{params}", timeout=5) as res:
        data = json.loads(res.read().decode("utf-8"))

    common = data.get("results", {}).get("common", {})
    if common.get("errorCode") != "0":
        print(f"[주소 API 오류] {common.get('errorCode')} - {common.get('errorMessage')}")
        return ""

    juso_list = data.get("results", {}).get("juso") or []
    if juso_list:
        return str(juso_list[0].get("zipNo", "")).strip()
    return ""

# 주소를 받아 우편번호를 조회하는 함수 (상세주소 포함 시 단계적 재검색 + 캐시)
def find_zipcode(address: str) -> str:
    cleaned = " ".join(str(address or "").split())
    if not cleaned:
        return ""
    if cleaned in _zip_cache:
        return _zip_cache[cleaned]

    # 검색 후보 생성: 원문 -> 괄호/쉼표 뒤 상세주소 제거 -> 뒤쪽 토큰(동/호 등) 단계적 제거
    candidates = [cleaned]
    no_paren = " ".join(re.sub(r"\([^)]*\)", "", cleaned).split())
    if no_paren and no_paren not in candidates:
        candidates.append(no_paren)
    before_comma = no_paren.split(",")[0].strip()
    if before_comma and before_comma not in candidates:
        candidates.append(before_comma)

    tokens = before_comma.split()
    for trim in range(1, 4):
        if len(tokens) - trim >= 3:
            trimmed = " ".join(tokens[:-trim])
            if trimmed not in candidates:
                candidates.append(trimmed)

    for kw in candidates:
        try:
            zip_no = _query_juso_zip(kw)
            if zip_no:
                _zip_cache[cleaned] = zip_no
                return zip_no
        except Exception as e:
            print(f"[주소 API 호출 실패] '{kw}': {e}")
            return ""

    print(f"[주소 API 검색 결과 없음] '{cleaned}'")
    return ""

# 엑셀 우편번호가 비어 있으면 주소 API로 조회하여 반환
def resolve_zipcode(zip_val, addr_val, label=""):
    zip_str = str(zip_val).strip() if zip_val is not None else ""
    if zip_str:
        return zip_str

    addr_str = str(addr_val).strip() if addr_val is not None else ""
    if not addr_str:
        return ""

    zip_no = find_zipcode(addr_str)
    if zip_no:
        print(f"[우편번호 자동조회] {label}: '{addr_str}' -> {zip_no}")
    else:
        print(f"[우편번호 조회 실패] {label}: '{addr_str}'")
    return zip_no

def run_macro():
    global is_running
    if is_running:
        return
    
    # 엑셀 파일 선택 여부 검사
    if not selected_excel_path:
        messagebox.showwarning("경고", "엑셀 파일을 선택하세요!")
        return

    is_running = True
    try:
        # OS 레벨 Alt/F1 키 떼기 처리
        pyautogui.keyUp('alt')
        pyautogui.keyUp('f1')

        # ================================
        # 신청자 이름 확인
        # ================================
        pyautogui.press('tab', presses=6, interval=0.1)
        pyautogui.hotkey('ctrl', 'c')
        name = pyperclip.paste().strip() # 공백 제거 포함

        # =========================================================================
        # 엑셀 C열에서 'name' 탐색 및 해당 행 변수 데이터 동적 로드
        # =========================================================================
        wb = openpyxl.load_workbook(selected_excel_path, data_only=True)
        ws = wb.active

        target_row = None
        # C열(3번째 열)을 탐색하여 신청자 이름과 일치하는 행 번호 찾기
        for row in range(1, ws.max_row + 1):
            cell_val = ws.cell(row=row, column=3).value
            if cell_val is not None and str(cell_val).strip() == name:
                target_row = row
                break

        if target_row is None:
            print(f"[오류] 엑셀 C열에서 '{name}' 님을 찾을 수 없습니다.")
            return

        print(f"'{name}' 님의 데이터 발견: 엑셀 {target_row}번째 행")

        # 1. 신청서 입력용 데이터 (Col 3 ~ Col 49)
        app_org         = str(ws.cell(row=target_row, column=3).value or '')   # C열: 신청자(기관명)
        app_bsman_no     = str(ws.cell(row=target_row, column=4).value or '')   # D열: 사업자(생년월일)번호
        app_phon        = str(ws.cell(row=target_row, column=5).value or '')   # E열: 전화
        app_fax         = str(ws.cell(row=target_row, column=6).value or '')   # F열: FAX
        app_celphon     = str(ws.cell(row=target_row, column=7).value or '')   # G열: 이동전화
        app_email       = str(ws.cell(row=target_row, column=8).value or '')   # H열: 이메일
        app_addr        = str(ws.cell(row=target_row, column=10).value or '')  # J열: 주소
        app_zip_no      = resolve_zipcode(ws.cell(row=target_row, column=9).value, app_addr, "신청자")  # I열: 우편번호 (비어있으면 API 조회)
        biz_prid_from   = fmt_date(ws.cell(row=target_row, column=11).value)   # K열: 사업기간 시작
        biz_prid_to     = fmt_date(ws.cell(row=target_row, column=12).value)   # L열: 사업기간 종료
        aspot_hope_dd   = fmt_date(ws.cell(row=target_row, column=13).value)   # M열: 현장확인 희망일
        
        inst_untprc     = str(ws.cell(row=target_row, column=15).value or '')  # O열: 설치단가(천원)
        actl_inst_capa  = str(ws.cell(row=target_row, column=16).value or '')  # P열: 실제총설치용량
        self_inst_yn    = str(ws.cell(row=target_row, column=17).value or '')  # Q열: 자체설치확인여부
        
        al_biz_cst      = str(ws.cell(row=target_row, column=18).value or '')  # R열: 총사업비(천원)
        govrn_assi_cst  = str(ws.cell(row=target_row, column=19).value or '')  # S열: 정부보조금(천원)
        self_cst        = str(ws.cell(row=target_row, column=20).value or '')  # T열: 자부담(천원)
        fian_cst        = str(ws.cell(row=target_row, column=21).value or '')  # U열: 기타(천원)

        inst_addr       = str(ws.cell(row=target_row, column=23).value or '')  # W열: 설치장소 주소
        inst_zip_no     = resolve_zipcode(ws.cell(row=target_row, column=22).value, inst_addr, "설치장소")  # V열: 설치장소 우편번호 (비어있으면 API 조회)
        inst_org_term   = str(ws.cell(row=target_row, column=24).value or '')  # X열: 설치장소 기관명(성명)
        inst_mngt_man   = str(ws.cell(row=target_row, column=25).value or '')  # Y열: 설치장소 관리자
        inst_phon       = str(ws.cell(row=target_row, column=26).value or '')  # Z열: 설치장소 전화
        inst_celphon    = str(ws.cell(row=target_row, column=27).value or '')  # AA열: 설치장소 이동전화
        inst_email      = str(ws.cell(row=target_row, column=28).value or '')  # AB열: 설치장소 이메일
        hanjeon_cust_no = str(ws.cell(row=target_row, column=29).value or '')  # AC열: 한전 고객번호
        kesco_cust_no   = str(ws.cell(row=target_row, column=30).value or '')  # AD열: 전기안전공사 고객번호

        prfe_nm         = str(ws.cell(row=target_row, column=31).value or '')  # AE열: 시공기업 기업명
        prfe_brnum      = str(ws.cell(row=target_row, column=32).value or '')  # AF열: 시공기업 사업자번호
        prfe_unde_nm    = str(ws.cell(row=target_row, column=33).value or '')  # AG열: 시공기업 담당자
        prfe_phon       = str(ws.cell(row=target_row, column=34).value or '')  # AH열: 시공기업 전화
        prfe_celphon    = str(ws.cell(row=target_row, column=35).value or '')  # AI열: 시공기업 이동전화
        prfe_email      = str(ws.cell(row=target_row, column=36).value or '')  # AJ열: 시공기업 이메일
        prfe_addr       = str(ws.cell(row=target_row, column=38).value or '')  # AL열: 시공기업 주소
        prfe_zip_no     = resolve_zipcode(ws.cell(row=target_row, column=37).value, prfe_addr, "시공기업")  # AK열: 시공기업 우편번호 (비어있으면 API 조회)

        rems_no         = str(ws.cell(row=target_row, column=39).value or '66')# AM열: REMS 모니터링기업 ID
        use_plc_sec = str(ws.cell(row=target_row, column=46).value or '1').strip().zfill(4) # AT열: 사용처구분
        engy_cnsm_fld = str(ws.cell(row=target_row, column=47).value or '0019').strip().zfill(4) # AU열: 에너지소비분야
        dfct_prid_from  = fmt_date(ws.cell(row=target_row, column=48).value)   # AV열: 하자보증기간 시작
        dfct_prid_to    = fmt_date(ws.cell(row=target_row, column=49).value)   # AW열: 하자보증기간 종료

        # 2. 설비/시스템 구성용 데이터 (Col 51 ~ Col 93)
        module1 = ws.cell(row=target_row, column=51).value       # AY열(51): 모듈 인증번호
        module1_num = ws.cell(row=target_row, column=52).value            # AZ열(52): 모듈 수량
        inverter1 = ws.cell(row=target_row, column=53).value     # BA열(53): 인버터 인증번호
        inverter1_num = ws.cell(row=target_row, column=54).value # BB열(54): 인버터 수량
        joined = str(ws.cell(row=target_row, column=55).value or '접속함') # BC열(55): 접속함
        joined_num = ws.cell(row=target_row, column=56).value    # BD열(56): 접속함 수량

        REMS_CID = ws.cell(row=target_row, column=57).value      # BE열(57): REMS CID
        REMS_modelname = str(ws.cell(row=target_row, column=58).value or '') # BF열(58): 모델명
        REMS_company = str(ws.cell(row=target_row, column=59).value or '')   # BG열(59): 모니터링업체명
        REMS_date = str(ws.cell(row=target_row, column=60).value or '') # BH열(60)
        REMS_commu = str(ws.cell(row=target_row, column=61).value or '1').strip().zfill(4) # BI열(61): 통신방식

        # 설비상태 변수들
        installForm1 = ws.cell(row=target_row, column=62).value  # BJ열(62): 설치형태(1)
        installForm2 = ws.cell(row=target_row, column=63).value  # BK열(63): 설치형태(2)
        installForm3 = ws.cell(row=target_row, column=64).value  # BL열(64): 설치형태(3)
        carbonModule = ws.cell(row=target_row, column=65).value  # BM열(65): 저탄소모듈
        angle1 = ws.cell(row=target_row, column=66).value        # BN열(66): 방위각
        angle2 = ws.cell(row=target_row, column=67).value        # BO열(67): 경사각
        shadow = ws.cell(row=target_row, column=68).value        # BP열(68): 그늘 발생 여부
        installLocation = ws.cell(row=target_row, column=69).value# BQ열(69): 설치 위치

        installLength = float(ws.cell(row=target_row, column=70).value or 0) # BR열(70): 가로
        installWidth = float(ws.cell(row=target_row, column=71).value or 0)  # BS열(71): 세로
        installArea = round(installLength * installWidth, 2)                # 총 면적 자동계산

        # 설치용량 상단 5개 (73~77번째 열)
        installCapacity1 = [
            ws.cell(row=target_row, column=73).value or 0,
            ws.cell(row=target_row, column=74).value or 0,
            ws.cell(row=target_row, column=75).value or 0,
            ws.cell(row=target_row, column=76).value or 0,
            ws.cell(row=target_row, column=77).value or 0
        ]

        # 설치용량 하단 15개 (78~92번째 열)
        installCapacity2 = []
        for c in range(78, 93):
            val = ws.cell(row=target_row, column=c).value
            installCapacity2.append(0 if (val is None or str(val) == 'nan') else val)

        linkMethod = ws.cell(row=target_row, column=93).value   # CM열(93번째): 계통연계방식
        wb.close()

        # ==========================================
        # 1. 신청서
        # ==========================================
        pyautogui.press('f12')
        time.sleep(0.6)
        pyautogui.hotkey('ctrl', '`')
        script_apply = f"""
        document.getElementById('txtAPP_ORG').value = "{app_org}"; // 신청자(기관명)
        document.getElementById('txtAPP_BSMAN_NO').value = "{app_bsman_no}"; // 사업자(생년월일)번호
        document.getElementById('txtAPP_PHON').value = "{app_phon}"; // 전화
        document.getElementById('txtAPP_FAX').value = "{app_fax}"; // FAX
        document.getElementById('txtAPP_CELPHON').value = "{app_celphon}"; // 이동전화
        document.getElementById('txtAPP_EMAIL').value = "{app_email}"; // E-Mail
        document.getElementById('txtAPP_ZIP_NO').value = "{app_zip_no}"; // 우편번호
        document.getElementById('txtAPP_ADDR').value = "{app_addr}"; // 주소
        document.getElementById('calBIZ_PRID_FROM').value = "{biz_prid_from}"; // 사업기간 시작
        document.getElementById('calBIZ_PRID_TO').value = "{biz_prid_to}"; // 사업기간 종료
        document.getElementById('calASPOT_HOPE_DD').value = "{aspot_hope_dd}"; // 현장확인 희망일
        document.getElementById('txtINST_UNTPRC').value = "{inst_untprc}"; // 설치단가(천원)
        document.getElementById('txtACTL_INST_CAPA').value = "{actl_inst_capa}"; // 실제총설치용량
        
        const el = document.getElementById('radSELF_INST_YN' + '{self_inst_yn}'.trim()); // 자체설치확인여부
        if (el) {{ el.disabled = false; el.checked = true; }}

        document.getElementById('txtAL_BIZ_CST').value = "{al_biz_cst}"; // 총사업비(천원)
        document.getElementById('txtGOVRN_ASSI_CST').value = "{govrn_assi_cst}"; // 정부보조금(천원)
        document.getElementById('txtSELF_CST').value = "{self_cst}"; // 자부담(천원)
        document.getElementById('txtFIAN_CST').value = "{fian_cst}"; // 기타(천원)
        document.getElementById('txtINST_ZIP_NO').value = "{inst_zip_no}"; // 설치장소 우편번호
        document.getElementById('txtINST_ADDR').value = "{inst_addr}"; // 설치장소 주소
        document.getElementById('txtINST_ORG_TERM').value = "{inst_org_term}"; // 설치장소 기관명(성명)
        document.getElementById('txtINST_MNGT_MAN').value = "{inst_mngt_man}"; // 설치장소 관리자
        document.getElementById('txtINST_PHON').value = "{inst_phon}"; // 설치장소 전화
        document.getElementById('txtINST_CELPHON').value = "{inst_celphon}"; // 설치장소 이동전화
        document.getElementById('txtINST_EMAIL').value = "{inst_email}"; // 설치장소 E-Mail
        document.getElementById('txtHANJEON_CUST_NO').value = "{hanjeon_cust_no}"; // 한전 고객번호
        document.getElementById('txtKESCO_CUST_NO').value = "{kesco_cust_no}"; // 전기안전공사 고객번호
        document.getElementById('txtPRFE_NM').value = "{prfe_nm}"; // 시공기업 기업명
        document.getElementById('txtPRFE_BRNUM').value = "{prfe_brnum}"; // 시공기업 사업자번호
        document.getElementById('txtPRFE_UNDE_NM').value = "{prfe_unde_nm}"; // 시공기업 담당자
        document.getElementById('txtPRFE_PHON').value = "{prfe_phon}"; // 시공기업 전화
        document.getElementById('txtPRFE_CELPHON').value = "{prfe_celphon}"; // 시공기업 이동전화
        document.getElementById('txtPRFE_EMAIL').value = "{prfe_email}"; // 시공기업 E-Mail
        document.getElementById('txtPRFE_ZIP_NO').value = "{prfe_zip_no}"; // 시공기업 우편번호
        document.getElementById('txtPRFE_ADDR').value = "{prfe_addr}"; // 시공기업 주소
        document.getElementById('ddlREMS_NO').value = "{rems_no}"; // REMS 인증 모니터링 기업 선택
        document.getElementById('ddlREMS_NO').dispatchEvent(new Event('change')); // REMS 선택 변경 이벤트 강제 트리거
        document.getElementById('ddlUSE_PLC_SEC').value = "{use_plc_sec}"; // 사용처구분 (가정용)
        document.getElementById('ddlENGY_CNSM_FLD').value = "{engy_cnsm_fld}"; // 에너지소비분야 (주거)
        document.getElementById('calDFCT_PRID_FROM').value = "{dfct_prid_from}"; // 하자보증기간 시작
        document.getElementById('calDFCT_PRID_TO').value = "{dfct_prid_to}"; // 하자보증기간 종료
        """
        pyperclip.copy(script_apply)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')

        # 저장 버튼 누르기
        script_save = "reg();"
        script_del = "del();"
        script_close = "window.close();"

        """ 주석 해제하면 저장 ON
        pyperclip.copy(script_save)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        pyautogui.press('enter', presses=2, interval=0.1)
        pyautogui.press('f12')
        """

        # 시스템구성으로 이동
        script_OpenSysConfig = "tab('2');"
        pyperclip.copy(script_OpenSysConfig)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')

        # ==========================================
        # 2. 시스템 구성
        # ==========================================

        # 설치상태
        script_InstallStatus = f"""
        (function() {{
            function setVal(id, val) {{
                let el = document.getElementById(id);
                if (el) {{
                    el.value = val;
                    el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                }}
            }}
            function checkRadio(id) {{
                let el = document.getElementById(id);
                if (el) {{
                    el.checked = true;
                    el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('click', {{ bubbles: true }}));
                }}
            }}

            // 라디오 버튼 (ID 정확한 매핑)
            checkRadio('radINST_TP' + {installForm1});  // radINST_TP1, radINST_TP2
            checkRadio('radINST_TP2' + {installForm2}); // radINST_TP21, radINST_TP22
            checkRadio('radINST_TP3' + ({installForm3} == 1 ? 'PV' : 'BIPV'));
            checkRadio('radINST_TP4' + ({carbonModule} == 1 ? 'Y' : 'N'));
            checkRadio('radSHAD_OCUR_YN' + {shadow});
            checkRadio('radINST_LOC' + {installLocation});
            checkRadio('radSYS_LINK_MTHD' + {linkMethod});

            // 설치방위각 경사각
            setVal('txtINST_INCLI_ANGLE', '{angle1}');
            setVal('txtINST_DRCT', '{angle2}');

            // 총 설치면적
            setVal('txtAL_INST_SUM', '{installArea}');
            setVal('txtAL_INST_HR', '{installLength}');
            setVal('txtAL_INST_VR', '{installWidth}');

            // 설치용량 (상단 5개)
            setVal('txtINST_CAPA_1', '{installCapacity1[0]}');
            setVal('txtINST_CAPA_CNT_1', '{installCapacity1[1]}');
            setVal('txtINST_CAPA_2', '{installCapacity1[2]}');
            setVal('txtINST_CAPA_CNT_2', '{installCapacity1[3]}');
            setVal('txtINST_AL_CAPA', '{installCapacity1[4]}');

            // 설치용량 (하단 15개)
            setVal('txtINST_MODUL_QTY_1', '{installCapacity2[0]}');
            setVal('txtINST_MODUL_SERI_1', '{installCapacity2[1]}');
            setVal('txtINST_MODUL_AROW_1', '{installCapacity2[2]}');

            setVal('txtINST_MODUL_QTY_2', '{installCapacity2[3]}');
            setVal('txtINST_MODUL_SERI_2', '{installCapacity2[4]}');
            setVal('txtINST_MODUL_AROW_2', '{installCapacity2[5]}');

            setVal('txtINST_MODUL_QTY_3', '{installCapacity2[6]}');
            setVal('txtINST_MODUL_SERI_3', '{installCapacity2[7]}');
            setVal('txtINST_MODUL_AROW_3', '{installCapacity2[8]}');

            setVal('txtINST_MODUL_QTY_4', '{installCapacity2[9]}');
            setVal('txtINST_MODUL_SERI_4', '{installCapacity2[10]}');
            setVal('txtINST_MODUL_AROW_4', '{installCapacity2[11]}');

            setVal('txtINST_MODUL_QTY_5', '{installCapacity2[12]}');
            setVal('txtINST_MODUL_SERI_5', '{installCapacity2[13]}');
            setVal('txtINST_MODUL_AROW_5', '{installCapacity2[14]}');
        }})();
        """
        pyperclip.copy(script_InstallStatus)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')

        # ==========================================

        # 모듈 - 등록
        script_OpenModule = "RegiMD('', '', '');"
        pyperclip.copy(script_OpenModule)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        time.sleep(0.6)

        # 모듈 등록 - 인증번호
        pyautogui.press('tab', presses=3)
        pyautogui.press('enter')
        time.sleep(0.6)

        # 인증번호 (태양광 모듈)
        pyautogui.press('tab', presses=3)
        pyautogui.write(str(module1))
        pyautogui.press('enter')

        # 인증번호 (태양광 모듈) - 파란색 클릭
        pyautogui.press('f12')
        time.sleep(0.6)
        pyautogui.hotkey('ctrl', '`')
        script_ModuleNum = f"""
        window.close = function() {{}};
        new Function(Array.from(document.querySelectorAll('a')).find(e => e.textContent.includes('{module1}')).getAttribute('onclick'))();
        """
        pyperclip.copy(script_ModuleNum)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        pyautogui.hotkey('alt', 'f4')
        pyautogui.hotkey('alt', 'f4')

        # 모듈 등록 - 수량(매)
        pyautogui.press('tab')
        pyperclip.copy(str(module1_num))
        pyautogui.hotkey('ctrl', 'v')

        # 모듈 등록 - 저장
        pyautogui.press('tab')
        pyautogui.press('tab')  # 임시로 삭제까지 가게
        pyautogui.press('enter', presses=3, interval=0.1)

        # ==========================================

        # 인버터 - 등록
        script_OpenInverter = "RegiINV('', '', '');"
        pyperclip.copy(script_OpenInverter)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        time.sleep(0.6)

        # 인버터 등록 - 인증번호
        pyautogui.press('tab', presses=3)
        pyautogui.press('enter')
        time.sleep(0.6)

        # 인증번호 (태양광 인버터)
        pyautogui.press('tab', presses=3)
        pyautogui.write(str(inverter1))
        pyautogui.press('enter')

        # 인증번호 (태양광 인버터) - 파란색 클릭
        pyautogui.press('f12')
        time.sleep(0.6)
        pyautogui.hotkey('ctrl', '`')
        script_ModuleNum = f"""
        window.close = function() {{}};
        new Function(Array.from(document.querySelectorAll('a')).find(e => e.textContent.includes('{inverter1}')).getAttribute('onclick'))();
        """
        pyperclip.copy(script_ModuleNum)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        pyautogui.hotkey('alt', 'f4')
        pyautogui.hotkey('alt', 'f4')

        # 인버터 등록 - 수량(매)
        pyautogui.press('tab')
        pyperclip.copy(str(inverter1_num))
        pyautogui.hotkey('ctrl', 'v')

        # 인버터 등록 - 저장
        pyautogui.press('tab')
        pyautogui.press('tab')  # 임시로 삭제까지 가게
        pyautogui.press('enter', presses=3, interval=0.1)

        # =================================================

        # 태양광발전 접속함 - 등록
        script_OpenJoined = "RegiCON('', '', '');"
        pyperclip.copy(script_OpenJoined)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        time.sleep(0.6)

        # 접속함 등록 - 인증번호
        pyautogui.press('tab', presses=3)
        pyautogui.press('enter')
        time.sleep(0.6)

        # 인증번호 (접속함 등록)
        pyautogui.press('tab', presses=3)
        pyperclip.copy(str(joined))
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')

        # 인증번호 (접속함) - 파란색 클릭
        pyautogui.press('f12')
        time.sleep(0.6)
        pyautogui.hotkey('ctrl', '`')
        script_ModuleNum = f"""
        window.close = function() {{}}; new Function(Array.from(document.querySelectorAll('a')).find(e => e.textContent.includes('{joined}')).getAttribute('onclick'))();
        """
        pyperclip.copy(script_ModuleNum)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        pyautogui.hotkey('alt', 'f4')
        pyautogui.hotkey('alt', 'f4')

        # 접속함 등록 - 수량(매)
        pyautogui.press('tab')
        pyperclip.copy(str(joined_num))
        pyautogui.hotkey('ctrl', 'v')

        # 접속함 등록 - 저장
        pyautogui.press('tab')
        pyautogui.press('tab')  # 임시로 삭제까지 가게
        pyautogui.press('enter', presses=3, interval=0.1)

        # ================================================
        
        # REMS - 등록
        script_OpenREMS = "RegiREMS('', '', '');"
        pyperclip.copy(script_OpenREMS)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        time.sleep(0.6)

        # REMS - CID, 모델명, 모니터링업체명, 제조년월, 통신방식
        pyautogui.press('f12')
        time.sleep(0.6)
        pyautogui.hotkey('ctrl', '`')
        script_REMS = f"""
        document.getElementById('txtMNTR_CID').value = '{REMS_CID}';
        document.getElementById('txtMNTR_MODEL_TERM').value = '{REMS_modelname}';
        document.getElementById('txtMNTR_MANUFAC_ENTE').value = '{REMS_company}';
        document.getElementById('calMNTR_YEAR').value = '{REMS_date}';
        document.getElementById('ddlMNTR_COMUMODE').value = '{REMS_commu}';
        """
        pyperclip.copy(script_REMS)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        pyautogui.hotkey('alt', 'f4')

        # REMS - 저장
        pyautogui.press('tab', presses=9, interval=0.1) # tab 한번 줄이면 저장됨
        pyautogui.press('enter', presses=3, interval=0.2)

        # 시스템 구성 최종 저장
        """
        pyperclip.copy(script_save)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter', presses=3, interval=0.1)
        pyperclip.copy(script_close)
        pyautogui.hotkey('ctrl', 'v')
        pyautogui.press('enter')
        """
        # 저장은 직접. 페이지 하단으로 이동
        pyautogui.hotkey('alt', 'f4')
        pyautogui.press('end')

        root.focus_force() # 메인 GUI 창 앞으로 가져오기
        messagebox.showinfo("설치계획서 매크로", f"매크로 완료 ({name})\n이 창을 닫고 저장을 눌러 마무리 하세요")

    finally:
        pyautogui.keyUp('alt')
        pyautogui.keyUp('f1')
        is_running = False


# =========================================================================
# [pynput GlobalHotKeys 단축키 설정]
# =========================================================================
listener = keyboard.GlobalHotKeys({
    '<alt>+<f1>': run_macro
})
listener.start()


# ====== [GUI 창 구성] ======

root = tk.Tk()
root.title("신청서 매크로")
root.attributes("-topmost", True)

window_width, window_height = 350, 250
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()

x_pos = screen_width - window_width - 40
y_pos = screen_height - window_height - 130

root.geometry(f"{window_width}x{window_height}+{x_pos}+{y_pos}")

lbl_info = tk.Label(
    root, 
    text="실행 : Alt + F1\n(오류 발생 시 이 창을 종료하세요)", 
    fg="black", 
    font=("맑은 고딕", 11),
    pady=5
)
lbl_info.pack(fill="x")

# 엑셀 파일 선택 버튼 UI
btn_excel = tk.Button(
    root,
    text="엑셀 파일 선택",
    command=select_excel_file,
    font=("맑은 고딕", 13),
    bg="#f0f0f0",
    pady=5
)
btn_excel.pack(pady=5)

# 선택된 파일명을 보여주는 라벨 UI
lbl_file = tk.Label(
    root,
    text="선택된 파일 없음",
    fg="gray",
    font=("맑은 고딕", 11)
)
lbl_file.pack(pady=5)

root.mainloop()