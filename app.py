import streamlit as st
import openai
import google.generativeai as genai
import json
from pptx import Presentation
from pptx.util import Cm
from pptx.oxml.ns import qn
from copy import deepcopy
from lxml import etree
from datetime import datetime
import io, os

st.set_page_config(page_title="공정이상보고서 자동화 Agent", page_icon="📋", layout="wide")

TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "템플릿_00.pptx")

# ── 세션 상태 ─────────────────────────────────────────────
_def = {
    "first_visit": True, "show_example": True,
    "api_key": "", "google_api_key": "", "model": "gpt-4o-mini", "user_text": "", "occurrence_type": "최초",
    "extracted_data": None, "edit_mode": {}, "ppt_bytes": None, "step": "input",
}
for k, v in _def.items():
    if k not in st.session_state:
        st.session_state[k] = v

st.markdown("""
<style>
#MainMenu, footer { visibility: hidden; }
.main-header {
    background: linear-gradient(135deg, #1F3864 0%, #2E5594 100%);
    color: white; padding: 24px 32px; border-radius: 14px;
    margin-bottom: 24px; text-align: center;
    box-shadow: 0 4px 16px rgba(31,56,100,.35);
}
.main-header h1 { margin: 0; font-size: 26px; }
.main-header p  { margin: 8px 0 0; font-size: 14px; opacity: .85; }
.step-badge {
    display: inline-block; background: #1F3864; color: white;
    border-radius: 20px; padding: 4px 14px; font-size: 13px;
    font-weight: 600; margin-bottom: 8px;
}
.example-box {
    background: #fffbea; border: 2px dashed #f0a500;
    border-radius: 10px; padding: 18px 20px; margin-bottom: 18px;
}
.example-box h4 { margin: 0 0 10px; color: #7a5000; }
.report-card {
    background: #f3f7ff; border: 1px solid #c5d8f5;
    border-radius: 10px; padding: 14px 16px; margin-bottom: 12px; min-height: 56px;
}
.report-card-value { color: #222; font-size: 14px; line-height: 1.65; white-space: pre-wrap; }
.success-banner {
    background: #d5e8d4; border-left: 4px solid #5a9e52;
    padding: 12px 16px; border-radius: 0 8px 8px 0; margin-bottom: 14px;
}
</style>
""", unsafe_allow_html=True)

EXAMPLE_TEXT = (
    "오늘 오전 10시 30분쯤에 PM21 프레스 센터롤 쪽에서 DRIVE FAULT 알람이 울렸어요. "
    "확인해보니까 모터 온도가 너무 높게 올라가 있었고 15시 53분에 라인이 멈췄어요. "
    "냉각 팬은 정상 작동 중이었고 모터 외함 온도 재보니까 67도 나왔어요. "
    "모터 검출 온도는 110도에서 152도 사이로 헌팅하고 있었어요. "
    "16시 00분에 모터 하이 리밋 드라이브 폴트로 완전히 중지됐고, "
    "16시 10분에 드라이브 패널에 임시 온도 센서 달아서 운전 재개했고 16시 42분에 초출 완료했어요. "
    "중지 시간은 15시 53분부터 16시 42분까지 총 49분이에요. "
    "원인은 모터 내부 온도 센서가 고장난 것 같아요. "
    "향후 대응 방안으로는 모터 온도 센서 점검 및 리드박스 임시 센서 취부 작업을 9월 3일 보수 때 진행할 예정이고, "
    "모터 온도 센서 주기적으로 점검해서 재발 방지할 거예요. "
    "같은 기종 다른 설비들도 동일 센서 사용하니까 전수 점검도 진행할 계획이에요. "
    "발생유형은 최초고 제품 처리나 손실비용은 따로 없어요."
)

FIELDS = [
    ("title",            "📝 보고서 제목",         False),
    ("equipment",        "⚙️ 설비명",              False),
    ("department",       "🏭 담당부서",             False),
    ("reporter",         "👤 보고자",               False),
    ("datetime",         "📅 발생 일시",             False),
    ("stop_time",        "⏱️ 중지 시간",             False),
    ("phenomenon",       "⚠️ 발생 현상",             True),
    ("measures",         "🔧 점검 및 조치",           True),
    ("cause",            "🔍 발생 원인",             True),
    ("countermeasure",   "💡 향후 대응방안",          True),
]


OPENAI_MODELS  = ["gpt-4o-mini", "gpt-4o", "gpt-3.5-turbo"]
GEMINI_MODELS  = ["gemini-1.5-pro", "gemini-1.5-flash"]
ALL_MODELS     = OPENAI_MODELS + GEMINI_MODELS

def _is_gemini(model: str) -> bool:
    return model in GEMINI_MODELS

# ── AI 호출 (OpenAI / Gemini 공통) ───────────────────────
def extract_report_data(text: str, occurrence_type: str, api_key: str, model: str = "gpt-4o-mini") -> dict:
    today = datetime.now().strftime("%Y-%m-%d")
    prompt = f"""당신은 제조 현장 공정이상보고서 작성 전문가입니다.
구어체 텍스트를 분석해 보고서 항목을 추출하세요.

오늘 날짜: {today} | 발생유형: {occurrence_type}

[입력 텍스트]
{text}

[핵심 규칙]
1. 입력 텍스트의 모든 수치(온도·시간·측정값·알람명 등)를 단 하나도 빠짐없이 포함하세요.

2. phenomenon(발생현황) 작성 방식:
   - 첫 줄: "MM월 DD일 HH:MM [설비명]에서 [이상현상] 발생" 형식으로 서술식 요약
   - 이후 세부사항은 " -. " 글머리기호로 나열 (알람명, 측정값, 경보값 포함)
   - 예시:
     "09월 02일 15:53분 PRESS CENTER ROLL MASTER DRIVE FAULT 발생 중지
      -. MOTOR 온도 HIGH (LIMIT : 155도)
      -. 냉각 FAN 정상작동, 육안 점검 특이사항 없음"

3. measures(점검 및 조치) 작성 방식:
   - "HH:MM분경 [조치내용]" 형식으로 시간순 나열
   - 조치 내용 아래 들여쓰기(공백 16개)로 세부 수치·확인 내용을 서술식으로 추가
   - 예시:
     "15:53분경 PRESS CENTER ROLL DRIVE ALARM 발생 확인
                      MOTOR 검출 온도 : 110~152도 HUNTING
                      MOTOR 외함 온도 : 67도
      16:00분경 MOTOR HIGH LIMIT DRIVE FAULT 완전중지
      16:10분경 DRIVE PANEL에서 임시 온도 SENSOR 취부 후 운전 재개
      16:42분경 기동 완료"

4. cause(발생원인): 원인을 완전한 서술식 문장으로 작성
   예: "모터 내부 온도 센서 고장으로 인한 정확한 온도 측정 불가로 DRIVE FAULT 발생"

5. countermeasure(향후 대응방안): 각 항목을 "-. [내용]" 형식으로 나열
   예정 일정이 있으면 "_YYYY년 MM월 DD일 예정" 형식으로 뒤에 추가

6. title: 설비명 + 이상현상 요약 (예: "PM21 PRESS CENTER ROLL MASTER DRIVE FAULT 발생 중지")
7. datetime_kor: "YYYY년 MM월 DD일  HH:MM" 형식
8. stop_time_kor: "HH:MM ~ HH:MM = X분" 형식
9. department: 담당 부서. 언급 없으면 "보전팀"
10. 없는 항목만 빈 문자열("")

[JSON 출력]
{{
  "title": "설비명+이상현상 요약 제목",
  "equipment": "설비명",
  "department": "담당부서",
  "reporter": "보고자",
  "datetime": "최초 발생 일시 (YYYY-MM-DD HH:MM)",
  "datetime_kor": "YYYY년 MM월 DD일  HH:MM",
  "stop_time": "중지 시간 요약",
  "stop_time_kor": "HH:MM ~ HH:MM = X분",
  "phenomenon": "서술식 요약 첫 줄 + -. 세부사항 (줄바꿈 구분)",
  "measures": "HH:MM분경 조치 + 들여쓰기 세부서술 (줄바꿈 구분)",
  "cause": "완전한 서술식 원인 설명",
  "countermeasure": "-. 항목별 향후 대응방안 (줄바꿈 구분)"
}}
JSON만 출력하세요."""

    if _is_gemini(model):
        genai.configure(api_key=api_key)
        gm = genai.GenerativeModel(
            model,
            generation_config={"response_mime_type": "application/json", "temperature": 0.3},
        )
        resp = gm.generate_content(prompt)
        return json.loads(resp.text)
    else:
        client = openai.OpenAI(api_key=api_key)
        resp = client.chat.completions.create(
            model=model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
            response_format={"type": "json_object"},
        )
        return json.loads(resp.choices[0].message.content)


# ── 템플릿 셀 텍스트 업데이트 ───────────────────────────────
def update_cell(cell, text: str):
    """테이블 셀의 텍스트를 교체하면서 기존 폰트 스타일(글꼴·크기·색상)을 보존합니다."""
    tf = cell.text_frame
    tc = cell._tc
    # a:p 는 a:tc 직접 자식이 아닌 a:txBody 안에 있음
    txBody = tc.find(qn('a:txBody'))
    if txBody is None:
        return

    # 기존 run 속성 추출 (첫 번째 유효 run)
    ref_rpr = None
    ref_ppr = None
    for para in tf.paragraphs:
        if ref_ppr is None:
            ppr = para._p.find(qn('a:pPr'))
            if ppr is not None:
                ref_ppr = deepcopy(ppr)
        for run in para.runs:
            rpr = run._r.find(qn('a:rPr'))
            if rpr is not None:
                ref_rpr = deepcopy(rpr)
                break
        if ref_rpr is not None:
            break

    # 기존 단락 모두 제거 (txBody 에서)
    for p_elem in list(txBody.findall(qn('a:p'))):
        txBody.remove(p_elem)

    # 새 단락 삽입
    lines = text.split('\n') if text else ['']
    for line in lines:
        p_elem = etree.Element(qn('a:p'))
        if ref_ppr is not None:
            p_elem.append(deepcopy(ref_ppr))

        stripped = line.strip()
        if stripped:
            r_elem = etree.SubElement(p_elem, qn('a:r'))
            if ref_rpr is not None:
                rpr_copy = deepcopy(ref_rpr)
                # ■ 로 시작하는 줄 → 굵게
                if stripped.startswith('■'):
                    rpr_copy.set('b', '1')
                else:
                    rpr_copy.attrib.pop('b', None)
                r_elem.append(rpr_copy)
            t_elem = etree.SubElement(r_elem, qn('a:t'))
            t_elem.text = line
        txBody.append(p_elem)


def update_textbox(shape, text: str):
    """텍스트박스(단일 단락)의 텍스트를 교체합니다."""
    tf = shape.text_frame
    # 기존 run 속성 추출
    ref_rpr = None
    for para in tf.paragraphs:
        for run in para.runs:
            rpr = run._r.find(qn('a:rPr'))
            if rpr is not None:
                ref_rpr = deepcopy(rpr)
                break
        if ref_rpr is not None:
            break

    for para in tf.paragraphs:
        p = para._p
        for r in list(p.findall(qn('a:r'))):
            p.remove(r)
        if text.strip():
            r_elem = etree.SubElement(p, qn('a:r'))
            if ref_rpr is not None:
                r_elem.append(deepcopy(ref_rpr))
            t_elem = etree.SubElement(r_elem, qn('a:t'))
            t_elem.text = text
        break  # 첫 번째 단락만 처리


# ── 템플릿 기반 PPT 생성 ─────────────────────────────────
def create_ppt(data: dict, occurrence_type: str) -> bytes:
    prs = Presentation(TEMPLATE_PATH)
    slide = prs.slides[0]

    # ── 각 Shape를 이름으로 찾아 내용 채우기 ──────────────
    for shape in slide.shapes:
        name = shape.name

        # [1] 부서명 + 날짜  (Group 130)
        if name == 'Group 130':
            dept = (data.get('department', '') or '').strip() or '보전팀'
            date_str = datetime.now().strftime('%Y. %m. %d')
            update_cell(shape.table.cell(0, 0), f"{dept}\n{date_str}")

        # [2] 개요 박스  (Group 201)
        elif name == 'Group 201':
            dt_kor  = data.get('datetime_kor') or data.get('datetime', '') or ''
            st_kor  = data.get('stop_time_kor') or data.get('stop_time', '') or ''
            title   = data.get('title', '') or ''
            ov = (
                f"○  일  시    ：  {dt_kor}\n"
                f"○  중  지    ：  {st_kor}\n"
                f"○  내  용    ：  {title}"
            )
            update_cell(shape.table.cell(0, 0), ov)

        # [3] 발생유형 표  (표 10)
        elif name == '표 10':
            tbl = shape.table
            is_choi = (occurrence_type == '최초')
            update_cell(tbl.cell(1, 1), 'O' if is_choi else '')
            update_cell(tbl.cell(2, 1), '' if is_choi else 'O')

        # [4] 세부내용 메인 표  (Group 1225)
        elif name == 'Group 1225':
            tbl   = shape.table
            nrows = len(tbl.rows)
            ncols = len(tbl.columns)

            # 발생현황 셀 인덱스 (3열→col1, 5열→col1)
            phen_col  = 1
            # 발생원인 셀 인덱스 (3열→col2, 5열→col3)
            cause_col = 2 if ncols <= 3 else 3

            # 발생현황: ■ 현황 + ■ 조치
            phen = (data.get('phenomenon') or '').strip()
            meas = (data.get('measures')   or '').strip()

            phen_lines = ['■ 현황']
            phen_lines += [l for l in phen.split('\n') if l.strip()]
            phen_lines += ['', '■ 조치']
            phen_lines += [l for l in meas.split('\n') if l.strip()]
            update_cell(tbl.cell(1, phen_col), '\n'.join(phen_lines))

            # 발생원인: ■ 원인
            cause = (data.get('cause') or '').strip()
            cause_lines = ['■ 원인']
            cause_lines += [l for l in cause.split('\n') if l.strip()]
            update_cell(tbl.cell(1, cause_col), '\n'.join(cause_lines))

            # 향후 대응방안 (마지막 행, col 1)
            ctr = (data.get('countermeasure') or '').strip()
            ctr_lines = [l for l in ctr.split('\n') if l.strip()]
            last_row = nrows - 1
            update_cell(tbl.cell(last_row, phen_col),
                        '\n'.join(ctr_lines) if ctr_lines else '-')

    # ── 제목 Rectangle 추가 (예시파일 XML 구조와 동일) ───────
    title_text = data.get('title', '') or ''
    if title_text:
        rect = slide.shapes.add_shape(1, Cm(3.215), Cm(0.139), Cm(20.488), Cm(1.111))
        rect.name = 'Rectangle 3'
        sp = rect._element

        # ❶ p:style 완전 제거 — 예시 파일엔 없음, 있으면 lt1(흰색) 상속되어 글자 안 보임
        style_elem = sp.find(qn('p:style'))
        if style_elem is not None:
            sp.remove(style_elem)

        # ❷ spPr: bwMode="auto", noFill, noFill 라인, effectLst 비움
        spPr = sp.spPr
        spPr.set('bwMode', 'auto')
        for tag in [qn('a:solidFill'), qn('a:gradFill'), qn('a:pattFill'),
                    qn('a:blipFill'), qn('a:noFill')]:
            for el in spPr.findall(tag):
                spPr.remove(el)
        prstGeom = spPr.find(qn('a:prstGeom'))
        ins_pos = list(spPr).index(prstGeom) + 1 if prstGeom is not None else len(spPr)
        spPr.insert(ins_pos, etree.Element(qn('a:noFill')))

        for el in spPr.findall(qn('a:ln')):
            spPr.remove(el)
        ln = etree.SubElement(spPr, qn('a:ln'))
        ln.set('w', '9525')
        ln.append(etree.Element(qn('a:noFill')))
        miter = etree.SubElement(ln, qn('a:miter'))
        miter.set('lim', '800000')
        ln.append(etree.Element(qn('a:headEnd')))
        ln.append(etree.Element(qn('a:tailEnd')))

        for el in spPr.findall(qn('a:effectLst')):
            spPr.remove(el)
        spPr.append(etree.Element(qn('a:effectLst')))

        # ❸ txBody: bodyPr를 예시 파일과 동일하게, 단락 정렬 제거
        txBody = sp.find(qn('p:txBody'))
        bodyPr = txBody.find(qn('a:bodyPr'))
        for attr in list(bodyPr.attrib.keys()):
            del bodyPr.attrib[attr]
        bodyPr.set('wrap', 'square')
        bodyPr.set('lIns', '0')
        bodyPr.set('rIns', '0')
        bodyPr.set('anchor', 'ctr')
        for el in bodyPr.findall(qn('a:spAutoFit')):
            bodyPr.remove(el)
        bodyPr.append(etree.Element(qn('a:spAutoFit')))

        p_elem = txBody.find(qn('a:p'))
        # 기존 pPr / run 모두 제거 후 새로 구성
        for el in list(p_elem):
            p_elem.remove(el)

        # ❹ pPr: 예시 파일과 동일한 Wingdings bullet (특수기호 ❖)
        pPr = etree.SubElement(p_elem, qn('a:pPr'))
        pPr.set('eaLnBrk', '1')
        pPr.set('latinLnBrk', '1')
        pPr.set('hangingPunct', '1')
        buFont = etree.SubElement(pPr, qn('a:buFont'))
        buFont.set('typeface', 'Wingdings')
        buFont.set('pitchFamily', '2')
        buFont.set('charset', '2')
        buChar = etree.SubElement(pPr, qn('a:buChar'))
        buChar.set('char', 'v')

        # ❺ run: 맑은 고딕 20pt + 색상 tx1(검정) 명시 — 예시 파일 PM23과 동일
        r_elem = etree.SubElement(p_elem, qn('a:r'))
        rPr = etree.SubElement(r_elem, qn('a:rPr'))
        rPr.set('lang', 'en-US')
        rPr.set('altLang', 'ko-KR')
        rPr.set('sz', '2000')
        rPr.set('dirty', '0')
        rPr.set('smtClean', '0')

        solidFill = etree.SubElement(rPr, qn('a:solidFill'))
        schemeClr = etree.SubElement(solidFill, qn('a:schemeClr'))
        schemeClr.set('val', 'tx1')

        latin = etree.SubElement(rPr, qn('a:latin'))
        latin.set('typeface', '맑은 고딕')
        latin.set('pitchFamily', '50')
        latin.set('charset', '-127')

        ea = etree.SubElement(rPr, qn('a:ea'))
        ea.set('typeface', '맑은 고딕')
        ea.set('pitchFamily', '50')
        ea.set('charset', '-127')

        t_elem = etree.SubElement(r_elem, qn('a:t'))
        t_elem.text = title_text

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


# ════════════════════════════════════════════════════════
# UI
# ════════════════════════════════════════════════════════
st.markdown("""
<div class="main-header">
    <h1>📋 공정이상보고서 자동화 Agent</h1>
    <p>현장 상황을 자유롭게 입력하면 AI가 한솔 표준 공정이상보고서를 자동으로 생성합니다</p>
</div>
""", unsafe_allow_html=True)

# 템플릿 파일 존재 확인
if not os.path.exists(TEMPLATE_PATH):
    st.error(f"❌ 템플릿 파일을 찾을 수 없습니다: `{TEMPLATE_PATH}`")
    st.stop()

# ── API 키 & 모델 설정 ────────────────────────────────────
_active_key = (st.session_state.google_api_key if _is_gemini(st.session_state.model)
               else st.session_state.api_key)
with st.expander("🔑 AI 모델 & API 키 설정", expanded=not bool(_active_key)):

    model_choice = st.selectbox(
        "사용 모델",
        ALL_MODELS,
        index=ALL_MODELS.index(st.session_state.model) if st.session_state.model in ALL_MODELS else 0,
        help=(
            "OpenAI — gpt-4o-mini: 빠르고 저렴 | gpt-4o: 고품질 | gpt-3.5-turbo: 기본\n"
            "Google — gemini-1.5-pro: 고품질 | gemini-1.5-flash: 빠름"
        ),
        format_func=lambda m: (
            f"🟢 {m}  (Google Gemini)" if m in GEMINI_MODELS else f"🔵 {m}  (OpenAI)"
        ),
    )
    if model_choice != st.session_state.model:
        st.session_state.model = model_choice
        st.rerun()

    if _is_gemini(st.session_state.model):
        ck, cs = st.columns([5, 1])
        with ck:
            g_raw = st.text_input("Google AI API Key", type="password",
                                  value=st.session_state.google_api_key,
                                  placeholder="AIza...", label_visibility="collapsed")
        with cs:
            st.markdown("&nbsp;&nbsp;✅ **설정됨**" if g_raw else "&nbsp;&nbsp;⚠️ **미설정**",
                        unsafe_allow_html=True)
        if g_raw != st.session_state.google_api_key:
            st.session_state.google_api_key = g_raw
            st.rerun()
        st.caption("Google AI Studio → [aistudio.google.com](https://aistudio.google.com) 에서 API 키 발급")
        if not st.session_state.google_api_key:
            st.warning("Google API 키를 입력해야 보고서를 생성할 수 있습니다.")
        else:
            st.success(f"API 키 설정 완료! (모델: {st.session_state.model})")
    else:
        ck, cs = st.columns([5, 1])
        with ck:
            raw = st.text_input("OpenAI API Key", type="password",
                                value=st.session_state.api_key,
                                placeholder="sk-proj-...", label_visibility="collapsed")
        with cs:
            st.markdown("&nbsp;&nbsp;✅ **설정됨**" if raw else "&nbsp;&nbsp;⚠️ **미설정**",
                        unsafe_allow_html=True)
        if raw != st.session_state.api_key:
            st.session_state.api_key = raw
            st.rerun()
        if not st.session_state.api_key:
            st.warning("OpenAI API 키를 입력해야 보고서를 생성할 수 있습니다.")
        else:
            st.success(f"API 키 설정 완료! (모델: {st.session_state.model})")

st.divider()

# ── STEP 1: 입력 ──────────────────────────────────────────
if st.session_state.step == "input":
    if st.session_state.first_visit and st.session_state.show_example:
        st.markdown(f"""<div class="example-box">
<h4>👋 처음 오셨나요? 아래처럼 자유롭게 입력해 보세요!</h4>
<p style="color:#444;font-style:italic;font-size:13px">{EXAMPLE_TEXT.replace(chr(10),'<br>')}</p>
</div>""", unsafe_allow_html=True)
        c1, c2, _ = st.columns([2, 1, 5])
        with c1:
            if st.button("예시 그대로 써보기", type="secondary"):
                st.session_state.user_text = EXAMPLE_TEXT
                st.session_state.first_visit = False
                st.session_state.show_example = False
                st.rerun()
        with c2:
            if st.button("닫기"):
                st.session_state.first_visit = False
                st.session_state.show_example = False
                st.rerun()

    st.markdown('<span class="step-badge">① 현장 상황 입력</span>', unsafe_allow_html=True)
    user_text = st.text_area(
        "상황 입력", value=st.session_state.user_text, height=200,
        placeholder="예) 오늘 오전 10시 30분쯤 PM21 프레스 센터롤에서 DRIVE FAULT 알람이 울렸어요...",
        label_visibility="collapsed")
    st.session_state.user_text = user_text
    cc = len(user_text.strip())
    st.caption(f"✏️ {cc}자 입력" + (" — 최소 30자 이상 작성해 주세요." if cc < 30 else " ✓"))

    st.markdown('<span class="step-badge">② 발생유형 선택</span>', unsafe_allow_html=True)
    occ = st.radio("발생유형", ["최초", "재발"],
                   index=0 if st.session_state.occurrence_type == "최초" else 1,
                   horizontal=True, label_visibility="collapsed")
    st.session_state.occurrence_type = occ

    st.divider()
    b1, b2, _ = st.columns([2, 1, 5])
    with b1:
        _has_key = (st.session_state.google_api_key if _is_gemini(st.session_state.model)
                    else st.session_state.api_key)
        go = st.button("🤖 보고서 만들기", type="primary", use_container_width=True,
                       disabled=not _has_key)
    with b2:
        if st.button("예시 보기", use_container_width=True):
            st.session_state.show_example = True
            st.session_state.first_visit = True
            st.rerun()

    if go:
        if cc < 30:
            st.error("⚠️ 조금 더 자세히 작성해 주세요. (최소 30자 이상)")
        else:
            with st.spinner("⏳ AI가 보고서 항목을 분석하고 있습니다..."):
                try:
                    use_key = (st.session_state.google_api_key if _is_gemini(st.session_state.model)
                               else st.session_state.api_key)
                    result = extract_report_data(user_text, occ, use_key, st.session_state.model)
                    result = {
                        k: ("\n".join(v) if isinstance(v, list) else str(v or ""))
                        for k, v in result.items()
                    }
                    st.session_state.extracted_data = result
                    st.session_state.edit_mode = {}
                    st.session_state.step = "preview"
                    st.rerun()
                except openai.AuthenticationError:
                    st.error("❌ OpenAI API 키가 올바르지 않습니다.")
                except openai.RateLimitError:
                    st.error("❌ API 사용 한도 초과. 잠시 후 다시 시도해 주세요.")
                except Exception as e:
                    st.error(f"❌ 오류: {e}")

# ── STEP 2: 미리보기/수정 ─────────────────────────────────
elif st.session_state.step == "preview":
    data = st.session_state.extracted_data
    st.markdown(
        '<div class="success-banner">✅ AI가 보고서 항목을 추출했습니다. 확인 후 수정하세요.</div>',
        unsafe_allow_html=True)
    st.markdown('<span class="step-badge">③ 항목 미리보기 및 수정</span>', unsafe_allow_html=True)

    cl, cr = st.columns(2)
    for idx, (fk, fl, multi) in enumerate(FIELDS):
        col = cl if idx % 2 == 0 else cr
        ek = f"edit_{fk}"
        with col:
            st.markdown(f"**{fl}**")
            if st.session_state.edit_mode.get(ek):
                kwargs = {"height": 130} if multi else {}
                nv = (st.text_area if multi else st.text_input)(
                    fl, value=data.get(fk, ""), key=f"inp_{fk}",
                    label_visibility="collapsed", **kwargs)
                s1, s2 = st.columns(2)
                with s1:
                    if st.button("💾 저장", key=f"sv_{fk}", use_container_width=True):
                        st.session_state.extracted_data[fk] = nv
                        st.session_state.edit_mode[ek] = False
                        st.rerun()
                with s2:
                    if st.button("취소", key=f"cn_{fk}", use_container_width=True):
                        st.session_state.edit_mode[ek] = False
                        st.rerun()
            else:
                raw_val = data.get(fk, "") or ""
                val = "\n".join(raw_val) if isinstance(raw_val, list) else str(raw_val)
                disp = (val.replace("\n", "<br>") if val.strip()
                        else '<span style="color:#aaa">미입력</span>')
                st.markdown(
                    f'<div class="report-card"><div class="report-card-value">{disp}</div></div>',
                    unsafe_allow_html=True)
                if st.button("✏️ 수정", key=f"eb_{fk}", use_container_width=True):
                    st.session_state.edit_mode[ek] = True
                    st.rerun()

    st.divider()
    p1, p2, _ = st.columns([2, 2, 4])
    with p1:
        if st.button("📊 PPT 생성하기", type="primary", use_container_width=True):
            with st.spinner("⏳ PPT 파일을 생성하고 있습니다..."):
                try:
                    st.session_state.ppt_bytes = create_ppt(
                        st.session_state.extracted_data,
                        st.session_state.occurrence_type)
                    st.session_state.step = "download"
                    st.rerun()
                except Exception as e:
                    st.error(f"❌ 파일 생성 실패: {e}")
    with p2:
        if st.button("← 다시 입력하기", use_container_width=True):
            st.session_state.step = "input"
            st.session_state.extracted_data = None
            st.rerun()

# ── STEP 3: 다운로드 ──────────────────────────────────────
elif st.session_state.step == "download":
    data = st.session_state.extracted_data
    st.markdown(
        '<div class="success-banner">🎉 PPT 보고서가 성공적으로 생성되었습니다!</div>',
        unsafe_allow_html=True)

    equip = (data.get("equipment") or "설비").replace(" ", "_")
    fname = f"{equip}_공정이상보고서_{datetime.now().strftime('%Y%m%d')}.pptx"

    d1, d2, _ = st.columns([2, 2, 4])
    with d1:
        st.download_button(
            "📥 PPT 다운로드", data=st.session_state.ppt_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary", use_container_width=True)
    with d2:
        if st.button("🔄 새 보고서 작성", use_container_width=True):
            for k in ["step", "extracted_data", "user_text", "edit_mode", "ppt_bytes"]:
                st.session_state[k] = _def.get(k)
            st.rerun()

    st.divider()
    st.info(
        "💡 **다음 단계**\n"
        "- 발생원인 칸에 관련 사진·다이어그램을 직접 삽입해 주세요.\n"
        "- 결재란에 서명을 추가하면 보고서가 완성됩니다.")
    with st.expander("📋 생성된 내용 확인"):
        st.json(data)
