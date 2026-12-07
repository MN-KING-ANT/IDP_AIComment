import base64
import io
import re
import fitz  # PyMuPDF
import streamlit as st
from openai import OpenAI
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from pptx import Presentation
from pptx.util import Inches as PptInches, Pt as PptPt
from pptx.dml.color import RGBColor as PptRGBColor

# ==========================================
# 1. 기본 페이지 설정 & 비밀번호 잠금
# ==========================================
st.set_page_config(
    page_title="IDP FastFacts AI Insight Analyzer",
    page_icon="📊",
    layout="wide",
)


def check_password():
    """st.secrets에 APP_PASSWORD가 설정되어 있으면 접근을 제한합니다."""
    app_pw = st.secrets.get("APP_PASSWORD", None)
    if not app_pw:
        return True  # 비밀번호 미설정(로컬 테스트 등) 시 통과

    if st.session_state.get("authenticated", False):
        return True

    st.title("🔒 IDP FastFacts AI 분석기")
    pw = st.text_input("접속 비밀번호를 입력하세요.", type="password")
    if st.button("로그인"):
        if pw == app_pw:
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("비밀번호가 올바르지 않습니다.")
    return False


if not check_password():
    st.stop()


# ==========================================
# 2. PDF 처리 유틸리티 (이미지 렌더링 + 메타데이터 추출)
# ==========================================
@st.cache_data(show_spinner=False)
def parse_pdf_pages(file_bytes: bytes, dpi: int = 150):
    """PDF의 각 페이지를 PNG 바이트와 텍스트 메타데이터로 변환합니다."""
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    pages = []
    for idx, page in enumerate(doc):
        # 차트 색상/숫자 정확도를 위해 이미지로 렌더링
        pix = page.get_pixmap(dpi=dpi)
        img_bytes = pix.tobytes("png")
        raw_text = page.get_text("text")

        # 소표본 경고(Base < 30) 및 Base 숫자 자동 탐지
        base_match = re.search(r"Base\s*=\s*(\d+)", raw_text, re.IGNORECASE)
        base_n = int(base_match.group(1)) if base_match else None
        is_low_base = (
            "base is under 30" in raw_text.lower()
            or (base_n is not None and base_n < 30)
        )

        # 장표 제목 추정 (첫 줄 또는 주요 텍스트)
        lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
        preview_title = lines[0][:45] if lines else f"Page {idx + 1}"

        pages.append(
            {
                "page_num": idx + 1,
                "img_bytes": img_bytes,
                "raw_text": raw_text,
                "base_n": base_n,
                "is_low_base": is_low_base,
                "preview_title": preview_title,
            }
        )
    doc.close()
    return pages


def img_to_b64(img_bytes: bytes) -> str:
    return base64.b64encode(img_bytes).decode("utf-8")


# ==========================================
# 3. AI 분석 함수 (Vision 페이지 분석 + 종합 전략 보고서)
# ==========================================
def analyze_single_page(
    client: OpenAI,
    model: str,
    page_info: dict,
    research_context: str,
    prev_context: str,
    extra_instruction: str = "",
) -> str:
    """단일 슬라이드 이미지를 Vision 모델로 정밀 분석합니다."""
    system_prompt = """당신은 글로벌 시장조사기관(Ipsos)의 시니어 정량 리서처이자 전략 컨설턴트입니다.
첨부된 FastFacts 결과 슬라이드 이미지를 보고, 단순 수치 낭독이 아닌 '의사결정에 바로 쓸 수 있는 날카로운 코멘트'를 작성하십시오.

[분석 원칙 - 반드시 준수]
1. 이미지의 차트 색상과 범례(Legend)를 정확히 대조하여 수치를 읽으십시오. 절대 항목과 수치를 혼동하지 마십시오.
2. 5점 척도 문항은 반드시 Top-2-Box(긍정 합계)와 Bottom-2-Box(부정 합계)를 직접 계산해 핵심 경향을 압축하십시오.
3. 수치 응답(금액, 횟수 등)은 평균(Mean)뿐 아니라 0원/무응답 비율, 최빈 구간, 극단치(Outlier)로 인한 평균 왜곡 여부를 반드시 짚으십시오.
4. [직전 장표 맥락]과 동일한 주제군(예: 이용률 → 결제/만족도, 인식 → 실제 행동)이라면, 반드시 앞 문항과 연결해 '퍼널 이탈(Funnel Drop)'이나 '태도-행동 괴리(Say-Do Gap)'를 포착하십시오.
5. Base가 30 미만인 소표본 장표라면, 과도한 일반화를 피하고 "(※ Base=N으로 소표본이므로 참고 수준 해석 필요)"를 명시하십시오.
6. 인구통계/조사개요 장표라면 간결하게 표본 구성 특징만 요약하십시오.
7. 첨부된 이미지와 직전 맥락에 근거하지 않은 외부 추측은 금지합니다.

[출력 포맷 - 반드시 이 마크다운 구조를 유지]
### [핵심 메시지를 담은 1줄 헤드라인 (Action Title)]
* **핵심 발견 (Key Findings):**
  * (정확한 수치·T2B/B2B·분포 특징을 포함한 핵심 팩트 1~2개)
  * (직전 장표와 연결되는 퍼널/괴리 발견점이 있다면 여기에 명시)
* **시사점 (So-What):**
  * (이 데이터가 비즈니스·마케팅·소비자 심리 관점에서 무엇을 의미하는지 1~2개)
"""

    user_prompt = f"""[분석 대상] 슬라이드 {page_info['page_num']}페이지
[조사 배경 및 분석 관점] {research_context if research_context.strip() else "일반 한국 소비자 트렌드 및 비즈니스 시사점 도출"}
[직전 장표 맥락 (연계 문항일 때만 연결 해석)]
{prev_context if prev_context else "없음 (첫 분석 장표)"}
"""
    if extra_instruction.strip():
        user_prompt += f"\n[추가 수정 요청사항]\n{extra_instruction.strip()}"

    response = client.chat.completions.create(
        model=model,
        temperature=0.3,
        messages=[
            {"role": "system", "content": system_prompt},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": user_prompt},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/png;base64,{img_to_b64(page_info['img_bytes'])}",
                            "detail": "high",
                        },
                    },
                ],
            },
        ],
    )
    return response.choices[0].message.content.strip()


def generate_strategy_report(
    client: OpenAI, model: str, page_insights: dict, research_context: str
) -> str:
    """페이지별 분석 결과를 취합해 거시적 종합 전략 보고서를 생성합니다."""
    combined = "\n\n".join(
        [f"--- [Page {p}] ---\n{txt}" for p, txt in sorted(page_insights.items())]
    )

    system_prompt = """당신은 글로벌 탑티어 전략 컨설턴트이자 리서치 디렉터입니다.
아래에 정리된 설문 장표별 분석 결과를 종합하여, 개별 문항을 뛰어넘는 '경영진 보고용 종합 전략 리포트'를 작성하십시오.

[작성 지침]
- 개별 문항을 페이지 순서대로 다시 요약하지 말고, 데이터를 관통하는 핵심 테마 3~4개로 재구조화하십시오.
- 서로 다른 문항 간의 모순(Say-Do Gap), 퍼널 병목, 소비자 심리의 이중성에 집중하십시오.
- 모든 근거는 제공된 장표별 분석 수치(페이지 번호 병기)에만 기반하십시오.

[필수 목차]
## 1. Executive Summary (조사 핵심 요약)
## 2. 핵심 진단: 데이터가 드러내는 소비자의 이중성과 모순
## 3. 주제별 심층 분석 (핵심 테마 3~4개)
## 4. 실행 가능한 전략적 제언 (Actionable Recommendations)
"""

    user_prompt = f"""[조사 배경 및 관점]
{research_context if research_context.strip() else "한국 소비자 인식 및 행동 조사 종합 분석"}

[장표별 분석 결과]
{combined}
"""
    response = client.chat.completions.create(
        model=model,
        temperature=0.4,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
    )
    return response.choices[0].message.content.strip()


# ==========================================
# 4. Word(.docx) & PowerPoint(.pptx) 내보내기
# ==========================================
def build_docx(pages_map: dict, page_insights: dict, strategy_report: str, include_images: bool = True) -> bytes:
    doc = Document()

    # 기본 폰트 설정
    style = doc.styles["Normal"]
    style.font.name = "Malgun Gothic"
    style.font.size = Pt(10)

    title = doc.add_heading("IDP FastFacts AI 분석 보고서", level=0)
    title.runs[0].font.color.rgb = RGBColor(0x00, 0x33, 0x66)

    # 종합 전략 보고서가 있으면 먼저 배치
    if strategy_report:
        doc.add_heading("Part 1. 종합 전략 분석 (Executive Summary)", level=1)
        for line in strategy_report.splitlines():
            line = line.strip()
            if not line:
                continue
            if line.startswith("## "):
                doc.add_heading(line.replace("## ", ""), level=2)
            elif line.startswith("### "):
                doc.add_heading(line.replace("### ", ""), level=3)
            elif line.startswith(("- ", "* ")):
                doc.add_paragraph(line[2:].replace("**", ""), style="List Bullet")
            else:
                doc.add_paragraph(line.replace("**", ""))
        doc.add_page_break()

    # 페이지별 인사이트
    doc.add_heading("Part 2. 장표별 상세 인사이트", level=1)
    for p_num in sorted(page_insights.keys()):
        doc.add_heading(f"Page {p_num}", level=2)
        if include_images and p_num in pages_map:
            doc.add_picture(io.BytesIO(pages_map[p_num]["img_bytes"]), width=Inches(5.8))

        for line in page_insights[p_num].splitlines():
            line = line.strip()
            if not line:
                continue
            if line.startswith("### "):
                p = doc.add_paragraph()
                run = p.add_run(line.replace("### ", "").replace("**", ""))
                run.bold = True
                run.font.size = Pt(11.5)
                run.font.color.rgb = RGBColor(0x00, 0x55, 0x87)
            elif line.startswith(("- ", "* ")):
                doc.add_paragraph(line[2:].replace("**", ""), style="List Bullet")
            else:
                doc.add_paragraph(line.replace("**", ""))
        doc.add_paragraph("")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_pptx(pages_map: dict, page_insights: dict) -> bytes:
    """16:9 와이드스크린 PPTX: 왼쪽 장표 이미지, 오른쪽 AI 코멘트 박스"""
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)
    blank_layout = prs.slide_layouts[6]

    for p_num in sorted(page_insights.keys()):
        slide = prs.slides.add_slide(blank_layout)
        comment_text = page_insights[p_num]
        lines = [ln.strip() for ln in comment_text.splitlines() if ln.strip()]

        # 헤드라인 추출
        headline = f"Page {p_num} 인사이트"
        body_lines = []
        for ln in lines:
            if ln.startswith("### "):
                headline = ln.replace("### ", "").replace("**", "")
            else:
                body_lines.append(ln.replace("**", ""))

        # 상단 타이틀 박스
        title_box = slide.shapes.add_textbox(PptInches(0.4), PptInches(0.25), PptInches(12.5), PptInches(0.75))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p_t = tf_title.paragraphs[0]
        p_t.text = f"[P.{p_num}] {headline}"
        p_t.font.name = "Malgun Gothic"
        p_t.font.size = PptPt(18)
        p_t.font.bold = True
        p_t.font.color.rgb = PptRGBColor(0x00, 0x25, 0x54)

        # 왼쪽: 원본 슬라이드 이미지
        if p_num in pages_map:
            slide.shapes.add_picture(
                io.BytesIO(pages_map[p_num]["img_bytes"]),
                PptInches(0.4),
                PptInches(1.2),
                width=PptInches(7.4),
            )

        # 오른쪽: AI 코멘트 텍스트 박스
        comment_box = slide.shapes.add_textbox(PptInches(8.0), PptInches(1.2), PptInches(4.9), PptInches(5.8))
        tf_body = comment_box.text_frame
        tf_body.word_wrap = True

        for idx, bl in enumerate(body_lines):
            p_b = tf_body.paragraphs[0] if idx == 0 else tf_body.add_paragraph()
            is_sub = bl.startswith(("* ", "- "))
            clean_txt = bl[2:] if is_sub else bl
            p_b.text = f"• {clean_txt}" if is_sub else clean_txt
            p_b.font.name = "Malgun Gothic"
            p_b.font.size = PptPt(11.5)
            p_b.space_after = PptPt(6)
            if "핵심 발견" in clean_txt or "시사점" in clean_txt:
                p_b.font.bold = True
                p_b.font.color.rgb = PptRGBColor(0x00, 0x6B, 0x76)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# 5. 메인 UI & 사이드바 설정
# ==========================================
with st.sidebar:
    st.header("⚙️ 분석 설정")

    # API 키: Secrets 우선, 없을 때만 직접 입력창 표시
    api_key = st.secrets.get("OPENAI_API_KEY", None)
    if not api_key:
        api_key = st.text_input("OpenAI API Key", type="password", placeholder="sk-...")
    else:
        st.success("API Key 로드 완료 (Secrets)")

    model_choice = st.selectbox(
        "AI 모델 선택",
        options=["gpt-4o", "gpt-4o-mini"],
        index=0,
        help="깊은 인사이트와 정밀한 차트 해석은 gpt-4o 권장 (40p 기준 약 1,000원 내외). 빠른 테스트는 gpt-4o-mini 권장.",
    )

    research_context = st.text_area(
        "조사 배경 / 분석 관점 (선택)",
        placeholder="예: 2026 한국 소비자 트렌드 조사. 유통·플랫폼 마케터 관점에서 시사점을 도출해 줘.",
        height=110,
    )

    st.divider()
    skip_low_base = st.checkbox("소표본(Base < 30) 페이지 기본 제외", value=True)
    include_img_in_docx = st.checkbox("Word 다운로드 시 차트 이미지 포함", value=True)
    st.caption("⚠️ 결과물은 AI가 분석한 초안이며, 공식 리서치 의견과 무관합니다.")

# 메인 타이틀
st.title("📊 IDP FastFacts AI 인사이트 분석기")
st.caption("PDF 슬라이드를 Vision AI로 직접 읽어 도넛 차트·워드클라우드·연계 문항의 심층 인사이트를 생성합니다.")

uploaded_file = st.file_uploader("IDP 결과 PDF 파일을 업로드하세요", type=["pdf"])

if uploaded_file:
    # 새 파일 업로드 시 세션 상태 초기화
    file_sig = f"{uploaded_file.name}_{uploaded_file.size}"
    if st.session_state.get("file_sig") != file_sig:
        st.session_state["file_sig"] = file_sig
        st.session_state["page_insights"] = {}
        st.session_state["strategy_report"] = ""

    with st.spinner("PDF 페이지를 이미지로 변환하고 구조를 파악하는 중..."):
        pages = parse_pdf_pages(uploaded_file.getvalue())
    pages_map = {p["page_num"]: p for p in pages}

    total_pages = len(pages)
    low_base_pages = [p["page_num"] for p in pages if p["is_low_base"]]

    # 문서 요약 메트릭
    c1, c2, c3 = st.columns(3)
    c1.metric("총 슬라이드 수", f"{total_pages}p")
    c2.metric("소표본(Base < 30) 감지", f"{len(low_base_pages)}p", help=f"해당 페이지: {low_base_pages}")
    c3.metric("분석 완료 장표", f"{len(st.session_state['page_insights'])}p")

    # 분석 대상 페이지 범위 선택
    with st.expander("📌 분석할 페이지 범위 선택 (인구통계·소표본 건너뛰기 가능)", expanded=True):
        col_r1, col_r2 = st.columns([2, 3])
        with col_r1:
            start_p, end_p = st.slider(
                "분석 페이지 범위",
                min_value=1,
                max_value=total_pages,
                value=(1, total_pages),
            )
        default_selected = [
            p["page_num"]
            for p in pages
            if start_p <= p["page_num"] <= end_p
            and not (skip_low_base and p["is_low_base"])
        ]
        with col_r2:
            selected_pages = st.multiselect(
                "최종 분석 대상 페이지 (개별 추가/제거 가능)",
                options=[p["page_num"] for p in pages],
                default=default_selected,
            )

    # 실행 버튼 영역
    btn_col1, btn_col2 = st.columns(2)
    run_pages_btn = btn_col1.button("🚀 선택한 페이지 AI 코멘트 생성", type="primary", use_container_width=True)
    run_strategy_btn = btn_col2.button(
        "🧠 종합 전략 보고서 생성 (페이지 분석 후 실행)",
        use_container_width=True,
        disabled=(len(st.session_state["page_insights"]) == 0),
    )

    if run_pages_btn:
        if not api_key:
            st.error("사이드바에 OpenAI API Key를 입력하거나 Secrets에 등록해 주세요.")
        elif not selected_pages:
            st.warning("분석할 페이지를 1개 이상 선택해 주세요.")
        else:
            client = OpenAI(api_key=api_key)
            progress = st.progress(0)
            status = st.empty()

            sorted_targets = sorted(selected_pages)
            recent_summaries = []  # 직전 2개 장표 맥락 저장용

            for i, p_num in enumerate(sorted_targets):
                status.info(f"⏳ Page {p_num} 분석 중... ({i + 1}/{len(sorted_targets)})")
                prev_ctx = "\n\n".join(recent_summaries[-2:])
                try:
                    insight = analyze_single_page(
                        client=client,
                        model=model_choice,
                        page_info=pages_map[p_num],
                        research_context=research_context,
                        prev_context=prev_ctx,
                    )
                    st.session_state["page_insights"][p_num] = insight
                    recent_summaries.append(f"[Page {p_num}]\n{insight}")
                except Exception as e:
                    st.error(f"Page {p_num} 분석 중 오류 발생: {e}")
                progress.progress((i + 1) / len(sorted_targets))

            status.success("✅ 선택한 모든 페이지의 코멘트 생성이 완료되었습니다!")
            st.rerun()

    if run_strategy_btn:
        if not api_key:
            st.error("OpenAI API Key가 필요합니다.")
        else:
            client = OpenAI(api_key=api_key)
            with st.spinner("🧠 전체 장표의 맥락을 엮어 종합 전략 보고서를 작성하는 중..."):
                st.session_state["strategy_report"] = generate_strategy_report(
                    client=client,
                    model=model_choice,
                    page_insights=st.session_state["page_insights"],
                    research_context=research_context,
                )
            st.success("✅ 종합 전략 보고서 작성 완료!")

    # ==========================================
    # 6. 결과 확인, 개별 수정 및 다운로드 탭
    # ==========================================
    if st.session_state["page_insights"]:
        st.divider()

        # 다운로드 버튼 바
        dl1, dl2 = st.columns(2)
        docx_bytes = build_docx(
            pages_map,
            st.session_state["page_insights"],
            st.session_state["strategy_report"],
            include_images=include_img_in_docx,
        )
        pptx_bytes = build_pptx(pages_map, st.session_state["page_insights"])

        dl1.download_button(
            "📥 Word 보고서 다운로드 (.docx)",
            data=docx_bytes,
            file_name="IDP_AI_Insights.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        dl2.download_button(
            "📊 PPTX 슬라이드 초안 다운로드 (.pptx)",
            data=pptx_bytes,
            file_name="IDP_AI_Insights.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )

        tab1, tab2 = st.tabs(["📑 장표별 코멘트 검수 & 수정", "🧠 종합 전략 보고서"])

        with tab1:
            for p_num in sorted(st.session_state["page_insights"].keys()):
                p_info = pages_map[p_num]
                badge = " ⚠️ 소표본(Base<30)" if p_info["is_low_base"] else ""
                with st.expander(f"Page {p_num}{badge} — {p_info['preview_title']}", expanded=True):
                    col_img, col_txt = st.columns([1.15, 1])
                    with col_img:
                        st.image(p_info["img_bytes"], use_container_width=True)
                    with col_txt:
                        # 직접 텍스트 수정 가능
                        edited = st.text_area(
                            f"Page {p_num} 코멘트 (직접 편집 가능)",
                            value=st.session_state["page_insights"][p_num],
                            height=280,
                            key=f"edit_{p_num}",
                        )
                        st.session_state["page_insights"][p_num] = edited

                        # 개별 페이지 재생성 기능
                        re_inst = st.text_input(
                            "이 페이지만 추가 지시로 다시 쓰기 (선택)",
                            placeholder="예: 20대 타겟 관점으로 시사점을 더 날카롭게 써줘",
                            key=f"inst_{p_num}",
                        )
                        if st.button(f"🔄 Page {p_num} 다시 분석", key=f"regen_{p_num}"):
                            if not api_key:
                                st.error("API Key가 필요합니다.")
                            else:
                                client = OpenAI(api_key=api_key)
                                # 직전 페이지가 분석되어 있으면 맥락으로 활용
                                prev_ctx = st.session_state["page_insights"].get(p_num - 1, "")
                                with st.spinner(f"Page {p_num} 재분석 중..."):
                                    new_comment = analyze_single_page(
                                        client=client,
                                        model=model_choice,
                                        page_info=p_info,
                                        research_context=research_context,
                                        prev_context=prev_ctx,
                                        extra_instruction=re_inst,
                                    )
                                st.session_state["page_insights"][p_num] = new_comment
                                st.rerun()

        with tab2:
            if st.session_state["strategy_report"]:
                st.markdown(st.session_state["strategy_report"])
            else:
                st.info("상단의 '🧠 종합 전략 보고서 생성' 버튼을 누르면 전체 장표를 엮은 종합 리포트가 여기에 표시됩니다.")
