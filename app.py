import io
import json
import re
import time
import fitz  # PyMuPDF
import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from pptx import Presentation
from pptx.util import Inches as PptInches, Pt as PptPt
from pptx.dml.color import RGBColor as PptRGBColor

# ==========================================
# 1. 페이지 기본 설정 & 안전한 Secrets 조회
# ==========================================
st.set_page_config(
    page_title="IDP FastFacts AI 분석기 (주제별 그룹핑)",
    page_icon="📊",
    layout="wide",
)


def get_secret(key: str, default=None):
    try:
        return st.secrets.get(key, default)
    except Exception:
        return default


def check_password():
    app_pw = get_secret("APP_PASSWORD")
    if not app_pw:
        return True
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
# 2. PDF 파싱 & 페이지 범위 유틸리티
# ==========================================
def extract_clean_title(raw_text: str, page_num: int) -> str:
    """도넛 차트 숫자/범례를 건너뛰고 실제 문항 제목 텍스트를 깔끔하게 추정합니다."""
    skip_patterns = [
        r"^ipsos$",
        r"^base\s*=",
        r"^note:",
        r"^\d+(\.\d+)?%?$",
        r"^[\d\s%.,|-]+$",
    ]
    candidates = []
    for ln in raw_text.splitlines():
        s = ln.strip()
        if not s or len(s) <= 1:
            continue
        if any(re.match(pat, s, re.IGNORECASE) for pat in skip_patterns):
            continue
        candidates.append(s)

    if not candidates:
        return f"Page {page_num}"

    # 물음표가 포함된 문장(실제 질문)이 있으면 최우선 채택
    for idx, c in enumerate(candidates[:6]):
        if "?" in c or "습니까" in c or "나요" in c or "주세요" in c:
            # 줄바꿈으로 잘린 질문은 직전 줄과 합침
            if idx > 0 and len(candidates[idx - 1]) > 8 and len(c) < 35:
                return f"{candidates[idx - 1]} {c}"[:75]
            return c[:75]

    return candidates[0][:75]


@st.cache_data(show_spinner=False)
def parse_pdf_pages(file_bytes: bytes, dpi: int = 150):
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    pages = []
    for idx, page in enumerate(doc):
        pix = page.get_pixmap(dpi=dpi)
        img_bytes = pix.tobytes("png")
        raw_text = page.get_text("text")

        base_match = re.search(r"Base\s*=\s*(\d+)", raw_text, re.IGNORECASE)
        base_n = int(base_match.group(1)) if base_match else None
        is_low_base = (
            "base is under 30" in raw_text.lower()
            or (base_n is not None and base_n < 30)
        )

        pages.append(
            {
                "page_num": idx + 1,
                "img_bytes": img_bytes,
                "raw_text": raw_text,
                "base_n": base_n,
                "is_low_base": is_low_base,
                "preview_title": extract_clean_title(raw_text, idx + 1),
            }
        )
    doc.close()
    return pages


def parse_page_range(range_str, max_page: int) -> list[int]:
    """'9-12', '23-24, 26', '16~19' 같은 문자열을 정렬된 페이지 번호 리스트로 변환합니다."""
    if not range_str or pd.isna(range_str):
        return []
    text = str(range_str).replace("~", "-").replace("，", ",").strip()
    result = set()

    for token in text.split(","):
        token = token.strip()
        if not token:
            continue
        if "-" in token:
            parts = token.split("-", 1)
            if parts[0].strip().isdigit() and parts[1].strip().isdigit():
                a, b = int(parts[0].strip()), int(parts[1].strip())
                if a > b:
                    a, b = b, a
                for p in range(max(1, a), min(max_page, b) + 1):
                    result.add(p)
        elif token.isdigit():
            p = int(token)
            if 1 <= p <= max_page:
                result.add(p)

    return sorted(result)


# ==========================================
# 3. Gemini 호출 함수 (자동 그룹핑 / 그룹 분석 / 전략 보고서)
# ==========================================
def call_gemini_with_retry(
    client: genai.Client,
    model: str,
    contents: list,
    system_prompt: str,
    json_mode: bool = False,
    max_retries: int = 2,
) -> str:
    for attempt in range(max_retries + 1):
        try:
            cfg_kwargs = {"system_instruction": system_prompt}
            if json_mode:
                cfg_kwargs["response_mime_type"] = "application/json"

            response = client.models.generate_content(
                model=model,
                contents=contents,
                config=types.GenerateContentConfig(**cfg_kwargs),
            )
            return (response.text or "").strip()
        except Exception as e:
            err_msg = str(e)
            if ("429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg) and attempt < max_retries:
                wait_sec = 20 * (attempt + 1)
                st.toast(f"⏳ 무료 API 속도 제한 감지 — {wait_sec}초 후 자동 재시도합니다...")
                time.sleep(wait_sec)
            else:
                raise e
    return ""


def auto_group_pages_with_ai(api_key: str, model: str, pages: list[dict]) -> list[dict]:
    """문항 제목 텍스트만 1회 호출해 흐름이 맞는 주제별 그룹 초안을 생성합니다."""
    client = genai.Client(api_key=api_key)

    toc_lines = []
    for p in pages:
        base_str = f"Base={p['base_n']}" if p["base_n"] else "Base=없음"
        low_tag = " [소표본 Base<30]" if p["is_low_base"] else ""
        toc_lines.append(f"Page {p['page_num']} ({base_str}{low_tag}): {p['preview_title']}")

    sys_prompt = """당신은 정량 시장조사 설문 설계 전문가입니다.
주어진 설문 결과 PDF 목차를 보고, 동일한 주제·흐름으로 이어지는 문항끼리 묶어 JSON 배열로 반환하십시오.

[그룹핑 규칙]
1. 조사 개요 및 인구통계(연령, 성별, 지역 등) 장표는 하나의 그룹으로 묶고 "포함": false로 설정하십시오.
2. 본 문항은 같은 주제군끼리 묶으십시오 (한 그룹당 가급적 2~6페이지 권장).
3. [소표본 Base<30]이 표시된 페이지는 해당 그룹의 페이지 범위에서 제외하십시오 (예: 23, 24, 26만 포함하고 25는 제외 -> "23-24, 26").
4. 반드시 아래 스키마의 JSON 배열만 출력하십시오.
[
  {"포함": false, "그룹명": "조사 개요 및 인구통계", "페이지": "1-6"},
  {"포함": true, "그룹명": "주제명", "페이지": "7-8"}
]
"""

    raw = call_gemini_with_retry(
        client=client,
        model=model,
        contents=["\n".join(toc_lines)],
        system_prompt=sys_prompt,
        json_mode=True,
    )

    match = re.search(r"\[.*\]", raw, re.DOTALL)
    parsed = json.loads(match.group(0) if match else raw)

    rows = []
    for item in parsed:
        rows.append(
            {
                "포함": bool(item.get("포함", True)),
                "그룹명": str(item.get("그룹명", "무제 그룹")),
                "페이지": str(item.get("페이지", "")),
            }
        )
    return rows


GROUP_SYSTEM_PROMPT = """당신은 글로벌 시장조사기관의 시니어 정량 리서처이자 전략 컨설턴트입니다.
사용자가 같은 주제 흐름으로 묶어 전달한 FastFacts 결과 슬라이드 이미지들을 함께 보고,
문항 간 맥락이 살아있는 '그룹 종합 인사이트'와 '개별 장표별 코멘트'를 작성하십시오.

[분석 원칙 - 반드시 준수]
1. 이미지의 차트 색상과 범례(Legend)를 정확히 대조하여 수치를 읽으십시오. 항목과 수치를 절대 혼동하지 마십시오.
2. 5점 척도 문항은 반드시 Top-2-Box(긍정 합계)와 Bottom-2-Box(부정 합계)를 직접 계산해 핵심 경향을 압축하십시오.
3. 수치 응답(금액, 횟수 등)은 평균(Mean)뿐 아니라 0원/무응답 비율, 최빈 구간, 극단치(Outlier)로 인한 평균 왜곡 여부를 짚으십시오.
4. 같은 그룹으로 묶인 문항들 사이의 '퍼널 이탈(Funnel Drop)', '태도-행동 괴리(Say-Do Gap)', '경험자 vs 비경험자 격차'를 적극적으로 연결해 해석하십시오.
5. Base가 30 미만인 소표본 장표라면 "(※ Base=N으로 소표본이므로 참고 수준 해석 필요)"를 명시하십시오.
6. 첨부 이미지에 없는 외부 추측은 금지합니다.

[출력 형식 - 매우 중요]
반드시 아래 태그 형식을 정확히 지켜 출력하십시오. 인사말이나 서론은 쓰지 마십시오.

(요청 페이지가 2장 이상인 경우에만 맨 위에 1회 작성)
[[GROUP_SUMMARY]]
* **핵심 흐름 요약:** (이 그룹의 문항들을 관통하는 1~2문장 핵심 메시지)
* **문항 간 연결 발견점 (Funnel / Gap):** (예: P.X의 높은 이용률 대비 P.Y의 낮은 결제율 등 교차 해석 1~2개)
* **섹션 전략 시사점:** (이 주제에서 도출되는 실무 액션 1개)

(이어서 요청받은 모든 페이지에 대해 순서대로 작성)
[[PAGE_번호]]
### [핵심 메시지를 담은 1줄 헤드라인 (Action Title)]
* **핵심 발견 (Key Findings):**
  * (정확한 수치·T2B/B2B·분포 특징을 포함한 핵심 팩트 1~2개)
  * (그룹 내 다른 페이지와 연결되는 맥락이 있다면 명시)
* **시사점 (So-What):**
  * (비즈니스·마케팅·소비자 심리 관점의 해석 1~2개)
"""

STRATEGY_SYSTEM_PROMPT = """당신은 글로벌 탑티어 전략 컨설턴트이자 리서치 디렉터입니다.
아래에 주제 그룹별로 정리된 설문 분석 결과를 종합하여, 경영진 보고에 바로 활용할 수 있는 '종합 전략 리포트'를 작성하십시오.

[작성 지침]
- 개별 문항을 순서대로 단순 요약하지 말고, 서로 다른 주제 그룹을 넘나드는 거시적 소비자 패턴 3~4개로 재구조화하십시오.
- 소비자의 이중성, 태도-행동 모순(Say-Do Gap), 시장 기회 영역에 집중하십시오.
- 모든 주장은 제공된 분석 수치(페이지 번호 병기)에만 근거하십시오.

[필수 목차]
## 1. Executive Summary (조사 핵심 요약)
## 2. 핵심 진단: 데이터가 드러내는 소비자의 이중성과 모순
## 3. 주제별 심층 분석 (핵심 테마 3~4개)
## 4. 실행 가능한 전략적 제언 (Actionable Recommendations)
"""


def parse_group_response(text: str, expected_pages: list[int]) -> tuple[str, dict[int, str]]:
    """[[GROUP_SUMMARY]]와 [[PAGE_N]] 블록을 분리합니다."""
    group_summary = ""
    summary_match = re.search(
        r"\[\[GROUP_SUMMARY\]\](.*?)(?=\[\[PAGE_\d+\]\]|$)", text, re.DOTALL
    )
    if summary_match:
        group_summary = summary_match.group(1).strip()

    pattern = re.compile(r"\[\[PAGE_(\d+)\]\]")
    matches = list(pattern.finditer(text))
    parsed_pages = {}

    if not matches:
        if len(expected_pages) == 1:
            parsed_pages[expected_pages[0]] = text.strip()
        else:
            for p in expected_pages:
                parsed_pages[p] = text.strip()
        return group_summary, parsed_pages

    for idx, m in enumerate(matches):
        p_num = int(m.group(1))
        start = m.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        parsed_pages[p_num] = text[start:end].strip()

    for p in expected_pages:
        if p not in parsed_pages:
            parsed_pages[p] = "### (응답 분리 누락)\n* 해당 페이지 코멘트가 누락되었습니다. 아래 '다시 분석' 버튼으로 재실행해 주세요."

    return group_summary, parsed_pages


def analyze_group(
    api_key: str,
    model: str,
    group_name: str,
    group_pages: list[dict],
    research_context: str,
    extra_instruction: str = "",
) -> tuple[str, dict[int, str]]:
    client = genai.Client(api_key=api_key)
    page_nums = [p["page_num"] for p in group_pages]

    intro_text = (
        f"[주제 그룹명] {group_name}\n"
        f"[포함된 페이지] {', '.join(f'Page {n}' for n in page_nums)} (총 {len(page_nums)}장)\n"
        f"[조사 배경 및 분석 관점] {research_context.strip() if research_context.strip() else '한국 소비자 트렌드 및 비즈니스 시사점 도출'}\n"
    )
    if len(page_nums) == 1:
        intro_text += "\n※ 단일 페이지 요청이므로 [[GROUP_SUMMARY]]는 생략하고 [[PAGE_번호]]만 출력하십시오.\n"
    if extra_instruction.strip():
        intro_text += f"\n[추가 수정 지시]\n{extra_instruction.strip()}\n"

    contents = [intro_text]
    for p in group_pages:
        base_note = f" (Base={p['base_n']})" if p["base_n"] else ""
        contents.append(f"\n--- 아래 이미지는 [[PAGE_{p['page_num']}]] 입니다{base_note} ---")
        contents.append(types.Part.from_bytes(data=p["img_bytes"], mime_type="image/png"))

    raw_output = call_gemini_with_retry(
        client=client,
        model=model,
        contents=contents,
        system_prompt=GROUP_SYSTEM_PROMPT,
    )
    return parse_group_response(raw_output, page_nums)


def generate_strategy_report(
    api_key: str,
    model: str,
    analyzed_groups: list[dict],
    group_summaries: dict,
    page_insights: dict,
    research_context: str,
) -> str:
    client = genai.Client(api_key=api_key)
    chunks = []
    for g in analyzed_groups:
        g_name = g["name"]
        chunks.append(f"=== [그룹: {g_name}] ===")
        if group_summaries.get(g_name):
            chunks.append(f"[그룹 종합 요약]\n{group_summaries[g_name]}")
        for p in g["pages"]:
            if p in page_insights:
                chunks.append(f"--- [Page {p}] ---\n{page_insights[p]}")

    prompt = (
        f"[조사 배경 및 관점]\n"
        f"{research_context.strip() if research_context.strip() else '한국 소비자 인식 및 행동 조사 종합 분석'}\n\n"
        f"[주제 그룹별 분석 결과]\n" + "\n\n".join(chunks)
    )
    return call_gemini_with_retry(
        client=client,
        model=model,
        contents=[prompt],
        system_prompt=STRATEGY_SYSTEM_PROMPT,
    )


# ==========================================
# 4. Word(.docx) & PowerPoint(.pptx) 내보내기 (그룹 구조 반영)
# ==========================================
def build_docx(
    pages_map: dict,
    analyzed_groups: list[dict],
    group_summaries: dict,
    page_insights: dict,
    strategy_report: str,
    include_images: bool = True,
) -> bytes:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Malgun Gothic"
    style.font.size = Pt(10)

    title = doc.add_heading("IDP FastFacts AI 분석 보고서", level=0)
    title.runs[0].font.color.rgb = RGBColor(0x00, 0x33, 0x66)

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

    doc.add_heading("Part 2. 주제 그룹별 상세 인사이트", level=1)
    for g in analyzed_groups:
        g_name = g["name"]
        valid_pages = [p for p in g["pages"] if p in page_insights]
        if not valid_pages:
            continue

        h = doc.add_heading(f"Section. {g_name}", level=2)
        h.runs[0].font.color.rgb = RGBColor(0x00, 0x55, 0x87)

        if group_summaries.get(g_name):
            p_lbl = doc.add_paragraph()
            r_lbl = p_lbl.add_run("▶ 섹션 연계 요약")
            r_lbl.bold = True
            for line in group_summaries[g_name].splitlines():
                line = line.strip()
                if not line:
                    continue
                if line.startswith(("- ", "* ")):
                    doc.add_paragraph(line[2:].replace("**", ""), style="List Bullet")
                else:
                    doc.add_paragraph(line.replace("**", ""))

        for p_num in valid_pages:
            doc.add_heading(f"Page {p_num}", level=3)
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


def build_pptx(
    pages_map: dict,
    analyzed_groups: list[dict],
    group_summaries: dict,
    page_insights: dict,
) -> bytes:
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)
    blank_layout = prs.slide_layouts[6]

    for g in analyzed_groups:
        g_name = g["name"]
        valid_pages = [p for p in g["pages"] if p in page_insights]
        if not valid_pages:
            continue

        # 2장 이상 묶인 그룹이면 섹션 요약 슬라이드 삽입
        if group_summaries.get(g_name):
            s_slide = prs.slides.add_slide(blank_layout)
            tb_h = s_slide.shapes.add_textbox(PptInches(0.6), PptInches(0.5), PptInches(12.0), PptInches(0.9))
            tf_h = tb_h.text_frame
            tf_h.word_wrap = True
            p_h = tf_h.paragraphs[0]
            p_h.text = f"SECTION | {g_name} (P.{valid_pages[0]}~P.{valid_pages[-1]})"
            p_h.font.name = "Malgun Gothic"
            p_h.font.size = PptPt(24)
            p_h.font.bold = True
            p_h.font.color.rgb = PptRGBColor(0x00, 0x25, 0x54)

            tb_b = s_slide.shapes.add_textbox(PptInches(0.6), PptInches(1.6), PptInches(12.0), PptInches(5.2))
            tf_b = tb_b.text_frame
            tf_b.word_wrap = True
            s_lines = [ln.strip() for ln in group_summaries[g_name].splitlines() if ln.strip()]
            for idx, sl in enumerate(s_lines):
                p_s = tf_b.paragraphs[0] if idx == 0 else tf_b.add_paragraph()
                clean_s = sl[2:] if sl.startswith(("* ", "- ")) else sl
                p_s.text = f"• {clean_s.replace('**', '')}"
                p_s.font.name = "Malgun Gothic"
                p_s.font.size = PptPt(16)
                p_s.space_after = PptPt(14)

        # 개별 장표 슬라이드
        for p_num in valid_pages:
            slide = prs.slides.add_slide(blank_layout)
            lines = [ln.strip() for ln in page_insights[p_num].splitlines() if ln.strip()]

            headline = f"Page {p_num} 인사이트"
            body_lines = []
            for ln in lines:
                if ln.startswith("### "):
                    headline = ln.replace("### ", "").replace("**", "")
                else:
                    body_lines.append(ln.replace("**", ""))

            title_box = slide.shapes.add_textbox(PptInches(0.4), PptInches(0.25), PptInches(12.5), PptInches(0.75))
            tf_title = title_box.text_frame
            tf_title.word_wrap = True
            p_t = tf_title.paragraphs[0]
            p_t.text = f"[{g_name} | P.{p_num}] {headline}"
            p_t.font.name = "Malgun Gothic"
            p_t.font.size = PptPt(17)
            p_t.font.bold = True
            p_t.font.color.rgb = PptRGBColor(0x00, 0x25, 0x54)

            if p_num in pages_map:
                slide.shapes.add_picture(
                    io.BytesIO(pages_map[p_num]["img_bytes"]),
                    PptInches(0.4),
                    PptInches(1.2),
                    width=PptInches(7.4),
                )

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
# 5. 사이드바 & 메인 UI
# ==========================================
with st.sidebar:
    st.header("⚙️ 무료 Gemini 설정")

    api_key = get_secret("GEMINI_API_KEY")
    if api_key:
        st.success("Gemini API Key 로드 완료 (Secrets)")
    else:
        api_key = st.text_input(
            "Gemini API Key (무료)",
            type="password",
            placeholder="AIza...",
        )
        st.caption("👉 [Google AI Studio 키 발급](https://aistudio.google.com/apikey)")

    model_choice = st.selectbox(
        "무료 모델 선택",
        options=[
            "gemini-3.8-flash",
            "gemini-4-hydrogen",
            "gemini-3.5-flash-lite",
        ],
        index=0,
    )

    delay_sec = st.slider(
        "그룹 간 대기 시간 (초)",
        min_value=0,
        max_value=15,
        value=6,
        help="무료 티어의 분당 호출 제한(429)을 피하기 위한 그룹 간 대기 시간입니다.",
    )

    research_context = st.text_area(
        "조사 배경 / 분석 관점 (선택)",
        placeholder="예: 2026 한국 소비자 트렌드 조사. 브랜드 마케터 관점에서 시사점을 도출해 줘.",
        height=100,
    )

    st.divider()
    include_img_in_docx = st.checkbox("Word 다운로드 시 차트 이미지 포함", value=True)
    st.warning("⚠️ 무료 티어는 입력 데이터가 AI 학습에 활용될 수 있으므로 테스트·공개 조사 문서로 먼저 검증하세요.")

st.title("📊 IDP FastFacts AI 인사이트 분석기")
st.caption("흐름이 이어지는 문항끼리 직접 그룹으로 묶어 분석하면 퍼널 이탈과 태도-행동 괴리(Say-Do Gap)까지 한 번에 잡아냅니다.")

uploaded_file = st.file_uploader("IDP 결과 PDF 파일을 업로드하세요", type=["pdf"])

if uploaded_file:
    file_sig = f"{uploaded_file.name}_{uploaded_file.size}"
    if st.session_state.get("file_sig") != file_sig:
        st.session_state["file_sig"] = file_sig
        st.session_state["page_insights"] = {}
        st.session_state["group_summaries"] = {}
        st.session_state["analyzed_groups"] = []
        st.session_state["strategy_report"] = ""
        st.session_state["editor_ver"] = st.session_state.get("editor_ver", 0) + 1
        st.session_state["groups_init"] = None

    with st.spinner("PDF 페이지를 변환하고 문항 목차를 추출하는 중..."):
        pages = parse_pdf_pages(uploaded_file.getvalue())
    pages_map = {p["page_num"]: p for p in pages}
    total_pages = len(pages)
    low_base_pages = [p["page_num"] for p in pages if p["is_low_base"]]

    # 초기 그룹 표 생성 (새 파일 업로드 시)
    if st.session_state.get("groups_init") is None:
        st.session_state["groups_init"] = pd.DataFrame(
            [
                {"포함": False, "그룹명": "조사 개요 및 인구통계 (예시)", "페이지": f"1-{min(6, total_pages)}"},
                {"포함": True, "그룹명": "그룹 1 (예시 - 자유롭게 수정)", "페이지": f"{min(7, total_pages)}-{min(12, total_pages)}"},
            ]
        )

    # 상단 요약 지표
    c1, c2, c3 = st.columns(3)
    c1.metric("총 슬라이드 수", f"{total_pages}p")
    c2.metric("소표본(Base < 30) 감지", f"{len(low_base_pages)}p", help=f"해당 페이지: {low_base_pages}")
    c3.metric("분석 완료 장표", f"{len(st.session_state['page_insights'])}p")

    # 1) 전체 페이지 목차 미리보기 (그룹 짤 때 참고용)
    with st.expander("📋 전체 페이지 문항 목차 보기 (묶을 페이지 번호 확인용)", expanded=False):
        toc_df = pd.DataFrame(
            [
                {
                    "Page": p["page_num"],
                    "Base": f"{p['base_n']}" if p["base_n"] else "-",
                    "주의": "⚠️ 소표본" if p["is_low_base"] else "",
                    "추출된 문항 제목": p["preview_title"],
                }
                for p in pages
            ]
        )
        st.dataframe(toc_df, use_container_width=True, hide_index=True, height=260)

    # 2) 주제별 페이지 그룹 설정 섹션
    st.subheader("🗂️ 분석할 페이지 그룹 설정")
    g_head1, g_head2 = st.columns([3, 1.3])
    with g_head1:
        st.caption(
            "표에서 **행 추가(+)/삭제** 및 수정이 가능합니다. 페이지는 `9-12`, `23-24, 26`처럼 자유롭게 입력하세요. "
            "(**1개 그룹 = API 1회 호출**)"
        )
    with g_head2:
        if st.button("✨ AI 자동 주제 그룹핑 (1회 호출)", use_container_width=True):
            if not api_key:
                st.error("사이드바에 Gemini API Key를 먼저 입력해 주세요.")
            else:
                with st.spinner("문항 제목을 읽고 주제별 그룹 초안을 짜는 중..."):
                    try:
                        auto_rows = auto_group_pages_with_ai(api_key, model_choice, pages)
                        st.session_state["groups_init"] = pd.DataFrame(auto_rows)
                        st.session_state["editor_ver"] = st.session_state.get("editor_ver", 0) + 1
                        st.rerun()
                    except Exception as e:
                        st.error(f"자동 그룹핑 실패: {e}")

    edited_groups_df = st.data_editor(
        st.session_state["groups_init"],
        key=f"group_editor_{st.session_state.get('editor_ver', 0)}",
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={
            "포함": st.column_config.CheckboxColumn("분석 포함", default=True, width="small"),
            "그룹명": st.column_config.TextColumn("주제(섹션)명", width="medium", required=True),
            "페이지": st.column_config.TextColumn(
                "묶을 페이지 (예: 9-12 또는 23-24, 26)", width="medium", required=True
            ),
        },
    )

    # 입력된 그룹 실시간 검증 및 예상 호출 수 표시
    active_groups = []
    warnings_list = []
    for idx, row in edited_groups_df.iterrows():
        if not row.get("포함", False):
            continue
        g_name = str(row.get("그룹명", "") or f"그룹 {idx + 1}").strip()
        p_list = parse_page_range(row.get("페이지", ""), total_pages)
        if not p_list:
            warnings_list.append(f"'{g_name}'의 페이지 범위가 비어 있거나 올바르지 않습니다.")
            continue
        if len(p_list) > 8:
            warnings_list.append(f"'{g_name}'에 {len(p_list)}장이 묶여 있습니다. 2~6장 단위로 나누면 차트 인식 정확도가 더 높습니다.")
        active_groups.append({"name": g_name, "pages": p_list})

    total_selected_p = sum(len(g["pages"]) for g in active_groups)
    st.info(
        f"📌 분석 예정: **{len(active_groups)}개 그룹 (총 {total_selected_p}페이지)** → 예상 API 호출: **{len(active_groups)}회**"
    )
    for w in warnings_list:
        st.warning(w)

    # 실행 버튼
    btn1, btn2 = st.columns(2)
    run_groups_btn = btn1.button("🚀 설정한 그룹대로 AI 분석 시작", type="primary", use_container_width=True)
    run_strategy_btn = btn2.button(
        "🧠 종합 전략 보고서 생성 (그룹 분석 후 실행)",
        use_container_width=True,
        disabled=(len(st.session_state["page_insights"]) == 0),
    )

    if run_groups_btn:
        if not api_key:
            st.error("사이드바에 무료 Gemini API Key를 입력하거나 Secrets에 등록해 주세요.")
        elif not active_groups:
            st.warning("분석 포함에 체크된 유효한 그룹이 1개 이상 필요합니다.")
        else:
            # 편집한 표 상태 유지
            st.session_state["groups_init"] = edited_groups_df.copy()
            st.session_state["analyzed_groups"] = active_groups

            progress = st.progress(0)
            status = st.empty()

            for i, grp in enumerate(active_groups):
                g_name = grp["name"]
                p_nums = grp["pages"]
                status.info(f"⏳ [{i + 1}/{len(active_groups)}] '{g_name}' 분석 중... (Page {p_nums})")

                try:
                    g_sum, p_res = analyze_group(
                        api_key=api_key,
                        model=model_choice,
                        group_name=g_name,
                        group_pages=[pages_map[n] for n in p_nums],
                        research_context=research_context,
                    )
                    if g_sum:
                        st.session_state["group_summaries"][g_name] = g_sum
                        st.session_state[f"gsum_edit_{g_name}"] = g_sum
                    for p_num, comment in p_res.items():
                        st.session_state["page_insights"][p_num] = comment
                        st.session_state[f"edit_{p_num}"] = comment
                except Exception as e:
                    st.error(f"'{g_name}' 분석 중 오류: {e}")

                progress.progress((i + 1) / len(active_groups))
                if delay_sec > 0 and i < len(active_groups) - 1:
                    time.sleep(delay_sec)

            status.success("✅ 모든 선택 그룹의 분석이 완료되었습니다!")
            st.rerun()

    if run_strategy_btn:
        if not api_key:
            st.error("Gemini API Key가 필요합니다.")
        else:
            with st.spinner("🧠 전체 그룹의 인사이트를 종합해 전략 보고서를 작성하는 중..."):
                try:
                    st.session_state["strategy_report"] = generate_strategy_report(
                        api_key=api_key,
                        model=model_choice,
                        analyzed_groups=st.session_state["analyzed_groups"],
                        group_summaries=st.session_state["group_summaries"],
                        page_insights=st.session_state["page_insights"],
                        research_context=research_context,
                    )
                    st.success("✅ 종합 전략 보고서 작성 완료!")
                except Exception as e:
                    st.error(f"전략 보고서 생성 오류: {e}")

    # ==========================================
    # 6. 결과 검수 (그룹별 보기/개별 수정) & 다운로드
    # ==========================================
    if st.session_state["page_insights"] and st.session_state["analyzed_groups"]:
        st.divider()

        dl1, dl2 = st.columns(2)
        docx_bytes = build_docx(
            pages_map,
            st.session_state["analyzed_groups"],
            st.session_state["group_summaries"],
            st.session_state["page_insights"],
            st.session_state["strategy_report"],
            include_images=include_img_in_docx,
        )
        pptx_bytes = build_pptx(
            pages_map,
            st.session_state["analyzed_groups"],
            st.session_state["group_summaries"],
            st.session_state["page_insights"],
        )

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

        tab1, tab2 = st.tabs(["📑 그룹별·장표별 코멘트 검수", "🧠 종합 전략 보고서"])

        with tab1:
            for g_idx, grp in enumerate(st.session_state["analyzed_groups"]):
                g_name = grp["name"]
                valid_pages = [p for p in grp["pages"] if p in st.session_state["page_insights"]]
                if not valid_pages:
                    continue

                st.markdown(f"### 📂 {g_name} `Pages: {', '.join(map(str, valid_pages))}`")

                # 그룹 종합 요약 편집 박스 (2장 이상 그룹)
                if st.session_state["group_summaries"].get(g_name):
                    gsum_key = f"gsum_edit_{g_name}"
                    if gsum_key not in st.session_state:
                        st.session_state[gsum_key] = st.session_state["group_summaries"][g_name]
                    edited_gsum = st.text_area(
                        f"💡 [{g_name}] 섹션 연계 종합 요약 (Word/PPTX 반영)",
                        height=130,
                        key=gsum_key,
                    )
                    st.session_state["group_summaries"][g_name] = edited_gsum

                # 그룹 내 개별 페이지 카드
                for p_num in valid_pages:
                    p_info = pages_map[p_num]
                    badge = " ⚠️ 소표본(Base<30)" if p_info["is_low_base"] else ""
                    with st.expander(f"Page {p_num}{badge} — {p_info['preview_title']}", expanded=True):
                        col_img, col_txt = st.columns([1.15, 1])
                        with col_img:
                            st.image(p_info["img_bytes"], use_container_width=True)
                        with col_txt:
                            edit_key = f"edit_{p_num}"
                            if edit_key not in st.session_state:
                                st.session_state[edit_key] = st.session_state["page_insights"][p_num]
                            edited = st.text_area(
                                f"Page {p_num} 코멘트 (직접 편집 가능)",
                                height=260,
                                key=edit_key,
                            )
                            st.session_state["page_insights"][p_num] = edited

                            re_inst = st.text_input(
                                "이 페이지만 추가 지시로 다시 쓰기 (선택)",
                                placeholder="예: T2B 수치 중심으로 간결하게 다듬어 줘",
                                key=f"inst_{p_num}_{g_idx}",
                            )
                            if st.button(f"🔄 Page {p_num} 다시 분석", key=f"regen_{p_num}_{g_idx}"):
                                if not api_key:
                                    st.error("API Key가 필요합니다.")
                                else:
                                    with st.spinner(f"Page {p_num} 재분석 중..."):
                                        try:
                                            _, p_res = analyze_group(
                                                api_key=api_key,
                                                model=model_choice,
                                                group_name=g_name,
                                                group_pages=[p_info],
                                                research_context=research_context,
                                                extra_instruction=re_inst,
                                            )
                                            new_comment = p_res[p_num]
                                            st.session_state["page_insights"][p_num] = new_comment
                                            st.session_state[edit_key] = new_comment
                                            st.rerun()
                                        except Exception as e:
                                            st.error(f"재분석 오류: {e}")
                st.divider()

        with tab2:
            if st.session_state["strategy_report"]:
                st.markdown(st.session_state["strategy_report"])
            else:
                st.info("상단의 '🧠 종합 전략 보고서 생성' 버튼을 누르면 전체 그룹을 엮은 종합 리포트가 여기에 표시됩니다.")
