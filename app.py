import base64
import datetime
import html
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

import anthropic
import fitz  # pymupdf
import openpyxl
import pandas as pd
from PIL import Image, ImageDraw
try:
    import pytesseract
    from pytesseract import Output
except ImportError:
    pytesseract = None
    Output = None
from pypdf import PdfReader
import streamlit as st
import streamlit.components.v1 as components

CLIP_URL = "https://unipass.customs.go.kr/clip/index.do"
TEMPLATE_PATH = Path("icel_quote_template.xlsx")
SHEET_NAME = "icel_quote_template"

# 1. 웹페이지 기본 설정
st.set_page_config(
    page_title="ICEL LOGISTICS AI 업무 도우미",
    page_icon="🚢",
    layout="wide",
)

# 2. ICEL LOGISTICS 리뉴얼 디자인: 대시보드형 레이아웃 + 아이스 블루 팔레트
st.markdown(
    """
    <style>
    :root {
      --ink:#172033; --muted:#64748B; --line:#DCE8F2;
      --canvas:#EEF6FC; --panel:#FFFFFF; --blue:#4F63F6;
      --blue-dark:#3449D8; --sky:#DDF3FB; --cyan:#45C7D8;
    }
    html, body, [class*="css"], .stApp, .stMarkdown, input, textarea, button, label, select {
      font-family:'Pretendard','Noto Sans KR','Malgun Gothic',sans-serif !important;
    }
    .stApp { background:linear-gradient(135deg,#EAF5FC 0%,#F5F8FF 52%,#E8F3FC 100%); color:var(--ink); }
    [data-testid="stHeader"] { background:rgba(239,247,253,.92); }
    .block-container { max-width:1540px; padding:1.35rem 2rem 3rem; }
    h1,h2,h3,h4 { color:var(--ink) !important; letter-spacing:-.035em; }
    h1,h2,h3 { font-weight:800 !important; }
    p, li { color:#344256; }

    /* Light navigation rail: all text and controls have explicit contrast */
    [data-testid="stSidebar"] {
      background:#FFFFFF !important; border-right:1px solid #DCE8F2;
      box-shadow:8px 0 28px rgba(63,103,145,.055);
    }
    [data-testid="stSidebar"] > div:first-child { background:#FFFFFF !important; }
    [data-testid="stSidebar"] [data-testid="stMarkdown"] p,
    [data-testid="stSidebar"] [data-testid="stMarkdown"] div,
    [data-testid="stSidebar"] [data-testid="stMarkdown"] span,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {
      color:#243247 !important;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] [role="radiogroup"] { gap:9px; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label {
      background:#F3F7FC !important; border:1px solid #E2EAF3 !important;
      border-radius:13px !important; padding:11px 13px !important;
      margin:0 !important; color:#25344A !important;
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label p,
    [data-testid="stSidebar"] [data-testid="stRadio"] label span,
    [data-testid="stSidebar"] [data-testid="stRadio"] label div { color:#25344A !important; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) {
      background:#E8EEFF !important; border:1px solid #AAB8FF !important;
      box-shadow:0 4px 12px rgba(79,99,246,.09);
    }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p,
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) span { color:#3449D8 !important; font-weight:800 !important; }
    [data-testid="stSidebar"] input, [data-testid="stSidebar"] textarea,
    [data-testid="stSidebar"] [data-baseweb="select"] {
      background:#FFFFFF !important; color:#172033 !important; border-color:#D6E1EC !important;
    }
    [data-testid="stSidebar"] input::placeholder { color:#8795A8 !important; }
    [data-testid="stSidebar"] [data-testid="stAlert"] {
      background:#EAF5FF !important; border:1px solid #C9E2F5 !important;
    }
    [data-testid="stSidebar"] [data-testid="stAlert"] p,
    [data-testid="stSidebar"] [data-testid="stAlert"] div { color:#24445F !important; }
    [data-testid="stSidebar"] [data-testid="stExpander"] {
      background:#F8FBFF !important; border:1px solid #DCE8F2 !important; border-radius:14px !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary p { color:#26364B !important; }

    /* Workspace cards and form controls */
    [data-testid="stVerticalBlockBorderWrapper"] {
      border:1px solid #DFEAF4 !important; border-radius:17px !important;
      background:#FFFFFF !important; box-shadow:0 5px 18px rgba(53,91,130,.045);
    }
    div[data-testid="stMetric"] {
      background:#FFFFFF; border:1px solid #DFEAF4; border-radius:16px;
      padding:16px 18px; box-shadow:0 5px 18px rgba(53,91,130,.045);
    }
    div[data-testid="stButton"] button, div[data-testid="stDownloadButton"] button,
    [data-testid="stLinkButton"] a {
      border-radius:11px; font-weight:750; min-height:2.65rem;
      border:1px solid #D8E4F0;
    }
    div[data-testid="stButton"] button[kind="primary"],
    div[data-testid="stDownloadButton"] button[kind="primary"] {
      background:var(--blue) !important; border-color:var(--blue) !important; color:#FFFFFF !important;
    }
    div[data-testid="stButton"] button[kind="primary"]:hover {
      background:var(--blue-dark) !important; border-color:var(--blue-dark) !important;
    }
    [data-testid="stTextInput"] input, [data-testid="stTextArea"] textarea,
    [data-testid="stSelectbox"] div[data-baseweb="select"], [data-testid="stDateInput"] input {
      border-radius:11px !important; border-color:#D5E2EE !important;
      background:#FFFFFF !important; color:#172033 !important;
    }
    [data-testid="stFileUploader"] section {
      background:#F7FBFF !important; border:1px dashed #AFC9E2 !important; border-radius:14px !important;
    }
    [data-testid="stTabs"] [data-baseweb="tab-list"] { gap:8px; border-bottom:1px solid #DCE8F2; }
    [data-testid="stTabs"] button[role="tab"] {
      background:#FFFFFF; border:1px solid #DFEAF4; border-radius:10px 10px 0 0;
      color:#53647A; padding:9px 15px;
    }
    [data-testid="stTabs"] button[aria-selected="true"] {
      background:#E8EEFF; color:#3449D8 !important; border-color:#B8C5FF;
    }

    .icel-brand {
      display:flex; align-items:center; justify-content:space-between; gap:20px;
      background:linear-gradient(112deg,#E4F5FC 0%,#D9EEFF 48%,#DCE8FF 100%);
      border:1px solid #CFE3F2; padding:24px 30px; border-radius:20px;
      color:#172033; margin:0 0 24px; box-shadow:0 12px 28px rgba(67,111,153,.09);
    }
    .icel-brand .eyebrow { color:#397A9B; font-size:10px; font-weight:850; letter-spacing:.2em; }
    .icel-brand .brand-title { color:#172B45; font-size:28px; line-height:1.25; font-weight:850; margin-top:8px; letter-spacing:-.045em; }
    .icel-brand .brand-sub { color:#526A82; font-size:12px; margin-top:8px; }
    .icel-brand .brand-mark { color:#4F63F6; font-size:38px; font-weight:900; letter-spacing:-.08em; padding-right:6px; }
    .section-kicker { color:#397FA8; font-size:10px; font-weight:850; letter-spacing:.16em; margin-bottom:5px; }
    [data-testid="stExpander"] { border:1px solid #DCE8F2; border-radius:12px; }
    hr { border-color:#DCE8F2 !important; }
    @media (max-width: 768px) {
      .block-container { padding:1rem .8rem 2rem; }
      .icel-brand { padding:18px; }
      .icel-brand .brand-title {font-size:22px;}
      .icel-brand .brand-mark {display:none;}
    }
    </style>
    <div class="icel-brand">
      <div><div class="eyebrow">ICEL LOGISTICS · INTELLIGENCE WORKSPACE</div>
      <div class="brand-title">물류 업무를 더 정확하고 스마트하게</div>
      <div class="brand-sub">AI 업무 지원 · 견적 자동화 · 선박 추적 · 무역 서류 검토</div></div>
      <div class="brand-mark">ICEL</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# 3. API 키 안전하게 불러오기
env_api_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
if not env_api_key:
    try:
        env_api_key = str(st.secrets.get("ANTHROPIC_API_KEY", "")).strip()
    except Exception:
        env_api_key = ""

with st.sidebar:
    st.markdown("<div style='padding:8px 4px 18px'><div style='font-size:11px;letter-spacing:.18em;color:#4F63F6;font-weight:900;margin-bottom:7px'>ICEL LOGISTICS</div><div style='font-size:22px;color:#172B45;font-weight:850;letter-spacing:-.04em'>업무 워크스페이스</div><div style='font-size:11px;color:#71839A;margin-top:5px'>SMART LOGISTICS · AI TOOLS</div></div>", unsafe_allow_html=True)
    selected_page = st.radio(
        "업무 메뉴 선택",
        ["홈", "이메일 업무", "견적 관리", "선박 추적 · 물류 현황", "서류 관리"],
        index=0,
        label_visibility="collapsed",
        key="main_navigation",
    )
    st.divider()
    with st.expander("⚙️ AI 연결 설정", expanded=False):
        if env_api_key:
            st.success("서버 설정에서 Claude API 키를 불러왔습니다.")
            api_key = env_api_key
        else:
            api_key = st.text_input(
                "Claude API 키",
                type="password",
                help="코드에 키를 적지 않고 화면에서 안전하게 입력합니다.",
            ).strip()

        model_name = st.selectbox(
            "Claude 모델 선택",
            [
                "claude-sonnet-5",
                "claude-haiku-4.5",
                "claude-opus-5",
            ],
            index=0,
            help="기본값은 실무 균형, haiku는 빠른 처리, opus는 고난도 분석에 적합합니다.",
        )

    with st.expander("업무 참고 및 주의사항", expanded=False):
        st.markdown(
            "- 관세율, HS CODE, 법령, 세금, 운임·마진 최종 확정은 담당자가 검토하세요.\n"
            "- 스캔 PDF는 최대 5페이지까지 시각 판독합니다.\n"
            "- 흐릿한 글씨·도장·숫자는 원문과 대조하세요."
        )
    st.link_button("관세법령정보포털 · HS CODE", CLIP_URL, use_container_width=True)

if selected_page != "홈" and not api_key:
    st.warning("왼쪽 사이드바의 AI 연결 설정에 Claude API 키를 입력하거나, Streamlit Secrets / 환경변수(`ANTHROPIC_API_KEY`)를 설정해 주세요.")
    st.stop()

client = anthropic.Anthropic(api_key=api_key) if api_key else None


# 4. Claude 전송 전 민감정보 탐지 및 가리기
# 정규식은 형식이 일정한 정보 위주로 탐지합니다. 이름·주소 등은 완전한 자동 탐지를 보장하지 않습니다.
SENSITIVE_PATTERNS = [
    ("이메일", re.compile(r"(?i)\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b")),
    ("주민등록번호", re.compile(r"(?<!\d)\d{6}\s*[-–— ]\s*[1-8]\d{6}(?!\d)")),
    ("사업자등록번호", re.compile(r"(?<!\d)\d{3}\s*[-–]\s*\d{2}\s*[-–]\s*\d{5}(?!\d)")),
    ("전화번호", re.compile(r"(?<!\d)(?:\+?82[- .]?)?(?:0\d{1,2})[- .]?\d{3,4}[- .]?\d{4}(?!\d)")),
    ("카드번호", re.compile(r"(?<!\d)(?:\d[ -]?){13,19}(?!\d)")),
]
# 계좌·여권·운송장 등은 숫자 형식만으로 오탐/미탐이 생기므로 식별자 라벨과 함께 있을 때 가립니다.
SENSITIVE_LABEL_PATTERN = re.compile(
    r"(?i)(계좌(?:번호)?|account(?:\s*(?:no|number))?|여권(?:번호)?|passport(?:\s*(?:no|number))?|"
    r"B/L(?:\s*(?:no|number))?|AWB(?:\s*(?:no|number))?|운송장(?:번호)?|사업자등록번호|"
    r"고객명|고객사명|회사명|화주명|수하인명|화주|수하인|담당자명|담당자|성명|이름|주소|address|consignee|shipper|company)\s*[:：#-]?\s*([^\n,;]{2,80})",
    re.IGNORECASE,
)


def _has_sensitive_pattern(value: str) -> bool:
    return any(pattern.search(value) for _, pattern in SENSITIVE_PATTERNS) or bool(SENSITIVE_LABEL_PATTERN.search(value))


def redact_sensitive_text(value: str) -> tuple[str, int]:
    """텍스트 내 정형 개인정보와 민감정보 라벨 뒤 값을 가립니다. (가린 항목 수 포함)"""
    if not value:
        return value, 0
    count = 0
    result = value
    for label, pattern in SENSITIVE_PATTERNS:
        result, n = pattern.subn(f"[{label} 가림]", result)
        count += n
    result, n = SENSITIVE_LABEL_PATTERN.subn(lambda m: f"{m.group(1)}: [민감정보 가림]", result)
    count += n
    return result, count


def redact_sensitive_image(image_b64: str) -> tuple[str, int]:
    """OCR로 식별된 민감정보가 있는 행 전체를 검은색으로 가립니다. OCR 실패 시 예외를 발생시킵니다."""
    import io as _io
    import base64 as _base64

    if pytesseract is None or Output is None:
        raise RuntimeError("pytesseract가 설치되어 있지 않습니다.")
    raw = _base64.b64decode(image_b64, validate=True)
    image = Image.open(_io.BytesIO(raw)).convert("RGB")
    # OCR 언어팩(한국어/영어)이 없거나 OCR 실행이 실패하면 원본 이미지를 보내지 않습니다.
    ocr = pytesseract.image_to_data(image, lang="kor+eng", output_type=Output.DICT)
    rows = {}
    for i, word in enumerate(ocr.get("text", [])):
        word = (word or "").strip()
        if not word:
            continue
        key = (ocr["block_num"][i], ocr["par_num"][i], ocr["line_num"][i])
        rows.setdefault(key, []).append(i)

    draw = ImageDraw.Draw(image)
    masked = 0
    for indices in rows.values():
        line_text = " ".join((ocr["text"][i] or "").strip() for i in indices)
        if not _has_sensitive_pattern(line_text):
            continue
        left = min(ocr["left"][i] for i in indices)
        top = min(ocr["top"][i] for i in indices)
        right = max(ocr["left"][i] + ocr["width"][i] for i in indices)
        bottom = max(ocr["top"][i] + ocr["height"][i] for i in indices)
        # 줄 전체를 가려 개인정보 일부가 남는 것을 줄입니다.
        draw.rectangle((max(0, left - 8), max(0, top - 5), min(image.width, right + 8), min(image.height, bottom + 5)), fill="black")
        masked += 1

    output = _io.BytesIO()
    image.save(output, format="PNG")
    return _base64.b64encode(output.getvalue()).decode("ascii"), masked


def ask_claude(
    system_instruction: str,
    prompt: str,
    image_b64_list: list[str] | None = None,
    max_tokens: int = 4096,
    model: str = "claude-sonnet-5",
) -> str:
    # 모든 탭의 Claude 호출이 이 함수를 통과하므로 중앙에서 전송 직전 검사합니다.
    safe_prompt, text_mask_count = redact_sensitive_text(prompt)
    safe_images = []
    image_mask_count = 0
    try:
        for image_data in image_b64_list or []:
            safe_image, masked_lines = redact_sensitive_image(image_data)
            safe_images.append(safe_image)
            image_mask_count += masked_lines
    except Exception as exc:
        st.error(
            "보안상 이미지의 민감정보 검사를 완료하지 못해 Claude 전송을 중단했습니다. "
            "OCR 설치 상태와 한국어·영어 언어팩을 확인하거나, 이미지의 개인정보를 직접 가린 뒤 다시 시도해 주세요. "
            f"(오류 유형: {type(exc).__name__})"
        )
        st.stop()

    if text_mask_count or image_mask_count:
        st.warning(
            f"Claude 전송 전에 민감정보를 가렸습니다. "
            f"텍스트 {text_mask_count}건, 이미지 {image_mask_count}줄. "
            "자동 탐지 누락 가능성이 있으므로 원본에 다른 개인정보가 없는지 확인해 주세요."
        )

    content_blocks: list[dict] = []
    for b64_img in safe_images:
        content_blocks.append(
            {
                "type": "image",
                "source": {
                    "type": "base64",
                    "media_type": "image/png",
                    "data": b64_img,
                },
            }
        )

    content_blocks.append({"type": "text", "text": safe_prompt})

    response = client.messages.create(
        model=model,
        max_tokens=max_tokens,
        system=system_instruction,
        messages=[{"role": "user", "content": content_blocks}],
    )

    text_chunks = [
        block.text for block in response.content if getattr(block, "type", None) == "text"
    ]
    return "\n".join(text_chunks).strip() or "응답이 비어 있습니다."


def parse_uploaded_file(uploaded_file, max_scan_pages: int = 5) -> tuple[str, list[str], str]:
    """반환값: (추출된_텍스트, 스캔_이미지_base64_리스트, 스캔_안내_메시지)"""
    if uploaded_file is None:
        return "", [], ""

    file_name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()
    scan_b64_list: list[str] = []
    scan_notice = ""

    try:
        if file_name.endswith(".pdf"):
            reader = PdfReader(io.BytesIO(raw_bytes))
            pages_text = []
            empty_page_indices = []

            for idx, page in enumerate(reader.pages):
                txt = (page.extract_text() or "").strip()
                if txt:
                    pages_text.append(f"[페이지 {idx + 1}]\n{txt}")
                else:
                    empty_page_indices.append(idx)

            # 텍스트 추출이 안 된 스캔 페이지뿐 아니라, 사진/도장이 삽입된 페이지도 OCR 마스킹 대상으로 렌더링합니다.
            doc = fitz.open(stream=raw_bytes, filetype="pdf")
            try:
                image_page_indices = [
                    idx for idx, page in enumerate(doc)
                    if idx in empty_page_indices or bool(page.get_images(full=True))
                ]
                target_indices = image_page_indices[:max_scan_pages]
                skipped_count = len(image_page_indices) - len(target_indices)

                for p_idx in target_indices:
                    pix = doc[p_idx].get_pixmap(dpi=150)
                    img_bytes = pix.tobytes("png")
                    scan_b64_list.append(base64.standard_b64encode(img_bytes).decode("utf-8"))
            finally:
                doc.close()

            if image_page_indices:
                if skipped_count > 0:
                    scan_notice = (
                        f"'{uploaded_file.name}': 이미지/OCR 검사는 최대 {max_scan_pages}페이지까지 진행합니다. "
                        f"(검사 대상 {len(image_page_indices)}장 중 앞 {len(target_indices)}장 검사, 뒤 {skipped_count}장 미검사)"
                    )
                else:
                    scan_notice = (
                        f"'{uploaded_file.name}': 이미지/OCR 검사 대상 {len(target_indices)}장을 처리합니다."
                    )
                pages_text.append(f"({scan_notice})")

            return "\n\n".join(pages_text), scan_b64_list, scan_notice

        elif file_name.endswith(".csv"):
            df = pd.read_csv(io.BytesIO(raw_bytes))
            text = df.to_markdown(index=False) if hasattr(df, "to_markdown") else df.to_string(index=False)
            return text, [], ""

        elif file_name.endswith((".xlsx", ".xls")):
            excel_data = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=None)
            sheets_text = []
            for sheet_name, df in excel_data.items():
                table_str = df.to_markdown(index=False) if hasattr(df, "to_markdown") else df.to_string(index=False)
                sheets_text.append(f"[시트: {sheet_name}]\n{table_str}")
            return "\n\n".join(sheets_text), [], ""

        else:
            return raw_bytes.decode("utf-8", errors="ignore"), [], ""

    except Exception as e:
        err_msg = f"({uploaded_file.name} 파일 처리 중 오류 발생: {e})"
        return err_msg, [], ""


def render_copyable_result(heading: str, result_text: str) -> None:
    """원클릭 복사 상자(st.code)와 서식 미리보기(복사 버튼 포함) 표시"""
    st.markdown(f"### {heading}")
    st.caption("상자 오른쪽 위 복사 아이콘을 누르면 전체 내용이 한 번에 복사됩니다.")
    st.code(result_text, language=None)

    with st.expander("서식 미리보기 (글자·목록·표 형태 확인)", expanded=False):
        escaped_text = html.escape(result_text)
        components.html(
            f"""
            <div style="display:flex; justify-content:flex-end; margin-bottom:8px;">
                <button id="copy-preview-btn" style="
                    padding:6px 12px;
                    font-size:13px;
                    font-family:'Malgun Gothic','맑은 고딕',sans-serif;
                    border:1px solid #d0d7de;
                    border-radius:6px;
                    background:#f6f8fa;
                    cursor:pointer;
                ">📋 미리보기 텍스트 복사</button>
            </div>
            <textarea id="preview-raw-text" style="position:fixed; left:-9999px;">{escaped_text}</textarea>
            <script>
                const btn = document.getElementById("copy-preview-btn");
                const ta = document.getElementById("preview-raw-text");
                btn.addEventListener("click", async () => {{
                    try {{
                        await navigator.clipboard.writeText(ta.value);
                    }} catch (e) {{
                        ta.select();
                        document.execCommand("copy");
                    }}
                    const orig = btn.innerText;
                    btn.innerText = "✅ 복사됨";
                    setTimeout(() => {{ btn.innerText = orig; }}, 1500);
                }});
            </script>
            """,
            height=45,
        )
        st.markdown(result_text)


# --- 항공 견적 양식(icel_quote_template.xlsx) 자동화 헬퍼 ---
def _to_num(val) -> float:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or "AT COST" in s.upper() or s.upper() in {"NONE", "NULL", "-"}:
        return 0.0
    cleaned = s.replace(",", "").replace("₩", "").replace("$", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _parse_rate_cell(val):
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s.upper() in {"NONE", "NULL", "-"}:
        return 0.0
    if "AT COST" in s.upper():
        return "AT COST"
    cleaned = s.replace(",", "").replace("₩", "").replace("$", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return s


def _extract_json_object(raw_text: str) -> dict:
    fenced = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", raw_text, flags=re.DOTALL)
    candidate = fenced.group(1) if fenced else raw_text.strip()
    if not candidate.startswith("{"):
        start = candidate.find("{")
        end = candidate.rfind("}")
        if start != -1 and end != -1 and end > start:
            candidate = candidate[start : end + 1]
    return json.loads(candidate)


def make_base_air_items_df(
    rate_100kg: float = 0.0,
    fsc_rate: float = 0.0,
    origin_handling: float = 0.0,
    origin_thc: float = 0.0,
    origin_airport: float = 0.0,
    origin_trucking: float = 0.0,
    origin_customs_val: str | float = "AT COST",
    dest_thc: float = 0.0,
    dest_do: float = 0.0,
    dest_handling: float = 0.0,
    dest_customs: float = 0.0,
    dest_trucking: float = 0.0,
    est_air_krw: float = 0.0,
    est_origin_krw: float = 0.0,
    est_dest_usd: float = 0.0,
) -> pd.DataFrame:
    """항공 견적 1~4번 섹션 항목을 화면에서 편집할 수 있는 DataFrame을 생성합니다."""
    rows = [
        {"섹션": "1. AIR FREIGHT", "항목": "AIR FREIGHT (+100KG)", "통화": "KRW", "요율/금액": float(rate_100kg), "단위": "PER KG (+100KG)", "비고/세부": ""},
        {"섹션": "1. AIR FREIGHT", "항목": "FSC (유류할증료)", "통화": "KRW", "요율/금액": float(fsc_rate), "단위": "PER KG", "비고/세부": ""},
        {"섹션": "2. ORIGIN LOCAL", "항목": "HANDLING CHARGE", "통화": "KRW", "요율/금액": float(origin_handling), "단위": "PER AWB", "비고/세부": ""},
        {"섹션": "2. ORIGIN LOCAL", "항목": "THC CHARGE", "통화": "KRW", "요율/금액": float(origin_thc), "단위": "PER CW(KG)", "비고/세부": ""},
        {"섹션": "2. ORIGIN LOCAL", "항목": "AIRPORT CHARGE", "통화": "KRW", "요율/금액": float(origin_airport), "단위": "PER AWB", "비고/세부": ""},
        {"섹션": "2. ORIGIN LOCAL", "항목": "TRUCKING CHARGE", "통화": "KRW", "요율/금액": float(origin_trucking), "단위": "PER 1T", "비고/세부": ""},
        {"섹션": "2. ORIGIN LOCAL", "항목": "EXPORT CUSTOMS CLEARANCE", "통화": "KRW", "요율/금액": origin_customs_val, "단위": "OTH", "비고/세부": "실비 정산"},
        {"섹션": "3. DEST LOCAL", "항목": "THC", "통화": "USD", "요율/금액": float(dest_thc), "단위": "PER CW(KG)", "비고/세부": ""},
        {"섹션": "3. DEST LOCAL", "항목": "D/O CHARGE", "통화": "USD", "요율/금액": float(dest_do), "단위": "PER AWB", "비고/세부": ""},
        {"섹션": "3. DEST LOCAL", "항목": "HANDLING CHARGE", "통화": "USD", "요율/금액": float(dest_handling), "단위": "PER AWB", "비고/세부": ""},
        {"섹션": "3. DEST LOCAL", "항목": "IMPORT CUSTOMS CLEARANCE", "통화": "USD", "요율/금액": float(dest_customs), "단위": "PER DOC", "비고/세부": ""},
        {"섹션": "3. DEST LOCAL", "항목": "TRUCKING CHARGE", "통화": "USD", "요율/금액": float(dest_trucking), "단위": "PER 1.25T", "비고/세부": ""},
        {"섹션": "4. ESTIMATED COST", "항목": "예상 항공운임", "통화": "KRW", "요율/금액": float(est_air_krw), "단위": "PER GW", "비고/세부": ""},
        {"섹션": "4. ESTIMATED COST", "항목": "예상 선적지 비용", "통화": "KRW", "요율/금액": float(est_origin_krw), "단위": "PER SHPT", "비고/세부": ""},
        {"섹션": "4. ESTIMATED COST", "항목": "예상 도착지 비용", "통화": "USD", "요율/금액": float(est_dest_usd), "단위": "PER SHPT", "비고/세부": ""},
    ]
    df = pd.DataFrame(rows)
    df["요율/금액"] = df["요율/금액"].astype(object)
    df["비고/세부"] = df["비고/세부"].astype(str)
    return df


def compute_air_estimated_costs(
    df: pd.DataFrame,
    cw_kg: float,
    truck_1t_units: float,
    truck_125t_units: float,
) -> pd.DataFrame:
    """1~3번 항공 항목과 중량/단위 기준으로 4번 예상비용(D49~D51)을 자동 계산합니다."""
    out = df.copy()
    out["요율/금액"] = out["요율/금액"].astype(object)

    air_rate = _to_num(out.loc[0, "요율/금액"])
    fsc_rate = _to_num(out.loc[1, "요율/금액"])

    o_handling = _to_num(out.loc[2, "요율/금액"])
    o_thc_per_kg = _to_num(out.loc[3, "요율/금액"])
    o_airport = _to_num(out.loc[4, "요율/금액"])
    o_trucking_rate = _to_num(out.loc[5, "요율/금액"])
    o_customs = _to_num(out.loc[6, "요율/금액"])

    d_thc_per_kg = _to_num(out.loc[7, "요율/금액"])
    d_do = _to_num(out.loc[8, "요율/금액"])
    d_handling = _to_num(out.loc[9, "요율/금액"])
    d_customs = _to_num(out.loc[10, "요율/금액"])
    d_trucking_rate = _to_num(out.loc[11, "요율/금액"])

    billable_cw = max(float(cw_kg), 100.0) if (air_rate > 0 or fsc_rate > 0) else float(cw_kg)
    est_air_krw = round((air_rate + fsc_rate) * billable_cw, 0)
    est_origin_krw = round(
        o_handling + (o_thc_per_kg * float(cw_kg)) + o_airport + (o_trucking_rate * float(truck_1t_units)) + o_customs,
        0,
    )
    est_dest_usd = round(
        (d_thc_per_kg * float(cw_kg)) + d_do + d_handling + d_customs + (d_trucking_rate * float(truck_125t_units)),
        2,
    )

    out.loc[12, "요율/금액"] = est_air_krw
    out.loc[13, "요율/금액"] = est_origin_krw
    out.loc[14, "요율/금액"] = est_dest_usd
    return out


def apply_ai_air_draft_to_df(ai_obj: dict, base_df: pd.DataFrame) -> pd.DataFrame:
    """AI JSON 응답을 항공 1~4번 항목 표에 반영합니다."""
    df = base_df.copy()
    df["요율/금액"] = df["요율/금액"].astype(object)
    df["비고/세부"] = df["비고/세부"].astype(str)

    af = ai_obj.get("air_freight") or {}
    if af.get("rate_100kg") is not None:
        df.loc[0, "요율/금액"] = _parse_rate_cell(af.get("rate_100kg"))
    if af.get("rate_remark"):
        df.loc[0, "비고/세부"] = str(af.get("rate_remark"))

    if af.get("fsc") is not None:
        df.loc[1, "요율/금액"] = _parse_rate_cell(af.get("fsc"))
    if af.get("fsc_remark"):
        df.loc[1, "비고/세부"] = str(af.get("fsc_remark"))

    origin_map = {
        "handling": 2,
        "thc": 3,
        "airport": 4,
        "trucking": 5,
        "customs": 6,
    }
    origin_obj = ai_obj.get("origin_charges") or {}
    for key, idx in origin_map.items():
        item = origin_obj.get(key) or {}
        if item.get("rate") is not None:
            df.loc[idx, "요율/금액"] = _parse_rate_cell(item.get("rate"))
        if item.get("remark") is not None:
            df.loc[idx, "비고/세부"] = str(item.get("remark"))

    dest_map = {
        "thc": 7,
        "do_charge": 8,
        "handling": 9,
        "customs": 10,
        "trucking": 11,
    }
    dest_obj = ai_obj.get("dest_charges") or {}
    for key, idx in dest_map.items():
        item = dest_obj.get(key) or {}
        if item.get("rate") is not None:
            df.loc[idx, "요율/금액"] = _parse_rate_cell(item.get("rate"))
        if item.get("remark") is not None:
            df.loc[idx, "비고/세부"] = str(item.get("remark"))

    est_obj = ai_obj.get("estimated_cost") or {}
    if est_obj.get("est_air_krw") is not None:
        df.loc[12, "요율/금액"] = _parse_rate_cell(est_obj.get("est_air_krw"))
    if est_obj.get("est_origin_krw") is not None:
        df.loc[13, "요율/금액"] = _parse_rate_cell(est_obj.get("est_origin_krw"))
    if est_obj.get("est_dest_usd") is not None:
        df.loc[14, "요율/금액"] = _parse_rate_cell(est_obj.get("est_dest_usd"))

    return df


def fill_icel_air_quote_xlsx(
    template_path: Path,
    quote_title: str,
    quoted_date_str: str,
    shipper_contact: str,
    shipper_name: str,
    our_contact: str,
    pol: str,
    pod: str,
    carrier: str,
    frequency: str,
    ts_type: str,
    schedule_remark: str,
    validity_text: str,
    fsc_remark: str,
    fx_rate: float,
    items_df: pd.DataFrame,
) -> bytes:
    """icel_quote_template.xlsx 양식의 제목·TO/FROM·1~4번 섹션 및 합계 셀에 값을 채웁니다."""
    if not template_path.exists():
        raise FileNotFoundError(f"템플릿 파일('{template_path}')을 찾을 수 없습니다.")

    wb = openpyxl.load_workbook(template_path)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active

    # 상단 제목 / 일자 / 본문 안내 문구
    clean_title = (quote_title or "").strip()
    if clean_title:
        ws["A6"] = clean_title
        ws["A14"] = (
            f"# 요청하신 {clean_title} 운임 및 국내 발생비용을 아래와 같이 알려 드리오니, "
            "업무에 참고하시기 바랍니다."
        )
    if quoted_date_str:
        ws["A7"] = f"Quoted Date: {quoted_date_str}"

    # TO 영역: B9:E9 = 화주 담당자, F9:J9 = 화주명
    ws["B9"] = (shipper_contact or "").strip() or None
    ws["F9"] = (shipper_name or "").strip() or None

    # FROM 영역: B10:E10 = 우리 회사 담당자, F10:J10 = 우리 회사명 고정 유지
    ws["B10"] = (our_contact or "").strip() or None

    # 1. AIR FREIGHT CHARGE (20행 & 비고 22~23행)
    if pol.strip():
        ws["A20"] = pol.strip()
    if pod.strip():
        ws["B20"] = pod.strip()
    if carrier.strip():
        ws["C20"] = carrier.strip()

    rate_100kg_val = _parse_rate_cell(items_df.loc[0, "요율/금액"]) if len(items_df) > 0 else 0.0
    fsc_val = _parse_rate_cell(items_df.loc[1, "요율/금액"]) if len(items_df) > 1 else 0.0
    ws["D20"] = rate_100kg_val if rate_100kg_val != 0.0 else None
    ws["E20"] = fsc_val if fsc_val != 0.0 else None

    if frequency.strip():
        ws["F20"] = frequency.strip()
    if ts_type.strip():
        ws["G20"] = ts_type.strip()
    if schedule_remark.strip():
        ws["H20"] = schedule_remark.strip()
    if validity_text.strip():
        ws["A22"] = validity_text.strip()
    if fsc_remark.strip():
        ws["A23"] = fsc_remark.strip()

    # 2. ORIGIN LOCAL CHARGES AT INCHEON (27~31행: D열 RATE, F열 REMARK)
    origin_rows = [27, 28, 29, 30, 31]
    for offset, row_num in enumerate(origin_rows):
        df_idx = 2 + offset
        if df_idx < len(items_df):
            val = _parse_rate_cell(items_df.loc[df_idx, "요율/금액"])
            remark = str(items_df.loc[df_idx, "비고/세부"] or "").strip()
            if val == "AT COST":
                ws[f"D{row_num}"] = "AT COST"
            elif isinstance(val, (int, float)) and val != 0.0:
                ws[f"D{row_num}"] = val
            elif val not in (0.0, None):
                ws[f"D{row_num}"] = val
            if remark:
                ws[f"F{row_num}"] = remark

    # 3. DESTINATION LOCAL CHARGES AT HANOI (38~42행: D열 RATE, F열 REMARK)
    dest_rows = [38, 39, 40, 41, 42]
    for offset, row_num in enumerate(dest_rows):
        df_idx = 7 + offset
        if df_idx < len(items_df):
            val = _parse_rate_cell(items_df.loc[df_idx, "요율/금액"])
            remark = str(items_df.loc[df_idx, "비고/세부"] or "").strip()
            if val == "AT COST":
                ws[f"D{row_num}"] = "AT COST"
            elif isinstance(val, (int, float)) and val != 0.0:
                ws[f"D{row_num}"] = val
            elif val not in (0.0, None):
                ws[f"D{row_num}"] = val
            if remark:
                ws[f"F{row_num}"] = remark

    # 4. ESTIMATED SHIPPING COST & TOTAL (47행 환율, 49~51행 예상비용, 52행 TOTAL)
    ws["H47"] = f"[EXCHANGE RATE KRW {fx_rate:,.2f}]"

    est_air_val = _to_num(items_df.loc[12, "요율/금액"]) if len(items_df) > 12 else 0.0
    est_orig_val = _to_num(items_df.loc[13, "요율/금액"]) if len(items_df) > 13 else 0.0
    est_dest_val = _to_num(items_df.loc[14, "요율/금액"]) if len(items_df) > 14 else 0.0

    ws["D49"] = est_air_val
    ws["D50"] = est_orig_val
    ws["D51"] = est_dest_val

    for df_idx, excel_row in [(12, 49), (13, 50), (14, 51)]:
        if df_idx < len(items_df):
            rem = str(items_df.loc[df_idx, "비고/세부"] or "").strip()
            if rem:
                ws[f"F{excel_row}"] = rem

    ws["D52"] = f"=D49+D50+(D51*{fx_rate})"

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def convert_xlsx_to_pdf(xlsx_bytes: bytes) -> tuple[bytes | None, str]:
    """채워진 xlsx 바이트를 임시 폴더에 저장 후 LibreOffice로 pdf 바이트로 변환합니다."""
    soffice_bin = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice_bin:
        return (
            None,
            "서버에서 LibreOffice(`soffice`)를 찾지 못했습니다. 저장소 루트에 `packages.txt`(`libreoffice-calc`, `fonts-nanum`)를 추가하고 Reboot app을 진행해 주세요.",
        )

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_path = Path(tmpdir)
        in_xlsx = tmp_path / "quote_filled.xlsx"
        out_pdf = tmp_path / "quote_filled.pdf"
        in_xlsx.write_bytes(xlsx_bytes)

        try:
            proc = subprocess.run(
                [
                    soffice_bin,
                    "--headless",
                    "--norestore",
                    "--convert-to",
                    "pdf",
                    str(in_xlsx),
                    "--outdir",
                    str(tmp_path),
                ],
                capture_output=True,
                text=True,
                timeout=60,
            )
            if proc.returncode != 0:
                err_detail = (proc.stderr or proc.stdout or "").strip()
                return None, f"PDF 변환 실패: {err_detail or '알 수 없는 오류'}"

            if out_pdf.exists() and out_pdf.stat().st_size > 0:
                return out_pdf.read_bytes(), ""

            return None, "PDF 파일이 생성되지 않았습니다."
        except subprocess.TimeoutExpired:
            return None, "PDF 변환 시간이 초과되었습니다. 잠시 후 다시 시도해 주세요."
        except Exception as e:
            return None, f"PDF 변환 중 오류: {e}"


# 4. 업무별 화면 전환: 기본 탭 대신 좌측 전용 내비게이션 사용
# 페이지를 전환해도 Streamlit 세션 상태와 기존 입력값은 유지됩니다.

# --- 홈: 독립형 업무 포털 대문 ---
if selected_page == "홈":
    st.markdown("""
    <style>
    .home-welcome { padding:30px 32px; border-radius:22px; background:linear-gradient(115deg,#E7F5FC 0%,#DDEBFF 58%,#E9EFFF 100%); border:1px solid #D2E5F4; margin:6px 0 24px; }
    .home-eyebrow { color:#397FA8; font-size:10px; font-weight:850; letter-spacing:.2em; }
    .home-title { color:#1C3150; font-size:32px; font-weight:850; letter-spacing:-.05em; margin:10px 0 7px; line-height:1.25; }
    .home-desc { color:#526A82; font-size:14px; }
    .home-section { color:#253B60; font-size:18px; font-weight:800; letter-spacing:-.03em; margin:10px 0 12px; }
    .home-card { background:#FFFFFF; border:1px solid #DCE8F2; border-radius:18px; padding:21px 21px 15px; min-height:142px; box-shadow:0 7px 22px rgba(54,91,130,.055); }
    .home-card-icon { font-size:25px; margin-bottom:12px; }
    .home-card-title { color:#243954; font-size:17px; font-weight:800; margin-bottom:5px; }
    .home-card-desc { color:#71839A; font-size:12px; line-height:1.55; }
    .home-foot { color:#8090A3; font-size:11px; margin-top:24px; padding-top:14px; border-top:1px solid #DCE8F2; }
    </style>
    <div class="home-welcome">
      <div class="home-eyebrow">WELCOME TO ICEL LOGISTICS</div>
      <div class="home-title">물류 업무의 시작,<br>ICEL WORKSPACE</div>
      <div class="home-desc">이메일부터 견적, 선박 추적, 무역 서류 검토까지 필요한 업무를 선택하세요.</div>
    </div>
    <div class="home-section">업무 바로가기 <span style="font-size:11px;color:#8193A8;font-weight:500;margin-left:8px">SELECT A WORKSPACE</span></div>
    """, unsafe_allow_html=True)

    home_cards = [
        ("✉️", "이메일 업무", "해외 파트너와 주고받는 무역·포워딩 이메일 작성 및 번역", "이메일 업무"),
        ("🧾", "견적 관리", "항공 운임 정보를 정리하고 ICEL 견적서 양식 자동 작성", "견적 관리"),
        ("🚢", "선박 추적 · 물류 현황", "선박 자료를 바탕으로 운항·통관·배송 현황 보고서 작성", "선박 추적 · 물류 현황"),
        ("📑", "서류 관리", "B/L, Invoice, Packing List 등 무역 서류 요약 및 항목 대조", "서류 관리"),
    ]
    for row_start in (0, 2):
        cols = st.columns(2, gap="large")
        for col, item in zip(cols, home_cards[row_start:row_start+2]):
            icon, title, desc, page_name = item
            with col:
                st.markdown(f"<div class='home-card'><div class='home-card-icon'>{icon}</div><div class='home-card-title'>{title}</div><div class='home-card-desc'>{desc}</div></div>", unsafe_allow_html=True)
                if st.button(f"{title} 열기  →", key=f"home_open_{row_start}_{page_name}", use_container_width=True, type="primary"):
                    st.session_state["main_navigation"] = page_name
                    st.rerun()

    st.markdown("<div class='home-foot'>ICEL LOGISTICS · SMART LOGISTICS WORKSPACE<br>AI가 작성한 내용과 자동 추출된 정보는 발송·제출 전에 담당자가 원문과 대조해 주세요.</div>", unsafe_allow_html=True)

# --- 메뉴 1: 이메일 작성·번역 ---
elif selected_page == "이메일 업무":
    st.markdown("<div class='section-kicker'>01 / COMMUNICATION</div>", unsafe_allow_html=True)
    st.subheader("ICEL LOGISTICS 무역·포워딩 이메일 작성 및 번역")
    st.caption("일반 PDF·스캔 PDF(최대 5페이지)·엑셀·CSV 파일을 올리거나 내용을 입력해 이메일 초안을 만듭니다.")

    col1, col2 = st.columns(2)
    with col1:
        purpose = st.selectbox(
            "업무 상황",
            [
                "운임 견적 안내",
                "선적 스케줄/도착 안내",
                "서류 보완 요청",
                "지연·체선료(Demurrage/Detention) 정중 안내",
                "단순 번역(원문 그대로 의미 전달)",
            ],
        )
    with col2:
        target_lang = st.selectbox(
            "작성/번역 언어",
            ["영어 (English)", "베트남어 (Tiếng Việt)", "중국어 (中文)", "한국어"],
        )

    email_file = st.file_uploader(
        "참고 파일 업로드 (PDF, XLSX, XLS, CSV - 선택)",
        type=["pdf", "xlsx", "xls", "csv"],
        key="upload_email_file",
    )

    memo = st.text_area(
        "전달할 핵심 내용 또는 번역할 원문",
        height=150,
        placeholder="예) 하이퐁발 부산행 40HQ 견적 안내. ETD 12/15, ETA 12/19 예정이며 서류 제출 지연 시 체선료 발생 가능성을 정중히 안내해 줘.",
        key="text_email_memo",
    )

    if st.button("이메일/번역 생성", type="primary", key="btn_email"):
        extracted_text, scan_imgs, scan_notice = parse_uploaded_file(email_file)
        combined_input = "\n\n".join(
            [
                part
                for part in [
                    memo.strip(),
                    f"[첨부 파일: {email_file.name}]\n{extracted_text}" if extracted_text else "",
                ]
                if part
            ]
        ).strip()

        if not combined_input and not scan_imgs:
            st.error("내용을 입력하거나 참고 파일을 올려 주세요.")
        else:
            if scan_notice:
                st.warning(scan_notice)
            if extracted_text:
                with st.expander("첨부 파일 텍스트/상태 미리보기 (검수용)", expanded=False):
                    st.text(extracted_text[:3000] + ("..." if len(extracted_text) > 3000 else ""))

            with st.spinner("초안을 작성하는 중입니다..."):
                is_translation_only = purpose.startswith("단순 번역")
                sys_prompt = (
                    "당신은 'ICEL LOGISTICS' 국제물류 포워딩 회사의 숙련된 실무자입니다. "
                    "정중하고 명확한 비즈니스 문체로 작성하세요. "
                    "스캔 이미지나 원문에서 흐릿하거나 불확실한 날짜·금액·규정은 [확인 필요]로 표시하고 임의로 지어내지 마세요. "
                    f"HS CODE나 관세율 관련 확인이 필요한 내용은 임의로 단정하지 말고 관세법령정보포털(CLIP, {CLIP_URL})에서 확인하도록 안내하세요."
                )
                user_prompt = (
                    "회사명: ICEL LOGISTICS\n"
                    f"상황: {purpose}\n"
                    f"목표 언어: {target_lang}\n"
                    f"입력 및 참고 자료:\n{combined_input or '(첨부 스캔 이미지만 제공됨)'}\n\n"
                    + (
                        "원문의 뜻이 왜곡되지 않게 자연스럽게 번역만 작성해 주세요."
                        if is_translation_only
                        else "이메일의 '제목(Subject)'과 '본문(Body)'을 나누어 작성해 주세요. 서명은 발송 메일에서 추가할 예정이므로 본문 끝에 서명 블록은 넣지 마세요."
                    )
                )
                result = ask_claude(
                    sys_prompt,
                    user_prompt,
                    image_b64_list=scan_imgs,
                    model=model_name,
                )
                render_copyable_result("생성 결과", result)

# --- 메뉴 2: 견적 초안 생성 (항공 / 해상 분리) ---
elif selected_page == "견적 관리":
    st.markdown("<div class='section-kicker'>02 / QUOTATION</div>", unsafe_allow_html=True)
    st.subheader("ICEL LOGISTICS 견적서 자동 작성 및 양식 출력")
    st.caption(
        f"운송 모드별 양식에 맞춰 견적 초안을 작성합니다. "
        f"(HS CODE·관세율 참고: [관세법령정보포털 CLIP]({CLIP_URL}))"
    )

    air_subtab, sea_subtab = st.tabs([
        "✈️ 항공 견적 (AIR)",
        "🚢 해상 견적 (SEA - 준비중)",
    ])

    with air_subtab:
        if not TEMPLATE_PATH.exists():
            st.error(
                f"저장소 루트에 `{TEMPLATE_PATH}` 파일이 없습니다. 빈 항공 견적 양식 엑셀(`icel_quote_template.xlsx`)을 `app.py`와 같은 위치에 올려 주세요."
            )
        else:
            st.markdown("#### 1. 건별 기본 정보 (제목 · TO · FROM)")
            quote_title = st.text_input(
                "견적 제목 (건마다 변경)",
                value="인천 - 하노이 향 일반 항공 수출 운송(DAP)",
                key="air_quote_title_input",
            )

            col_to1, col_to2, col_from1, col_date = st.columns([1.2, 1.3, 1.3, 1.0])
            with col_to1:
                shipper_contact = st.text_input(
                    "화주 담당자 (TO · B9:E9)",
                    placeholder="예) 000과장님",
                    key="air_shipper_contact_input",
                )
            with col_to2:
                shipper_name = st.text_input(
                    "화주명 (TO · F9:J9)",
                    placeholder="예) 무슨무슨회사",
                    key="air_shipper_name_input",
                )
            with col_from1:
                our_contact = st.text_input(
                    "우리 회사 담당자 (FROM · B10:E10)",
                    placeholder="예) 000주임",
                    key="air_our_contact_input",
                )
            with col_date:
                quoted_date_val = st.date_input(
                    "견적일 (Quoted Date)",
                    value=datetime.date.today(),
                    key="air_quoted_date_input",
                )
            st.caption("※ FROM 영역의 회사명(`F10:J10` — `㈜아이씨이엘로지스틱스`)은 양식 기준으로 고정 유지됩니다.")

            st.markdown("#### 2. 항공 운송 구간·중량·환율 및 참고 파일")
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                pol = st.text_input("출발지 (POL)", value="ICN", key="air_q_pol")
                pod = st.text_input("도착지 (POD)", value="HAN", key="air_q_pod")
            with c2:
                carrier = st.text_input("항공사/운송 (CARRIER)", value="KE (CONSOL)", key="air_q_carrier")
                fx_rate = st.number_input("적용 환율 (KRW/USD)", min_value=1.0, step=1.0, value=1350.0, key="air_q_fx")
            with c3:
                cw_kg = st.number_input("청구중량 CW (KG)", min_value=0.0, step=10.0, value=200.0, key="air_q_cw")
                gw_kg = st.number_input("총중량 GW (KG)", min_value=0.0, step=10.0, value=200.0, key="air_q_gw")
            with c4:
                frequency = st.text_input("운항빈도 (FREQUANCY)", value="DAILY", key="air_q_freq")
                ts_type = st.text_input("경유/직항 (T/S)", value="DIRECT", key="air_q_ts")

            c5, c6, c7, c8 = st.columns(4)
            with c5:
                truck_1t_units = st.number_input("인천 TRUCKING (1T 단위 수량)", min_value=0.0, step=0.5, value=1.0, key="air_q_t1")
            with c6:
                truck_125t_units = st.number_input("하노이 TRUCKING (1.25T 단위 수량)", min_value=0.0, step=0.5, value=1.0, key="air_q_t125")
            with c7:
                schedule_remark = st.text_input("스케줄 비고 (H20)", value="ETD : ~ ETA :", key="air_q_sched_rem")
            with c8:
                validity_text = st.text_input("운임 유효기간 (A22)", value="*운임 유효 기간 : ~2026/  /", key="air_q_valid")

            fsc_remark = st.text_input("FSC 안내 문구 (A23)", value="*FSC(유류할증료) 원/KG 인상 예정", key="air_q_fsc_rem")

            quote_file = st.file_uploader(
                "항공사/파트너 견적서·화물정보 업로드 (PDF, XLSX, XLS, CSV - 선택)",
                type=["pdf", "xlsx", "xls", "csv"],
                key="air_upload_quote_file",
            )
            quote_memo = st.text_area(
                "AI 초안 반영 메모 (1번 항공운임, 2번 인천 부대비용, 3번 하노이 부대비용 등)",
                height=95,
                placeholder="예) +100KG 항공운임 2,400원, FSC 500원. 인천 HANDLING 30,000원, THC 120원/KG, AIRPORT 15,000원, TRUCKING 120,000원. 하노이 THC 0.15 USD/KG, D/O 45 USD, HANDLING 35 USD, IMPORT CUSTOMS 50 USD, TRUCKING 80 USD.",
                key="air_text_quote_memo",
            )

            if "air_quote_items_df" not in st.session_state:
                st.session_state["air_quote_items_df"] = make_base_air_items_df()

            b1, b2, b3 = st.columns([1.4, 1.3, 1.0])
            with b1:
                run_ai_draft = st.button("🤖 AI로 1~3번 운임·비용 초안 채우기", type="primary", key="btn_air_quote_ai_fill")
            with b2:
                run_recalc = st.button("🧮 입력 중량·요율로 4번 예상비용 계산", key="btn_air_quote_recalc")
            with b3:
                run_reset = st.button("↩️ 표 초기화", key="btn_air_quote_reset")

            if run_reset:
                st.session_state["air_quote_items_df"] = make_base_air_items_df()
                st.rerun()

            if run_ai_draft:
                extracted_q_text, q_scan_imgs, q_scan_notice = parse_uploaded_file(quote_file)
                if q_scan_notice:
                    st.warning(q_scan_notice)
                if extracted_q_text:
                    with st.expander("첨부 견적 파일 텍스트 미리보기", expanded=False):
                        st.text(extracted_q_text[:3000] + ("..." if len(extracted_q_text) > 3000 else ""))

                with st.spinner("AI가 1~3번 항공운임 및 수출/수입 부대비용 초안을 채우는 중입니다..."):
                    sys_prompt = (
                        "당신은 'ICEL LOGISTICS' 항공화물 견적 실무 보조 AI입니다. "
                        "제공된 메모와 첨부 자료를 바탕으로 1번 항공운임, 2번 인천 부대비용, 3번 하노이 부대비용 값을 추출해 "
                        "반드시 유효한 JSON만 출력하세요. 정보가 없는 항목은 임의로 지어내지 말고 0(또는 'AT COST')으로 두세요. "
                        f"HS CODE 및 관세율 확인이 필요한 경우 임의로 확정하지 말고 관세법령정보포털(CLIP, {CLIP_URL})에서 대조하도록 비고에 안내하세요."
                    )
                    user_prompt = (
                        f"견적 제목: {quote_title}\n"
                        f"POL: {pol}, POD: {pod}, CARRIER: {carrier}, CW: {cw_kg}KG, GW: {gw_kg}KG, 환율: {fx_rate}\n"
                        f"입력 메모:\n{quote_memo or '(메모 없음)'}\n"
                        f"첨부 자료:\n{extracted_q_text or '(첨부 텍스트 없음)'}\n\n"
                        "아래 JSON 형식만 반환하세요:\n"
                        "{\n"
                        '  "air_freight": {"pol": "", "pod": "", "carrier": "", "rate_100kg": 0, "rate_remark": "", "fsc": 0, "fsc_remark": "", "frequency": "", "ts": "", "schedule_remark": ""},\n'
                        '  "origin_charges": {\n'
                        '    "handling": {"rate": 0, "remark": ""},\n'
                        '    "thc": {"rate": 0, "remark": ""},\n'
                        '    "airport": {"rate": 0, "remark": ""},\n'
                        '    "trucking": {"rate": 0, "remark": ""},\n'
                        '    "customs": {"rate": "AT COST", "remark": "실비 정산"}\n'
                        "  },\n"
                        '  "dest_charges": {\n'
                        '    "thc": {"rate": 0, "remark": ""},\n'
                        '    "do_charge": {"rate": 0, "remark": ""},\n'
                        '    "handling": {"rate": 0, "remark": ""},\n'
                        '    "customs": {"rate": 0, "remark": ""},\n'
                        '    "trucking": {"rate": 0, "remark": ""}\n'
                        "  }\n"
                        "}"
                    )
                    raw_ai_out = ask_claude(
                        sys_prompt,
                        user_prompt,
                        image_b64_list=q_scan_imgs,
                        model=model_name,
                    )
                    try:
                        parsed_obj = _extract_json_object(raw_ai_out)
                        updated_df = apply_ai_air_draft_to_df(parsed_obj, st.session_state["air_quote_items_df"])
                        updated_df = compute_air_estimated_costs(
                            updated_df,
                            cw_kg=cw_kg,
                            truck_1t_units=truck_1t_units,
                            truck_125t_units=truck_125t_units,
                        )
                        st.session_state["air_quote_items_df"] = updated_df
                        st.success("AI 초안과 4번 예상비용 계산값이 표에 반영되었습니다. 아래 표에서 바로 수정할 수 있습니다.")
                    except Exception as parse_err:
                        st.warning(f"JSON 파싱 중 안내({parse_err}): AI 응답 원문을 확인해 주세요.")
                        st.code(raw_ai_out, language=None)

            if run_recalc:
                recalc_df = compute_air_estimated_costs(
                    st.session_state["air_quote_items_df"],
                    cw_kg=cw_kg,
                    truck_1t_units=truck_1t_units,
                    truck_125t_units=truck_125t_units,
                )
                st.session_state["air_quote_items_df"] = recalc_df
                st.success("현재 1~3번 항공 항목과 중량·단위 기준으로 4번 예상비용을 다시 계산했습니다.")

            st.markdown("#### 3. 화면에서 항목 수정 (`st.data_editor`)")
            st.caption("1~4번 항공 항목의 `요율/금액`과 `비고/세부`를 클릭해 자유롭게 수정하세요.")

            edited_df = st.data_editor(
                st.session_state["air_quote_items_df"],
                use_container_width=True,
                num_rows="fixed",
                disabled=["섹션", "항목", "통화", "단위"],
                key="air_quote_items_editor",
            )
            st.session_state["air_quote_items_df"] = edited_df

            preview_est_air = _to_num(edited_df.loc[12, "요율/금액"])
            preview_est_orig = _to_num(edited_df.loc[13, "요율/금액"])
            preview_est_dest = _to_num(edited_df.loc[14, "요율/금액"])
            preview_total_krw = preview_est_air + preview_est_orig + (preview_est_dest * fx_rate)

            st.info(
                f"**4번 예상비용 & TOTAL 미리보기 (환율 {fx_rate:,.2f} KRW/USD)**\n\n"
                f"- 예상 항공운임 (`D49`): **KRW {preview_est_air:,.0f}** | "
                f"예상 선적지 비용 (`D50`): **KRW {preview_est_orig:,.0f}** | "
                f"예상 도착지 비용 (`D51`): **USD {preview_est_dest:,.2f}**\n"
                f"- **TOTAL (`D52`):** **KRW {preview_total_krw:,.0f}**"
            )

            st.markdown("#### 4. 항공 회사 양식(.xlsx) 채우기 및 엑셀·PDF 다운로드")
            formatted_date = quoted_date_val.strftime("%Y/%m/%d")
            safe_title = re.sub(r'[\\/:*?"<>|]+', "_", quote_title).strip() or "ICEL_항공견적서"

            try:
                filled_xlsx_bytes = fill_icel_air_quote_xlsx(
                    template_path=TEMPLATE_PATH,
                    quote_title=quote_title,
                    quoted_date_str=formatted_date,
                    shipper_contact=shipper_contact,
                    shipper_name=shipper_name,
                    our_contact=our_contact,
                    pol=pol,
                    pod=pod,
                    carrier=carrier,
                    frequency=frequency,
                    ts_type=ts_type,
                    schedule_remark=schedule_remark,
                    validity_text=validity_text,
                    fsc_remark=fsc_remark,
                    fx_rate=fx_rate,
                    items_df=edited_df,
                )
                pdf_bytes, pdf_msg = convert_xlsx_to_pdf(filled_xlsx_bytes)

                dl1, dl2 = st.columns(2)
                with dl1:
                    st.download_button(
                        label="📥 채워진 항공 양식 다운로드 (.xlsx)",
                        data=filled_xlsx_bytes,
                        file_name=f"{safe_title}_{quoted_date_val.strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        key="btn_dl_air_quote_xlsx",
                    )
                with dl2:
                    if pdf_bytes:
                        st.download_button(
                            label="📄 변환된 항공 견적서 다운로드 (.pdf)",
                            data=pdf_bytes,
                            file_name=f"{safe_title}_{quoted_date_val.strftime('%Y%m%d')}.pdf",
                            mime="application/pdf",
                            key="btn_dl_air_quote_pdf",
                        )
                    else:
                        st.warning(pdf_msg)
            except Exception as build_err:
                st.error(f"항공 견적서 양식 생성 중 오류: {build_err}")

    with sea_subtab:
        st.info(
            "### 🚢 해상 견적서(SEA) 자동화 기능은 준비 중입니다.\n\n"
            "해상 전용 표준 양식(`icel_sea_quote_template.xlsx`)과 컨테이너/LCL 항목 규칙이 확정되면 "
            "항공 탭과 동일하게 **AI 초안 채우기 → 화면 수정 → 엑셀/PDF 다운로드** 흐름으로 연결할 예정입니다."
        )
        st.markdown(
            "**해상 견적 자동화 반영 예정 항목 (참고)**\n"
            "* **기본 정보:** 견적 제목, `TO` (화주 담당자 / 화주명), `FROM` (우리 회사 담당자 / 회사명 고정), 견적일, 유효기간\n"
            "* **운송 조건:** `POL`, `POD`, 운송모드(`FCL 20FT / 40HQ / LCL`), 선사(`CARRIER`), 인코텀즈(`FOB / CIF / DAP` 등), 스케줄(`ETD / ETA`)\n"
            "* **비용 구성:** `Ocean Freight`, `BAF/CAF/LSS` 등 할증료, 출발지/도착지 로컬 차지(`THC`, `D/O`, `Handling`, `Customs`, `Trucking`), 적용 환율 및 합계"
        )

# --- 메뉴 3: 선박 추적 및 물류 현황 보고 ---
elif selected_page == "선박 추적 · 물류 현황":
    st.markdown("<div class='section-kicker'>03 / VESSEL & SHIPMENT</div>", unsafe_allow_html=True)
    st.subheader("선박 추적 · 해상운송 통합 현황")
    st.caption("MarineTraffic 등에서 직접 조회한 자료를 첨부하고, 확인된 정보와 담당자 입력 정보를 구분해 보고서를 작성합니다.")

    with st.container(border=True):
        st.markdown("<div class='section-kicker'>01 / SHIPMENT PROFILE</div>", unsafe_allow_html=True)
        st.markdown("#### 선적 기본 정보")
        p1, p2, p3 = st.columns(3)
        with p1:
            vessel_name = st.text_input("선박명", placeholder="예) MSC LELLA", key="track_vessel_name")
            imo_number = st.text_input("IMO 번호", placeholder="예) 9947158", key="track_imo")
        with p2:
            origin_port = st.text_input("출발항 (POL)", placeholder="예) BUSAN NEW PORT", key="track_origin")
            destination_port = st.text_input("도착항 (POD)", placeholder="예) MANZANILLO", key="track_destination")
        with p3:
            bl_number = st.text_input("B/L 번호 (선택)", placeholder="필요한 경우 입력", key="track_bl")
            report_date = st.date_input("보고서 기준일", value=datetime.date.today(), key="track_report_date")

    with st.container(border=True):
        st.markdown("<div class='section-kicker'>02 / SOURCE MATERIAL</div>", unsafe_allow_html=True)
        st.markdown("#### 선박 추적 자료 첨부")
        tracking_files = st.file_uploader(
            "MarineTraffic / VesselFinder 화면 캡처 또는 자료 (PNG, JPG, PDF, XLSX, XLS, CSV)",
            type=["png", "jpg", "jpeg", "webp", "pdf", "xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key="tracking_source_files",
            help="위치 지도, 현재 속도, ETA, 항로, 항만 일정이 보이는 화면을 첨부해 주세요. 원본 자료에 고객 개인정보가 포함되어 있는지 먼저 확인해 주세요.",
        )
        tracking_note = st.text_area(
            "추가 운송 정보 및 담당자 메모",
            height=110,
            placeholder="예) 선사 안내 ETA: 12/11 05:00 UTC. 통관 서류는 현지 파트너에게 전달 완료. 하역 일정은 아직 미확정.",
            key="tracking_manual_note",
        )

    with st.container(border=True):
        st.markdown("<div class='section-kicker'>03 / DESTINATION & DELIVERY</div>", unsafe_allow_html=True)
        st.markdown("#### 입항 이후 일정 및 진행 상태")
        d1, d2, d3 = st.columns(3)
        with d1:
            berth_status = st.selectbox("접안 및 하역", ["미확인", "예정", "진행 중", "완료", "지연"], key="track_berth")
            customs_status = st.selectbox("수입통관", ["미확인", "서류 준비 중", "신고 완료", "검사 중", "통관 완료", "보류/지연"], key="track_customs")
        with d2:
            inland_status = st.selectbox("내륙운송", ["미확인", "배차 예정", "배차 완료", "운송 중", "완료", "지연"], key="track_inland")
            delivery_status = st.selectbox("최종 배송", ["미확인", "예정", "배송 중", "배송 완료", "지연"], key="track_delivery")
        with d3:
            target_delivery = st.text_input("최종 배송 목표일", placeholder="예) 2026-12-18 또는 미정", key="track_delivery_date")
            local_contact = st.text_input("현지 담당자 / 파트너 (선택)", placeholder="담당자 또는 업체", key="track_local_contact")

    if st.button("선박 · 물류 현황 보고서 생성", type="primary", key="btn_generate_tracking_report", use_container_width=True):
        if not vessel_name.strip() and not imo_number.strip():
            st.error("선박명 또는 IMO 번호 중 하나는 입력해 주세요.")
        elif not tracking_files and not tracking_note.strip():
            st.error("선박 추적 자료를 첨부하거나 운송 정보를 입력해 주세요.")
        else:
            extracted_parts = []
            tracking_images = []
            notices = []
            for uploaded in tracking_files:
                suffix = Path(uploaded.name).suffix.lower()
                if suffix in {".png", ".jpg", ".jpeg", ".webp"}:
                    try:
                        img = Image.open(io.BytesIO(uploaded.getvalue())).convert("RGB")
                        img_out = io.BytesIO()
                        img.save(img_out, format="PNG")
                        tracking_images.append(base64.b64encode(img_out.getvalue()).decode("ascii"))
                    except Exception as image_err:
                        notices.append(f"{uploaded.name}: 이미지 처리 실패 ({type(image_err).__name__})")
                else:
                    txt, imgs, notice = parse_uploaded_file(uploaded)
                    if txt:
                        extracted_parts.append(f"[첨부 파일: {uploaded.name}]\n{txt}")
                    tracking_images.extend(imgs)
                    if notice:
                        notices.append(notice)
            for notice in notices:
                st.warning(notice)

            shipment_context = (
                f"보고서 기준일: {report_date.isoformat()}\n"
                f"선박명: {vessel_name or '자료에서 확인'}\nIMO 번호: {imo_number or '자료에서 확인'}\n"
                f"출발항: {origin_port or '미입력'}\n도착항: {destination_port or '미입력'}\n"
                f"B/L 번호: {bl_number or '미입력'}\n"
                f"접안/하역 상태: {berth_status}\n수입통관 상태: {customs_status}\n"
                f"내륙운송 상태: {inland_status}\n최종 배송 상태: {delivery_status}\n"
                f"최종 배송 목표일: {target_delivery or '미입력'}\n현지 담당자: {local_contact or '미입력'}\n"
                f"담당자 메모: {tracking_note or '없음'}\n\n"
                + "\n\n".join(extracted_parts)
            )
            system_prompt = (
                "당신은 국제 해상운송 포워딩 업무 보고서 작성 보조자입니다. 첨부 이미지와 문서 및 담당자 입력값만 근거로 한국어 보고서를 작성하세요. "
                "선박 위치, 속도, 운항 거리, 진행률, ETA, 실제 출항/도착 시각을 자료에서 확인할 수 없으면 추정하거나 만들어내지 말고 '자료 미확인'으로 표시하세요. "
                "입항 이후 접안·하역·통관·반출·내륙운송·최종 배송은 담당자가 입력한 상태만 반영하고, 근거가 없는 날짜나 완료 여부는 절대 생성하지 마세요. "
                "예상 일정과 실제 실적을 명확히 구분하고, 시간대(UTC/현지시간)가 있으면 함께 표시하세요. "
                "보고서 구성: 1) 선박 및 운송 구간 요약 2) 현재 운항 정보 및 ETA 3) 출항·입항 일정 4) 통관·배송 진행 단계 5) 체크리스트 6) 지연 리스크 및 종합 의견 7) 자료 출처와 미확인 항목. "
                "숫자·날짜의 자료 간 불일치가 있으면 임의로 하나를 선택하지 말고 차이를 지적하세요."
            )
            user_prompt = f"다음 선적 건의 현황 보고서를 작성해 주세요.\n\n{shipment_context}"
            with st.spinner("첨부 자료를 확인하고 물류 현황 보고서를 작성하고 있습니다..."):
                try:
                    report_text = ask_claude(
                        system_prompt,
                        user_prompt,
                        image_b64_list=tracking_images,
                        max_tokens=6000,
                        model=model_name,
                    )
                    st.session_state["latest_tracking_report"] = report_text
                    st.session_state["latest_tracking_meta"] = {
                        "vessel": vessel_name or imo_number or "선박 정보 미입력",
                        "route": f"{origin_port or '출발항 미입력'} → {destination_port or '도착항 미입력'}",
                        "date": report_date.strftime("%Y-%m-%d"),
                    }
                except Exception as tracking_err:
                    st.error(f"보고서 생성 중 오류가 발생했습니다: {tracking_err}")

    if st.session_state.get("latest_tracking_report"):
        st.divider()
        st.markdown("<div class='section-kicker'>04 / REPORT OUTPUT</div>", unsafe_allow_html=True)
        st.markdown("#### 생성된 물류 현황 보고서")
        meta = st.session_state.get("latest_tracking_meta", {})
        st.caption(f"{meta.get('vessel', '')}  ·  {meta.get('route', '')}  ·  기준일 {meta.get('date', '')}")
        st.markdown(st.session_state["latest_tracking_report"])
        try:
            from reportlab.lib import colors
            from reportlab.lib.pagesizes import A4
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib.enums import TA_LEFT
            from reportlab.pdfbase import pdfmetrics
            from reportlab.pdfbase.cidfonts import UnicodeCIDFont
            from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
            pdfmetrics.registerFont(UnicodeCIDFont("HYSMyeongJo-Medium"))
            pdf_buffer = io.BytesIO()
            pdf_doc = SimpleDocTemplate(pdf_buffer, pagesize=A4, rightMargin=42, leftMargin=42, topMargin=42, bottomMargin=42)
            styles = getSampleStyleSheet()
            title_style = ParagraphStyle("IcelTitle", parent=styles["Title"], fontName="HYSMyeongJo-Medium", fontSize=19, leading=25, textColor=colors.HexColor("#142D40"), alignment=TA_LEFT, spaceAfter=8)
            body_style = ParagraphStyle("IcelBody", parent=styles["BodyText"], fontName="HYSMyeongJo-Medium", fontSize=9, leading=15, textColor=colors.HexColor("#263746"), spaceAfter=5)
            small_style = ParagraphStyle("IcelSmall", parent=body_style, fontSize=8, textColor=colors.HexColor("#607586"))
            story = [Paragraph("ICEL LOGISTICS", small_style), Paragraph("해상운송 · 통관 · 배송 현황 보고서", title_style), Paragraph(html.escape(f"{meta.get('vessel','')}  |  {meta.get('route','')}  |  기준일 {meta.get('date','')}"), small_style), Spacer(1, 14)]
            for line in st.session_state["latest_tracking_report"].splitlines():
                line = line.strip()
                if not line:
                    story.append(Spacer(1, 4))
                elif line.startswith("#"):
                    story.append(Paragraph(html.escape(line.lstrip("# ")), ParagraphStyle("IcelHead", parent=body_style, fontSize=12, leading=17, textColor=colors.HexColor("#087F83"), spaceBefore=7, spaceAfter=5)))
                else:
                    clean = line.replace("**", "").replace("`", "")
                    story.append(Paragraph(html.escape(clean).replace("  ", " "), body_style))
            pdf_doc.build(story)
            st.download_button("보고서 PDF 다운로드", data=pdf_buffer.getvalue(), file_name=f"ICEL_물류현황_{meta.get('date','')}.pdf", mime="application/pdf", type="primary", key="btn_tracking_pdf")
        except Exception as pdf_err:
            st.warning(f"PDF 생성 모듈 또는 한글 폰트 처리에 문제가 있어 텍스트 보고서만 표시합니다. ({type(pdf_err).__name__})")

# --- 메뉴 4: 서류 요약·대조 ---
elif selected_page == "서류 관리":
    st.markdown("<div class='section-kicker'>04 / DOCUMENT CONTROL</div>", unsafe_allow_html=True)
    st.subheader("선적·무역 서류 요약 및 항목 대조")
    st.caption(
        f"일반 PDF·스캔 PDF(최대 5페이지)·엑셀·CSV 파일을 올리거나 텍스트를 직접 붙여넣어 비교할 수 있습니다. "
        f"(HS CODE·품목분류 확인: [관세법령정보포털 CLIP]({CLIP_URL}))"
    )

    col_left, col_right = st.columns(2)

    with col_left:
        st.markdown("#### 서류 1 (기준 서류: 예 B/L 또는 Invoice)")
        file_a = st.file_uploader(
            "서류 1 파일 업로드 (PDF, XLSX, XLS, CSV)",
            type=["pdf", "xlsx", "xls", "csv"],
            key="upload_doc_a",
        )
        doc_a = st.text_area(
            "서류 1 텍스트 추가/직접 입력",
            height=140,
            placeholder="파일을 올리지 않거나 보충할 내용이 있다면 여기에 붙여넣으세요.",
            key="text_doc_a",
        )

    with col_right:
        st.markdown("#### 서류 2 (비교 서류: 예 Packing List 또는 CI - 선택)")
        file_b = st.file_uploader(
            "서류 2 파일 업로드 (PDF, XLSX, XLS, CSV)",
            type=["pdf", "xlsx", "xls", "csv"],
            key="upload_doc_b",
        )
        doc_b = st.text_area(
            "서류 2 텍스트 추가/직접 입력",
            height=140,
            placeholder="비교할 서류가 있다면 파일을 올리거나 붙여넣으세요.",
            key="text_doc_b",
        )

    if st.button("서류 분석 시작", type="primary", key="btn_doc"):
        text_a, imgs_a, notice_a = parse_uploaded_file(file_a)
        text_b, imgs_b, notice_b = parse_uploaded_file(file_b)

        combined_a = "\n".join([part for part in [text_a, doc_a.strip()] if part]).strip()
        combined_b = "\n".join([part for part in [text_b, doc_b.strip()] if part]).strip()
        all_scan_imgs = imgs_a + imgs_b

        if not combined_a and not imgs_a:
            st.error("최소한 서류 1의 파일이나 텍스트를 입력해 주세요.")
        else:
            for notice in [notice_a, notice_b]:
                if notice:
                    st.warning(notice)

            if combined_a or combined_b:
                with st.expander("추출된 서류 텍스트/상태 미리보기 (검수용)", expanded=False):
                    st.markdown("**[서류 1]**")
                    st.text((combined_a or "(스캔 이미지만 있음)")[:3000])
                    if combined_b or imgs_b:
                        st.markdown("**[서류 2]**")
                        st.text((combined_b or "(스캔 이미지만 있음)")[:3000])

            with st.spinner("서류 내용을 분석하고 대조하는 중입니다..."):
                sys_prompt = (
                    "당신은 'ICEL LOGISTICS' 무역 서류 검토 보조 AI입니다. "
                    "입력된 서류(텍스트 및 스캔 이미지)에서 핵심 정보(화주/수하인, 출발·도착지, 품명, 수량, 중량, 금액/조건 등)를 요약하세요. "
                    "서류 2가 있으면 서류 1과 서류 2의 차이점이나 불일치 가능성이 있는 항목을 표나 목록으로 명확히 짚어주세요. "
                    "원문이나 이미지에서 판독이 어렵거나 없는 내용은 추측하지 말고 [확인 필요] 또는 '원문 미기재'로 표시하세요. "
                    f"HS CODE 및 품목분류·관세율 확인이 필요한 경우 임의로 확정하지 말고 관세법령정보포털(CLIP, {CLIP_URL})에서 대조하도록 안내하세요."
                )
                combined_prompt = (
                    f"[서류 1]\n{combined_a or '(스캔 이미지 참조)'}\n\n"
                    f"[서류 2]\n{combined_b if (combined_b or imgs_b) else '(입력 없음)'}"
                )
                result = ask_claude(
                    sys_prompt,
                    combined_prompt,
                    image_b64_list=all_scan_imgs,
                    model=model_name,
                )
                render_copyable_result("분석 결과", result)
