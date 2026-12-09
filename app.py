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

# 2. 맑은 고딕 글씨체 스타일 적용
st.markdown(
    """
    <style>
    html, body, [class*="css"], .stApp, .stMarkdown, .stTextInput input, .stTextArea textarea, .stSelectbox div, button {
        font-family: "Malgun Gothic", "맑은 고딕", "Apple SD Gothic Neo", sans-serif !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("🚢 ICEL LOGISTICS AI 업무 도우미 (Claude Edition)")
st.caption("일반/스캔 PDF·엑셀·CSV 파일을 지원하는 사내 업무 도우미입니다. (이메일 서명·로고는 발송 메일에서 추가)")

# 3. API 키 안전하게 불러오기
env_api_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
if not env_api_key:
    try:
        env_api_key = str(st.secrets.get("ANTHROPIC_API_KEY", "")).strip()
    except Exception:
        env_api_key = ""

with st.sidebar:
    st.header("🔑 AI 연결 설정")
    if env_api_key:
        st.success("서버 설정에서 Claude API 키를 불러왔습니다.")
        api_key = env_api_key
    else:
        api_key = st.text_input(
            "Claude API 키 입력 (sk-ant-...)",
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
        help="기본값(claude-sonnet-5)은 실무 균형이 좋고, haiku는 빠른/저비용 처리, opus는 고난도 분석에 적합합니다.",
    )

    auto_mask_enabled = st.checkbox(
        "AI 전송 전 민감 패턴 자동 가리기",
        value=True,
        help="이메일, 전화번호, 사업자등록번호, 주민등록번호 형식을 AI로 보내기 전에 자동으로 치환합니다.",
    )

    st.divider()
    st.info(
        "**주의사항**\n\n"
        "- 관세율, HS CODE, 법령, 세금, 운임·마진 최종 확정은 반드시 담당자가 검토하세요.\n"
        "- 스캔 PDF는 최대 5페이지까지 시각 판독하며, 그 이상은 쪼개 첨부하여 주세요.\n"
        "- 스캔 PDF의 흐릿한 글씨·도장·숫자는 원문과 꼭 대조하세요."
    )
    st.link_button(
        "🔎 관세법령정보포털(CLIP) HS CODE 조회",
        CLIP_URL,
    )

if not api_key:
    st.warning("왼쪽 사이드바에 Claude API 키(`sk-ant-...`)를 입력하거나, Streamlit Secrets / 환경변수(`ANTHROPIC_API_KEY`)를 설정해 주세요.")
    st.stop()

client = anthropic.Anthropic(api_key=api_key)


def sanitize_sensitive_text(text: str) -> tuple[str, dict[str, int]]:
    """AI 전송 전 이메일, 주민등록번호, 사업자등록번호, 전화번호 패턴을 마스킹합니다."""
    counts = {"email": 0, "rrn": 0, "biz_no": 0, "phone": 0}
    if not text:
        return text, counts

    masked = text

    # 1) 이메일 주소
    email_pattern = re.compile(r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b")
    masked, counts["email"] = email_pattern.subn("[EMAIL]", masked)

    # 2) 주민등록번호 (6자리-7자리)
    rrn_pattern = re.compile(r"\b\d{6}[-\s]?[1-4]\d{6}\b")
    masked, counts["rrn"] = rrn_pattern.subn("[RRN]", masked)

    # 3) 사업자등록번호 (3자리-2자리-5자리)
    biz_pattern = re.compile(r"\b\d{3}[-\s]?\d{2}[-\s]?\d{5}\b")
    masked, counts["biz_no"] = biz_pattern.subn("[BIZ_NO]", masked)

    # 4) 전화번호 (휴대폰, 지역번호/대표번호, 국제전화 +82 등)
    phone_pattern = re.compile(
        r"(?<!\d)(?:\+?\d{1,3}[-\s.]?)?(?:01[016789]|02|0[3-6][0-9]|070|080|050\d)[-\s.]?\d{3,4}[-\s.]?\d{4}(?!\d)"
    )
    masked, counts["phone"] = phone_pattern.subn("[PHONE]", masked)

    return masked, counts


def ask_claude(
    system_instruction: str,
    prompt: str,
    image_b64_list: list[str] | None = None,
    max_tokens: int = 4096,
    model: str = "claude-sonnet-5",
    mask_sensitive: bool = True,
) -> tuple[str, dict[str, int]]:
    total_counts = {"email": 0, "rrn": 0, "biz_no": 0, "phone": 0}
    final_system = system_instruction
    final_prompt = prompt

    if mask_sensitive:
        final_system, sys_c = sanitize_sensitive_text(final_system)
        final_prompt, prm_c = sanitize_sensitive_text(final_prompt)
        for k in total_counts:
            total_counts[k] = sys_c[k] + prm_c[k]

    content_blocks: list[dict] = []

    if image_b64_list:
        for b64_img in image_b64_list:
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

    content_blocks.append(
        {
            "type": "text",
            "text": final_prompt,
        }
    )

    response = client.messages.create(
        model=model,
        max_tokens=max_tokens,
        system=final_system,
        messages=[
            {
                "role": "user",
                "content": content_blocks,
            }
        ],
    )

    text_chunks = [
        block.text for block in response.content if getattr(block, "type", None) == "text"
    ]
    return ("\n".join(text_chunks).strip() or "응답이 비어 있습니다."), total_counts


def render_mask_summary(counts: dict[str, int]) -> None:
    total = sum(counts.values())
    if total > 0:
        parts = []
        if counts["phone"]:
            parts.append(f"전화번호 {counts['phone']}건")
        if counts["email"]:
            parts.append(f"이메일 {counts['email']}건")
        if counts["biz_no"]:
            parts.append(f"사업자번호 {counts['biz_no']}건")
        if counts["rrn"]:
            parts.append(f"주민등록번호 {counts['rrn']}건")
        st.caption(f"🔒 AI 전송 전 자동 마스킹 적용됨: {', '.join(parts)}")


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

            if empty_page_indices:
                doc = fitz.open(stream=raw_bytes, filetype="pdf")
                target_indices = empty_page_indices[:max_scan_pages]
                skipped_count = len(empty_page_indices) - len(target_indices)

                for p_idx in target_indices:
                    pix = doc[p_idx].get_pixmap(dpi=150)
                    img_bytes = pix.tobytes("png")
                    scan_b64_list.append(base64.standard_b64encode(img_bytes).decode("utf-8"))
                doc.close()

                if skipped_count > 0:
                    scan_notice = (
                        f"'{uploaded_file.name}': 스캔 PDF는 최대 {max_scan_pages}페이지까지 시각 판독하며, "
                        f"그 이상은 쪼개 첨부하여 주세요. (총 {len(empty_page_indices)}장 중 앞 {len(target_indices)}장 판독, 뒤 {skipped_count}장 미판독)"
                    )
                else:
                    scan_notice = (
                        f"'{uploaded_file.name}': 스캔 PDF는 최대 {max_scan_pages}페이지까지 시각 판독하며, "
                        f"그 이상은 쪼개 첨부하여 주세요. (총 {len(target_indices)}장 판독)"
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


# 4. 3개 핵심 탭 구성
tab1, tab2, tab3 = st.tabs([
    "✉️ 이메일 작성·번역",
    "💰 견적 초안 생성",
    "📄 서류 요약·대조",
])

# --- 탭 1: 이메일 작성·번역 ---
with tab1:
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
                result, mask_counts = ask_claude(
                    sys_prompt,
                    user_prompt,
                    image_b64_list=scan_imgs,
                    model=model_name,
                    mask_sensitive=auto_mask_enabled,
                )
                render_mask_summary(mask_counts)
                render_copyable_result("생성 결과", result)

# --- 탭 2: 견적 초안 생성 (항공 / 해상 분리) ---
with tab2:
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
                    raw_ai_out, mask_counts = ask_claude(
                        sys_prompt,
                        user_prompt,
                        image_b64_list=q_scan_imgs,
                        model=model_name,
                        mask_sensitive=auto_mask_enabled,
                    )
                    render_mask_summary(mask_counts)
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

# --- 탭 3: 서류 요약·대조 ---
with tab3:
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
                result, mask_counts = ask_claude(
                    sys_prompt,
                    combined_prompt,
                    image_b64_list=all_scan_imgs,
                    model=model_name,
                    mask_sensitive=auto_mask_enabled,
                )
                render_mask_summary(mask_counts)
                render_copyable_result("분석 결과", result)
