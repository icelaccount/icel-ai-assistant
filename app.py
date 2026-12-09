import base64
import html
import io
import os
import anthropic
import fitz  # pymupdf
import pandas as pd
from pypdf import PdfReader
import streamlit as st
import streamlit.components.v1 as components

CLIP_URL = "https://unipass.customs.go.kr/clip/index.do"

# 1. 웹페이지 기본 설정
st.set_page_config(
    page_title="ICEL LOGISTICS AI 업무 도우미",
    page_icon="🚢",
    layout="wide",
)

# 2. 맑은 고딕 글씨체 스타일 적용 (복사 상자 st.code는 정렬/복사 정확도를 위해 고정폭 유지)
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

# 3. API 키 안전하게 불러오기 (환경변수/Secrets 우선, 없으면 화면 비밀번호 칸에서 입력)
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


def ask_claude(
    system_instruction: str,
    prompt: str,
    image_b64_list: list[str] | None = None,
    max_tokens: int = 4096,
    model: str = "claude-sonnet-5",
) -> str:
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
            "text": prompt,
        }
    )

    response = client.messages.create(
        model=model,
        max_tokens=max_tokens,
        system=system_instruction,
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
                result = ask_claude(
                    sys_prompt,
                    user_prompt,
                    image_b64_list=scan_imgs,
                    model=model_name,
                )
                render_copyable_result("생성 결과", result)

# --- 탭 2: 견적 초안 생성 ---
with tab2:
    st.subheader("ICEL LOGISTICS 빠른 운임 견적 초안 (초안 검토용)")
    st.caption(
        f"선사·협력사 견적서(일반 PDF·스캔 PDF 최대 5페이지·엑셀·CSV)를 올릴 수 있으며, ICEL 실무 항목 기준으로 초안 표를 구성합니다. "
        f"(HS CODE·관세율 참고: [관세법령정보포털 CLIP]({CLIP_URL}))"
    )

    quote_file = st.file_uploader(
        "참고 운임표·견적서 업로드 (PDF, XLSX, XLS, CSV - 선택)",
        type=["pdf", "xlsx", "xls", "csv"],
        key="upload_quote_file",
    )

    c1, c2, c3 = st.columns(3)
    with c1:
        pol = st.text_input("출발지 (POL)", placeholder="예: Haiphong / Incheon")
        pod = st.text_input("도착지 (POD)", placeholder="예: Busan / Ho Chi Minh")
    with c2:
        mode = st.selectbox("운송 형태", ["해상 FCL (20FT)", "해상 FCL (40HQ)", "해상 LCL", "항공 (Air)"])
        cost_usd = st.number_input("기준 매입원가 합계 (USD)", min_value=0.0, step=50.0, value=1000.0)
    with c3:
        margin_pct = st.number_input("목표 마진율 (%)", min_value=0.0, max_value=80.0, step=1.0, value=15.0)
        extra_note = st.text_input(
            "부대비용·조건 메모",
            value="O/F, THC, DOC/BL Fee, 통관비·내륙운송비 별도 / 견적 유효기간 7일",
        )

    icel_quote_items = st.text_input(
        "ICEL 기본 견적 항목 (필요시 수정 가능)",
        value="Ocean/Air Freight (O/F), THC, DOC/B/L Fee, Customs Clearance, Inland Trucking, 기타 부대비용",
        help="견적 초안 표에 반영할 기본 항목 목록입니다.",
    )

    if st.button("견적 초안 만들기", type="primary", key="btn_quote"):
        extracted_quote_text, quote_scan_imgs, quote_scan_notice = parse_uploaded_file(quote_file)

        if quote_scan_notice:
            st.warning(scan_notice)
        if extracted_quote_text:
            with st.expander("첨부 견적 파일 텍스트/상태 미리보기 (검수용)", expanded=False):
                st.text(extracted_quote_text[:3000] + ("..." if len(extracted_quote_text) > 3000 else ""))

        with st.spinner("ICEL 견적 양식에 맞춰 초안을 계산하고 작성하는 중입니다..."):
            if margin_pct < 100:
                suggested_price = cost_usd / (1 - margin_pct / 100)
                est_profit = suggested_price - cost_usd
            else:
                suggested_price = cost_usd
                est_profit = 0.0

            calc_summary = (
                "작성 주체: ICEL LOGISTICS\n"
                f"출발지(POL): {pol or '미기재'}, 도착지(POD): {pod or '미기재'}, 운송형태: {mode}\n"
                f"기준 매입원가 합계: USD {cost_usd:,.2f}, 목표 마진율: {margin_pct:.1f}%\n"
                f"산출 참고가(마진율 역산): USD {suggested_price:,.2f} (예상 차액 약 USD {est_profit:,.2f})\n"
                f"ICEL 기본 견적 항목: {icel_quote_items}\n"
                f"부대비용·조건 메모: {extra_note or '없음'}\n"
                f"참고 파일({quote_file.name if quote_file else '없음'}):\n"
                f"{extracted_quote_text if extracted_quote_text else '(첨부 텍스트 없음)'}"
            )
            sys_prompt = (
                "당신은 'ICEL LOGISTICS' 포워딩 견적 실무 보조 AI입니다. "
                "제시된 숫자와 참고 파일(텍스트 및 스캔 이미지)을 바탕으로 고객 발송 전 담당자가 검토할 견적 초안 표와 안내 문구를 작성하세요. "
                "표에는 ICEL 기본 견적 항목과 조건·비고란을 깔끔하게 정리하되, 세부 항목별 금액이 입력되지 않은 항목은 '별도 협의 / [확인 필요]'로 표기하세요. "
                "최종 단가·세금·할증료·환율 적용은 ICEL 사내 정책과 실제 선사/항공사·세관 확정 요율에 따라 최종 확정해야 함을 분명히 안내하세요. "
                f"HS CODE 및 관세율 확인이 필요한 경우 추측하지 말고 관세법령정보포털(CLIP, {CLIP_URL})에서 직접 대조하도록 안내하세요."
            )
            result = ask_claude(
                sys_prompt,
                calc_summary,
                image_b64_list=quote_scan_imgs,
                model=model_name,
            )
            render_copyable_result("견적 초안 결과 (ICEL 양식)", result)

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
                result = ask_claude(
                    sys_prompt,
                    combined_prompt,
                    image_b64_list=all_scan_imgs,
                    model=model_name,
                )
                render_copyable_result("분석 결과", result)
