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
                result = ask_claude(
                    sys_prompt,
                    combined_prompt,
                    image_b64_list=all_scan_imgs,
                    model=model_name,
                )
                render_copyable_result("분석 결과", result)
