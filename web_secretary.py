import datetime
import json
import os
import threading
import time
import streamlit as st

from secretary_crew import (
    AGENDA_FILE,
    MINUTES_DOCX_FILE,
    REPORT_DIR,
    add_manual_minute_entry,
    export_and_backup_all_docs,
    load_minutes_entries,
    mode_add_agenda,
    mode_add_personal_event,
    mode_archive_meeting,
    mode_briefing_only,
    mode_daily_strategy_report,
    mode_evening_briefing,
    mode_morning_email_to_tasks,
    mode_send_notice_manual,
    mode_sync_agendas_to_calendar,
    mode_sync_gmail_and_optionally_notify,
    mode_weekly_summary_report,
    save_minutes_entries,
)

st.set_page_config(
    page_title="AI 수석 비서 & 전략 인텔리전스 대시보드",
    page_icon="🤖",
    layout="wide",
)


def _shutdown_server_after_delay(delay_sec: float = 1.0):
    time.sleep(delay_sec)
    os._exit(0)


# =========================================================
# 상단 타이틀 및 우측 서버 종료 버튼
# =========================================================
head_col1, head_col2 = st.columns([5, 1])
with head_col1:
    st.title("🤖 AI 수석 비서 & 전략 인텔리전스 웹 대시보드")
    st.caption("secretary_crew.py · Google Workspace · Drive 백업 · 텔레그램 통합 제어판")

with head_col2:
    st.write("")
    with st.popover("🛑 서버 종료", use_container_width=True):
        st.warning("웹 대시보드 서버를 종료하시겠습니까?")
        confirm_exit = st.checkbox("네, 서버를 종료합니다.", key="confirm_shutdown_chk")
        if st.button("지금 종료 실행", type="primary", disabled=not confirm_exit, use_container_width=True):
            st.success("👋 AI 수석 비서 웹 서버를 종료합니다. 브라우저 탭을 닫으셔도 됩니다.")
            threading.Thread(target=_shutdown_server_after_delay, args=(1.0,), daemon=True).start()
            st.stop()

tab1, tab2, tab3, tab4 = st.tabs(
    [
        "📊 브리핑 & 전략/주간 리포트",
        "📋 회의 안건 · 회의록 추가/수정/관리",
        "📅 개인일정 & 아침 메일·할 일",
        "📁 Word(.docx) 다운로드 & Drive 백업",
    ]
)

# =========================================================
# 탭 1: 주간·월간 브리핑 / 전략 리포트 / 주간 종합 보고서 / 퇴근 전 브리핑
# =========================================================
with tab1:
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("1. 주간·월간 일정 및 대기 안건 브리핑")
        st.write("향후 35일간 캘린더 일정과 차기 정기회의 상정대기 안건을 한눈에 브리핑합니다.")
        if st.button("📋 브리핑 지금 조회", use_container_width=True, type="primary"):
            with st.spinner("캘린더 일정과 안건 목록을 조회 중입니다..."):
                res = mode_briefing_only()
            st.success("브리핑 조회 완료")
            st.markdown(res)

    with col2:
        st.subheader("2. 컴비네이션&유니온 전략 고도화 리포트")
        custom_topic = st.text_input(
            "특정 주제 직접 지정 (비워두면 AI가 신규 토픽 자동 발굴)",
            placeholder="예: 가맹점 0.5% 에스크로 기금과 B2B 복지몰 연동 모델",
        )
        target_group = st.radio("리포트 이메일 발송 대상", ["임원진", "전직원"], horizontal=True)
        auto_agenda = st.checkbox("핵심 과제를 차기 임원회의 안건에도 자동 상정", value=True)

        if st.button("🚀 전략 리포트(.docx) 생성 · Drive 백업 · 발송", use_container_width=True, type="primary"):
            with st.spinner("지식 베이스 참조 -> 동향 분석 -> Word 생성 -> Drive 백업 -> 메일 발송 중..."):
                res = mode_daily_strategy_report(
                    custom_topic=custom_topic.strip(),
                    auto_register_agenda=auto_agenda,
                    target_group=target_group,
                )
            st.success("전략 리포트 생성 및 발송 완료")
            st.markdown(res)

    st.divider()
    st.subheader("3. 주간 종합 보고서 (전략 리포트 + 회의록 + Google Tasks 통합)")
    w_col1, w_col2, w_col3 = st.columns([1, 1, 2])
    with w_col1:
        weekly_days = st.number_input("취합할 최근 일수", min_value=1, max_value=31, value=7, key="weekly_days_in")
    with w_col2:
        weekly_target = st.radio("이메일 발송 대상", ["임원진", "전직원"], horizontal=True, key="weekly_target_in")
    with w_col3:
        st.write("")
        if st.button("📦 주간 종합 보고서(.docx) 생성 · Drive 백업 · 이메일·텔레그램 발송", use_container_width=True, type="primary"):
            with st.spinner(f"최근 {int(weekly_days)}일간의 데이터를 취합해 발송 중입니다..."):
                w_res = mode_weekly_summary_report(days=int(weekly_days), target_group=weekly_target)
            st.success("주간 종합 보고서 생성 및 발송 완료")
            st.markdown(w_res)

    st.divider()
    st.subheader("4. 퇴근 전 브리핑 (내일 일정 · 미완료 할 일 · 대기 안건)")
    if st.button("🌆 퇴근 전 브리핑 조회 및 텔레그램 발송", use_container_width=True):
        with st.spinner("내일 일정과 미완료 할 일, 대기 안건을 요약 중입니다..."):
            e_res = mode_evening_briefing(send_telegram=True)
        st.success("퇴근 전 브리핑 완료")
        st.markdown(e_res)

# =========================================================
# 탭 2: 회의 안건 상정 / 수정·삭제 / 회의록 이관 / 회의록 직접 추가·수정·삭제
# =========================================================
with tab2:
    c1, c2 = st.columns(2)

    with c1:
        st.subheader("새 안건 상정 및 Gmail '[안건]' 수집")
        m_type_add = st.selectbox("대상 회의 선택", ["임원회의", "전체직원회의"], key="add_m_type")
        new_topic = st.text_input("상정할 안건 내용")
        if st.button("➕ 새 안건 상정 및 캘린더 반영", use_container_width=True):
            if new_topic.strip():
                with st.spinner("안건 상정 및 캘린더 반영 중..."):
                    res = mode_add_agenda(m_type_add, new_topic.strip())
                st.success(res)
            else:
                st.warning("안건 내용을 입력하세요.")

        st.divider()
        if st.button("📥 Gmail '[안건]' 이메일 자동 수집 및 캘린더 반영", use_container_width=True):
            with st.spinner("미확인 '[안건]' 메일 수집 중..."):
                res = mode_sync_gmail_and_optionally_notify(send_email=False)
            st.success("Gmail 수집 완료")
            st.markdown(res)

        st.divider()
        notice_group = st.radio("안건표 공지 메일 발송 대상", ["임원진", "전직원"], horizontal=True, key="notice_grp")
        if st.button("📧 확정된 차기 회의 안건표 이메일 발송", use_container_width=True):
            with st.spinner(f"{notice_group} 대상 공지 메일 발송 중..."):
                res = mode_send_notice_manual(notice_group)
            st.success(res)

    with c2:
        st.subheader("상정대기 안건 조회 · 수정 · 삭제")
        m_type_edit = st.selectbox("조회할 회의", ["임원회의", "전체직원회의"], key="edit_m_type")

        agenda_data = {"전체직원회의": [], "임원회의": []}
        if AGENDA_FILE.exists():
            agenda_data = json.loads(AGENDA_FILE.read_text(encoding="utf-8"))

        items = agenda_data.get(m_type_edit, [])
        pending_indices = [i for i, item in enumerate(items) if item.get("status") == "상정대기"]

        if not pending_indices:
            st.info(f"[{m_type_edit}] 현재 상정대기 중인 안건이 없습니다.")
        else:
            options = {
                f"{idx + 1}. [{items[real_i].get('date', '')}] {items[real_i].get('topic', '')}": real_i
                for idx, real_i in enumerate(pending_indices)
            }
            selected_label = st.selectbox("수정/삭제할 안건 선택", list(options.keys()))
            target_idx = options[selected_label]

            edited_text = st.text_input("안건 내용 수정", value=items[target_idx]["topic"])
            b1, b2 = st.columns(2)
            with b1:
                if st.button("✏️ 수정 저장 및 캘린더 동기화", use_container_width=True):
                    items[target_idx]["topic"] = edited_text.strip()
                    AGENDA_FILE.write_text(json.dumps(agenda_data, ensure_ascii=False, indent=2), encoding="utf-8")
                    with st.spinner("구글 캘린더 동기화 중..."):
                        sync_res = mode_sync_agendas_to_calendar()
                    st.success(f"안건 수정 완료: {sync_res}")
                    st.rerun()
            with b2:
                if st.button("🗑️ 안건 삭제 및 캘린더 동기화", use_container_width=True):
                    items.pop(target_idx)
                    AGENDA_FILE.write_text(json.dumps(agenda_data, ensure_ascii=False, indent=2), encoding="utf-8")
                    with st.spinner("구글 캘린더 동기화 중..."):
                        sync_res = mode_sync_agendas_to_calendar()
                    st.success(f"안건 삭제 완료: {sync_res}")
                    st.rerun()

        st.divider()
        st.subheader("종료된 회의 마감(Archived) 및 회의록 이관")
        m_type_arc = st.selectbox("종료된 회의", ["임원회의", "전체직원회의"], key="arc_m_type")
        arc_date = st.date_input("회의 날짜", value=datetime.date.today())
        decisions = st.text_area("주요 의결 사항 요약", value="상정 안건 원안대로 의결")
        if st.button("📑 회의 마감 · 회의록(.docx) 이관 · Drive 백업", use_container_width=True):
            with st.spinner("회의록 생성 및 Google Drive 백업 중..."):
                res = mode_archive_meeting(m_type_arc, arc_date.isoformat(), decisions)
            st.success(res)
            st.rerun()

    st.divider()
    m_head_col, m_dl_col = st.columns([4, 1])
    with m_head_col:
        st.subheader("📖 주간회의·임원회의록 직접 추가 · 수정 · 검색")
    with m_dl_col:
        if MINUTES_DOCX_FILE.exists():
            with MINUTES_DOCX_FILE.open("rb") as m_fp:
                st.download_button(
                    label="⬇️ 누적 회의록(.docx) 받기",
                    data=m_fp.read(),
                    file_name=MINUTES_DOCX_FILE.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )

    # ── [신규] 회의록 직접 추가 폼 ──
    with st.expander("➕ 새 주간회의 / 임원회의록 직접 작성(추가)하기", expanded=False):
        with st.form("add_minute_form", clear_on_submit=True):
            am_col1, am_col2 = st.columns(2)
            with am_col1:
                am_type = st.selectbox("회의 구분", ["임원회의", "전체직원회의", "주간회의"], key="am_type_sel")
            with am_col2:
                am_date = st.date_input("회의 날짜", value=datetime.date.today(), key="am_date_sel")
            am_topics = st.text_area("상정 및 논의 안건 (한 줄에 하나씩 입력)", height=100, key="am_topics_in")
            am_decisions = st.text_area("주요 의결 사항 및 후속 조치", height=120, key="am_decisions_in")
            am_drive = st.checkbox("저장 시 Word(.docx) 자동 변환 및 Google Drive 백업", value=True, key="am_drive_chk")
            if st.form_submit_button("💾 새 회의록 등록", type="primary", use_container_width=True):
                if not am_topics.strip() and not am_decisions.strip():
                    st.warning("안건 또는 의결 사항을 입력해 주세요.")
                else:
                    with st.spinner("회의록 등록 및 Word/Drive 반영 중..."):
                        msg = add_manual_minute_entry(
                            am_type, am_date.isoformat(), am_topics, am_decisions, sync_drive=am_drive
                        )
                    st.success(msg)
                    st.rerun()

    # ── [조회 · 검색 · 수정 · 삭제] ──
    minutes_entries = load_minutes_entries()
    if not minutes_entries:
        st.info("아직 작성된 회의록(meeting_minutes.md)이 없습니다.")
    else:
        f_col1, f_col2 = st.columns([1, 2])
        with f_col1:
            filter_type = st.selectbox("회의 구분 필터", ["전체", "임원회의", "전체직원회의", "주간회의"], key="minutes_filter_type")
        with f_col2:
            search_kw = st.text_input(
                "회의록 키워드 검색",
                placeholder="안건명, 날짜(예: 2026-12), 의결 내용 등으로 검색...",
                key="minutes_search_kw",
            )

        filtered_with_idx = [
            (real_idx, e)
            for real_idx, e in enumerate(minutes_entries)
            if (filter_type == "전체" or e["meeting_type"] == filter_type)
            and (not search_kw.strip() or search_kw.strip().lower() in e["body"].lower())
        ]

        st.caption(f"총 {len(minutes_entries)}건 중 {len(filtered_with_idx)}건이 조회되었습니다 (최신순).")
        if not filtered_with_idx:
            st.warning("검색 조건에 일치하는 회의록이 없습니다.")
        else:
            for disp_idx, (real_idx, entry) in enumerate(filtered_with_idx):
                with st.expander(f"📌 {entry['header']}", expanded=(disp_idx == 0)):
                    edited_body = st.text_area(
                        "회의록 내용 (직접 수정 가능)",
                        value=entry["body"],
                        height=220,
                        key=f"edit_min_body_{real_idx}",
                    )
                    eb1, eb2 = st.columns([3, 1])
                    with eb1:
                        if st.button(
                            "✏️ 수정 내용 저장 (+ Word/Drive 반영)",
                            key=f"save_min_{real_idx}",
                            use_container_width=True,
                            type="primary",
                        ):
                            minutes_entries[real_idx]["body"] = edited_body.strip()
                            with st.spinner("수정 내용 저장 및 Word/Drive 갱신 중..."):
                                save_msg = save_minutes_entries(minutes_entries, sync_drive=True)
                            st.success(save_msg)
                            st.rerun()
                    with eb2:
                        if st.button("🗑️ 삭제", key=f"del_min_{real_idx}", use_container_width=True):
                            minutes_entries.pop(real_idx)
                            with st.spinner("삭제 반영 및 Word/Drive 갱신 중..."):
                                del_msg = save_minutes_entries(minutes_entries, sync_drive=True)
                            st.success(f"삭제 완료 | {del_msg}")
                            st.rerun()

# =========================================================
# 탭 3: 자연어 개인일정 등록 & 아침 메일 -> Google Tasks
# =========================================================
with tab3:
    col_a, col_b = st.columns(2)

    with col_a:
        st.subheader("자연어 개인일정 등록")
        event_input = st.text_input(
            "일정을 자연어로 입력하세요",
            placeholder="예: 이번 주 금요일 오후 2시부터 3시30분까지 구로디지털단지 카페 미팅",
        )
        if st.button("📅 구글 캘린더에 등록", use_container_width=True, type="primary"):
            if event_input.strip():
                with st.spinner("날짜·시간 분석 및 캘린더 등록 중..."):
                    res = mode_add_personal_event(event_input.strip())
                st.success(res)
            else:
                st.warning("일정 내용을 입력하세요.")

    with col_b:
        st.subheader("최근 개인 메일 요약 -> Google Tasks 등록")
        mail_cnt = st.slider("읽어올 최근 안 읽은 메일 개수", min_value=1, max_value=15, value=5)
        if st.button("📬 메일 요약 및 오늘 할 일 자동 등록", use_container_width=True, type="primary"):
            with st.spinner("수신 메일 분석 및 Google Tasks 등록 중..."):
                res = mode_morning_email_to_tasks(mail_cnt)
            st.success("오늘 할 일 등록 완료")
            st.markdown(res)

# =========================================================
# 탭 4: 생성된 Word(.docx) 문서 다운로드 및 Drive 일괄 백업
# =========================================================
with tab4:
    st.subheader("Word(.docx) 리포트 및 회의록 관리")
    if st.button("🔄 전체 마크다운(.md) -> Word(.docx) 변환 및 Drive 일괄 백업"):
        with st.spinner("전체 문서 변환 및 Google Drive 백업 중..."):
            backed_up = export_and_backup_all_docs()
        for f_path, msg in backed_up:
            st.write(f"- **{f_path.name}**: {msg}")

    st.divider()
    docx_files = sorted(REPORT_DIR.glob("*.docx"), key=lambda p: p.stat().st_mtime, reverse=True)
    if MINUTES_DOCX_FILE.exists():
        docx_files.insert(0, MINUTES_DOCX_FILE)

    if not docx_files:
        st.info("아직 생성된 Word(.docx) 문서가 없습니다.")
    else:
        for f in docx_files:
            fc1, fc2 = st.columns([4, 1])
            with fc1:
                st.write(f"📄 **{f.name}**")
            with fc2:
                with f.open("rb") as fp:
                    st.download_button(
                        label="⬇️ 다운로드",
                        data=fp.read(),
                        file_name=f.name,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"dl_{f.name}",
                    )