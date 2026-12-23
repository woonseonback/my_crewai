import os
import re
import sys
import json
import time
import base64
import asyncio
import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
import pandas as pd
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
from pypdf import PdfReader
from pptx import Presentation

# Windows Python asyncio 소켓 종료 시 발생하는 무해한 WinError 10054 로그 억제
if sys.platform == "win32":
    def _silence_proactor_connection_reset():
        try:
            loop = asyncio.get_event_loop()
        except RuntimeError:
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)

        default_handler = loop.get_exception_handler()

        def custom_exception_handler(loop, context):
            exc = context.get("exception")
            if isinstance(exc, ConnectionResetError) and getattr(exc, "winerror", None) == 10054:
                return
            if default_handler:
                default_handler(loop, context)
            else:
                loop.default_exception_handler(context)

        loop.set_exception_handler(custom_exception_handler)

    _silence_proactor_connection_reset()

BASE_DIR = Path(__file__).resolve().parent
if (BASE_DIR / ".env").exists():
    load_dotenv(BASE_DIR / ".env", override=True)
if (BASE_DIR / "gemini.env").exists():
    load_dotenv(BASE_DIR / "gemini.env", override=True)

api_key = os.getenv("GEMINI_API_KEY")
if not api_key:
    raise ValueError(f"GEMINI_API_KEY를 찾을 수 없습니다. {BASE_DIR} 폴더를 확인하세요.")

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

from crewai import Agent, Task, Crew, Process, LLM
from crewai.tools import tool
from crewai_tools import SerperDevTool

# 우선순위 모델 목록 (서버 부하가 적은 lite 모델을 우선 배치하고 상위 flash 모델을 예비로 구성)
FALLBACK_MODELS = [
    "gemini/gemini-3.5-flash-lite",
    "gemini/gemini-3.1-flash-lite",
    "gemini/gemini-3.6-flash",
    "gemini/gemini-3.8-flash",
]


def build_llm(model_name: str) -> LLM:
    return LLM(
        model=model_name,
        api_key=api_key,
        temperature=0.2,
    )


gemini_llm = build_llm(FALLBACK_MODELS[0])


def run_crew_with_fallback(agents: list, tasks: list):
    """
    429(분당 토큰 한도 초과) 발생 시 60초 대기 후 재시도하고,
    503(서버 과부하) 발생 시 점진적 대기(15초->30초->45초) 후 재시도하며,
    404(모델 지원 종료) 발생 시 다음 예비 Gemini 모델로 즉시 교체해 끝까지 실행합니다.
    """
    last_error = None
    for model_name in FALLBACK_MODELS:
        current_llm = build_llm(model_name)
        for ag in agents:
            ag.llm = current_llm

        for attempt in range(1, 4):
            try:
                crew = Crew(
                    agents=agents,
                    tasks=tasks,
                    process=Process.sequential,
                )
                return crew.kickoff()
            except Exception as e:
                err_msg = str(e)
                last_error = e
                if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
                    wait_sec = 60
                    print(
                        f"\n⚠️ [{model_name}] 분당 토큰 한도(429) 초과 -> "
                        f"한도 초기화를 위해 {wait_sec}초 대기 후 재시도합니다 ({attempt}/3)..."
                    )
                    time.sleep(wait_sec)
                elif "503" in err_msg or "UNAVAILABLE" in err_msg:
                    wait_sec = 15 * attempt
                    print(
                        f"\n⚠️ [{model_name}] Google 서버 일시 혼잡(503) -> "
                        f"{wait_sec}초 대기 후 재시도합니다 ({attempt}/3)..."
                    )
                    time.sleep(wait_sec)
                elif "404" in err_msg or "NOT_FOUND" in err_msg:
                    print(f"\n⚠️ [{model_name}] 모델 지원 종료(404) -> 다음 예비 모델로 즉시 전환합니다.")
                    break
                else:
                    raise e

        print(f"🔄 [{model_name}] 다음 예비 모델로 자동 전환합니다...")

    raise RuntimeError(f"모든 Gemini 예비 모델 호출에 실패했습니다. 잠시 후 다시 실행해 주세요. (마지막 오류: {last_error})")


def _sanitize_text(text: str) -> str:
    """
    PDF/PPTX 텍스트 추출 시 포함될 수 있는 깨진 UTF-16 서로게이트 문자와
    인코딩 불가 문자를 안전하게 정제합니다.
    """
    if not text:
        return ""
    cleaned = re.sub(r"[\ud800-\udfff]", "", text)
    return cleaned.encode("utf-8", errors="ignore").decode("utf-8")


# Calendar + Gmail + Google Sheets + Google Tasks + Google Drive 권한 통합
SCOPES = [
    "https://www.googleapis.com/auth/calendar",
    "https://www.googleapis.com/auth/gmail.modify",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/tasks",
    "https://www.googleapis.com/auth/drive.file",
]

AGENDA_FILE = BASE_DIR / "meeting_agendas.json"
MINUTES_FILE = BASE_DIR / "meeting_minutes.md"
MINUTES_DOCX_FILE = BASE_DIR / "meeting_minutes.docx"
CONTACTS_EXCEL_FILE = BASE_DIR / "contacts.xlsx"

REPORT_DIR = BASE_DIR / "strategy_reports"
REPORT_DIR.mkdir(exist_ok=True)
TOPIC_HISTORY_FILE = BASE_DIR / "strategy_topic_history.json"

# 컴비네이션&유니온 기존 전략 자료 보관 폴더 (.docx, .pdf, .pptx, .md, .txt 자동 참조)
KNOWLEDGE_BASE_DIR = BASE_DIR / "strategy_knowledge_base"
KNOWLEDGE_BASE_DIR.mkdir(exist_ok=True)

CONTACTS_SHEET_ID = os.getenv("CONTACTS_SHEET_ID", "").strip()
CONTACTS_SHEET_RANGE = "Sheet1!A:E"

# Google Drive 백업 대상 폴더 ID (미설정 시 'AI_수석비서_백업' 폴더 자동 생성)
GDRIVE_BACKUP_FOLDER_ID = os.getenv("GDRIVE_BACKUP_FOLDER_ID", "").strip()
DEFAULT_GDRIVE_FOLDER_NAME = "AI_수석비서_백업"

EXECUTIVE_MEETING_WEEKDAY = 2  # 0=월, 1=화, 2=수, 3=목, 4=금

serper_api_key = os.getenv("SERPER_API_KEY", "").strip()
search_tool = SerperDevTool() if serper_api_key else None


# =========================================================
# 1. Google 인증 및 서비스 헬퍼
# =========================================================
def get_google_credentials():
    creds = None
    token_path = BASE_DIR / "token.json"
    creds_path = BASE_DIR / "credentials.json"

    if token_path.exists():
        creds = Credentials.from_authorized_user_file(str(token_path), SCOPES)
    if not creds or not creds.valid:
        try:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                raise ValueError("새 인증 필요")
        except Exception:
            flow = InstalledAppFlow.from_client_secrets_file(str(creds_path), SCOPES)
            creds = flow.run_local_server(port=0)
        with open(token_path, "w") as token:
            token.write(creds.to_json())
    return creds


def get_calendar_service():
    return build("calendar", "v3", credentials=get_google_credentials())


def get_gmail_service():
    return build("gmail", "v1", credentials=get_google_credentials())


def get_sheets_service():
    return build("sheets", "v4", credentials=get_google_credentials())


def get_tasks_service():
    return build("tasks", "v1", credentials=get_google_credentials())


def get_drive_service():
    return build("drive", "v3", credentials=get_google_credentials())


# =========================================================
# 2. 텔레그램 직접 전송 & Google Drive 백업 헬퍼
# =========================================================
def _send_text_to_telegram_direct(message_text: str) -> str:
    """텔레그램 봇 폴링 없이 직접 텍스트 메시지를 전송합니다."""
    bot_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    chat_id = os.getenv("TELEGRAM_ALLOWED_CHAT_ID", "").strip()
    if not bot_token or not chat_id:
        return "텔레그램 전송 건너뜀 (.env에 TELEGRAM_BOT_TOKEN / TELEGRAM_ALLOWED_CHAT_ID 미설정)"

    try:
        import requests

        url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
        payload = {
            "chat_id": chat_id,
            "text": _sanitize_text(message_text)[:4000],
            "parse_mode": "Markdown",
        }
        resp = requests.post(url, json=payload, timeout=15)
        if resp.status_code == 200:
            return "텔레그램 텍스트 브리핑 전송 완료"
        return f"텔레그램 전송 오류({resp.status_code}): {resp.text[:200]}"
    except Exception as e:
        return f"텔레그램 전송 예외: {e}"


def _send_file_to_telegram_direct(file_path: Path, caption: str = "") -> str:
    """텔레그램 봇 폴링 없이 직접 문서(.docx 등)를 전송합니다."""
    bot_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    chat_id = os.getenv("TELEGRAM_ALLOWED_CHAT_ID", "").strip()
    if not bot_token or not chat_id:
        return "텔레그램 전송 건너뜀 (.env에 TELEGRAM_BOT_TOKEN / TELEGRAM_ALLOWED_CHAT_ID 미설정)"

    if not file_path.exists():
        return f"텔레그램 전송 실패: 파일 없음 ({file_path.name})"

    try:
        import requests

        url = f"https://api.telegram.org/bot{bot_token}/sendDocument"
        with file_path.open("rb") as fp:
            resp = requests.post(
                url,
                data={"chat_id": chat_id, "caption": _sanitize_text(caption)[:1000]},
                files={"document": (file_path.name, fp)},
                timeout=30,
            )
        if resp.status_code == 200:
            return f"텔레그램 문서 전송 완료: {file_path.name}"
        return f"텔레그램 전송 오류({resp.status_code}): {resp.text[:200]}"
    except Exception as e:
        return f"텔레그램 전송 예외: {e}"


def _get_or_create_backup_folder(service) -> str:
    if GDRIVE_BACKUP_FOLDER_ID:
        return GDRIVE_BACKUP_FOLDER_ID

    query = (
        f"name='{DEFAULT_GDRIVE_FOLDER_NAME}' and "
        "mimeType='application/vnd.google-apps.folder' and trashed=false"
    )
    res = service.files().list(q=query, fields="files(id, name)", pageSize=1).execute()
    files = res.get("files", [])
    if files:
        return files[0]["id"]

    folder_meta = {
        "name": DEFAULT_GDRIVE_FOLDER_NAME,
        "mimeType": "application/vnd.google-apps.folder",
    }
    created = service.files().create(body=folder_meta, fields="id").execute()
    return created["id"]


def upload_docx_to_gdrive(local_file_path: Path) -> str:
    if not local_file_path.exists():
        return f"업로드 실패: 로컬 파일이 존재하지 않습니다 ({local_file_path})"

    try:
        service = get_drive_service()
        folder_id = _get_or_create_backup_folder(service)
        file_name = local_file_path.name
        mime_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

        media = MediaFileUpload(str(local_file_path), mimetype=mime_type, resumable=True)

        safe_name = file_name.replace("'", "\\'")
        query = f"name='{safe_name}' and '{folder_id}' in parents and trashed=false"
        existing = (
            service.files()
            .list(q=query, fields="files(id, name, webViewLink)", pageSize=1)
            .execute()
            .get("files", [])
        )

        if existing:
            file_id = existing[0]["id"]
            updated = (
                service.files()
                .update(fileId=file_id, media_body=media, fields="id, name, webViewLink")
                .execute()
            )
            return f"Google Drive 최신본 업데이트 완료: {updated.get('name')} ({updated.get('webViewLink', '')})"

        file_meta = {"name": file_name, "parents": [folder_id]}
        created = (
            service.files()
            .create(body=file_meta, media_body=media, fields="id, name, webViewLink")
            .execute()
        )
        return f"Google Drive 신규 백업 완료: {created.get('name')} ({created.get('webViewLink', '')})"

    except Exception as e:
        return f"Google Drive 업로드 오류({local_file_path.name}): {e}"


# =========================================================
# 3. Markdown -> Word(.docx) 서식 변환 헬퍼
# =========================================================
def _add_formatted_runs(paragraph, text: str, font_size: int = 10, base_color: RGBColor = None):
    safe_text = _sanitize_text(text)
    tokens = re.split(r"(\*\*.*?\*\*)", safe_text)
    for token in tokens:
        if not token:
            continue
        is_bold = False
        clean_text = token
        if token.startswith("**") and token.endswith("**") and len(token) > 4:
            is_bold = True
            clean_text = token[2:-2]

        run = paragraph.add_run(clean_text)
        run.bold = is_bold
        run.font.name = "맑은 고딕"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
        run.font.size = Pt(font_size)
        if base_color:
            run.font.color.rgb = base_color


def convert_md_to_docx(md_text: str, output_docx_path: Path, doc_subtitle: str = "") -> Path:
    doc = Document()

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "맑은 고딕"
    normal_style._element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
    normal_style.font.size = Pt(10)

    if doc_subtitle:
        meta_p = doc.add_paragraph()
        _add_formatted_runs(meta_p, doc_subtitle, font_size=9, base_color=RGBColor(110, 110, 110))

    clean_md = _sanitize_text(md_text)
    for raw_line in clean_md.splitlines():
        line = raw_line.rstrip()

        if not line.strip():
            continue

        if line.strip() in ("---", "***", "___"):
            sep_p = doc.add_paragraph("─" * 55)
            sep_p.runs[0].font.color.rgb = RGBColor(190, 190, 190)
            sep_p.runs[0].font.size = Pt(8)
            continue

        if line.startswith("# "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            _add_formatted_runs(p, f"**{line[2:].strip()}**", font_size=16, base_color=RGBColor(20, 55, 115))
        elif line.startswith("## "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            _add_formatted_runs(p, f"**{line[3:].strip()}**", font_size=13, base_color=RGBColor(35, 85, 155))
        elif line.startswith("### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(7)
            p.paragraph_format.space_after = Pt(3)
            _add_formatted_runs(p, f"**{line[4:].strip()}**", font_size=11, base_color=RGBColor(50, 50, 50))
        elif re.match(r"^\s*[-*]\s+", line):
            bullet_text = re.sub(r"^\s*[-*]\s+", "", line)
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(2)
            _add_formatted_runs(p, bullet_text, font_size=10)
        elif re.match(r"^\s*\d+\.\s+", line):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Pt(12)
            p.paragraph_format.space_after = Pt(2)
            _add_formatted_runs(p, line.strip(), font_size=10)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3)
            _add_formatted_runs(p, line.strip(), font_size=10)

    output_docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx_path))
    return output_docx_path


# =========================================================
# 4. 수신자 주소록 로더 (Google Sheets 우선 -> 로컬 contacts.xlsx 폴백)
# =========================================================
def _ensure_sample_contacts_excel():
    if not CONTACTS_EXCEL_FILE.exists():
        sample_df = pd.DataFrame(
            [
                {"이름": "백운선", "직책": "대표이사", "구분": "임원", "이메일": "WoonSunBack@gmail.com", "발송여부": "Y"},
                {"이름": "홍길동", "직책": "이사", "구분": "임원", "이메일": "exec_sample@example.com", "발송여부": "N"},
                {"이름": "김철수", "직책": "팀장", "구분": "직원", "이메일": "staff_sample@example.com", "발송여부": "N"},
            ]
        )
        sample_df.to_excel(CONTACTS_EXCEL_FILE, index=False)


def load_recipient_emails(target_group: str) -> tuple[list[str], str]:
    df = None
    source_label = ""

    if CONTACTS_SHEET_ID:
        try:
            service = get_sheets_service()
            result = (
                service.spreadsheets()
                .values()
                .get(spreadsheetId=CONTACTS_SHEET_ID, range=CONTACTS_SHEET_RANGE)
                .execute()
            )
            rows = result.get("values", [])
            if len(rows) >= 2:
                headers = [h.strip() for h in rows[0]]
                df = pd.DataFrame(rows[1:], columns=headers)
                source_label = "Google Sheets"
        except Exception as e:
            print(f"⚠️ Google Sheets 조회 실패({e}), 로컬 contacts.xlsx로 전환합니다.")

    if df is None:
        _ensure_sample_contacts_excel()
        df = pd.read_excel(CONTACTS_EXCEL_FILE)
        source_label = f"로컬 엑셀({CONTACTS_EXCEL_FILE.name})"

    df.columns = [str(c).strip() for c in df.columns]
    df["발송여부"] = df["발송여부"].astype(str).str.strip().str.upper()
    df["구분"] = df["구분"].astype(str).str.strip()
    df["이메일"] = df["이메일"].astype(str).str.strip()

    active_df = df[(df["발송여부"] == "Y") & (df["이메일"].str.contains("@", na=False))]

    if target_group == "전직원":
        filtered = active_df[active_df["구분"].isin(["임원", "직원"])]
    else:
        filtered = active_df[active_df["구분"] == "임원"]

    emails = filtered["이메일"].drop_duplicates().tolist()
    return emails, source_label


def _extract_email_body(payload) -> str:
    if "parts" in payload:
        for part in payload["parts"]:
            if part.get("mimeType") == "text/plain" and "data" in part.get("body", {}):
                return base64.urlsafe_b64decode(part["body"]["data"]).decode("utf-8", errors="ignore")
            if "parts" in part:
                nested = _extract_email_body(part)
                if nested:
                    return nested
    elif "data" in payload.get("body", {}):
        return base64.urlsafe_b64decode(payload["body"]["data"]).decode("utf-8", errors="ignore")
    return ""


# =========================================================
# 5. 비서 및 전략 연구원 전용 Custom Tools (모든 함수 docstring 포함)
# =========================================================
@tool("calculate_next_meeting_dates")
def calculate_next_meeting_dates() -> str:
    """오늘 날짜를 기준으로 다음 '매월 첫째 주 월요일 전체직원회의'와 '매주 임원회의' 날짜(YYYY-MM-DD)를 계산합니다."""
    today = datetime.date.today()

    first_day_this_month = today.replace(day=1)
    days_until_mon = (0 - first_day_this_month.weekday()) % 7
    first_monday = first_day_this_month + datetime.timedelta(days=days_until_mon)

    if first_monday <= today:
        if today.month == 12:
            first_day_next_month = datetime.date(today.year + 1, 1, 1)
        else:
            first_day_next_month = datetime.date(today.year, today.month + 1, 1)
        days_until_next_mon = (0 - first_day_next_month.weekday()) % 7
        first_monday = first_day_next_month + datetime.timedelta(days=days_until_next_mon)

    days_ahead = (EXECUTIVE_MEETING_WEEKDAY - today.weekday()) % 7
    if days_ahead == 0:
        days_ahead = 7
    next_exec_date = today + datetime.timedelta(days=days_ahead)

    return json.dumps(
        {
            "오늘_날짜": today.isoformat(),
            "다음_전체직원회의_날짜(첫째주_월요일)": first_monday.isoformat(),
            "다음_임원회의_날짜": next_exec_date.isoformat(),
        },
        ensure_ascii=False,
    )


@tool("list_upcoming_events")
def list_upcoming_events(days: int = 35) -> str:
    """오늘부터 향후 지정된 일수(days) 동안의 구글 캘린더 일정을 조회합니다."""
    service = get_calendar_service()
    now = datetime.datetime.now(datetime.timezone.utc)
    time_min = now.isoformat()
    time_max = (now + datetime.timedelta(days=days)).isoformat()

    events_result = (
        service.events()
        .list(
            calendarId="primary",
            timeMin=time_min,
            timeMax=time_max,
            singleEvents=True,
            orderBy="startTime",
        )
        .execute()
    )
    events = events_result.get("items", [])
    if not events:
        return f"향후 {days}일간 등록된 일정이 없습니다."

    lines = []
    for ev in events:
        start = ev["start"].get("dateTime", ev["start"].get("date"))
        loc = f" | 장소: {ev['location']}" if ev.get("location") else ""
        lines.append(
            f"- [{start}] {ev.get('summary', '(제목없음)')}{loc} | 설명: {ev.get('description', '없음')}"
        )
    return _sanitize_text("\n".join(lines))


@tool("upsert_meeting_event")
def upsert_meeting_event(
    summary: str,
    date_str: str,
    start_time: str,
    end_time: str,
    agenda_description: str,
) -> str:
    """특정 날짜에 동일 제목의 정기 회의 일정이 있으면 안건 설명을 수정하고, 없으면 새 일정을 생성합니다."""
    service = get_calendar_service()
    day_start = f"{date_str}T00:00:00+09:00"
    day_end = f"{date_str}T23:59:59+09:00"

    existing_events = (
        service.events()
        .list(
            calendarId="primary",
            timeMin=day_start,
            timeMax=day_end,
            singleEvents=True,
        )
        .execute()
        .get("items", [])
    )

    target_event = next(
        (ev for ev in existing_events if summary in ev.get("summary", "")), None
    )

    start_iso = f"{date_str}T{start_time}+09:00"
    end_iso = f"{date_str}T{end_time}+09:00"

    if target_event:
        patch_body = {
            "summary": summary,
            "description": _sanitize_text(agenda_description),
            "start": {"dateTime": start_iso, "timeZone": "Asia/Seoul"},
            "end": {"dateTime": end_iso, "timeZone": "Asia/Seoul"},
        }
        updated = (
            service.events()
            .patch(calendarId="primary", eventId=target_event["id"], body=patch_body)
            .execute()
        )
        return f"[기존 일정 업데이트 완료] '{updated.get('summary')}' ({date_str} {start_time}~{end_time})"

    insert_body = {
        "summary": summary,
        "description": _sanitize_text(agenda_description),
        "start": {"dateTime": start_iso, "timeZone": "Asia/Seoul"},
        "end": {"dateTime": end_iso, "timeZone": "Asia/Seoul"},
    }
    created = service.events().insert(calendarId="primary", body=insert_body).execute()
    return f"[신규 일정 등록 완료] '{created.get('summary')}' ({date_str} {start_time}~{end_time})"


@tool("create_personal_event")
def create_personal_event(
    summary: str,
    date_str: str,
    start_time: str,
    end_time: str,
    location: str = "",
    description: str = "",
) -> str:
    """구글 캘린더에 일반 개인일정(미팅, 약속, 출장, 병원 등)을 신규 등록하고 동시간대 충돌 여부를 확인합니다."""
    service = get_calendar_service()
    start_iso = f"{date_str}T{start_time}+09:00"
    end_iso = f"{date_str}T{end_time}+09:00"

    overlapping = (
        service.events()
        .list(
            calendarId="primary",
            timeMin=start_iso,
            timeMax=end_iso,
            singleEvents=True,
        )
        .execute()
        .get("items", [])
    )
    conflict_note = ""
    if overlapping:
        names = ", ".join([ev.get("summary", "(제목없음)") for ev in overlapping])
        conflict_note = f" (※ 주의: 동시간대에 기존 일정 [{names}]과 겹칩니다)"

    event_body = {
        "summary": _sanitize_text(summary),
        "location": _sanitize_text(location),
        "description": _sanitize_text(description),
        "start": {"dateTime": start_iso, "timeZone": "Asia/Seoul"},
        "end": {"dateTime": end_iso, "timeZone": "Asia/Seoul"},
    }
    created = service.events().insert(calendarId="primary", body=event_body).execute()
    return (
        f"[개인일정 등록 완료] '{created.get('summary')}' | "
        f"일시: {date_str} {start_time[:5]}~{end_time[:5]} | "
        f"장소: {location or '미지정'}{conflict_note}"
    )


@tool("fetch_unread_agenda_emails")
def fetch_unread_agenda_emails() -> str:
    """Gmail 받은편지함에서 제목에 '[안건]'이 포함된 읽지 않은 이메일을 가져오고 중복 수집 방지를 위해 읽음 처리합니다."""
    service = get_gmail_service()
    query = 'subject:"[안건]" is:unread'
    results = service.users().messages().list(userId="me", q=query, maxResults=10).execute()
    messages = results.get("messages", [])

    if not messages:
        return "신규로 수신된 '[안건]' 미확인 이메일이 없습니다."

    collected = []
    for msg in messages:
        msg_id = msg["id"]
        detail = service.users().messages().get(userId="me", id=msg_id, format="full").execute()
        headers = detail.get("payload", {}).get("headers", [])

        subject = next((h["value"] for h in headers if h["name"].lower() == "subject"), "(제목없음)")
        sender = next((h["value"] for h in headers if h["name"].lower() == "from"), "(발신자미상)")
        body_text = _extract_email_body(detail.get("payload", {})).strip() or detail.get("snippet", "")

        service.users().messages().modify(
            userId="me",
            id=msg_id,
            body={"removeLabelIds": ["UNREAD"]},
        ).execute()

        collected.append(
            {
                "발신자": _sanitize_text(sender),
                "제목": _sanitize_text(subject),
                "본문내용": _sanitize_text(body_text)[:600],
            }
        )

    return json.dumps(collected, ensure_ascii=False, indent=2)


@tool("fetch_recent_personal_emails")
def fetch_recent_personal_emails(max_count: int = 5) -> str:
    """받은편지함(Primary)에서 광고/소셜 메일을 제외한 최근 읽지 않은 개인/업무 이메일 최대 max_count개를 읽어옵니다."""
    service = get_gmail_service()
    query = "in:inbox is:unread -category:promotions -category:social"
    results = service.users().messages().list(userId="me", q=query, maxResults=max_count).execute()
    messages = results.get("messages", [])

    if not messages:
        return "오늘 새로 도착한 읽지 않은 개인/업무 메일이 없습니다."

    emails_data = []
    for msg in messages:
        detail = service.users().messages().get(userId="me", id=msg["id"], format="full").execute()
        headers = detail.get("payload", {}).get("headers", [])
        subject = next((h["value"] for h in headers if h["name"].lower() == "subject"), "(제목없음)")
        sender = next((h["value"] for h in headers if h["name"].lower() == "from"), "(발신자미상)")
        body_text = _extract_email_body(detail.get("payload", {})).strip() or detail.get("snippet", "")

        emails_data.append(
            {
                "발신자": _sanitize_text(sender),
                "제목": _sanitize_text(subject),
                "본문요약": _sanitize_text(body_text)[:700],
            }
        )

    return json.dumps(emails_data, ensure_ascii=False, indent=2)


@tool("create_google_task")
def create_google_task(title: str, notes: str = "", due_date_str: str = "") -> str:
    """정리된 실행 항목을 Google Tasks(구글 할 일)에 등록합니다."""
    service = get_tasks_service()
    if not due_date_str:
        due_date_str = datetime.date.today().isoformat()

    due_rfc3339 = f"{due_date_str}T00:00:00.000Z"

    task_body = {
        "title": _sanitize_text(title),
        "notes": _sanitize_text(notes),
        "due": due_rfc3339,
    }
    created = service.tasks().insert(tasklist="@default", body=task_body).execute()
    return f"[오늘 할 일 등록 완료] '{created.get('title')}' (마감일: {due_date_str})"


@tool("send_meeting_notice_email")
def send_meeting_notice_email(
    target_group: str,
    subject: str,
    body_text: str,
    attachment_path: str = "",
) -> str:
    """Google Sheets 또는 로컬 contacts.xlsx 주소록에서 수신자 명단을 읽어와 회의 안내나 리포트를 Gmail로 첨부 발송합니다."""
    recipients, source_label = load_recipient_emails(target_group)
    if not recipients:
        return f"[{target_group}] ({source_label})에서 발송여부가 'Y'인 수신자를 찾지 못했습니다."

    service = get_gmail_service()
    message = MIMEMultipart()
    message["to"] = ", ".join(recipients)
    message["subject"] = _sanitize_text(subject)
    message.attach(MIMEText(_sanitize_text(body_text), "plain", _charset="utf-8"))

    attached_info = "없음"
    if attachment_path:
        file_p = Path(attachment_path.strip())
        if file_p.exists() and file_p.is_file():
            with file_p.open("rb") as f:
                part = MIMEBase("application", "vnd.openxmlformats-officedocument.wordprocessingml.document")
                part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header(
                "Content-Disposition",
                "attachment",
                filename=("utf-8", "", file_p.name),
            )
            message.attach(part)
            attached_info = file_p.name

    raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode("utf-8")
    service.users().messages().send(userId="me", body={"raw": raw_message}).execute()

    return (
        f"[이메일 발송 완료] 출처: {source_label} | 대상: {target_group} ({len(recipients)}명: {', '.join(recipients)}) | "
        f"첨부파일: {attached_info} | 제목: '{subject}'"
    )


@tool("manage_meeting_agenda")
def manage_meeting_agenda(action: str, meeting_type: str = "임원회의", topic: str = "") -> str:
    """정기 회의 안건을 추가하거나, 아직 완료되지 않은 '상정대기' 안건 목록만 조회합니다."""
    data = {"전체직원회의": [], "임원회의": []}
    if AGENDA_FILE.exists():
        data = json.loads(AGENDA_FILE.read_text(encoding="utf-8"))

    if action == "add" and topic:
        clean_topic = _sanitize_text(topic)
        today_str = datetime.date.today().isoformat()
        pending_topics = [
            item["topic"]
            for item in data.get(meeting_type, [])
            if item.get("status") == "상정대기"
        ]
        if clean_topic in pending_topics:
            return f"[{meeting_type}] 이미 동일한 안건이 상정대기 중입니다: {clean_topic}"

        data.setdefault(meeting_type, []).append(
            {"date": today_str, "topic": clean_topic, "status": "상정대기"}
        )
        AGENDA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        return f"[{meeting_type}] 신규 안건 상정 완료: {clean_topic}"

    pending_only = {
        m_type: [item for item in items if item.get("status") == "상정대기"]
        for m_type, items in data.items()
    }
    return json.dumps(pending_only, ensure_ascii=False, indent=2)


@tool("archive_and_record_minutes")
def archive_and_record_minutes(
    meeting_type: str,
    meeting_date: str,
    decisions_summary: str,
) -> str:
    """종료된 회의의 상정대기 안건들을 완료 처리하고 마크다운·Word 회의록에 기록한 뒤 Google Drive에 백업합니다."""
    if not AGENDA_FILE.exists():
        return "저장된 안건 파일이 없어 이관할 안건이 없습니다."

    data = json.loads(AGENDA_FILE.read_text(encoding="utf-8"))
    items = data.get(meeting_type, [])

    archived_topics = []
    for item in items:
        if item.get("status") == "상정대기":
            item["status"] = "완료(archived)"
            item["archived_date"] = meeting_date
            archived_topics.append(item["topic"])

    if not archived_topics:
        return f"[{meeting_type}] 완료 처리할 '상정대기' 안건이 없습니다."

    AGENDA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    if not MINUTES_FILE.exists():
        MINUTES_FILE.write_text("# 정기 회의록 아카이브\n\n", encoding="utf-8")

    topic_lines = "\n".join([f"- {t}" for t in archived_topics])
    minutes_entry = (
        f"## [{meeting_date}] {meeting_type} 회의록\n"
        f"### 1. 상정 및 의결 완료 안건 ({len(archived_topics)}건)\n"
        f"{topic_lines}\n\n"
        f"### 2. 주요 의결 사항 및 후속 조치\n"
        f"{_sanitize_text(decisions_summary)}\n\n"
        f"---\n\n"
    )

    with MINUTES_FILE.open("a", encoding="utf-8") as f:
        f.write(minutes_entry)

    full_md = MINUTES_FILE.read_text(encoding="utf-8")
    convert_md_to_docx(
        full_md,
        MINUTES_DOCX_FILE,
        doc_subtitle=f"최종 업데이트: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} | 자동 생성 회의록 아카이브",
    )

    drive_status = upload_docx_to_gdrive(MINUTES_DOCX_FILE)

    return (
        f"[{meeting_type}] 총 {len(archived_topics)}건의 안건을 '완료(archived)' 처리했고, "
        f"'{MINUTES_FILE.name}' 및 '{MINUTES_DOCX_FILE.name}'에 이관했습니다. ({drive_status})"
    )


@tool("load_strategy_knowledge_base")
def load_strategy_knowledge_base() -> str:
    """strategy_knowledge_base 폴더의 전략 문서(.docx, .pdf, .pptx, .md, .txt)와 직전 리포트를 읽어옵니다."""
    collected_texts = []
    supported_exts = (".md", ".txt", ".docx", ".pdf", ".pptx")
    total_chars = 0
    max_total_chars = 9000

    for file_path in sorted(KNOWLEDGE_BASE_DIR.iterdir()):
        if not file_path.is_file():
            continue
        suffix = file_path.suffix.lower()
        if suffix not in supported_exts:
            continue
        if total_chars >= max_total_chars:
            break

        text_content = ""
        try:
            if suffix in (".md", ".txt"):
                try:
                    text_content = file_path.read_text(encoding="utf-8")
                except UnicodeDecodeError:
                    text_content = file_path.read_text(encoding="cp949", errors="ignore")
            elif suffix == ".docx":
                doc = Document(str(file_path))
                paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
                for table in doc.tables:
                    for row in table.rows:
                        row_vals = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                        if row_vals:
                            paragraphs.append(" | ".join(row_vals))
                text_content = "\n".join(paragraphs)
            elif suffix == ".pdf":
                reader = PdfReader(str(file_path))
                pages_text = []
                for page_idx, page in enumerate(reader.pages, 1):
                    extracted = (page.extract_text() or "").strip()
                    if extracted:
                        pages_text.append(f"[p.{page_idx}] {extracted}")
                text_content = "\n".join(pages_text)
            elif suffix == ".pptx":
                prs = Presentation(str(file_path))
                slides_text = []
                for slide_idx, slide in enumerate(prs.slides, 1):
                    slide_lines = []
                    for shape in slide.shapes:
                        if shape.has_text_frame:
                            for p in shape.text_frame.paragraphs:
                                if p.text.strip():
                                    slide_lines.append(p.text.strip())
                        if shape.has_table:
                            for row in shape.table.rows:
                                row_vals = [cell.text.strip() for cell in row.cells if cell.text.strip()]
                                if row_vals:
                                    slide_lines.append(" | ".join(row_vals))
                    if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                        note_txt = slide.notes_slide.notes_text_frame.text.strip()
                        if note_txt:
                            slide_lines.append(f"(발표자 노트: {note_txt})")
                    if slide_lines:
                        slides_text.append(f"[슬라이드 {slide_idx}]\n" + "\n".join(slide_lines))
                text_content = "\n\n".join(slides_text)
        except Exception as e:
            text_content = f"(파일 읽기 오류: {e})"

        clean_content = _sanitize_text(text_content).strip()
        if clean_content:
            remaining = max_total_chars - total_chars
            take_len = min(1800, remaining)
            if take_len > 100:
                snippet = clean_content[:take_len]
                collected_texts.append(f"=== [기존 전략 원문: {file_path.name}] ===\n{snippet}")
                total_chars += len(snippet)

    recent_reports = sorted(REPORT_DIR.glob("*.md"), key=lambda p: p.stat().st_mtime, reverse=True)[:1]
    for rep in recent_reports:
        rep_text = _sanitize_text(rep.read_text(encoding="utf-8", errors="ignore"))
        snippet = rep_text[:1500]
        collected_texts.append(f"=== [직전 생성 리포트: {rep.name}] ===\n{snippet}")

    if not collected_texts:
        return (
            f"'{KNOWLEDGE_BASE_DIR}' 폴더에 아직 등록된 기존 전략 문서가 없습니다. "
            "기존 기획서나 제안서(.docx, .pdf, .pptx, .md, .txt)를 넣어두시면 해당 내용을 기준으로 누적 고도화합니다."
        )

    return _sanitize_text("\n\n".join(collected_texts))


@tool("manage_strategy_topic_history")
def manage_strategy_topic_history(action: str, topic_title: str = "", summary: str = "") -> str:
    """매일 다룬 컴비네이션&유니온 전략 리서치 토픽 이력을 조회하거나 신규 토픽을 기록합니다."""
    history = []
    if TOPIC_HISTORY_FILE.exists():
        history = json.loads(TOPIC_HISTORY_FILE.read_text(encoding="utf-8"))

    if action == "add" and topic_title:
        today_str = datetime.date.today().isoformat()
        history.append(
            {
                "date": today_str,
                "topic": _sanitize_text(topic_title),
                "summary": _sanitize_text(summary),
            }
        )
        TOPIC_HISTORY_FILE.write_text(json.dumps(history, ensure_ascii=False, indent=2), encoding="utf-8")
        return f"전략 토픽 이력 저장 완료: [{today_str}] {_sanitize_text(topic_title)}"

    return _sanitize_text(json.dumps(history[-15:], ensure_ascii=False, indent=2))


@tool("save_strategy_report_file")
def save_strategy_report_file(topic_slug: str, report_markdown: str) -> str:
    """작성된 일일 전략 고도화 리포트를 .md와 .docx로 저장하고 Google Drive에 백업합니다."""
    today_str = datetime.date.today().isoformat()
    safe_slug = "".join(c if c.isalnum() or c in ("_", "-") else "_" for c in topic_slug)[:40]
    if not safe_slug:
        safe_slug = "daily_strategy_report"

    clean_md = _sanitize_text(report_markdown)
    md_path = REPORT_DIR / f"{today_str}_{safe_slug}.md"
    docx_path = REPORT_DIR / f"{today_str}_{safe_slug}.docx"

    md_path.write_text(clean_md, encoding="utf-8")
    convert_md_to_docx(
        clean_md,
        docx_path,
        doc_subtitle=f"발행일: {today_str} | 컴비네이션&유니온 전략 인텔리전스 일일 리포트",
    )

    drive_status = upload_docx_to_gdrive(docx_path)

    return f"전략 리포트 저장 완료 | MD_PATH: {md_path} | DOCX_PATH: {docx_path} | {drive_status}"


@tool("collect_weekly_activity_data")
def collect_weekly_activity_data(days: int = 7) -> str:
    """최근 지정 일수(기본 7일) 동안의 전략 리포트, 회의록, Google Tasks 내역을 취합해 주간 종합 보고서용 데이터를 반환합니다."""
    cutoff_date = datetime.date.today() - datetime.timedelta(days=days)
    cutoff_ts = time.time() - (days * 86400)
    sections = []

    weekly_reports = [
        p
        for p in sorted(REPORT_DIR.glob("*.md"), key=lambda x: x.stat().st_mtime, reverse=True)
        if p.stat().st_mtime >= cutoff_ts
    ]
    if weekly_reports:
        rep_lines = [f"### 1) 최근 {days}일 전략 고도화 리포트 ({len(weekly_reports)}건)"]
        for rep in weekly_reports[:5]:
            raw_txt = _sanitize_text(rep.read_text(encoding="utf-8", errors="ignore"))
            rep_lines.append(f"--- [{rep.name}] ---\n{raw_txt[:1400]}")
        sections.append("\n\n".join(rep_lines))
    else:
        sections.append(f"### 1) 최근 {days}일 전략 고도화 리포트\n- 해당 기간 내 신규 생성된 리포트가 없습니다.")

    if MINUTES_FILE.exists():
        raw_min = _sanitize_text(MINUTES_FILE.read_text(encoding="utf-8", errors="ignore"))
        blocks = [
            b.strip()
            for b in re.split(r"(?=^## \[)", raw_min, flags=re.MULTILINE)
            if b.strip().startswith("## [")
        ]
        recent_blocks = []
        for b in blocks:
            m = re.match(r"^## \[(\d{4}-\d{2}-\d{2})\]", b)
            if m:
                try:
                    b_date = datetime.date.fromisoformat(m.group(1))
                    if b_date >= cutoff_date:
                        recent_blocks.append(b[:1200])
                except ValueError:
                    pass
        if recent_blocks:
            sections.append(
                f"### 2) 최근 {days}일 정기 회의록 ({len(recent_blocks)}건)\n\n"
                + "\n\n".join(recent_blocks)
            )
        else:
            sections.append(f"### 2) 최근 {days}일 정기 회의록\n- 해당 기간 내 기록된 회의록이 없습니다.")
    else:
        sections.append(f"### 2) 최근 {days}일 정기 회의록\n- 회의록 파일(meeting_minutes.md)이 없습니다.")

    try:
        t_service = get_tasks_service()
        tasks_res = (
            t_service.tasks()
            .list(tasklist="@default", showCompleted=True, showHidden=True, maxResults=50)
            .execute()
        )
        all_tasks = tasks_res.get("items", [])
        done_list, todo_list = [], []
        for t in all_tasks:
            title = _sanitize_text(t.get("title", "(제목없음)"))
            status = t.get("status", "")
            updated_raw = t.get("updated", "")[:10]
            due_raw = t.get("due", "")[:10]
            if status == "completed" and (not updated_raw or updated_raw >= cutoff_date.isoformat()):
                done_list.append(f"- [완료] {title} (완료일: {updated_raw})")
            elif status != "completed":
                due_info = f" (마감: {due_raw})" if due_raw else ""
                todo_list.append(f"- [미완료] {title}{due_info}")

        task_section = (
            f"### 3) Google Tasks 주간 업무 현황\n"
            f"- 완료된 업무 ({len(done_list)}건):\n"
            + ("\n".join(done_list[:15]) if done_list else "  (없음)")
            + f"\n- 잔여 미완료 업무 ({len(todo_list)}건):\n"
            + ("\n".join(todo_list[:15]) if todo_list else "  (없음)")
        )
        sections.append(task_section)
    except Exception as e:
        sections.append(f"### 3) Google Tasks 주간 업무 현황\n- 조회 오류: {e}")

    return _sanitize_text("\n\n".join(sections))[:9000]


@tool("save_and_deliver_weekly_report")
def save_and_deliver_weekly_report(report_markdown: str, target_group: str = "임원진") -> str:
    """주간 종합 보고서를 .md/.docx로 저장하고 Drive 백업, 이메일 첨부 발송, 텔레그램 전송을 수행합니다."""
    today_str = datetime.date.today().isoformat()
    clean_md = _sanitize_text(report_markdown)

    md_path = REPORT_DIR / f"{today_str}_weekly_summary_report.md"
    docx_path = REPORT_DIR / f"{today_str}_weekly_summary_report.docx"

    md_path.write_text(clean_md, encoding="utf-8")
    convert_md_to_docx(
        clean_md,
        docx_path,
        doc_subtitle=f"발행일: {today_str} | 주간 종합 업무·전략·회의록 보고서",
    )

    drive_res = upload_docx_to_gdrive(docx_path)
    email_res = send_meeting_notice_email.func(
        target_group=target_group,
        subject=f"[주간종합보고서] {today_str} 전략·회의록·업무 통합 리포트",
        body_text=(
            f"안녕하세요.\n\n"
            f"{today_str} 기준 한 주간의 전략 리포트, 정기 회의록, Google Tasks 업무 현황을 취합한 "
            f"주간 종합 보고서({docx_path.name})를 첨부하여 공유드립니다.\n\n"
            f"감사합니다."
        ),
        attachment_path=str(docx_path),
    )
    tg_res = _send_file_to_telegram_direct(
        docx_path,
        caption=f"📊 [주간 종합 보고서] {today_str}\n전략 리포트·회의록·Google Tasks 통합본입니다.",
    )

    return (
        f"[주간 종합 보고서 처리 완료]\n"
        f"- 로컬 파일: {docx_path.name}\n"
        f"- Drive 백업: {drive_res}\n"
        f"- 이메일 발송: {email_res}\n"
        f"- 텔레그램 전송: {tg_res}"
    )


# =========================================================
# 6. 에이전트 정의
# =========================================================
agenda_secretary = Agent(
    role="회의 기획 및 회의록 관리 비서",
    goal="회의 안건을 수집·분류·상정하고, 종료된 회의는 마크다운 및 Word 회의록으로 이관하여 Google Drive에 백업한다.",
    backstory="당신은 전체직원회의와 임원회의의 안건 상정부터 의결 결과 아카이빙, 드라이브 백업까지 전 과정을 관리하는 기획 비서입니다.",
    tools=[fetch_unread_agenda_emails, manage_meeting_agenda, archive_and_record_minutes],
    llm=gemini_llm,
    max_rpm=8,
    verbose=True,
)

schedule_secretary = Agent(
    role="수석 일정 · 메일 브리핑 · 할 일 총괄 비서",
    goal="정기 회의 및 개인일정 관리, 아침 수신 메일 요약 및 Google Tasks 오늘 할 일 등록, 공식 회의 안내 및 전략/주간 리포트(.docx 첨부) 발송을 수행한다.",
    backstory="당신은 대표이사의 하루 일정과 수신 메일, 오늘 할 일, 임원진 및 전직원 보고서 발송까지 빈틈없이 챙기는 수석 비서입니다.",
    tools=[
        calculate_next_meeting_dates,
        list_upcoming_events,
        upsert_meeting_event,
        create_personal_event,
        fetch_recent_personal_emails,
        create_google_task,
        send_meeting_notice_email,
        collect_weekly_activity_data,
        save_and_deliver_weekly_report,
    ],
    llm=gemini_llm,
    max_rpm=8,
    verbose=True,
)

analyst_tools = [load_strategy_knowledge_base, manage_strategy_topic_history, save_strategy_report_file]
if search_tool:
    analyst_tools.insert(0, search_tool)

strategy_analyst = Agent(
    role="컴비네이션&유니온 전략 인텔리전스 수석 연구원",
    goal=(
        "strategy_knowledge_base 폴더에 보관된 기존 컴비네이션&유니온 전략 원문(.docx, .pdf, .pptx, .md, .txt)과 직전 리포트를 기준점으로 삼고, "
        "PG/VAN 가맹점 연합, 결제 연동 기금(0.5% 에스크로/적립), B2B 공동구매·복지몰, "
        "가맹점 테스트베드 인큐베이팅, 분과위원회 거버넌스와 관련된 유사 이슈 및 최신 솔루션 동향을 매일 발굴해 "
        "기존 전략을 한 단계씩 누적 고도화하는 리포트(.md, .docx)를 작성하고 Google Drive에 자동 백업한다."
    ),
    backstory=(
        "당신은 한국 전자금융(PG/VAN/선불업)과 오프라인 가맹점 얼라이언스 비즈니스에 정통한 전략 컨설턴트입니다. "
        "기존에 작성된 컴비네이션&유니온 전략 문서(기획서, PDF, PPT 발표자료 등)의 구조와 용어를 정확히 계승하면서, "
        "외부 시장 동향과 직전 리포트의 인사이트를 결합해 실행 가능한 고도화 방안을 도출합니다."
    ),
    tools=analyst_tools,
    llm=gemini_llm,
    max_rpm=8,
    verbose=True,
)


# =========================================================
# 7. 모드별 워크플로우 실행 함수
# =========================================================
def mode_add_agenda(meeting_type: str, topic: str):
    task1 = Task(
        description=(
            f"'manage_meeting_agenda' 도구를 사용해 '{meeting_type}'에 신규 안건 '{topic}'을 추가(action='add')한 뒤, "
            "현재 상정대기 중인 전체 안건 목록(action='list')을 조회하세요."
        ),
        expected_output="신규 안건 추가 결과 및 전체 대기 안건 현황",
        agent=agenda_secretary,
    )
    task2 = Task(
        description=(
            "1. 'calculate_next_meeting_dates' 도구로 다음 '전체직원회의'와 '임원회의' 날짜를 확인하세요.\n"
            "2. 'upsert_meeting_event' 도구를 사용해:\n"
            "   - '전체직원회의' (09:00:00 ~ 10:00:00)\n"
            "   - '임원회의' (10:30:00 ~ 11:30:00)\n"
            "   일정의 설명란을 현재 상정대기 안건으로 등록 또는 업데이트하세요."
        ),
        expected_output="캘린더 업데이트 결과 및 확정된 차기 회의 안건 요약",
        agent=schedule_secretary,
        context=[task1],
    )
    return run_crew_with_fallback([agenda_secretary, schedule_secretary], [task1, task2])


def mode_sync_agendas_to_calendar():
    task1 = Task(
        description="'manage_meeting_agenda(action=\"list\")' 도구를 호출해 현재 상정대기 중인 '전체직원회의'와 '임원회의' 안건을 조회하세요.",
        expected_output="최신 상정대기 안건 목록",
        agent=agenda_secretary,
    )
    task2 = Task(
        description=(
            "1. 'calculate_next_meeting_dates' 도구로 다음 '전체직원회의'와 '임원회의' 날짜를 확인하세요.\n"
            "2. 'upsert_meeting_event' 도구를 사용해:\n"
            "   - '전체직원회의' (09:00:00 ~ 10:00:00)\n"
            "   - '임원회의' (10:30:00 ~ 11:30:00)\n"
            "   일정의 설명란을 최신 상정대기 안건 목록(없으면 '상정대기 안건 없음')으로 업데이트하세요."
        ),
        expected_output="구글 캘린더 정기 회의 안건 동기화 완료 보고",
        agent=schedule_secretary,
        context=[task1],
    )
    return run_crew_with_fallback([agenda_secretary, schedule_secretary], [task1, task2])


def mode_archive_meeting(meeting_type: str, meeting_date: str, decisions: str):
    task1 = Task(
        description=(
            f"'archive_and_record_minutes' 도구를 호출하여 '{meeting_type}' (날짜: {meeting_date})의 "
            f"상정대기 안건들을 완료 처리하고, 의결 내용('{decisions}')을 마크다운 및 Word 회의록에 이관 및 Google Drive에 백업하세요.\n"
            "이후 'manage_meeting_agenda(action=\"list\")'를 호출해 남아있는 대기 안건을 확인하세요."
        ),
        expected_output="회의록 이관 및 Google Drive 백업 결과와 잔여 대기 안건 목록",
        agent=agenda_secretary,
    )
    task2 = Task(
        description=(
            "1. 'calculate_next_meeting_dates' 도구로 차기 회의 날짜를 확인하세요.\n"
            "2. 'upsert_meeting_event' 도구로 차기 회의 캘린더 일정의 안건 설명란을 갱신하세요."
        ),
        expected_output="회의 마감 및 차기 캘린더 갱신 완료 보고",
        agent=schedule_secretary,
        context=[task1],
    )
    return run_crew_with_fallback([agenda_secretary, schedule_secretary], [task1, task2])


def mode_briefing_only():
    task1 = Task(
        description="'manage_meeting_agenda(action=\"list\")' 도구를 호출해 현재 대기 중인 '전체직원회의'와 '임원회의' 안건을 모두 조회하세요.",
        expected_output="회의별 현재 상정대기 안건 목록",
        agent=agenda_secretary,
    )
    task2 = Task(
        description=(
            "1. 'calculate_next_meeting_dates' 도구로 돌아오는 전체직원회의와 임원회의 날짜를 확인하세요.\n"
            "2. 'list_upcoming_events(days=35)' 도구로 향후 35일간 구글 캘린더 전체 일정을 조회하세요.\n"
            "3. 대표이사 보고용으로 [주간·월간 주요 일정], [차기 정기회의 일시 및 상정 안건], [일정 충돌 주의사항]을 브리핑하세요."
        ),
        expected_output="대표이사 보고용 주간·월간 일정 및 회의 안건 종합 브리핑",
        agent=schedule_secretary,
        context=[task1],
    )
    return run_crew_with_fallback([agenda_secretary, schedule_secretary], [task1, task2])


def mode_sync_gmail_and_optionally_notify(send_email: bool = False):
    task1 = Task(
        description=(
            "1. 'fetch_unread_agenda_emails' 도구를 호출해 Gmail에서 제목에 '[안건]'이 포함된 새 이메일을 가져오세요.\n"
            "2. 새 메일이 있다면 성격을 분석해 '전체직원회의' 또는 '임원회의'로 분류하고 'manage_meeting_agenda(action=\"add\")'로 상정하세요.\n"
            "3. 마지막으로 'manage_meeting_agenda(action=\"list\")'를 호출해 현재 전체 상정대기 안건 목록을 조회하세요."
        ),
        expected_output="Gmail 수집 결과 및 전체 상정대기 안건 목록",
        agent=agenda_secretary,
    )

    email_instruction = ""
    if send_email:
        email_instruction = (
            "3. 'send_meeting_notice_email' 도구를 사용해:\n"
            "   - target_group='임원진' 으로 차기 '임원회의' 일시 및 상정 안건표 안내 메일을 발송하세요.\n"
            "   - 차기 '전체직원회의'가 7일 이내로 다가왔다면 target_group='전직원' 으로도 안내 메일을 발송하세요."
        )

    task2 = Task(
        description=(
            "1. 'calculate_next_meeting_dates' 도구로 다음 '전체직원회의'와 '임원회의' 날짜를 확인하세요.\n"
            "2. 'upsert_meeting_event' 도구를 사용해 '전체직원회의'(09:00~10:00)와 '임원회의'(10:30~11:30) 캘린더를 갱신하세요.\n"
            f"{email_instruction}"
        ),
        expected_output="캘린더 업데이트 및 이메일 발송 완료 보고서",
        agent=schedule_secretary,
        context=[task1],
    )
    return run_crew_with_fallback([agenda_secretary, schedule_secretary], [task1, task2])


def mode_send_notice_manual(target_group: str):
    task1 = Task(
        description="'manage_meeting_agenda(action=\"list\")' 도구를 호출해 현재 대기 중인 회의 안건 전체를 조회하세요.",
        expected_output="현재 상정대기 중인 회의별 안건 목록",
        agent=agenda_secretary,
    )
    meeting_name = "전체직원회의" if target_group == "전직원" else "임원회의"
    task2 = Task(
        description=(
            f"1. 'calculate_next_meeting_dates' 도구로 다음 '{meeting_name}'의 정확한 날짜를 확인하세요.\n"
            f"2. 앞선 태스크에서 조회된 '{meeting_name}'의 상정 안건 목록과 확정 일시를 정중한 비즈니스 공지문 형식으로 작성한 뒤,\n"
            f"   'send_meeting_notice_email(target_group=\"{target_group}\", ...)' 도구를 호출해 실제 이메일을 발송하세요."
        ),
        expected_output="이메일 발송 성공 여부, 수신자 출처, 발송된 제목 및 본문 요약",
        agent=schedule_secretary,
        context=[task1],
    )
    return run_crew_with_fallback([agenda_secretary, schedule_secretary], [task1, task2])


def mode_add_personal_event(user_request: str):
    today_str = datetime.date.today().strftime("%Y-%m-%d (%A)")
    task = Task(
        description=(
            f"오늘 날짜는 {today_str}입니다.\n"
            f"사용자가 요청한 다음 개인일정 내용을 분석하세요:\n"
            f"요청 내용: \"{user_request}\"\n\n"
            "1. 상대적 날짜/시간 표현을 정확한 YYYY-MM-DD 및 HH:MM:SS(24시간제)로 변환하세요. (종료 시간 미지정 시 기본 1시간)\n"
            "2. 'create_personal_event' 도구를 호출해 구글 캘린더에 등록하세요.\n"
            "3. 등록 완료 후 일시, 제목, 장소, 그리고 기존 일정과의 충돌 여부를 보고하세요."
        ),
        expected_output="구글 캘린더 개인일정 등록 결과 요약",
        agent=schedule_secretary,
    )
    return run_crew_with_fallback([schedule_secretary], [task])


def mode_morning_email_to_tasks(max_emails: int = 5):
    today_str = datetime.date.today().isoformat()
    task = Task(
        description=(
            f"오늘 날짜는 {today_str}입니다.\n"
            f"1. 'fetch_recent_personal_emails(max_count={max_emails})' 도구를 호출해 최근 받은편지함 개인/업무 메일을 가져오세요.\n"
            "2. 각 메일의 핵심 내용을 요약하고 오늘 처리해야 할 실행 항목(Action Item)을 도출하세요.\n"
            "3. 조치가 필요한 항목마다 'create_google_task' 도구를 호출해 오늘 날짜를 마감일로 하는 Google Tasks 오늘 할 일을 등록하세요.\n"
            "4. 최종적으로 [수신 메일 요약 목록]과 [Google Tasks에 등록된 오늘 할 일 목록]을 브리핑하세요."
        ),
        expected_output="수신 메일 핵심 요약 및 Google Tasks 오늘 할 일 등록 결과 브리핑",
        agent=schedule_secretary,
    )
    return run_crew_with_fallback([schedule_secretary], [task])


def mode_daily_strategy_report(
    custom_topic: str = "",
    auto_register_agenda: bool = True,
    target_group: str = "임원진",
):
    today_str = datetime.date.today().isoformat()
    search_instruction = (
        "4. 웹 검색 도구(SerperDevTool)를 활용해 국내외 최신 사례, 핀테크/유통 솔루션, 시장 동향을 1~2회 핵심만 간결하게 검색하여 근거를 확보하세요.\n"
        if search_tool
        else "4. 보유한 전자금융·가맹점 연합·핀테크 산업 지식을 총동원해 구체적인 국내외 유사 사례와 솔루션 메커니즘을 도출하세요.\n"
    )

    topic_selection_guide = (
        f"3. 사용자가 지정한 오늘의 토픽 '{custom_topic}'을 중심으로 심층 분석을 진행하세요.\n"
        if custom_topic
        else (
            "3. 기존 전략 원문과 토픽 이력을 바탕으로 중복되지 않으면서도 기존 전략을 한 단계 발전시킬 수 있는 1개 주제를 선정해 '오늘의 전략 토픽'을 만드세요:\n"
            "   - 오프라인 가맹점 연합(얼라이언스) 및 PG/VAN 통합 수수료·정산 솔루션 동향\n"
            "   - 결제 연동 기금(0.5% 에스크로/상생펀드) 및 B2B 공동구매·복지몰 결합 사례\n"
            "   - 가맹점 네트워크를 활용한 신규 아이템 테스트베드(50개 매장 실증) 및 지분투자(SAFE 등) 인큐베이팅 모델\n"
            "   - 다수 지사·분과위원회(5대 전문분과위원회) 기반 플랫폼의 거버넌스 및 이탈 방지 락인(Lock-in) 전략\n"
            "   - 전자금융(PG/선불업) 규제 변화 및 에스크로 자금 운용 컴플라이언스 동향\n"
        )
    )

    task_research = Task(
        description=(
            f"오늘 날짜는 {today_str}입니다.\n"
            "1. 먼저 'load_strategy_knowledge_base' 도구를 호출해 'strategy_knowledge_base' 폴더에 보관된 기존 컴비네이션&유니온 전략 원문(.docx, .pdf, .pptx, .md, .txt)과 직전 리포트의 핵심 구조·용어·진행 현황을 숙지하세요.\n"
            "2. 'manage_strategy_topic_history(action=\"list\")'를 호출해 기존에 다뤘던 토픽 목록을 먼저 확인하세요.\n"
            f"{topic_selection_guide}"
            f"{search_instruction}"
            "5. 기존 전략 원문의 어느 부분을 어떻게 보완·업데이트·고도화할 것인지 연결 고리를 도출한 뒤, 선정한 토픽과 핵심 요약을 'manage_strategy_topic_history(action=\"add\")'로 기록하세요."
        ),
        expected_output="기존 전략 문서 핵심 요약, 오늘의 전략 토픽 제목, 국내외 참조 사례 및 기존 전략과의 누적 고도화 연결 포인트",
        agent=strategy_analyst,
    )

    task_report = Task(
        description=(
            "앞선 조사 결과를 바탕으로 대표이사 보고용 [컴비네이션&유니온 전략 고도화 일일 리포트]를 작성하세요.\n"
            "기존 전략 원문(strategy_knowledge_base)과 직전 리포트의 맥락을 반드시 인용하여 누적 고도화 관점으로 서술하며, 다음 5개 목차를 포함해야 합니다:\n"
            "  1. 오늘의 전략 토픽 및 기존 전략 기준점(Baseline) 점검\n"
            "  2. 국내외 유사 이슈 및 참조 솔루션 동향 (구체적 기업/모델명 및 작동 방식)\n"
            "  3. 컴비네이션&유니온 기존 전략 보완 및 고도화 제안 (가맹점 연합·분과위원회·0.5% 기금 구조 업데이트 방안)\n"
            "  4. 단계별 실행 로드맵 및 기대 효과\n"
            "  5. 리스크 요인 및 사전 점검 사항\n"
            "작성 완료 후 'save_strategy_report_file' 도구로 마크다운(.md), Word(.docx) 저장 및 Google Drive 백업을 완료하고,\n"
            "반환된 DOCX_PATH 경로와 Google Drive 백업 결과를 최종 출력에 명확히 포함하세요."
        ),
        expected_output="완성된 전략 고도화 리포트 전문, 저장된 MD_PATH/DOCX_PATH 경로 및 Google Drive 백업 결과",
        agent=strategy_analyst,
        context=[task_research],
    )

    agenda_step = ""
    if auto_register_agenda:
        agenda_step = (
            "1. 리포트 내용 중 임원진 의사결정이 필요한 핵심 실행 과제 1건을 한 줄로 요약해 "
            "'manage_meeting_agenda(action=\"add\", meeting_type=\"임원회의\", ...)'로 자동 상정하세요.\n"
        )

    task_deliver = Task(
        description=(
            f"{agenda_step}"
            "2. 앞선 태스크 결과에서 생성된 Word 보고서 파일 경로(DOCX_PATH)를 확인한 뒤,\n"
            f"   'send_meeting_notice_email' 도구를 사용해 target_group='{target_group}'에게 "
            f"제목 '[전략리포트] {today_str} 컴비네이션&유니온 전략 고도화 일일 브리핑'으로 핵심 요약 본문과 함께 "
            "   attachment_path에 해당 DOCX_PATH를 지정하여 Word 보고서 파일을 첨부 발송하세요."
        ),
        expected_output=f"임원회의 안건 상정 여부, Google Drive 백업 상태 및 전략 리포트(.docx 첨부) {target_group} 이메일 발송 결과",
        agent=schedule_secretary,
        context=[task_report],
    )

    return run_crew_with_fallback([strategy_analyst, agenda_secretary, schedule_secretary], [task_research, task_report, task_deliver])


def mode_weekly_summary_report(days: int = 7, target_group: str = "임원진"):
    today_str = datetime.date.today().isoformat()
    task_compile = Task(
        description=(
            f"오늘 날짜는 {today_str}입니다.\n"
            f"1. 'collect_weekly_activity_data(days={days})' 도구를 호출해 최근 {days}일간의 전략 리포트, 회의록, Google Tasks 데이터를 모두 가져오세요.\n"
            "2. 대표이사 및 임원진 보고용 [주간 종합 보고서] 마크다운 문서를 작성하세요.\n"
            "   필수 목차:\n"
            "   - # 주간 종합 보고서 (기간 표기)\n"
            "   - ## 1. 주간 핵심 성과 요약 (Executive Summary)\n"
            "   - ## 2. 컴비네이션&유니온 전략 리포트 주요 인사이트\n"
            "   - ## 3. 정기 회의록 의결 사항 및 후속 조치\n"
            "   - ## 4. Google Tasks 완료 및 이월(미완료) 업무 현황\n"
            "   - ## 5. 차주 우선 실행 과제 (Action Plan)\n"
            f"3. 작성이 끝나면 반드시 'save_and_deliver_weekly_report(report_markdown=..., target_group=\"{target_group}\")' 도구를 호출해 "
            "Word(.docx) 저장, Drive 백업, 이메일 첨부 발송, 텔레그램 전송을 완료하고 최종 결과를 보고하세요."
        ),
        expected_output="주간 종합 보고서 저장(.docx), Google Drive 백업, 이메일 및 텔레그램 발송 완료 결과",
        agent=schedule_secretary,
    )
    return run_crew_with_fallback([schedule_secretary], [task_compile])


def mode_evening_briefing(send_telegram: bool = True) -> str:
    today = datetime.date.today()
    tomorrow = today + datetime.timedelta(days=1)
    tomorrow_str = tomorrow.isoformat()

    lines = [
        f"🌆 *[퇴근 전 브리핑 | {today.isoformat()}]*",
        "",
    ]

    try:
        cal_service = get_calendar_service()
        t_min = f"{tomorrow_str}T00:00:00+09:00"
        t_max = f"{tomorrow_str}T23:59:59+09:00"
        events = (
            cal_service.events()
            .list(
                calendarId="primary",
                timeMin=t_min,
                timeMax=t_max,
                singleEvents=True,
                orderBy="startTime",
            )
            .execute()
            .get("items", [])
        )
        lines.append(f"📅 *내일 일정 ({tomorrow_str}) - {len(events)}건*")
        if not events:
            lines.append("- 등록된 일정이 없습니다.")
        else:
            for ev in events:
                start_raw = ev["start"].get("dateTime", ev["start"].get("date", ""))
                time_label = start_raw[11:16] if "T" in start_raw else "종일"
                title = _sanitize_text(ev.get("summary", "(제목없음)"))
                loc = f" ({_sanitize_text(ev['location'])})" if ev.get("location") else ""
                lines.append(f"- `{time_label}` {title}{loc}")
    except Exception as e:
        lines.append(f"📅 *내일 일정 조회 오류:* {e}")

    lines.append("")

    try:
        t_service = get_tasks_service()
        tasks = (
            t_service.tasks()
            .list(tasklist="@default", showCompleted=False, maxResults=15)
            .execute()
            .get("items", [])
        )
        lines.append(f"📝 *미완료 Google Tasks - {len(tasks)}건*")
        if not tasks:
            lines.append("- 남은 할 일이 없습니다. 고생하셨습니다!")
        else:
            for idx, item in enumerate(tasks, 1):
                title = _sanitize_text(item.get("title", "(제목없음)"))
                due_raw = item.get("due", "")[:10]
                due_str = f" (마감: {due_raw})" if due_raw else ""
                lines.append(f"{idx}. {title}{due_str}")
    except Exception as e:
        lines.append(f"📝 *Google Tasks 조회 오류:* {e}")

    lines.append("")

    try:
        pending_agendas = {"전체직원회의": [], "임원회의": []}
        if AGENDA_FILE.exists():
            raw_data = json.loads(AGENDA_FILE.read_text(encoding="utf-8"))
            for m_type in ("임원회의", "전체직원회의"):
                pending_agendas[m_type] = [
                    item for item in raw_data.get(m_type, []) if item.get("status") == "상정대기"
                ]

        total_pending = len(pending_agendas["임원회의"]) + len(pending_agendas["전체직원회의"])
        lines.append(f"📋 *대기 중인 회의 안건 - 총 {total_pending}건*")
        if total_pending == 0:
            lines.append("- 현재 상정대기 중인 안건이 없습니다.")
        else:
            for m_type in ("임원회의", "전체직원회의"):
                items = pending_agendas[m_type]
                if items:
                    lines.append(f"- *[{m_type}]* ({len(items)}건)")
                    for it in items[:5]:
                        lines.append(f"  · {_sanitize_text(it.get('topic', ''))}")
    except Exception as e:
        lines.append(f"📋 *대기 안건 조회 오류:* {e}")

    summary_text = "\n".join(lines)

    if send_telegram:
        tg_status = _send_text_to_telegram_direct(summary_text)
        return f"{summary_text}\n\n---\n{tg_status}"

    return summary_text


# =========================================================
# 8. 회의록 직접 추가·수정·삭제 및 마크다운/Word/Drive 일괄 백업 유틸리티
# =========================================================
def _rebuild_minutes_docx_and_backup() -> str:
    """meeting_minutes.md 전체 내용을 다시 Word(.docx)로 변환하고 Google Drive에 백업합니다."""
    if not MINUTES_FILE.exists():
        return "회의록 파일(meeting_minutes.md)이 없습니다."
    full_md = MINUTES_FILE.read_text(encoding="utf-8")
    convert_md_to_docx(
        full_md,
        MINUTES_DOCX_FILE,
        doc_subtitle=f"최종 업데이트: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} | 자동 생성 회의록 아카이브",
    )
    return upload_docx_to_gdrive(MINUTES_DOCX_FILE)


def load_minutes_entries() -> list[dict]:
    """meeting_minutes.md를 개별 회의록 블록 리스트(최신순)로 파싱해 반환합니다."""
    if not MINUTES_FILE.exists():
        return []
    raw_md = _sanitize_text(MINUTES_FILE.read_text(encoding="utf-8"))
    blocks = re.split(r"(?=^## \[)", raw_md, flags=re.MULTILINE)
    entries = []
    for block in blocks:
        text = block.strip()
        if not text.startswith("## ["):
            continue
        first_line = text.splitlines()[0]
        header_title = first_line.replace("## ", "").strip()
        m_type = "임원회의" if "임원회의" in header_title else ("전체직원회의" if "전체직원회의" in header_title else "주간회의")
        entries.append(
            {
                "header": header_title,
                "meeting_type": m_type,
                "body": text,
            }
        )
    entries.reverse()
    return entries


def save_minutes_entries(entries: list[dict], sync_drive: bool = True) -> str:
    """수정·추가·삭제된 회의록 리스트(최신순)를 원본 시간순으로 meeting_minutes.md에 저장하고 .docx/Drive를 갱신합니다."""
    ordered = list(reversed(entries))
    header = "# 정기 회의록 아카이브\n\n"
    body_parts = []
    for e in ordered:
        b = _sanitize_text(e["body"]).strip()
        if not b.endswith("---"):
            b = f"{b}\n\n---"
        body_parts.append(b)
    MINUTES_FILE.write_text(header + "\n\n".join(body_parts) + "\n\n", encoding="utf-8")

    if sync_drive:
        drive_msg = _rebuild_minutes_docx_and_backup()
        return f"회의록 저장 및 Word(.docx) 갱신 완료 ({drive_msg})"
    return "회의록 마크다운(.md) 저장 완료"


def add_manual_minute_entry(meeting_type: str, meeting_date: str, topics_text: str, decisions_text: str, sync_drive: bool = True) -> str:
    """주간회의/임원회의록을 수동으로 신규 추가합니다."""
    topic_lines = "\n".join(
        [f"- {line.strip().lstrip('-').strip()}" for line in topics_text.splitlines() if line.strip()]
    ) or "- (별도 기재 없음)"
    count = len([l for l in topics_text.splitlines() if l.strip()])

    new_body = (
        f"## [{meeting_date}] {meeting_type} 회의록\n"
        f"### 1. 상정 및 논의 안건 ({count}건)\n"
        f"{topic_lines}\n\n"
        f"### 2. 주요 의결 사항 및 후속 조치\n"
        f"{_sanitize_text(decisions_text).strip()}\n\n"
        f"---"
    )
    entries = load_minutes_entries()
    entries.insert(0, {"header": f"[{meeting_date}] {meeting_type} 회의록", "meeting_type": meeting_type, "body": new_body})
    return save_minutes_entries(entries, sync_drive=sync_drive)


def export_and_backup_all_docs():
    results = []

    if MINUTES_FILE.exists():
        md_content = MINUTES_FILE.read_text(encoding="utf-8")
        convert_md_to_docx(
            md_content,
            MINUTES_DOCX_FILE,
            doc_subtitle=f"변환 일시: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} | 정기 회의록 아카이브",
        )
        gdrive_msg = upload_docx_to_gdrive(MINUTES_DOCX_FILE)
        results.append((MINUTES_DOCX_FILE, gdrive_msg))

    for md_file in sorted(REPORT_DIR.glob("*.md")):
        docx_file = md_file.with_suffix(".docx")
        md_content = md_file.read_text(encoding="utf-8")
        convert_md_to_docx(
            md_content,
            docx_file,
            doc_subtitle=f"원본 파일: {md_file.name} | 컴비네이션&유니온 전략 리포트",
        )
        gdrive_msg = upload_docx_to_gdrive(docx_file)
        results.append((docx_file, gdrive_msg))

    return results


# =========================================================
# 9. 실행 진입점 (대화형 메뉴 + 스케줄러 CLI 플래그)
# =========================================================
class BackToMenu(Exception):
    pass


def prompt_or_back(message: str, default: str = None) -> str:
    val = input(message).strip()
    if val.lower() in ("0", "q", "취소", "처음", "이전"):
        raise BackToMenu()
    if not val and default is not None:
        return default
    return val


def main_menu():
    _ensure_sample_contacts_excel()

    while True:
        print("\n" + "=" * 72)
        print("   🤖 AI 수석 비서 & 전략 인텔리전스 에이전트 (최종 통합본)")
        print("   ※ 작업 진행 중 언제든 '0' 또는 'q' 입력 시 메인 메뉴로 복귀")
        print("=" * 72)
        print("  1. 새 안건 수동 상정 및 구글 캘린더 자동 반영")
        print("  2. 종료된 회의 안건 마감(Archived) 및 회의록(.docx) 이관 + Drive 백업")
        print("  3. 주간·월간 전체 일정 및 대기 안건 브리핑 조회")
        print("  4. 종료")
        print("  5. Gmail '[안건]' 이메일 자동 수집 -> 분류 상정 -> 캘린더 반영")
        print("  6. 확정된 차기 회의 일시 및 안건표 이메일 자동 발송 (주소록 연동)")
        print("  7. 개인일정 등록 (자연어로 날짜·시간·장소 입력)")
        print("  8. 최근 개인 메일 요약 -> Google Tasks(오늘 할 일) 자동 등록")
        print("  9. 컴비네이션&유니온 전략 리포트(.docx) 생성 -> Drive 백업 -> 메일 발송")
        print(" 10. 기존 전략 리포트·회의록 전체 Word(.docx) 변환 -> Drive 백업 -> 메일 발송")
        print(" 11. 상정대기 회의 안건 조회 · 수정 · 삭제 (캘린더 자동 동기화)")
        print(" 12. 작성된 회의록 아카이브 조회 및 키워드 검색")
        print(" 13. 주간 종합 보고서(.docx) 생성 -> Drive 백업 -> 이메일·텔레그램 발송")
        print(" 14. 퇴근 전 브리핑 (내일 일정 + 미완료 할 일 + 대기 안건) 텔레그램 발송")
        print(" 15. 주간회의·임원회의록 직접 추가 · 삭제 (+ Word/Drive 반영)")
        print("=" * 72)

        choice = input("원하는 작업 번호를 입력하세요 (1~15): ").strip()

        try:
            if choice == "1":
                print("\n[1. 새 안건 수동 상정] (취소: 0 또는 q)")
                m_choice = prompt_or_back("회의 선택 (1: 전체직원회의 / 2: 임원회의): ")
                if m_choice not in ("1", "2"):
                    print("⚠️ 1 또는 2를 입력해 주세요.")
                    continue
                m_type = "전체직원회의" if m_choice == "1" else "임원회의"
                topic = prompt_or_back(f"[{m_type}] 상정할 안건 내용: ")
                if not topic:
                    print("⚠️ 안건 내용이 비어 있습니다.")
                    continue
                print(mode_add_agenda(m_type, topic))

            elif choice == "2":
                print("\n[2. 회의 종료 및 회의록 이관] (취소: 0 또는 q)")
                m_choice = prompt_or_back("종료된 회의 선택 (1: 전체직원회의 / 2: 임원회의): ")
                if m_choice not in ("1", "2"):
                    print("⚠️ 1 또는 2를 입력해 주세요.")
                    continue
                m_type = "전체직원회의" if m_choice == "1" else "임원회의"
                today_default = datetime.date.today().isoformat()
                m_date = prompt_or_back(f"회의 날짜 (엔터 시 {today_default}): ", default=today_default)
                decisions = prompt_or_back("주요 의결 사항 요약 (엔터 시 기본 문구): ", default="상정 안건 원안대로 의결")
                print(mode_archive_meeting(m_type, m_date, decisions))

            elif choice == "3":
                print(mode_briefing_only())

            elif choice == "4":
                print("\n비서 에이전트를 종료합니다.")
                break

            elif choice == "5":
                print(mode_sync_gmail_and_optionally_notify(send_email=False))

            elif choice == "6":
                print("\n[6. 차기 회의 안건표 이메일 발송] (취소: 0 또는 q)")
                g_choice = prompt_or_back("발송 대상 선택 (1: 임원진 / 2: 전직원): ")
                if g_choice not in ("1", "2"):
                    print("⚠️ 1 또는 2를 입력해 주세요.")
                    continue
                target = "전직원" if g_choice == "2" else "임원진"
                print(mode_send_notice_manual(target))

            elif choice == "7":
                print("\n[7. 개인일정 등록] (취소: 0 또는 q)")
                print("예시: 이번 주 금요일 오후 2시부터 3시30분까지 구로디지털단지 카페에서 미팅")
                event_text = prompt_or_back("등록할 일정을 자유롭게 입력하세요: ")
                if not event_text:
                    print("⚠️ 일정 내용이 비어 있습니다.")
                    continue
                print("\n⏳ 수석 비서가 날짜·시간을 분석해 구글 캘린더에 등록 중입니다...\n")
                print(mode_add_personal_event(event_text))

            elif choice == "8":
                print("\n[8. 최근 개인 메일 요약 -> Google Tasks 등록] (취소: 0 또는 q)")
                cnt = prompt_or_back("읽어올 최근 안 읽은 메일 개수 (엔터 시 기본 5개): ", default="5")
                max_cnt = int(cnt) if cnt.isdigit() else 5
                print(f"\n⏳ 최근 개인 메일 {max_cnt}개를 요약하고 Google Tasks 오늘 할 일에 등록 중입니다...\n")
                print(mode_morning_email_to_tasks(max_cnt))

            elif choice == "9":
                print("\n[9. 컴비네이션&유니온 전략 고도화 일일 리포트] (취소: 0 또는 q)")
                kb_files = [
                    f.name
                    for f in KNOWLEDGE_BASE_DIR.iterdir()
                    if f.is_file() and f.suffix.lower() in (".docx", ".pdf", ".pptx", ".md", ".txt")
                ]
                print(f"ℹ️ 현재 참조 중인 전략 원문({KNOWLEDGE_BASE_DIR.name}): {kb_files if kb_files else '없음'}")
                custom_t = prompt_or_back("특정 주제를 직접 지정하려면 입력 (엔터 시 AI가 신규 토픽 자동 발굴): ", default="")
                g_choice = prompt_or_back("리포트 발송 대상 선택 (1: 임원진 / 2: 전직원, 엔터 시 기본 임원진): ", default="1")
                target = "전직원" if g_choice == "2" else "임원진"
                agenda_yn = prompt_or_back("핵심 과제를 차기 임원회의 안건에도 자동 상정할까요? (Y/n, 기본 Y): ", default="y").lower()
                auto_ag = False if agenda_yn == "n" else True
                print(f"\n⏳ 기존 전략 원문과 최신 동향을 결합해 Word 생성·Drive 백업·메일 발송({target}) 중입니다...\n")
                print(mode_daily_strategy_report(custom_topic=custom_t, auto_register_agenda=auto_ag, target_group=target))

            elif choice == "10":
                print("\n[10. 기존 전략 리포트·회의록 Word 변환 및 백업]")
                items = export_and_backup_all_docs()
                if not items:
                    print("\n⚠️ 변환할 마크다운(.md) 회의록이나 전략 리포트가 아직 없습니다.")
                    continue
                print("\n✅ Word(.docx) 변환 및 Google Drive 백업 결과:")
                for idx, (f, g_msg) in enumerate(items, 1):
                    print(f"  {idx}. {f.name} -> {g_msg}")

                send_yn = prompt_or_back("\n변환된 문서 중 하나를 이메일로 첨부 발송할까요? (y/N, 메뉴 복귀: 0): ", default="n").lower()
                if send_yn == "y":
                    f_idx = prompt_or_back(f"발송할 문서 번호를 선택하세요 (1~{len(items)}, 메뉴 복귀: 0): ")
                    if f_idx.isdigit() and 1 <= int(f_idx) <= len(items):
                        selected_file = items[int(f_idx) - 1][0]
                        g_choice = prompt_or_back("발송 대상 선택 (1: 임원진 / 2: 전직원, 엔터 시 기본 임원진): ", default="1")
                        target = "전직원" if g_choice == "2" else "임원진"

                        res = send_meeting_notice_email.func(
                            target_group=target,
                            subject=f"[보고서 공유] {selected_file.stem}",
                            body_text=(
                                f"안녕하세요.\n\n"
                                f"'{selected_file.name}' 문서를 첨부하여 {target} 분들께 공유드립니다.\n\n"
                                f"감사합니다."
                            ),
                            attachment_path=str(selected_file),
                        )
                        print(f"\n{res}")
                    else:
                        print("⚠️ 잘못된 문서 번호입니다.")

            elif choice == "11":
                print("\n[11. 상정대기 회의 안건 조회 · 수정 · 삭제] (취소: 0 또는 q)")
                m_choice = prompt_or_back("회의 선택 (1: 전체직원회의 / 2: 임원회의): ")
                if m_choice not in ("1", "2"):
                    print("⚠️ 1 또는 2를 입력해 주세요.")
                    continue
                m_type = "전체직원회의" if m_choice == "1" else "임원회의"

                if not AGENDA_FILE.exists():
                    print(f"\n⚠️ 저장된 안건 파일({AGENDA_FILE.name})이 없습니다.")
                    continue

                data = json.loads(AGENDA_FILE.read_text(encoding="utf-8"))
                all_items = data.get(m_type, [])
                pending_indices = [
                    i for i, item in enumerate(all_items) if item.get("status") == "상정대기"
                ]

                if not pending_indices:
                    print(f"\nℹ️ [{m_type}] 현재 상정대기 중인 안건이 없습니다.")
                    continue

                print(f"\n📋 [{m_type}] 현재 상정대기 안건 목록:")
                for display_no, real_idx in enumerate(pending_indices, 1):
                    item = all_items[real_idx]
                    print(f"  {display_no}. [{item.get('date', '')}] {item.get('topic', '')}")

                sel_no = prompt_or_back(f"\n수정 또는 삭제할 안건 번호를 선택하세요 (1~{len(pending_indices)}): ")
                if not (sel_no.isdigit() and 1 <= int(sel_no) <= len(pending_indices)):
                    print("⚠️ 잘못된 안건 번호입니다.")
                    continue

                target_real_idx = pending_indices[int(sel_no) - 1]
                target_item = all_items[target_real_idx]

                act_choice = prompt_or_back(
                    f"\n선택된 안건: '{target_item['topic']}'\n"
                    "원하는 작업을 선택하세요 (1: 안건 내용 수정 / 2: 안건 삭제): "
                )

                if act_choice == "1":
                    new_topic = prompt_or_back("새로운 안건 내용을 입력하세요: ")
                    if not new_topic:
                        print("⚠️ 수정할 내용이 비어 있어 취소되었습니다.")
                        continue
                    old_topic = target_item["topic"]
                    all_items[target_real_idx]["topic"] = new_topic
                    AGENDA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
                    print(f"\n✅ 안건 수정 완료:\n  변경 전: {old_topic}\n  변경 후: {new_topic}")

                elif act_choice == "2":
                    confirm = prompt_or_back(
                        f"정말로 '{target_item['topic']}' 안건을 삭제할까요? (y/N): ", default="n"
                    ).lower()
                    if confirm != "y":
                        print("\n↩️ 삭제를 취소했습니다.")
                        continue
                    removed = all_items.pop(target_real_idx)
                    AGENDA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
                    print(f"\n🗑️ 안건 삭제 완료: '{removed['topic']}'")
                else:
                    print("⚠️ 1 또는 2를 입력해 주세요.")
                    continue

                sync_yn = prompt_or_back("\n변경된 안건표를 구글 캘린더에도 즉시 반영할까요? (Y/n, 기본 Y): ", default="y").lower()
                if sync_yn != "n":
                    print("\n⏳ 구글 캘린더 회의 일정에 최신 안건표를 반영 중입니다...\n")
                    print(mode_sync_agendas_to_calendar())

            elif choice == "12":
                print("\n[12. 작성된 회의록 아카이브 조회 및 검색] (취소: 0 또는 q)")
                entries = load_minutes_entries()
                if not entries:
                    print("\nℹ️ 기록된 회의록 항목이 없습니다.")
                    continue

                kw = prompt_or_back("검색할 키워드 또는 날짜 입력 (전체 최신 5건 보기는 엔터): ", default="")
                matched = [e for e in entries if not kw or kw.lower() in e["body"].lower()]

                if not matched:
                    print(f"\n⚠️ '{kw}'와 일치하는 회의록이 없습니다.")
                    continue

                print(f"\n📖 조회된 회의록: 총 {len(matched)}건 (최신순 최대 5건 표시)\n" + "=" * 68)
                for entry in matched[:5]:
                    print(entry["body"])
                    print("=" * 68)

            elif choice == "13":
                print("\n[13. 주간 종합 보고서 생성 및 이메일·텔레그램 발송] (취소: 0 또는 q)")
                days_in = prompt_or_back("취합할 최근 일수 (엔터 시 기본 7일): ", default="7")
                days_val = int(days_in) if days_in.isdigit() else 7
                g_choice = prompt_or_back("이메일 발송 대상 선택 (1: 임원진 / 2: 전직원, 엔터 시 기본 임원진): ", default="1")
                target = "전직원" if g_choice == "2" else "임원진"
                print(f"\n⏳ 최근 {days_val}일간 전략 리포트·회의록·Google Tasks를 취합해 발송 중입니다...\n")
                print(mode_weekly_summary_report(days=days_val, target_group=target))

            elif choice == "14":
                print("\n[14. 퇴근 전 브리핑 조회 및 텔레그램 발송]")
                print(mode_evening_briefing(send_telegram=True))

            elif choice == "15":
                print("\n[15. 주간회의·임원회의록 직접 추가 · 삭제] (취소: 0 또는 q)")
                act = prompt_or_back("작업 선택 (1: 새 회의록 직접 추가 / 2: 기존 회의록 삭제): ")
                if act == "1":
                    m_sel = prompt_or_back("회의 구분 (1: 전체직원회의(주간회의) / 2: 임원회의): ")
                    m_type = "임원회의" if m_sel == "2" else "전체직원회의"
                    today_def = datetime.date.today().isoformat()
                    m_date = prompt_or_back(f"회의 날짜 (엔터 시 {today_def}): ", default=today_def)
                    topics = prompt_or_back("논의 안건 (줄바꿈 대신 쉼표로 구분 입력): ").replace(",", "\n")
                    decisions = prompt_or_back("주요 의결 사항 및 후속 조치: ")
                    print(add_manual_minute_entry(m_type, m_date, topics, decisions, sync_drive=True))
                elif act == "2":
                    entries = load_minutes_entries()
                    if not entries:
                        print("⚠️ 등록된 회의록이 없습니다.")
                        continue
                    for idx, e in enumerate(entries, 1):
                        print(f"  {idx}. {e['header']}")
                    del_no = prompt_or_back(f"삭제할 번호 선택 (1~{len(entries)}): ")
                    if del_no.isdigit() and 1 <= int(del_no) <= len(entries):
                        removed = entries.pop(int(del_no) - 1)
                        print(f"🗑️ 삭제 완료: {removed['header']}")
                        print(save_minutes_entries(entries, sync_drive=True))
                    else:
                        print("⚠️ 잘못된 번호입니다.")
                else:
                    print("⚠️ 1 또는 2를 입력해 주세요.")

            else:
                print("⚠️ 1~15 사이의 번호를 입력해 주세요.")

        except BackToMenu:
            print("\n↩️ 현재 작업을 취소하고 맨 처음 메인 메뉴로 돌아갑니다.")
            continue


if __name__ == "__main__":
    _ensure_sample_contacts_excel()
    arg = sys.argv[1] if len(sys.argv) > 1 else ""

    if arg == "--auto":
        log_path = BASE_DIR / "auto_run.log"
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        res = mode_sync_gmail_and_optionally_notify(send_email=True)
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"\n=== [{now_str}] 주간 회의 자동화 실행 결과 ===\n{res}\n")
        print(res)

    elif arg == "--morning":
        log_path = BASE_DIR / "morning_briefing.log"
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        res = mode_morning_email_to_tasks(max_emails=5)
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"\n=== [{now_str}] 아침 9시 메일 정리 및 할 일 등록 결과 ===\n{res}\n")
        print(res)

    elif arg == "--strategy":
        log_path = BASE_DIR / "strategy_run.log"
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        res = mode_daily_strategy_report(custom_topic="", auto_register_agenda=True, target_group="임원진")
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"\n=== [{now_str}] 일일 전략 고도화 리포트 실행 결과 ===\n{res}\n")
        print(res)

    elif arg == "--weekly":
        log_path = BASE_DIR / "weekly_report.log"
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        res = mode_weekly_summary_report(days=7, target_group="임원진")
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"\n=== [{now_str}] 주간 종합 보고서 자동 실행 결과 ===\n{res}\n")
        print(res)

    elif arg == "--evening":
        log_path = BASE_DIR / "evening_briefing.log"
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        res = mode_evening_briefing(send_telegram=True)
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"\n=== [{now_str}] 저녁 6시 퇴근 전 브리핑 실행 결과 ===\n{res}\n")
        print(res)

    else:
        main_menu()