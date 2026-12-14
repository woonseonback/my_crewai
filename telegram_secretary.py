import os
import re
import sys
import json
import time
import shutil
import socket
import logging
import datetime
import tempfile
import threading
from pathlib import Path
from dotenv import load_dotenv
import telebot
from google import genai
from google.genai import types

# 기존 secretary_crew.py의 핵심 기능 및 서비스 임포트
from secretary_crew import (
    BASE_DIR,
    REPORT_DIR,
    MINUTES_DOCX_FILE,
    get_tasks_service,
    create_google_task,
    mode_briefing_only,
    mode_add_personal_event,
    mode_add_agenda,
    mode_daily_strategy_report,
)

load_dotenv(BASE_DIR / ".env", override=True)

# 백그라운드(pythonw.exe) 실행 시에도 오류 및 작동 내역을 확인할 수 있도록 파일 로그 기록
LOG_FILE = BASE_DIR / "telegram_bot.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
logger = logging.getLogger("TelegramSecretary")

BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
ALLOWED_CHAT_ID = os.getenv("TELEGRAM_ALLOWED_CHAT_ID", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()

if not BOT_TOKEN or not ALLOWED_CHAT_ID:
    raise ValueError(".env 파일에 TELEGRAM_BOT_TOKEN과 TELEGRAM_ALLOWED_CHAT_ID를 먼저 설정하세요.")

bot = telebot.TeleBot(BOT_TOKEN)
genai_client = genai.Client(api_key=GEMINI_API_KEY)

# PC 카카오톡 대화 내보내기 감시 폴더 설정
KAKAO_INBOX_DIR = BASE_DIR / "kakao_inbox"
KAKAO_PROCESSED_DIR = KAKAO_INBOX_DIR / "processed"
KAKAO_INBOX_DIR.mkdir(exist_ok=True)
KAKAO_PROCESSED_DIR.mkdir(exist_ok=True)

# 대화방별 마지막 조회된 Google Tasks ID 매핑 (번호로 완료 처리용)
LAST_TASK_MAP: dict[int, list[dict]] = {}

# 단일 인스턴스 잠금용 로컬 포트 (Windows에서 프로세스 종료 시 OS가 즉시 회수)
INSTANCE_LOCK_PORT = 47891
_lock_socket = None


def acquire_single_instance_lock(port: int = INSTANCE_LOCK_PORT) -> bool:
    """
    로컬 루프백 포트를 점유하여 텔레그램 봇이 동시에 2개 이상 실행되는 것(409 Conflict)을 원천 차단합니다.
    """
    global _lock_socket
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        sock.bind(("127.0.0.1", port))
        sock.listen(1)
        _lock_socket = sock
        return True
    except OSError:
        sock.close()
        return False


def is_authorized(message) -> bool:
    """허용된 대표이사 본인 텔레그램 계정인지 검증"""
    return str(message.chat.id) == ALLOWED_CHAT_ID


def transcribe_voice_with_gemini(ogg_path: str) -> str:
    """텔레그램 음성 메시지(.ogg)를 Gemini에 전달해 한국어 텍스트로 정확히 변환"""
    with open(ogg_path, "rb") as f:
        audio_bytes = f.read()

    response = genai_client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=[
            types.Part.from_bytes(data=audio_bytes, mime_type="audio/ogg"),
            "이 음성 메시지의 한국어 발화 내용을 오타 없이 정확한 한 문장의 텍스트로만 받아적어 주세요. 부연 설명은 쓰지 마세요.",
        ],
    )
    return response.text.strip()


# =========================================================
# 카카오톡 대화 분석 -> 실행 항목 추출 및 Google Tasks 등록 엔진
# =========================================================
def extract_and_register_kakao_tasks(raw_chat: str, source_label: str = "카카오톡 공유 메시지") -> list[str]:
    """
    카카오톡 대화 내역을 Gemini로 분석해 대표이사(수신자)가 처리·회신·확인해야 할
    실행 항목(Action Item)만 골라 Google Tasks에 자동 등록합니다.
    """
    today_str = datetime.date.today().isoformat()
    # 긴 내보내기 파일의 경우 가장 최근 대화(뒷부분 최대 4,500자) 위주로 분석
    trimmed_chat = raw_chat[-4500:] if len(raw_chat) > 4500 else raw_chat

    prompt = (
        f"오늘 날짜는 {today_str}입니다.\n"
        "다음 카카오톡 대화 내용을 분석하여, 대표이사(수신자) 입장에서 반드시 처리·회신·검토·참석해야 할 "
        "구체적인 실행 항목(Action Item)만 추출하세요.\n\n"
        "[추출 규칙]\n"
        "1. 단순 인사, 안부, 감사 표현, 잡담은 제외하세요.\n"
        "2. 일정 조율, 자료 요청, 결재/승인, 계약 검토, 전화/메일 회신 등 실제 행동이 필요한 건만 포함하세요.\n"
        "3. 처리할 실행 항목이 하나도 없으면 반드시 빈 배열 [] 만 출력하세요.\n"
        "4. 반드시 아래 JSON 배열 형식으로만 응답하고 마크다운 코드블록 외의 부연 설명은 쓰지 마세요.\n"
        '[{"title": "핵심 할 일 제목 (간결하게)", "notes": "발신자 및 요청 배경 요약", "due_date": "YYYY-MM-DD"}]\n\n'
        f"[카카오톡 대화 원문]\n{trimmed_chat}"
    )

    resp = genai_client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
    )
    cleaned_json = re.sub(r"```json|```", "", resp.text).strip()

    try:
        tasks_to_add = json.loads(cleaned_json)
    except json.JSONDecodeError:
        logger.warning(f"카카오톡 분석 JSON 파싱 실패, 원문 응답: {cleaned_json}")
        return []

    if not isinstance(tasks_to_add, list) or not tasks_to_add:
        return []

    registered_results = []
    for item in tasks_to_add:
        title = str(item.get("title", "카톡 요청 확인")).strip()
        notes = f"[{source_label}] {str(item.get('notes', '')).strip()}"
        due_date = str(item.get("due_date", today_str)).strip()
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", due_date):
            due_date = today_str

        res = create_google_task.func(
            title=title,
            notes=notes,
            due_date_str=due_date,
        )
        registered_results.append(res)

    return registered_results


def watch_kakao_inbox_folder():
    """
    백그라운드 스레드: C:\my_crewai\kakao_inbox 폴더에 PC 카카오톡 대화 내보내기(.txt/.csv) 파일이
    저장되면 자동으로 읽어 처리할 일만 Google Tasks에 등록하고 텔레그램으로 결과 알림을 보냅니다.
    """
    logger.info(f"PC 카카오톡 내보내기 폴더 자동 감시 시작: {KAKAO_INBOX_DIR}")
    while True:
        try:
            for file_path in sorted(KAKAO_INBOX_DIR.iterdir()):
                if not file_path.is_file():
                    continue
                if file_path.suffix.lower() not in (".txt", ".csv"):
                    continue

                # 파일 쓰기가 완전히 끝날 때까지 1초 대기
                time.sleep(1)
                logger.info(f"새 카카오톡 내보내기 파일 감지: {file_path.name}")

                try:
                    content = file_path.read_text(encoding="utf-8")
                except UnicodeDecodeError:
                    content = file_path.read_text(encoding="cp949", errors="ignore")

                registered = extract_and_register_kakao_tasks(
                    content,
                    source_label=f"PC카톡 파일({file_path.name})",
                )

                # 처리 완료된 파일은 processed 폴더로 이동 (중복 처리 방지)
                dest_path = KAKAO_PROCESSED_DIR / f"{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_{file_path.name}"
                shutil.move(str(file_path), str(dest_path))

                if registered:
                    msg = (
                        f"📥 *[PC 카카오톡 내보내기 자동 분석 완료]*\n"
                        f"- 파일명: `{file_path.name}`\n"
                        f"- Google Tasks 자동 등록 ({len(registered)}건):\n"
                        + "\n".join(registered)
                    )
                else:
                    msg = (
                        f"📥 *[PC 카카오톡 내보내기 분석 완료]*\n"
                        f"- 파일명: `{file_path.name}`\n"
                        f"- 결과: 별도로 처리할 실행 항목(Task)이 없는 일반 대화입니다."
                    )

                bot.send_message(int(ALLOWED_CHAT_ID), msg, parse_mode="Markdown")

        except Exception as e:
            logger.error(f"kakao_inbox 폴더 감시 중 오류: {e}")

        time.sleep(5)


# =========================================================
# Google Tasks 조회 / 완료 헬퍼
# =========================================================
def fetch_pending_google_tasks(chat_id: int) -> str:
    service = get_tasks_service()
    results = (
        service.tasks()
        .list(tasklist="@default", showCompleted=False, maxResults=20)
        .execute()
    )
    items = results.get("items", [])

    if not items:
        LAST_TASK_MAP[chat_id] = []
        return "✅ 현재 Google Tasks에 남아있는 미완료 할 일이 없습니다."

    LAST_TASK_MAP[chat_id] = items
    lines = ["📝 *[Google Tasks 미완료 할 일 목록]*\n"]
    for idx, item in enumerate(items, 1):
        title = item.get("title", "(제목없음)")
        due_raw = item.get("due", "")
        due_str = f" (마감: {due_raw[:10]})" if due_raw else ""
        lines.append(f"{idx}. {title}{due_str}")

    lines.append("\n💡 완료 처리하려면 `완료 1` 처럼 번호를 입력하세요.")
    return "\n".join(lines)


def complete_google_task_by_index(chat_id: int, display_idx: int) -> str:
    tasks_list = LAST_TASK_MAP.get(chat_id)
    if not tasks_list:
        fetch_pending_google_tasks(chat_id)
        tasks_list = LAST_TASK_MAP.get(chat_id, [])

    if not tasks_list:
        return "완료 처리할 미완료 할 일이 없습니다."

    if display_idx < 1 or display_idx > len(tasks_list):
        return f"⚠️ 1번부터 {len(tasks_list)}번 사이의 번호를 입력해 주세요."

    target = tasks_list[display_idx - 1]
    service = get_tasks_service()
    service.tasks().patch(
        tasklist="@default",
        task=target["id"],
        body={"status": "completed"},
    ).execute()

    return f"☑️ 할 일 완료 처리되었습니다:\n- *{target.get('title', '')}*"


# =========================================================
# 최신 Word(.docx) 리포트 / 회의록 텔레그램 직접 첨부 전송 헬퍼
# =========================================================
def get_latest_strategy_docx() -> Path | None:
    docx_files = sorted(
        REPORT_DIR.glob("*.docx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return docx_files[0] if docx_files else None


def send_docx_to_telegram(chat_id: int, file_path: Path, caption: str = ""):
    if not file_path or not file_path.exists():
        bot.send_message(chat_id, "⚠️ 전송할 Word(.docx) 파일을 찾을 수 없습니다.")
        return

    with file_path.open("rb") as doc_file:
        bot.send_document(
            chat_id,
            doc_file,
            caption=caption or f"📄 {file_path.name}",
            visible_file_name=file_path.name,
        )


# =========================================================
# 명령 라우팅 처리
# =========================================================
def route_command_text(chat_id: int, text: str):
    clean_text = text.strip()
    logger.info(f"명령 수신 ({len(clean_text)}자): {clean_text[:80]}")

    if clean_text in ("/start", "/help", "도움말", "메뉴"):
        help_msg = (
            "🤖 *AI 수석 비서 원격 제어 명령어*\n\n"
            "1️⃣ *브리핑*: 주간·월간 일정 및 대기 안건 조회\n"
            "2️⃣ *할일* / *완료 1*: Google Tasks 오늘 할 일 조회 및 번호로 완료 처리\n"
            "3️⃣ *카톡 [대화내용]* (또는 긴 카톡 대화 그대로 공유·붙여넣기): 처리해야 할 일만 추출해 *Google Tasks 자동 등록*\n"
            "4️⃣ *일정 [내용]*: 자연어 개인일정 캘린더 등록\n"
            "5️⃣ *안건 [내용]*: 차기 임원회의 안건 상정\n"
            "6️⃣ *리포트*: 전략 고도화 리포트 신규 생성 -> Drive 백업 -> 메일 발송 + *대화방으로 .docx 파일 전송*\n"
            "7️⃣ *최근리포트* / *회의록*: 저장된 최신 전략 리포트 또는 누적 회의록 `.docx` 파일 즉시 받기\n\n"
            "📂 *PC 카톡 자동 감시*: `C:\\my_crewai\\kakao_inbox` 폴더에 대화 내보내기(.txt) 저장 시 자동 분석·알림\n"
            "🎙️ *음성 메시지*: 마이크 버튼으로 위 내용을 말씀하셔도 동일하게 실행됩니다."
        )
        bot.send_message(chat_id, help_msg, parse_mode="Markdown")
        return

    try:
        # 1. Google Tasks 할 일 조회
        if clean_text in ("할일", "할 일", "할일조회", "오늘할일", "오늘 할 일"):
            msg = fetch_pending_google_tasks(chat_id)
            bot.send_message(chat_id, msg, parse_mode="Markdown")

        # 2. Google Tasks 할 일 완료 처리 (예: "완료 1", "할일완료 2")
        elif re.match(r"^(할일\s*)?완료\s*\d+$", clean_text):
            num_match = re.search(r"\d+", clean_text)
            idx = int(num_match.group())
            res_msg = complete_google_task_by_index(chat_id, idx)
            bot.send_message(chat_id, res_msg, parse_mode="Markdown")

        # 3. 주간·월간 일정 브리핑
        elif clean_text.startswith(("브리핑", "일정조회", "일정 확인")):
            bot.send_message(chat_id, "⏳ 주간·월간 일정 및 대기 안건 브리핑을 조회 중입니다...")
            result = mode_briefing_only()
            bot.send_message(chat_id, f"📋 *[일정 및 안건 브리핑]*\n\n{result}", parse_mode="Markdown")

        # 4. 임원회의 안건 상정
        elif clean_text.startswith(("안건 ", "안건:")):
            topic = clean_text[3:].strip()
            bot.send_message(chat_id, f"⏳ 임원회의 안건 상정 및 캘린더 반영 중...\n- 안건: {topic}")
            result = mode_add_agenda("임원회의", topic)
            bot.send_message(chat_id, f"✅ *[안건 상정 완료]*\n\n{result}", parse_mode="Markdown")

        # 5. 이미 생성된 최신 전략 리포트 .docx 즉시 전송
        elif clean_text in ("최근리포트", "최근 리포트", "리포트파일", "보고서파일"):
            latest_doc = get_latest_strategy_docx()
            if latest_doc:
                send_docx_to_telegram(
                    chat_id,
                    latest_doc,
                    caption=f"📊 최신 전략 고도화 리포트: {latest_doc.name}",
                )
            else:
                bot.send_message(chat_id, "⚠️ 아직 생성된 전략 리포트(.docx)가 없습니다. `리포트`를 입력해 새로 생성해 보세요.")

        # 6. 누적 회의록 .docx 즉시 전송
        elif clean_text in ("회의록", "회의록파일"):
            if MINUTES_DOCX_FILE.exists():
                send_docx_to_telegram(
                    chat_id,
                    MINUTES_DOCX_FILE,
                    caption="📑 정기 회의록 누적 아카이브 (.docx)",
                )
            else:
                bot.send_message(chat_id, "⚠️ 아직 생성된 회의록 파일(meeting_minutes.docx)이 없습니다.")

        # 7. 전략 리포트 신규 생성 후 텔레그램 대화방으로 .docx 파일 직접 첨부 전송
        elif clean_text.startswith(("리포트", "전략리포트", "전략 리포트")):
            bot.send_message(
                chat_id,
                "⏳ 컴비네이션&유니온 전략 고도화 리포트(.docx) 생성 및 Drive 백업·발송 중입니다 (약 1분 소요)...",
            )
            result = mode_daily_strategy_report(
                custom_topic="",
                auto_register_agenda=True,
                target_group="임원진",
            )
            bot.send_message(chat_id, f"📊 *[전략 리포트 실행 완료]*\n\n{result}", parse_mode="Markdown")

            latest_doc = get_latest_strategy_docx()
            if latest_doc:
                send_docx_to_telegram(
                    chat_id,
                    latest_doc,
                    caption=f"📎 방금 생성된 전략 보고서 파일입니다: {latest_doc.name}",
                )

        # 8. 카카오톡 대화 분석 -> 처리할 일만 추출해 Google Tasks 자동 등록
        # ('카톡' 접두어가 있거나, 여러 줄/60자 이상의 대화 내용을 공유·붙여넣기 한 경우 자동 작동)
        elif (
            clean_text.startswith(("카톡", "대화분석", "할일추출"))
            or ("\n" in clean_text and not clean_text.startswith(("일정 ", "일정:")))
            or (len(clean_text) >= 60 and not clean_text.startswith(("일정 ", "일정:")))
        ):
            raw_chat = re.sub(r"^(카톡|대화분석|할일추출)[:\s]*", "", clean_text).strip()
            bot.send_message(chat_id, "⏳ 대화 내용을 분석해 꼭 처리해야 할 일(Google Tasks)을 추출 중입니다...")
            registered = extract_and_register_kakao_tasks(raw_chat, source_label="텔레그램 전달 대화")
            if not registered:
                bot.send_message(chat_id, "ℹ️ 분석 결과 별도로 처리해야 할 실행 항목(Task)이 없는 일반 대화입니다.")
            else:
                bot.send_message(
                    chat_id,
                    f"✅ *[대화 분석 -> Google Tasks {len(registered)}건 등록 완료]*\n\n" + "\n".join(registered),
                    parse_mode="Markdown",
                )

        # 9. 자연어 개인일정 등록
        else:
            event_desc = clean_text[3:].strip() if clean_text.startswith(("일정 ", "일정:")) else clean_text
            bot.send_message(chat_id, f"⏳ 구글 캘린더 개인일정 등록 중...\n- 요청: {event_desc}")
            result = mode_add_personal_event(event_desc)
            bot.send_message(chat_id, f"📅 *[개인일정 처리 결과]*\n\n{result}", parse_mode="Markdown")

    except Exception as e:
        logger.exception("명령 처리 중 오류 발생")
        bot.send_message(chat_id, f"❌ 작업 실행 중 오류가 발생했습니다:\n`{e}`", parse_mode="Markdown")


@bot.message_handler(content_types=["text"])
def handle_text_message(message):
    if not is_authorized(message):
        return
    route_command_text(message.chat.id, message.text)


@bot.message_handler(content_types=["voice"])
def handle_voice_message(message):
    if not is_authorized(message):
        return

    bot.send_message(message.chat.id, "🎙️ 음성 메시지를 텍스트로 변환 중입니다...")
    file_info = bot.get_file(message.voice.file_id)
    downloaded_bytes = bot.download_file(file_info.file_path)

    with tempfile.NamedTemporaryFile(delete=False, suffix=".ogg") as tmp:
        tmp.write(downloaded_bytes)
        tmp_path = tmp.name

    try:
        transcribed_text = transcribe_voice_with_gemini(tmp_path)
        bot.send_message(message.chat.id, f"📝 인식된 지시: \"{transcribed_text}\"")
        route_command_text(message.chat.id, transcribed_text)
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


# =========================================================
# 네트워크 끊김 및 409 충돌 자동 정리 무한 루프 진입점
# =========================================================
def run_polling_forever():
    retry_delay = 5
    while True:
        try:
            bot.remove_webhook()
            logger.info("텔레그램 원격 AI 수석 비서 폴링 연결을 시작합니다.")
            bot.polling(
                none_stop=False,
                interval=1,
                timeout=30,
                long_polling_timeout=30,
                allowed_updates=["message"],
            )
        except KeyboardInterrupt:
            logger.info("사용자에 의해 텔레그램 봇이 정상 종료되었습니다.")
            break
        except Exception as e:
            bot.stop_polling()
            err_str = str(e)
            if "409" in err_str:
                logger.warning(
                    "409 충돌 감지: 다른 위치에서 봇이 실행 중이거나 이전 세션이 남아있습니다. "
                    "15초 대기 후 재연결을 시도합니다..."
                )
                time.sleep(15)
            else:
                logger.warning(f"네트워크/API 일시 끊김 감지 ({e}) -> {retry_delay}초 후 자동 재연결합니다...")
                time.sleep(retry_delay)
                retry_delay = min(retry_delay * 2, 60)
        else:
            retry_delay = 5


if __name__ == "__main__":
    if not acquire_single_instance_lock():
        msg = f"⚠️ 이미 telegram_secretary.py가 백그라운드에서 실행 중입니다 (포트 {INSTANCE_LOCK_PORT} 점유됨). 중복 실행을 종료합니다."
        print(msg)
        logger.warning(msg)
        sys.exit(0)

    # PC 카카오톡 내보내기 폴더 감시 스레드 시작 (데몬 스레드로 메인 종료 시 함께 종료)
    watcher_thread = threading.Thread(target=watch_kakao_inbox_folder, daemon=True)
    watcher_thread.start()

    print("🤖 텔레그램 원격 AI 수석 비서 + 카카오톡 자동 분석 봇이 가동되었습니다.")
    run_polling_forever()