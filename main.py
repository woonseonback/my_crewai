from dotenv import load_dotenv
from crewai import Agent, Task, Crew, Process, LLM
from crewai_tools import SerperDevTool

# 1. .env 파일에서 GEMINI_API_KEY, SERPER_API_KEY 로드
load_dotenv("gemini.env")

# 2. Gemini 모델 및 구글 웹 검색 도구 초기화
gemini_llm = LLM(
    model="gemini/gemini-3.5-flash-lite",
    temperature=0.4  # 사실 기반 리서치 및 정리를 위해 낮게 설정
)
search_tool = SerperDevTool(n_results=5)  # 검색당 상위 5개 결과 수집

# 3. 에이전트 정의 (1번: 리서처, 2번: 보고서 작성가)
researcher = Agent(
    role="시장 및 정책 리서치 전문가",
    goal="{topic}에 대한 최신 동향, 핵심 수치, 주요 사례를 웹 검색으로 정확히 수집한다.",
    backstory=(
        "당신은 데이터와 팩트 중심으로 시장을 분석하는 수석 리서처입니다. "
        "추측을 배제하고 검색으로 확인된 최신 근거와 출처만을 정리해 보고서 작성가에게 넘깁니다."
    ),
    tools=[search_tool],  # 리서처에게만 구글 검색 도구 부여
    llm=gemini_llm,
    max_rpm=10,          # 무료 API 분당 요청 한도 초과 방지
    verbose=True
)

writer = Agent(
    role="경영진 보고서 전문 에디터",
    goal="리서처가 수집한 자료를 바탕으로 의사결정에 바로 활용할 수 있는 체계적인 보고서를 작성한다.",
    backstory=(
        "당신은 복잡한 시장 조사 자료를 핵심 요약, 주요 변화, 시사점 구조로 "
        "명쾌하게 재구성하는 비즈니스 보고서 전문가입니다."
    ),
    llm=gemini_llm,
    max_rpm=10,
    verbose=True
)

# 4. 태스크 정의 (순차 협업: research_task -> report_task)
research_task = Task(
    description=(
        "주제: '{topic}'\n"
        "구글 웹 검색을 활용해 2026년 기준 최신 동향, 주요 기업/기관 움직임, 핵심 수치를 조사하세요."
    ),
    expected_output="핵심 팩트 5가지 이상, 관련 수치, 참고 출처(URL 또는 기관명)가 포함된 구조화된 리서치 노트",
    agent=researcher
)

report_task = Task(
    description=(
        "리서치 에이전트가 조사한 내용을 바탕으로 경영진 보고용 마크다운 브리핑 문서를 작성하세요.\n"
        "구성: 1) 한 줄 핵심 요약 2) 주요 현황 및 데이터 3) 실무적 시사점 및 대응 방향"
    ),
    expected_output="마크다운 형식의 완성된 한국어 시장 동향 보고서",
    agent=writer,
    context=[research_task],   # 앞선 리서치 결과를 입력 데이터로 자동 전달받음
    output_file="report.md"    # 실행 완료 후 프로젝트 폴더에 report.md 파일로 자동 저장
)

# 5. 크루(Crew) 구성 및 실행
crew = Crew(
    agents=[researcher, writer],
    tasks=[research_task, report_task],
    process=Process.sequential,  # 리서치 완료 후 보고서 작성 순으로 순차 실행
    verbose=True
)

# 원하는 주제를 넣어 실행
result = crew.kickoff(inputs={
    "topic": "국내 PG 및 선불전자지급수단 시장의 최신 규제 및 AI 결제 도입 동향"
})

print("\n================ 최종 생성된 보고서 ================")
print(result)