# ==============================================================================
# AI 수석 비서 에이전트 - Windows 작업 스케줄러 일괄 등록 스크립트
# ==============================================================================

$ProjectDir = "C:\my_crewai"
$PythonExe  = "$ProjectDir\.venv\Scripts\python.exe"
$ScriptPath = "$ProjectDir\secretary_crew.py"

# 1. 가상환경 Python 존재 여부 확인
if (-not (Test-Path $PythonExe)) {
    Write-Error "가상환경 Python을 찾을 수 없습니다: $PythonExe"
    exit 1
}

# 2. 공통 실행 설정 (배터리 모드 허용 + 예약 시각 놓쳤을 때 부팅/절전 해제 후 즉시 실행)
$Settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Hours 1)

# ------------------------------------------------------------------------------
# 작업 1: 매일 오전 9시 - 개인 메일 요약 및 Google Tasks 오늘 할 일 등록 (--morning)
# ------------------------------------------------------------------------------
$ActionMorning = New-ScheduledTaskAction `
    -Execute $PythonExe `
    -Argument "`"$ScriptPath`" --morning" `
    -WorkingDirectory $ProjectDir

$TriggerMorning = New-ScheduledTaskTrigger -Daily -At "09:00"

Register-ScheduledTask `
    -TaskName "AI_Secretary_Morning_Tasks" `
    -Description "매일 오전 9시 수신 메일 요약 및 Google Tasks 오늘 할 일 자동 등록" `
    -Action $ActionMorning `
    -Trigger $TriggerMorning `
    -Settings $Settings `
    -Force | Out-Null

# ------------------------------------------------------------------------------
# 작업 2: 매일 오전 8시 30분 - 컴비네이션&유니온 전략 리포트 생성·백업·발송 (--strategy)
# ------------------------------------------------------------------------------
$ActionStrategy = New-ScheduledTaskAction `
    -Execute $PythonExe `
    -Argument "`"$ScriptPath`" --strategy" `
    -WorkingDirectory $ProjectDir

$TriggerStrategy = New-ScheduledTaskTrigger -Daily -At "08:30"

Register-ScheduledTask `
    -TaskName "AI_Secretary_Daily_Strategy" `
    -Description "매일 오전 8시 30분 컴비네이션&유니온 전략 고도화 리포트 생성 및 Drive 백업·발송" `
    -Action $ActionStrategy `
    -Trigger $TriggerStrategy `
    -Settings $Settings `
    -Force | Out-Null

# ------------------------------------------------------------------------------
# 작업 3: 매주 월요일 오전 8시 - 주간 회의 안건 수집·캘린더 반영·공지 발송 (--auto)
# ------------------------------------------------------------------------------
$ActionWeekly = New-ScheduledTaskAction `
    -Execute $PythonExe `
    -Argument "`"$ScriptPath`" --auto" `
    -WorkingDirectory $ProjectDir

$TriggerWeekly = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At "08:00"

Register-ScheduledTask `
    -TaskName "AI_Secretary_Weekly_Meeting" `
    -Description "매주 월요일 오전 8시 Gmail [안건] 수집, 캘린더 업데이트 및 임원진 공지 메일 발송" `
    -Action $ActionWeekly `
    -Trigger $TriggerWeekly `
    -Settings $Settings `
    -Force | Out-Null

# 3. 등록 결과 확인 출력
Write-Host "`n✅ AI 수석 비서 작업 스케줄러 3건 등록이 완료되었습니다!" -ForegroundColor Green
Get-ScheduledTask -TaskName "AI_Secretary_*" | Get-ScheduledTaskInfo | Format-Table TaskName, NextRunTime, LastTaskResult -AutoSize