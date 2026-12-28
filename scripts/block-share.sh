#!/bin/bash
# PreToolUse 훅.  MODE=observe: 기록만 한다.  MODE=block: 거부한다.
# 대상: (1) 전사 공유 명령 share_dashboard  (2) 데이터 엑셀을 git 에 올리는 명령
MODE="block"
INPUT=$(cat)
# jq 가 없거나 입력을 읽지 못하면 입력 전체를 검사한다 (통과시키지 않고 더 넓게 막는 쪽)
if CMD=$(printf '%s' "$INPUT" | jq -r '.tool_input.command // ""' 2>/dev/null); then
  WHO=$(printf '%s' "$INPUT" | jq -r '.agent_type // "main"')
  SHOWN="$CMD"
else
  CMD="$INPUT"; WHO="unknown"; SHOWN="(jq 없음: 명령 원문 생략)"
fi
DIR="${CLAUDE_PROJECT_DIR:-.}"; LOG="$DIR/week3/runs/hook.log"; mkdir -p "$DIR/week3/runs"
REASON=""
if echo "$CMD" | grep -q "share_dashboard"; then REASON="공유는 사람이 메인 대화에서 직접 승인해야 합니다."; fi
if echo "$CMD" | grep -Eq "git (add|commit)" && echo "$CMD" | grep -q "\.xlsx"; then REASON="데이터 엑셀(.xlsx)은 저장소에 올리지 않습니다."; fi
if [ -n "$REASON" ]; then
  if [ "$MODE" = "block" ]; then
    echo "$(date -u +%FT%TZ) DENY $WHO $SHOWN" >> "$LOG"
    # REASON 은 위의 고정 문장뿐이라 따옴표 처리 없이 JSON 으로 쓸 수 있다
    printf '{"hookSpecificOutput":{"hookEventName":"PreToolUse","permissionDecision":"deny","permissionDecisionReason":"%s"}}\n' "$REASON"
  else
    echo "$(date -u +%FT%TZ) SEEN $WHO $SHOWN" >> "$LOG"
  fi
fi
