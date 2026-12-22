# hr-plugin

HR 담당자가 월간 인사 데이터로 퇴직 위험을 분류하고(`/hr-risk`), 그 결과를 브라우저 대시보드로 보는(`/make-dashboard`) 플러그인입니다. 모든 데이터는 합성 연습용입니다.

| 스킬 | 언제 쓰나 |
|---|---|
| `/hr-risk` | 매월 초 인사 데이터 엑셀을 넣어 직원·조직을 상/중/하로 나누고 3줄 요약과 근거를 받을 때 |
| `/make-dashboard` | hr-risk 결과 엑셀(`퇴직위험_결과_YYYYMM.xlsx`)과 같은 달 원본으로 내부용·공유용 대시보드(HTML)를 만들 때 |

설치:

```
/plugin marketplace add ./ && /plugin install hr-plugin@hr-team
```
