---
name: edu-report
description: >
  This skill should be used when the user invokes "/edu-report", or asks to run the
  강의평가 결과 처리 파이프라인, process a new 강의평가 로우데이터 file, generate an
  엑셀집계/NPS요약/결과보고서/이메일초안 for a training course evaluation, or check for
  new 로우데이터 in the 강의평가결과 folders. Trigger phrases include "강의평가 결과
  처리해줘", "신규 로우데이터 확인해줘", "결과보고서 만들어줘", "NPS 요약 만들어줘",
  "이메일 초안 작성해줘", "/edu-report".
metadata:
  version: "0.2.0"
---

# 강의평가 결과보고 파이프라인

로우데이터 1건을 감지해 엑셀집계 → NPS요약 → 결과보고서(docx/pdf, 승인) →
전사 이메일 초안(Gmail 임시보관함 저장, 승인) 까지 순서대로 진행한다. 1~3단계는
자동 진행하고, 4~5단계는 각각 별도 승인 관문을 둔다.

## 0단계. 폴더 연결 확인

`references/folder-and-naming.md`를 따른다. 연결된 폴더가 없으면
`request_cowork_directory`로 파이프라인 루트 폴더 연결을 요청한다. 연결되면 5개
고정 하위 폴더가 있는지 확인하고 없으면 생성한다. 이 플러그인은 연결된 폴더
바깥의 경로는 절대 읽거나 쓰지 않는다.

## 1단계. 수강평 확인

1. `1.강의평가결과(로우데이터)/`에서 파일명 규칙(`로우데이터_회사명_과정명_YYMMDD.xlsx`)에
   맞는 파일 중 YYMMDD가 가장 최근인 신규 파일을 찾는다. 이미 2~5단계 산출물이
   전부 존재하는 차수는 "이미 처리됨"으로 보고 건너뛴다. 처리할 신규 파일이 없으면
   **2단계로 진행하지 말고** 사용자에게 그대로 알린다.
2. 같은 폴더에서 같은 회사명·과정명·YYMMDD를 가진 `과정정보_...xlsx` 파일을 찾는다.
   없으면 **진행하지 말고** 사용자에게 물어본다.
3. 로우데이터 파일명에서 회사명·과정명·교육일자(YYMMDD)를 추출하고, 과정정보
   파일에서 장소·강사·참석인원·시작~종료시각·총교육시간·수강대상을 읽는다. 이
   값들을 이후 2~5단계 모든 산출물의 파일명·본문에 그대로 재사용한다.
   `references/folder-and-naming.md`의 자동 기재 규칙(수강대상/보고서 날짜 빈 값
   처리)을 적용한다.
4. `scripts/extract_raw.py`의 `extract_records(로우데이터_경로)`로 응답자 전원을
   `(ID, 추천점수, 업무활용계획, 개선점, 좋았던점, 희망주제)` 튜플 리스트로
   추출한다. **이 리스트가 2~3단계 전체의 유일한 데이터 출처다 — 이후 어떤
   단계에서도 점수나 응답 텍스트를 사람이 다시 읽고 손으로 타이핑하지 않는다.**
   `len(records)`를 "응답 건수"로 기록해 둔다 — 3단계 검증 보고에 필요하다.

## 2단계. 엑셀 집계

`scripts/fill_excel_aggregate.py`의 `fill_excel_aggregate()`를 사용한다 (셀을
대화식으로 하나씩 고치지 말 것 — 반드시 스크립트로 처리). 절차:

1. **점수·정성 응답을 손으로 옮겨 적지 않는다.** 1단계에서 만든 `records`를
   `scripts/extract_raw.py`의 `score_counts_from_records(records)` /
   `qualitative_from_records(records)`에 그대로 넘겨 `score_counts`/`qualitative`
   인자를 만든다 (정렬은 스크립트 내부에서 문장 길이 내림차순으로 자동 처리).
2. `fill_excel_aggregate(template_path=".../assets/엑셀집계_회사명_과정명_YYMMDD.xlsx", output_path="<루트>/2.강의평가결과(엑셀집계)/엑셀집계_<회사명>_<과정명>_<YYMMDD>.xlsx", header=..., score_counts=..., qualitative=...)`
   를 실행한다.
3. `references/cell-map.md`를 참고해 수식 셀이 손상되지 않았는지 최종 확인한다
   (스크립트가 `assert_not_formula`로 이미 방어하지만, 파일을 열어 E13/G13/I13/T13/E8이
   여전히 `=`로 시작하는지 눈으로도 한 번 확인).
4. 저장 전 정렬이 실제로 맞는지 검증한다 — 각 정성 문항 섹션의 응답이 위에서
   아래로 문장 길이 내림차순인지 코드로 확인하고, 어긋나면 바로잡는다.

## 3단계. NPS 요약

`scripts/fill_nps_summary.py`의 `fill_nps_summary()`를 사용한다. 절차:

1. `respondents` 인자에는 1단계에서 만든 `records`를 그대로 전달한다 — 응답자
   데이터를 다시 타이핑하지 않는다.
2. Promoter(9~10점) 중 가장 대표성 있는 코멘트 1건을 `promoter_highlight`로,
   Detractor(1~6점, 없으면 `None`)의 대표 코멘트를 `detractor_highlight`로 고른다 —
   가장 구체적이고 서비스 개선에 참고가 될 만한 응답을 우선한다. 이 선택은
   `records`에서 해당 id/텍스트를 그대로 가리키기만 하고, 원문을 다시 옮겨 적을
   때도 `records`의 값을 복사해 쓴다.
3. `fill_nps_summary(template_path=".../assets/NPS요약_회사명_과정명_YYMMDD.xlsx", output_path="<루트>/3.NPS요약본/NPS요약_<회사명>_<과정명>_<YYMMDD>.xlsx", course_info=..., respondents=..., promoter_highlight=..., detractor_highlight=...)`
   를 실행한다. 응답 인원이 33명을 넘거나 미만이어도 스크립트가 COUNTIFS/AVERAGE
   참조 범위를 자동 보정한다 (`references/cell-map.md` 참고).
4. **검산 — 반드시 `scripts/extract_raw.py`의 `verify_against_raw()`를 사용한다.**
   저장된 엑셀집계/NPS요약 파일을 재계산 라운드트립(`soffice --headless
   --convert-to xlsx`) 후, `verify_against_raw(raw_path=로우데이터_경로,
   agg_path=재계산된_엑셀집계_경로, nps_path=재계산된_NPS요약_경로)`를 호출한다.
   이 함수는 **로우데이터 원본을 처음부터 다시 읽어** 산출물과 대조하므로,
   2~3단계 어딘가에서 값이 잘못 전달된 경우 반드시 잡아낸다 — 산출물끼리
   서로 비교하는 방식(같은 오류를 공유해 "일치"로 잘못 통과함)은 절대 쓰지
   않는다. `result["ok"]`가 `False`면 원인을 밝히고 수정한 뒤 다시 검산한다.
5. `references/verification-report-format.md`에 정의된 형식 그대로, `verify_against_raw`
   결과(`result["checks"]`)를 인용해 1~3단계 검증 결과를 채팅에 요약 보고한다.
   문제가 없으면 "1~3단계 검증 완료, 이상 없음"으로 끝맺는다. 원인을 특정할 수
   없거나 데이터 자체가 훼손된 것으로 의심되면 진행을 멈추고 알린다.

## 4단계. 결과보고서 작성 → 승인 대기

1. 2·3단계에서 저장한 파일을 읽어 수치를 가져온다. **모든 수치는 3단계 검산값
   그대로 사용하고 재계산하지 않는다.**
2. `scripts/make_charts.py`로 이번 차수 실제 데이터의 점수 분포 막대그래프와 NPS
   등급 도넛차트를 PNG로 새로 생성한다. 이전 차수 이미지나 임시 파일을 재사용하지
   않는다.
3. `assets/결과보고서_회사명_과정명_YYMMDD.docx`를 템플릿 구조 그대로 따라 docx
   스킬로 작성한다. 표 구조·문구는 템플릿을 그대로 쓰되 `[ ]`, `[과정명]` 같은
   플레이스홀더와 예시 숫자는 전부 실제 값으로 치환한다. "차트 자동 생성 영역"
   표는 위에서 만든 실제 차트 이미지로 교체한다. 5장 카테고리 표는
   `references/category-rules.md` 규칙대로 채운다.
4. docx를 pdf로 변환한다 (pdf 스킬 또는 docx 스킬의 변환 기능 사용).
5. 두 파일을 `4.결과보고서/결과보고서_<회사명>_<과정명>_<YYMMDD>.docx`/`.pdf`로
   저장한다.
6. 채팅으로 승인을 요청하고 사용자 응답을 기다린다. **승인 전에는 5단계로
   진행하지 않는다.** 수정 요청이 오면 반영 후 다시 승인을 요청한다.

## 5단계. 전사 이메일 초안 → 승인 대기 → Gmail 임시보관함 저장

1. `assets/이메일초안_회사명_과정명_YYMMDD.txt` 템플릿 구조를 그대로 따라 공식적이고
   담백한 톤으로 본문을 작성한다. 수치는 4단계 결과보고서와 동일한 값을 쓴다.
2. 본문 하단에 다음 안내 문구를 반드시 포함한다:
   `붙임: 결과보고서_[회사명]_[과정명]_[YYMMDD].docx / .pdf (담당자 발송 시 직접 첨부 필요)`
3. `5.수신자목록/` 폴더에서 "수신 대상 여부" 컬럼이 있는 엑셀 파일을 파일명과
   무관하게 찾아, "수신 대상 여부"가 `Y`인 행의 이메일 주소를 수신자 목록으로
   추출한다. 목록이 비어 있거나 조회에 실패하면 **초안을 만들지 말고** 사용자에게
   알린다.
4. `5.수신자목록/이메일초안_<회사명>_<과정명>_<YYMMDD>.txt`로 초안을 저장하고,
   채팅으로 승인을 요청한 뒤 응답을 기다린다. **절대 이 단계에서 실제 발송을
   시도하지 않는다** (Gmail MCP 커넥터에는 발송 기능이 없다).
5. 승인되면 Gmail MCP(`create_draft`)로 제목·본문·수신자를 그대로 임시보관함에
   저장한다. 첨부파일은 담당자가 Gmail에서 직접 첨부해야 한다는 점을 승인 요청
   메시지에 함께 안내한다. 수정 요청이 오면 반영 후 다시 승인을 요청한다.

## 공통 유의사항

- 1~3단계는 자동 진행, 4~5단계는 각각 별도 승인 관문. 사용자 승인 없이 4→5단계로
  넘어가지 않는다.
- 검산·정렬 확인 등 QA는 2·3단계에 명시된 대로 스스로 고치고 계속 진행하되, 원인을
  특정할 수 없거나 데이터 자체가 훼손된 것으로 의심되면 진행을 멈추고 알린다.
- 모든 셀 조작은 `scripts/`의 함수를 통해서 하고, 대화식으로 셀 하나하나를 고치지
  않는다.
- **로우데이터의 점수·정성 응답은 어떤 단계에서도 사람이 다시 손으로 타이핑하지
  않는다.** 반드시 `scripts/extract_raw.py`의 `extract_records()`로 추출한 결과를
  2~5단계 전체에서 그대로 재사용한다. 수기로 옮겨 적으면 오타가 나도 이후
  단계들이 그 오타를 공유하게 되어, 산출물끼리만 비교하는 검증으로는 절대
  걸러지지 않는다 — 실제로 이 문제가 한 번 발생한 적이 있다 (응답자 점수를
  손으로 옮기다 7점을 9점으로 잘못 입력했고, 그때의 검증은 산출물끼리만
  대조했기 때문에 통과해버렸다). 그래서 3단계 검산은 항상 로우데이터 원본을
  그 자리에서 다시 읽어 대조하는 `verify_against_raw()`를 통해서만 한다.
- 연결된 폴더 바깥의 경로에는 접근하지 않는다 (`references/folder-and-naming.md`).

## 참고 자료

- `references/cell-map.md` — 입력 셀 vs 수식 셀 전체 매핑
- `references/category-rules.md` — 결과보고서 5장 정성 피드백 카테고리 분류 규칙
- `references/verification-report-format.md` — 3단계 후 채팅 검증 보고 형식과
  `verify_against_raw()` 사용법
- `references/folder-and-naming.md` — 폴더 구조/접근 범위/파일명 규칙
- `scripts/extract_raw.py` — 로우데이터에서 `records`/`score_counts`/`qualitative`를
  코드로 추출하고(`extract_records`, `score_counts_from_records`,
  `qualitative_from_records`), 저장된 산출물을 로우데이터 원본과 독립적으로
  재대조하는(`verify_against_raw`) 함수. **2~3단계는 반드시 이 파일을 거쳐야
  한다 — 값을 직접 타이핑해 스크립트 인자를 만들지 않는다.**
- `scripts/common.py`, `scripts/fill_excel_aggregate.py`, `scripts/fill_nps_summary.py`,
  `scripts/make_charts.py` — 실제 데이터 채우기/차트 생성 스크립트 (그대로 import해서
  쓰거나, 그 차수 데이터에 맞게 값만 바꿔 실행)
