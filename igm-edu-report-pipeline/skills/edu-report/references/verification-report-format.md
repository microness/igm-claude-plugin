# 3단계 완료 후 채팅 검증 보고 형식

3단계(NPS 요약)까지 끝나면 4단계로 넘어가기 전에 반드시 아래 내용을 채팅으로
요약 보고한다. 항목별로 "일치/불일치"를 명확히 표시하고, 불일치가 있으면 원인과
수정 여부를 함께 적는다. 문제가 없으면 마지막 줄을 "1~3단계 검증 완료, 이상 없음"
으로 끝맺는다.

보고에 반드시 포함할 내용:

**1단계**
- 근거로 삼은 로우데이터 파일명
- 응답 건수(로우데이터 실제 행 수)

**2단계**
- 로우데이터 응답 건수 vs 엑셀집계 파일의 "평가인원"(T13) 일치 여부
- 정성 답변 정렬(문장 길이 내림차순)이 실제로 맞는지 — 각 섹션 첫 행부터 마지막
  행까지 길이가 내림차순인지 직접 확인한 결과

**3단계**
- NPS요약 파일의 Promoter+Passive+Detractor 합계(B15+B16+B17) vs 전체 응답 인원(B14)
  일치 여부
- NPS 계산식이 `(Promoter인원-Detractor인원)÷전체인원×100` 인지 B19 수식/값으로 확인한
  결과
- 평균 만족도(B23)가 로우데이터 원점수 평균과 일치하는지 — 어떤 파일의 어떤 값을
  대조했는지 구체적으로 명시

## 실행 방법

이 검증은 사람이 눈으로 셀을 읽는 방식이 아니라, 저장된 xlsx 파일을 다시 열어
(`openpyxl`, 필요하면 `libreoffice --headless --convert-to xlsx`로 재계산 후) 실제
값을 코드로 대조해서 확인한다. 파이썬으로 다음을 계산해 비교하면 된다:

```python
# 예시 — 실제 파일 경로/시트명은 그 차수 파일에 맞게 바꿔서 실행
import openpyxl
raw = openpyxl.load_workbook(로우데이터_경로)["Sheet1"]
응답건수 = raw.max_row - 1  # 헤더 제외

agg = openpyxl.load_workbook(엑셀집계_결과_경로, data_only=True)["sheet1"]
평가인원 = agg["T13"].value

nps = openpyxl.load_workbook(NPS요약_결과_경로, data_only=True)["NPS요약"]
promoter, passive, detractor = nps["B15"].value, nps["B16"].value, nps["B17"].value
전체응답인원 = nps["B14"].value
nps_score = nps["B19"].value
평균만족도 = nps["B23"].value
```

`data_only=True`로 열려면 파일이 한 번은 엑셀/리브레오피스에서 저장되어 수식이
계산된 상태여야 한다 — 저장 직후라면 `soffice --headless --convert-to xlsx`로
한 번 재계산 라운드트립을 거친 뒤 대조한다.
