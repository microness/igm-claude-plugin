# IGM Cowork 플러그인 마켓플레이스

이 저장소는 IGM 강의평가 결과보고 파이프라인 플러그인 1개를 배포하는 Cowork
플러그인 마켓플레이스입니다.

## 설치

```
/plugin marketplace add <owner>/<repo>
/plugin install igm-edu-report-pipeline@igm-edu-report-pipeline-marketplace
```

Cowork 데스크톱 앱에서는 플러그인 화면에서 이 저장소 URL을 추가해 설치할 수 있습니다.

## 포함된 플러그인

- **[igm-edu-report-pipeline](./igm-edu-report-pipeline)** — 강의평가 로우데이터를
  받아 엑셀 집계·NPS 요약·결과보고서(docx/pdf)·전사 이메일 초안(Gmail 임시보관함
  저장)까지 자동으로 만들어주는 파이프라인. `/edu-report`로 호출. 자세한 사용법은
  [플러그인 README](./igm-edu-report-pipeline/README.md) 참고.
