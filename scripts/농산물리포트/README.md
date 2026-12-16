# 농산물 리포트 만드는 도구

farm-report.html · farm-report.xlsx · farm-report.docx를 다시 만들 때 쓰는 파일이에요.
응답은 모두 **연습용 가상 응답 50개**예요.

| 파일 | 하는 일 |
|---|---|
| `gen_responses.ps1` | 여행자 유형 7가지를 섞어 가상 응답 50개를 만들어 `responses.json`에 저장 |
| `../농산물_설문폼_가상응답50명.gs` | Apps Script: 구글 폼을 만들고 가상 응답 50개를 제출 |
| `farm_template.html` | 웹 리포트 틀 (`__ROWS__` 자리에 응답이 들어가요) |
| `make_tallies.ps1` | 문항별 집계를 `tallies.json`으로 저장 |
| `build_xlsx.ps1` | `tallies.json` → farm-report.xlsx (문항별 시트 + 연결된 차트) |
| `content.json` | Word 문서에 들어갈 글 (분석, 인사이트, 그룹, 페르소나) |
| `build_survey_xlsx.ps1` | 설문지를 `설문지-양식.xlsx` 모양으로 채운 docs/농산물설문지.xlsx와, 응답 엑셀(docs/농산물설문조사.xlsx, GitHub에는 안 올림)을 만들어요 |
| `build_docx.ps1` | `content.json` + `tallies.json` → farm-report.docx |
| `render_pages.ps1`, `verify_xlsx.ps1` | Word 페이지 그림으로 확인, Excel 차트 연결 확인 |

## 다시 만들기 (PowerShell, 이 폴더에서)

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\make_tallies.ps1
```

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build_xlsx.ps1 -JsonPath .\tallies.json -OutPath ..\..\farm-report.xlsx
```

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build_docx.ps1 -ContentPath .\content.json -TalliesPath .\tallies.json -OutPath ..\..\farm-report.docx
```

웹 리포트는 `farm_template.html`의 `__ROWS__`를 응답 표(머리글 줄 + 응답 50줄, JSON)로 바꿔서 `farm-report.html`로 저장해요.
