# 스크립트 사용법

career-docs의 스크립트는 이 폴더의 `scripts/`에 있다. 경로는 플러그인 버전마다 바뀌므로 문서에 적지 말고, 스킬을 불러올 때 알려 주는 스킬 폴더에서 찾는다. Python 명령은 `docs/apply/config.md`의 "Python 명령"을 쓴다(기본 `python -X utf8`).

## office.py: docx·pptx 읽기와 고치기

```bash
python -X utf8 <scripts>/office.py map   <파일>            # 묶음과 주소 표
python -X utf8 <scripts>/office.py text  <파일>            # 머리글·바닥글, 본문, 표, 글상자, 메모의 글자(한 줄에 한 문단)
python -X utf8 <scripts>/office.py build <기준 파일> <결과> <plan.json> [--overwrite] [--force]
python -X utf8 <scripts>/office.py props <파일> --title "…" --author "…" [--subject …] [--keywords …]
python -X utf8 <scripts>/office.py scan  <파일> <낱말> [<낱말> …]
python -X utf8 <scripts>/office.py render <pdf> <폴더> [--dpi 110]   # 쪽마다 PNG(pymupdf 필요)
python -X utf8 <scripts>/office.py count <입력본.md>                # 칸(제목)마다 글자 수
```

**주소**
- docx: `12`는 본문 12번째 덩어리(문단이나 표). `12/r0c1/p0`은 12번 표의 0행 1칸 0번 문단.
- pptx: `s3`은 3쪽. `s3/#12/p0`은 3쪽의 12번 도형 0번 문단. `s3/#7/r1c0/p0`은 3쪽 7번 표의 1행 0칸 0번 문단.

**plan.json**: 모든 주소는 build 직전에 `map`으로 본 **기준 파일**(build의 첫 인자) 기준이다. 스크립트가 주소를 먼저 다 찾은 뒤 순서대로 적용하므로, 앞의 op 때문에 번호가 밀리는 것을 계산하지 않아도 된다.

```json
{"ops": [
  {"op": "delete", "from": "20", "to": "27", "expect": "20번에 있어야 할 글자"},
  {"op": "move", "from": "30", "to": "35", "before": "12"},
  {"op": "replace", "at": "14", "old": "바꿀 글자", "new": "새 글자"},
  {"op": "replace", "at": "14", "old": null, "new": "문단 전체를 이 글자로"},
  {"op": "insert_after", "at": "14", "like": "14", "lines": ["새 줄 1", "새 줄 2"]},
  {"op": "remove", "at": "3/r1c2/p1"},
  {"op": "keep", "from": "12", "to": "18"}
]}
```

- `remove`는 문단 하나를 지운다(표 칸 안 문단, pptx 문단도 된다). 본문의 묶음이나 표 전체는 `delete`로 지운다. 표 칸이나 글상자 안의 마지막 문단은 지울 수 없어 글자만 비운다. 빈 칸이 보기 싫으면 사용자가 Office에서 칸이나 열을 정리한다.
- pptx: `{"op": "delete", "slides": [3, 4]}`, `{"op": "move", "slide": 5, "before": 2}`(`"before": "end"`이면 맨 뒤), replace, insert_after, remove는 docx와 같다. keep은 없다.
- `expect`는 모든 op에 붙일 수 있다(pptx의 delete는 첫 쪽, move는 옮기는 쪽의 글자를 본다). 그 주소의 글자에 expect가 없으면 아무 파일도 쓰지 않고 멈춘다. **모든 op에 늘 붙인다**: 묶음은 지도의 시작 글자, 문단은 그 문단의 글자 일부. 글상자 안 글자도 expect로 쓸 수 있다.
- 앞 op가 지운 자리를 뒤 op가 겨누면(그 앞으로 옮기기, 그 문단 고치기) 아무 파일도 쓰지 않고 멈춘다. 순서를 바꾸거나 op를 나눈다.
- `map`은 표의 빈 칸도 "빈 칸"으로 보여 준다. 빈 칸은 `{"op": "replace", "at": "<칸 주소>", "old": null, "new": "…"}`로 채운다. 새 글자는 그 칸에 정해 둔 글꼴을 따른다.
- `replace`의 old는 그 문단에 정확히 한 번 있어야 한다. 바뀐 글자는 old가 처음 걸친 글자 조각의 서식(굵게 등)을 따른다.
- `insert_after`는 `like` 문단의 서식을 복사한 새 문단을 넣는다. 문단 서식(목록 기호, 들여쓰기, 줄 간격)은 그대로 온다. 글자 서식은 like에서 가장 긴 글자 조각의 서식을 쓴다. like가 `이름표: 내용` 꼴이고 이름표만 서식이 다르면(굵게 등), 새 줄도 첫 쌍점까지는 이름표 서식, 그 뒤는 내용 서식으로 나눈다. 넣은 뒤 PDF로 서식을 눈으로 확인한다.
- `keep`은 범위 안의 문단이 같은 쪽에 붙어 있게 한다(다음 문단과 함께). 쪽 나눔에서 묶음이 갈라질 때 쓴다.
- 결과 파일이 있으면 `--overwrite` 없이는 멈춘다. 덮어쓸 때는 스크립트가 먼저 그 파일을 옆 `backup/`에 복사한다. Master 자신에 쓸 때(Master 반영)도 같다.
- build는 만든 파일의 지문을 같은 폴더의 `.career-docs-built.json`에 적는다. 그 뒤 사용자가 Word에서 결과 파일을 직접 고쳤으면, 다음 build는 `--force` 없이 덮어쓰지 않고 멈춘다(`props`로 바꾼 문서 속성은 직접 고친 것으로 치지 않는다). 멈추면 `--force`를 쓰지 말고 apply의 "직접 고친 회사 버전" 절차를 따른다.
- 파일이 Word나 PowerPoint에서 열려 있으면(`~$` 잠금 파일) 멈춘다. 닫아 달라고 한다.

**할 수 없는 것**: 글상자, 콘텐츠 컨트롤, 그림 속 글자 고치기, 표의 행과 칸 더하기·빼기, 새 도형이나 그림 만들기, 서식 바꾸기(글꼴, 여백, 크기). 이런 일은 사용자가 Word·PowerPoint에서 직접 하도록 무엇을 어디서 고칠지 적어 준다.

**render**: PDF의 쪽마다 PNG를 만든다. Read로 열어 모양(잘림, 빈 칸, 번호, 목차)을 눈으로 본다. pymupdf가 없으면 설치 명령을 알려 주고 멈춘다.

**count**: 입력본 md에서 제목(`#`) 한 줄과 그 아래 글자를 한 칸으로 보고, 칸마다 글자 수를 표로 낸다: 공백 포함, 공백 제외, 바이트(한글 2바이트, 옛 사이트 방식), 바이트(UTF-8), 줄 수. `>`로 시작하는 줄과 `<!-- -->` 주석은 세지 않는다. 줄바꿈도 한 글자로 센다.

**props**: 제목, 작성자, 주제, 키워드를 넣는다. 작성자를 넣으면 "마지막 수정한 사람"도 같게 한다. 설명(comments) 칸은 `--comments`를 주지 않으면 비운다(만든 도구 이름 같은 것이 남지 않게).

**scan**: 본문, 표, 글상자, 머리글·바닥글, 메모, 문서 속성까지 찾는다. 서식 틀(슬라이드 마스터 등) 안의 보이지 않는 글자는 건너뛴다. 한글 낱말은 다른 글자에 붙어 있어도 찾고("예시커머스에서"), 영문·숫자 낱말은 앞뒤에 다른 영문·숫자가 없을 때만 찾는다("SK"는 "SKILL" 안에서 걸리지 않음). 결과의 "N번 슬라이드 파일"은 파일 안 번호라서 쪽 순서와 다를 수 있다.

## export.ps1: PDF 내보내기와 쪽 수

```bash
powershell -NoProfile -ExecutionPolicy Bypass -File <scripts>/export.ps1 -Path <파일> [-Pdf <결과.pdf>] [-ProbeFile <probes.txt>]
```

- 원본이 아니라 사본을 Word·PowerPoint로 열어 PDF를 만들고, 쪽 수를 센다. 자기가 연 것만 닫는다.
- 문서 속성(제목, 작성자)을 PDF에도 넣는다. 그래서 `props`를 먼저 하고 PDF를 만든다.
- 결과는 JSON 한 줄이다: `{"ok": true, "pdf": "…", "pages": 2, "probes": [{"text": "…", "page": 1}], "backup": null}`.
- 같은 이름의 PDF가 있으면 `backup/`으로 옮긴 뒤 새로 쓴다. 그 PDF가 열려 있으면 실패한다.
- `-ProbeFile`(docx만): UTF-8 글자 파일, 한 줄에 글자 하나. 각 글자가 몇 쪽에서 처음 나오는지 알려 준다. 묶음의 첫 줄과 마지막 줄 글자를 넣으면, 두 쪽 번호가 다를 때 그 묶음이 쪽 나눔에서 갈라진 것이다.
- 쪽 수는 이 PC의 글꼴로 잰 값이다. 글꼴이 없는 PC에서는 달라질 수 있다.
- 스크립트 안에는 시간 제한이 없다. 그래서 부르는 쪽이 이렇게 한다.
  1. 부르기 전에 시각을 적어 둔다: `powershell -NoProfile -Command "Get-Date -Format o"`.
  2. Bash 도구의 timeout을 240000(4분)으로 주고 부른다.
  3. 시간이 넘으면 그 시각보다 늦게 뜬 Office 프로세스를 찾는다: `powershell -NoProfile -Command "Get-Process WINWORD,POWERPNT -EA 0 | ? { $_.StartTime -gt [datetime]'<적어 둔 시각>' } | Select Id,ProcessName,StartTime"`.
  4. 찾은 것을 사용자에게 보이고, 그 번호(Id)만 `Stop-Process -Id <번호>`로 끈다. 적어 둔 시각보다 먼저 떠 있던 Office 창(사용자 것)은 끄지 않는다.
  5. 그 뒤로는 사용자에게 Office에서 직접 PDF로 저장해 달라고 하고, 쪽 수와 글자 확인만 한다.
- PowerPoint는 사용자 한 명에 하나만 뜬다. 사용자가 PowerPoint를 열어 둔 채면 내보내기가 그 창 안에서 돌고, 스크립트는 그 창을 닫지 않는다. 멈추면 사용자 창도 함께 멈출 수 있으니, 포트폴리오를 내보내기 전에 PowerPoint를 닫아 달라고 한다.
- Bash에서 Python과 PowerShell을 부를 때 경로에 한글이나 빈칸이 있으면 따옴표로 감싼다.
- Git Bash는 `/`로 시작하는 인자를 Windows 경로로 바꿔 버린다(예: `scan`에 넘긴 `"/ 18"`). 그런 글자를 넘길 때는 명령 앞에 `MSYS_NO_PATHCONV=1`을 붙인다.
