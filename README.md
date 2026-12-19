# career-docs

채용 공고마다 이력서와 포트폴리오를 손으로 고치는 일을 Claude Code로 옮긴 플러그인입니다.

- **Master** 이력서(docx)와 포트폴리오(pptx)를 기준으로 둡니다.
- 공고가 오면 분석하고, Master에서 회사 판을 만들고, 문구를 맞추고, 제출용 PDF까지 만듭니다.
- 회사 판에서 새로 정한 문구는 다시 Master에 넣습니다.
- 쓰면서 고르고 고친 것을 기록해 **당신만의 서류 규칙**으로 쌓습니다. 같은 말을 두 번 하지 않게 하려는 것입니다.

제출은 직접 합니다. 이 플러그인은 제출 파일을 준비하는 데까지만 합니다.

## 필요한 것

- Windows, Microsoft Word와 PowerPoint(PDF 내보내기와 쪽 수 세기에 씁니다)
- Python 3: [python.org](https://www.python.org/downloads/)에서 설치하고, 설치 화면에서 "Add python.exe to PATH"를 켭니다. `python-docx`, `python-pptx`(필수)와 `pymupdf`(PDF를 쪽 그림으로 확인할 때)는 처음 세팅 때 설치를 물어봅니다.
- Claude Code
- 회사가 hwp 양식을 주면 한글 프로그램에서 docx로 저장해 쓰거나, 칸마다 붙여 넣을 입력본을 받아 직접 옮깁니다.
- Master가 `.hwp`·`.doc`·`.ppt`라면 Word·PowerPoint에서 `.docx`·`.pptx`로 "다른 이름으로 저장"해 두세요. 이 플러그인은 docx와 pptx만 다룹니다.

## 설치

Claude Code에서:

```
/plugin marketplace add sh-potato/career-docs
/plugin install career-docs@career-docs
```

설치한 뒤 Claude Code를 다시 시작합니다.

업데이트:

```
/plugin marketplace update career-docs
```

## 쓰는 법

지원 서류를 모아 둔 폴더(이력서, 포트폴리오, 예전 회사별 판이 있는 곳)에서 Claude Code를 엽니다.

| 명령 | 하는 일 |
|---|---|
| `/career-docs:setup` | **처음 한 번.** 폴더의 서류를 살펴 Master를 정하고, 묶음 지도, 사실 장부, 말투와 규칙을 `docs/apply/`에 만듭니다. 묻는 말에 답하면 됩니다. 다시 돌리면 고칠 곳만 고칩니다. |
| `/career-docs:apply <공고 링크나 본문>` | 공고 하나를 제출 PDF까지 만듭니다: 공고 저장 → 선별 → 구성 후보와 쪽 수 → 문구 → 포트폴리오 → 제출본과 검사 → 독립 검토 → 폴더 정리 → Master 반영 |
| `/career-docs:jd-match <공고>` | 공고 분석과 선별 문서만 만듭니다(Master와 회사 판은 고치지 않음). "지원할 만한가"를 볼 때 씁니다. |
| `/career-docs:form-fill <양식 파일 / 사이트 이름>` | 회사 지정 양식(docx, hwp)이나 채용 사이트 입력칸을 Master 내용으로 칸마다 채웁니다. 양식은 채운 사본과 PDF를, 사이트는 칸마다 붙여 넣을 글자와 글자 수를 정리한 입력본을 만듭니다. `apply`가 공고에서 지정 양식을 찾으면 알아서 부릅니다. |
| `/career-docs:wording` | 문구 후보를 받거나 Master 문구를 다듬습니다. "이 줄 다듬어 줘", "후보 줘"라고만 해도 불립니다. |

## 작업 폴더에 생기는 것

```
docs/apply/
  config.md        이름, 환경, 폴더, 제출 파일 이름, 쪽 수 한도
  master-map.md    Master의 묶음과 주소, 회사마다 고른 것
  facts.md         서류에 쓸 수 있는 숫자와 사실(출처와 기여)
  rules.md         당신의 진행 방식, 말투, 줄 쓰는 법, 쓰지 않는 말
  change-log.md    문구가 정해질 때마다 쌓이는 기록
  forms/<사이트>.md 채용 사이트마다 입력칸 목록과 지난번 글자
Master/            Master 이력서·포트폴리오와 backup/
지원/<회사>/        제출 PDF(맨 위)와 _작업 파일/
```

`docs/apply/`의 문서는 직접 고쳐도 됩니다. 규칙과 기록은 이 작업 폴더에만 쌓이고, 플러그인을 업데이트해도 지워지지 않습니다.

## 할 수 없는 것

- 글상자, 그림 속 글자, 표의 행 더하기·빼기, 서식(글꼴, 여백) 바꾸기. 이런 곳은 어디를 어떻게 고칠지 알려 주고, 직접 Word·PowerPoint에서 고치게 합니다.
- 쪽 수는 이 PC의 글꼴로 잽니다. 다른 PC에서 열면 달라질 수 있습니다.
- `facts.md`에 없는 숫자는 쓰지 않습니다. 새 사실은 말로 알려 주면 날짜와 함께 장부에 더한 뒤 씁니다.

## 플러그인을 고치는 사람에게

저장소의 `tests/`에 시험 도구가 있습니다(설치한 플러그인에서는 쓰지 않아도 됩니다).

- `tests/make_fixtures.py <빈 폴더>`: 가상의 인물로 문단형, 표형, 글상자형 이력서와 포트폴리오를 만듭니다.
- `tests/smoke.py`: Word 없이 `office.py`의 동작을 빠르게 확인합니다. `PASS`가 나와야 합니다.

```
python -X utf8 tests/smoke.py
```
