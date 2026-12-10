# hwpx-tools

DOCX를 한글(HWPX) 문서로 바꾸고, 기관 양식(.hwpx)에 내용을 채우고, 완성된 HWPX를 명령어로 고치는 도구입니다.
Word로 쓴 연구계획서·보고서를 한글 양식으로 옮기는 일을 반복할 때 쓰려고 만들었습니다.

- **변환**: DOCX → HWPX. 글자 크기·굵기·색·정렬·들여쓰기·그림 크기·표 테두리를 DOCX에서 되살리거나, 프리셋으로 역할(제목/본문/캡션/표/참고문헌)별 서식을 입힙니다.
- **양식 채우기**: 양식의 표지와 제목(`1.`, `1)`)은 그대로 두고 같은 번호의 DOCX 내용을 그 아래에 넣습니다. `작성 요령` 상자와 빈 줄을 지웁니다.
- **편집**: 문구 교체, 그림 크기, 그림·표 바깥 여백, 그림을 다른 HWPX의 표로 바꾸기
- **점검·보정**: Mac 한글이 강제 종료되거나 파일을 못 여는 원인을 찾아 고칩니다.
- **읽기**: HWPX 또는 HWP 5.0(확장자만 .hwpx인 파일 포함)의 본문 글자 추출

## 설치

Python 3.11 이상과 [pandoc](https://pandoc.org/installing.html)이 필요합니다.

```bash
brew install pandoc                     # Windows: winget install pandoc
pip install git+https://github.com/t09n0tch/hwpx-tools
```

설치하면 `hwpx` 명령이 생깁니다. `hwpx -h`, `hwpx <명령> -h`로 옵션을 볼 수 있습니다.

### Claude Code 스킬로 쓰기

`skills/hwpx/`는 Claude Code 스킬입니다. 연결해 두면 "이 docx를 이 한글 양식에 넣어줘"처럼만 말해도 Claude가 이 도구로 작업합니다(입력 점검 → 변환·양식 채우기 → 점검 → 한글에서 확인할 것 안내).

```bash
git clone https://github.com/t09n0tch/hwpx-tools ~/hwpx-tools
uv tool install -e ~/hwpx-tools              # hwpx 명령 (또는 pip install -e ~/hwpx-tools)
ln -s ~/hwpx-tools/skills/hwpx ~/.claude/skills/hwpx
```

## 빠른 사용

```bash
# 1) 그냥 변환 (DOCX 서식 유지)
hwpx convert 보고서.docx 보고서.hwpx

# 2) 프리셋 서식으로 변환 (한글 기본 글꼴만 쓰는 프리셋)
hwpx convert 보고서.docx 보고서.hwpx --preset hamchorom

# 3) 기관 양식에 채우기
hwpx fill-form 계획서.docx 양식.hwpx 결과.hwpx --preset barun-gothic --profile nrf-proposal

# 4) 결과 손보기
hwpx replace 결과.hwpx 결과2.hwpx 문구수정.tsv           # old<TAB>new
hwpx picture 결과2.hwpx 결과3.hwpx --caption "<그림 1>" --scale 0.9
hwpx margin 결과3.hwpx 최종.hwpx --bottom 1.5 --figure-tables --until 참고문헌
hwpx check 최종.hwpx
```

`examples/build_example.sh`가 마크다운 예제로 위 흐름을 처음부터 끝까지 실행합니다(결과는 `examples/out/`).

## 명령

| 명령 | 하는 일 |
|---|---|
| `convert DOCX OUT` | DOCX → HWPX. `--preset` 역할별 서식, `--template` 쪽 설정·스타일을 가져올 HWPX, `--font` 글꼴 일괄 지정 |
| `fill-form DOCX FORM OUT` | 양식 채우기. `--profile` 양식 규칙, `--preset` 서식, `--only 1,2,ref` 일부 장만 |
| `fix IN OUT` | 한글(Mac 포함)이 열 수 있게 보정, 안 쓰는 그림 삭제 |
| `replace IN OUT TSV` | 문구 교체(글자 서식 유지). 문서에서 한 번만 나오는 문구만 바꾸고, 아니면 오류로 멈춤. `*문구`는 모두, `=문구`는 run 전체가 같은 것 |
| `picture IN OUT` | 그림 크기: `--scale 0.9` 또는 `--width 120`(mm). `--caption "<그림 1>"`로 한 그림만, `--all-before`로 캡션 앞 그림 여러 개 |
| `margin IN OUT` | 개체 바깥 여백(mm): `--top/--bottom/--left/--right`, `--figure-tables`(캡션이 붙은 표도), `--until 텍스트`(그 문단 전까지만) |
| `insert-table IN TABLE OUT --caption "<그림 8>"` | 그림을 다른 HWPX 파일의 표로 교체(표가 쓰는 스타일까지 옮김) |
| `docx IN OUT` | 변환 전 DOCX 손질: `--fixes TSV`(문구 교체·캡션 삭제), `--split-captions`, `--swap 캡션 그림 [폭mm]`, `--table-to-image 캡션 그림 [폭mm]` |
| `text FILE` | 본문 글자(HWPX, HWP 5.0) |
| `outline FILE` | 최상위 문단 목록(문단 스타일, 표·그림 크기) |
| `check FILE` | 한글이 거부하거나 강제 종료하는 문제 점검 |
| `pdf-styles PDF OUT.json` | 한글(Mac)이 만든 PDF에서 글자 크기·장평·자간 역분석 (`pip install "hwpx-tools[pdf]"`) |
| `list` | 내장 프리셋·양식 설정 목록 |

## 양식 설정 (`--profile`)

TOML 파일입니다. 내장: `generic`(기본), `nrf-proposal`(한국연구재단 연구계획서 양식). 모든 키는 생략할 수 있습니다.

```toml
[headings]
outline = ['^(\d+)\.(?!\d)', '^(\d+)\)']   # 1단계, 2단계 제목 (괄호 안 = 번호)
named = { ref = '^-?\s*참고문헌' }           # 번호 없는 1단계 제목, 이름으로 짝지음
max_len = 40                                 # 이보다 긴 문단은 제목으로 보지 않음

[region]
start = ''                  # 다시 만들 부분의 첫 문단 (공백 무시). 비우면 첫 1단계 제목
stop = '※대표적연구실적'     # 이 글자로 시작하는 문단부터는 양식 그대로

[remove]
boxes = ['작성요령(제출시삭제할것)']   # 이 글자가 든 문단(보통 상자 표)을 지움
blank_lines = true

[[copy_cells]]              # DOCX 표의 칸 글자를 양식 표로 복사 (예: 표지 과제명)
table = '과제명'
cells = [[2, 0], [2, 1]]    # [열, 행]
```

짝짓기 규칙: DOCX의 `2.` 아래 내용은 양식의 `2.` 아래로, DOCX의 `2.` 안 `1)`은 양식의 같은 장 `1)` 아래로 갑니다. 양식에 없는 `1)`은 그냥 본문 소제목으로 남습니다. DOCX에만 있는 1단계 제목이 있으면 오류로 멈춥니다.

## 서식 프리셋 (`--preset`)

JSON 파일입니다. 내장: `hamchorom`(한글 기본 글꼴만), `barun-gothic`(나눔바른고딕, TTF판 설치 필요).

```json
{
  "heading":  {"face": "함초롬돋움", "size": 15, "bold": true, "para": ["LEFT", 0, 0, 1200, 600, 130, true],
               "number": {"color": "#C8025A"}},
  "subhead":  {"size": 12, "number": {"color": "#FFFFFF", "shade": "#C8025A", "pad": true, "paren": false}},
  "body":     {"face": "함초롬바탕", "size": 10, "ratio": 96, "spacing": -5,
               "para": ["JUSTIFY", 0, 1000, 0, 0, 160, false]},
  "caption":  {"size": 9, "label": {"bold": true, "color": "#147558"}},
  "cell": {"size": 9}, "ref": {"size": 9}, "pic": {"para": ["CENTER", 0, 0, 0, 0, 100, true]}
}
```

- 역할: `heading`, `subhead`, `subhead2`, `subhead3`(제목 깊이), `body`, `caption`(`<그림`, `<표`로 시작), `ref`(`[1]`로 시작), `cell`(표 안), `pic`(그림만 있는 문단)
- 제목 깊이는 번호 모양이 나온 순서로 정합니다. 예: `1.` 다음 `1)` 다음 `가.` → heading, subhead, subhead2
- 글자: `face` 글꼴, `size` pt, `bold`(null이면 DOCX 그대로), `ratio` 장평 %, `spacing` 자간 %, `color`, `shade` 음영
- `number`: 제목 번호만 다르게 (`paren: false`이면 `1)` → `1`, `pad: true`이면 번호 양옆에 공백, 음영 상자용)
- `label`: 캡션의 `<그림 n>` 부분만 다르게
- `para` = `[정렬, 왼쪽 여백, 첫 줄 들여쓰기, 문단 위, 문단 아래, 줄간격 %, 다음 문단과 붙임]`. 단위는 **1/100pt**(10pt = 1000). 들여쓰기가 음수면 내어쓰기
- `heading.chapter_gap`: 양식 채우기에서 두 번째 장부터 장 제목 위 간격
- `_rules`(선택): 역할 판정 규칙 바꾸기. 예: `{"caption_prefixes": ["<그림", "<표", "[그림"]}`

## 알아 두면 좋은 것

- **확인은 한글에서.** LibreOffice는 HWPX를 열지 못합니다. `hwpx check`는 구조만 봅니다.
- **확장자만 .hwpx인 HWP 5.0 파일**이 흔합니다(기관 배포 양식 등). 이런 파일은 한글에서 열어 HWPX로 다시 저장해야 양식으로 쓸 수 있습니다. `hwpx text`로 글자는 바로 읽을 수 있습니다.
- **Mac 한글 강제 종료**는 대개 문단이 없는 표 칸 때문입니다. 이 도구의 모든 명령은 저장 전에 `fix`를 거칩니다.
- **글꼴 이름**: 나눔바른고딕 OTF판은 이름이 "나눔바른고딕OTF"라 문서의 "나눔바른고딕"과 연결되지 않습니다. TTF판을 설치하세요.
- **단위**: 글자 크기 pt×100, 문단 여백·간격 1/100pt, 그림·표 크기 1mm = 283.465.
- **한계**: 양식은 첫 구역(section)만 채웁니다. 각주·수식·변경 내용 추적은 pandoc/pypandoc-hwpx가 처리하는 만큼만 옮겨집니다. DOCX 서식 복원은 글자 순서로 짝을 맞추므로, 변환에서 글자가 크게 달라지면 그 뒤로는 기본 서식이 됩니다(경고 출력).

## 감사

변환의 기본은 [pandoc](https://pandoc.org)과 [pypandoc-hwpx](https://github.com/msjang/pypandoc-hwpx)(MIT)입니다. 이 도구는 pypandoc-hwpx 0.1.1의 몇 가지 문제(들여쓴 문단 누락, 링크의 `&`, 빈 표 칸, 그림 15cm 제한)를 고쳐서 씁니다.

## 개발

```bash
uv venv && uv pip install -e ".[dev,pdf]"
.venv/bin/pytest
```

라이선스: MIT
