# Word Studio 공통 조판 설계와 Windows 비교 기준

**구현 제안 · 2026-12-27 · 대상은 macOS, Windows, Linux, Android 태블릿**

**최신 실측은 [Windows에서 웹 Word와 비교한 결과](WINDOWS_WORD_WEB_LAYOUT.md)를 먼저 본다.** 표준임대차계약서, 보증 미가입 동의서, 표준근로계약서는 현재 Windows에서 양쪽 단계의 비교 가능 문단 360개가 모두 원본 줄 시작점과 일치한다. 아래에는 변경 전 사례를 남겼다.

같은 문서를 같은 Word Studio 버전으로 열면 기기마다 **각 줄의 첫 글자와 끝 글자, 쪽의 시작과 끝, 표가 나뉘는 행**이 같아야 한다. 화면 확대, 모니터 배율, 태블릿 회전은 종이를 보여 주는 크기만 바꾼다. 글자 가장자리의 색과 선명도는 달라도 된다.

이 문서는 [초기 측정 당시 앱 코드](https://github.com/beaur8-prog/word-studio/tree/1ec70fb76f840b262703cab9f0aed604b7569d6d)에서 공통 엔진으로 옮기는 작업 지침이다. 아래 공통 엔진은 구현 제안이다. Windows 측정값은 이전 버전의 기록이다. 기준은 Word Studio 안의 편집, 읽기, 인쇄 미리보기와 PDF 인쇄다. 외부 한컴오피스와 Microsoft Word의 조판은 별도 호환성 검사로 다룬다.

[Mac에서 시작](#mac에서-먼저-할-일) · [Windows 결과](#windows-측정-결과) · [원본 줄 비교](#hwp에-저장된-줄과-직접-비교한-결과) · [줄 차이 재현](#mac에서-재현할-세-가지-사례) · [Word와 HWP 동시 검증](#word와-hwp를-함께-개선하는-방법) · [구현 순서](#구현-순서와-통과-기준)

**Windows용 Word를 맞추면서 HWP를 지키는 원칙**은 글자 폭과 쪽 나누기 계산을 공유하고, 문단마다 원본 형식의 규칙을 적용하는 것이다. Word 자동 행간을 수정할 때 HWP의 고정 행간까지 바꾸지 않는다. 같은 변경에서 일반 DOCX, HWP 원본, HWP에서 저장한 DOCX를 모두 검사한다. 한 경로가 좋아져도 다른 경로에 새 문제가 생기면 변경 범위를 다시 좁힌다.

## Mac에서 먼저 할 일

1. 최신 `main`에서 아래 검사를 실행하고 코드를 바꾸기 전 결과를 보관한다. [Mac과 Windows의 웹 Word 비교](WINDOWS_WORD_WEB_LAYOUT.md#mac-기록과-windows-실측-비교)에서 이전 Mac의 시작 쪽이 달랐던 표 2문단과 긴 본문 6문단을 먼저 확인한다. 이어 같은 커밋으로 빌드한 두 앱의 출력과 공통 웹 Word 인쇄본으로 [원본 10개를 대조한다](WINDOWS_WORD_WEB_LAYOUT.md#최신-mac에서-같은-기준으로-다시-비교하기). Windows 전용 보정은 첫 측정에서 Mac에 적용하지 않는다.
2. `standard-lease.hwp`와 `deposit-guarantee-consent.hwp`의 6쪽·2쪽을 지킨다. `landscape-pagination.hwp`와 `.hwpx`는 각각 4쪽이며, 각 쪽에 머리행 1개와 본문 6행이 있어야 한다.
3. `01-employment-contract.hwp`에서 쪽수는 같아도 줄이 달라지는 경우를 찾는다. **가장 먼저 달라지는 문단 한 개**를 골라 원본 좌표, 변환 직후 문단 속성, 실제 선택된 글꼴, 줄 끝, 쪽 끝 순서로 대조한다.
4. 첫 변경에서는 기존 편집과 인쇄를 유지하면서, OS와 무관한 입력과 줄 끝을 별도로 계산해 차이만 기록한다. [첫 구현의 완료 조건](#첫-구현의-완료-조건)을 충족한 문단부터 새 결과로 표시한다.

### 바로 실행하는 검사

저장소 루트에서 실행한다. 파일 검증은 Node.js만 있으면 된다. 브라우저 검사는 Node.js 22.12 이상, `npm ci`로 설치한 의존성과 Chrome을 사용한다. 검사 도구가 루프백 주소에서 Vite를 시작하고 종료한다. 기본 HWP 검사는 별도 앱 실행이나 시험 문서 다운로드가 필요 없다.

```sh
git status --short --branch
git rev-parse HEAD
node scripts/hwp-layout-corpus.cjs --verify
npm ci
node scripts/hwp-layout-corpus.cjs --quick
node scripts/hwp-layout-corpus.cjs --quick --compare-windows
```

| 하고 싶은 일 | 저장소 루트에서 실행할 명령 |
|---|---|
| 한 파일의 저장 전후 줄 차이까지 실패 처리 | `node scripts/hwp-layout-corpus.cjs 01-employment-contract.hwp --trace-lines --strict-lines` |
| 복잡한 표와 반복 머리행을 Windows와 비교 | `node scripts/hwp-layout-corpus.cjs mois-budget.hwpx household-finance.hwp household-finance.hwpx --compare-windows` |
| 64개를 전부 검사해 현재 기기 결과 기록 | `node scripts/hwp-layout-corpus.cjs --all` |
| 64개를 검사하면서 Windows와 쪽별 대조 | `node scripts/hwp-layout-corpus.cjs --all --compare-windows` |
| 실제 편집 화면의 계약서·표·배율 검사 | `npx playwright test tests/hwp-rental-forms.spec.ts tests/hwp-grid-insets.spec.ts tests/document-zoom.spec.ts` |
| 한 표에서 Word와 HWP 행간의 상호 영향 검사 | `npx playwright test tests/word-hwp-line-independence.spec.ts` |
| Android 브라우저 모의 검사 | `npm run test:android-ui` |

- `--quick`은 양식 4개와 예상 차단 3개다. `--all`은 장문 문서가 있어 오래 걸린다. 파일 이름을 직접 줄 때는 [파일 목록](../tests/fixtures/hwp/layout-corpus.json)의 이름을 사용한다.
- 기본 검사는 원본 보기 쪽수, 변환 미리보기 쪽수, 저장 전후 인쇄 쪽수와 쪽별 본문·표 행 수·그림 수를 확인한다. `--strict-lines`는 같은 기기의 저장 전후 문단·줄 차이도 실패 처리한다. `--compare-windows`는 저장 전과 저장 후를 각각 Windows의 **같은 단계**와 비교한다. 지금은 차이가 날 수 있으며, 실패한 경우에도 다음 표본을 검사한다.
- 출력 경로는 `.cache/hwp-layout/<플랫폼>-<실행 시각>.json`이다. `before[0]`과 `after[0]`은 각각 첫 인쇄 쪽과 DOCX 재열기 후 첫 인쇄 쪽이다. 화면에 보고하는 쪽 번호는 1부터 센다. [검사 실행기](../scripts/hwp-layout-corpus.cjs)와 [브라우저 측정 코드](../scripts/hwp-layout-probe.js)는 시험용이며 앱에 포함하지 않는다.
- `text`는 본문 영역의 원문 공백까지 포함한 문자열 지문이다. `lines`는 인쇄 본문 안의 각 문단·제목을 순서대로 읽어 **문단별 텍스트와 줄 경계 배열**을 묶은 지문이다. 줄 위치는 [paragraphLineOffsets](../src/paragraph-fragments.ts)가 DOM에서 추정한다. 문단 분할이나 글꼴별 높이 차이에도 바뀔 수 있다. 지문 차이가 난 쪽을 실제 화면에서 대조한다. 이 측정은 머리글·바닥글·각주 전체, 그림 픽셀, 겹침과 잘림을 보증하지 않는다.
- `--trace-lines`를 붙이면 해당 파일의 쪽마다 문단별 텍스트 지문과 UTF-16 줄 시작 위치(`br`은 한 칸으로 계산)를 `paragraphs`에 저장한다. 첫 줄의 시작인 0은 생략한다. 저장 전후 첫 차이가 문단 자체에 있는지, 같은 텍스트의 줄 위치에 있는지 출력한다. 두 OS에서 같은 명령으로 얻은 보고서의 해당 쪽을 대조할 수 있다.
- Windows 기록은 현재 구현을 이해하기 위한 관찰값이다. 양쪽 모두 원본과 다른 경우에는 원본과 편집 안전성을 우선한다. 비교 실패를 지우기 위해 기준 파일부터 갱신하지 않는다.

## Windows 측정 결과

### 같은 버전의 Windows 재측정

Windows 11 Pro x64(빌드 26300), Intel Core i5-1135G7, 메모리 16 GiB, Node.js 24.22.3, Chrome 159.0.8154.113 환경에서 [HWP·HWPX 64개 결과](https://github.com/beaur8-prog/word-studio/blob/b8dbb15556b136b44bbad2caf9cbc4c85222d171/tests/fixtures/hwp/windows-layout.json)와 [DOCX 10개 결과](https://github.com/beaur8-prog/word-studio/blob/b8dbb15556b136b44bbad2caf9cbc4c85222d171/tests/fixtures/hwp/windows-docx-layout.json)를 기록했다. 한 문서씩 새 페이지에서 앱의 실제 가져오기·인쇄 레이아웃·DOCX 저장·재열기 코드를 실행했다. 검사 브라우저는 Chrome 헤드리스, 1,440 × 1,000 CSS px, 기기 배율 1이다. `createPrintLayout`에 `nativeDesktop: true`를 전달했다. 설치 앱을 직접 조작한 결과는 아래에 따로 표시했다.

| 검사 | 결과 | 해석 |
|---|---:|---|
| HWP 42개 + HWPX 22개 | 61개 변환 · 3개 예상 차단 | 편집 대상과 의도한 차단을 구분 |
| 원본 보기·변환 미리보기·인쇄·DOCX 재열기 쪽수 | 61/61개 · 1,169쪽 | 원본 뷰어와 비교 |
| HWP 변환 후 DOCX 저장 전후 쪽별 본문·표 행 수·그림 수 | 1,169/1,169쪽 | 같은 쪽의 세 값 모두 일치 |
| HWP 변환 후 DOCX 저장 전후 문단별 텍스트·줄 경계 | 1,022/1,169쪽 | 동일 문단/줄 지문이 나온 쪽 |
| Word 원본 DOCX 10개와 과거 Word 웹판 PDF 쪽수 | 10/10개 · 30쪽 | 원본 파일의 SHA-256 일치 확인 |
| Word 원본 DOCX를 Studio에서 저장 전후 비교 | 30/30쪽 | 본문·표 행 수·그림 수·문단 및 줄 지문 일치 |

**쪽수와 줄바꿈을 따로 본다.** 61개 중 35개는 모든 쪽에서 문단·줄 지문까지 일치했다. 나머지 26개의 147쪽은 검토 대상이다. 문단을 나눈 방식이나 DOM의 측정값에도 지문이 바뀌므로 147쪽이 모두 잘못됐다고 볼 수 없다. 3개 차단 사유는 HWP 3.0 헤더 1개, 변경 내용 추적 2개다. [파일별 설명](../tests/fixtures/hwp/README.md)을 참고한다.

### Mac에서 재현할 세 가지 사례

세 사례의 문단 번호와 줄 차이는 초기 측정에서 가져왔다. 최신 코드에서 차이가 사라졌다면 `--strict-source-lines --strict-lines`로 확인하고 남은 다른 사례를 찾는다.

| 파일 | Windows에서 확인한 위치 | 다음 대조 |
|---|---|---|
| `standard-lease.hwp` | 6쪽 모두 본문과 줄 지문 일치 | 저장 안정성 대조군. 아래 원본 비교와 서명란·체크칸도 확인 |
| `deposit-guarantee-consent.hwp` | 2쪽 57번째 문단의 줄 시작 `[62, 121, 180] → [61, 121, 180]` | 두 번째 줄 첫 글자와 셀 안쪽 폭, 띄어쓰기, DOCX 단위 변환을 대조 |
| `01-employment-contract.hwp` | 총 7쪽 중 5쪽에서 지문 차이. 첫 차이는 1쪽 두 번째 문단 | 원본에 저장된 줄 시작과 양쪽 출력을 함께 확인 |

```sh
node scripts/hwp-layout-corpus.cjs 01-employment-contract.hwp deposit-guarantee-consent.hwp standard-lease.hwp --trace-lines --compare-windows
```

표준근로계약서 첫 차이는 **원본 HWP 64 → Studio 변환 직후 75 → DOCX 재열기 64**였다. 첫 줄의 시작 0을 뺀 두 번째 줄 시작 위치다. 첫 구역의 두 번째 문단에서 `getParagraphLineMetrics(0, 1, '[]')`의 `stored`가 참이고 시작값은 `[0, 64]`다. 원문 78자의 지문은 세 경로가 같다. 이 문단은 **재열기 후의 줄 경계가 원본과 일치한다.** 표준근로계약서의 최상위 문단 187개 중 156개, 표 셀 문단 77개 중 63개에서 비교가 가능했다. 이 중 변환 직후 5개, 재열기 후 0개가 원본의 줄 시작 위치와 달랐다. 저장 전과 맞추려고 재열기 결과를 75로 변경하면 원본에서 멀어진다.

같은 표본을 별도로 살펴보니 원본 줄 폭은 약 642.51 CSS px였다. 두 인쇄 DOM에서 문단 폭은 약 642.52 CSS px, 높이 40 CSS px, 두 줄로 같았다. 문단의 `white-space`는 양쪽 모두 `break-spaces`였고 재열기 쪽에는 `pre`로 표시되는 문자 구간이 있었다. **조사할 단서**는 원본 앞뒤 공백의 대응, 줄 구간을 나누는 방식과 자간이다. 같은 조건에서 하나씩 바꿔 원인을 확인한다.

미가입 동의서는 반대로 **원본 HWP 62 → 변환 직후 62 → 재열기 61**이다. 첫 구역 두 번째 문단의 표 셀에서 200자의 텍스트가 세 단계에 한 번씩만 등장했다. 원본 `cellPath`는 `[{"controlIndex":0,"cellIndex":4,"cellParaIndex":4}]`다. 이 경우에는 DOCX를 기록하고 다시 읽을 때 표의 안쪽 폭과 글자별 폭이 어떻게 변하는지 추적한다. 두 문서의 첫 차이를 같은 기본 자간 값으로 고치지 않는다.

원본 비교와 저장 전후 비교는 결과가 다를 수 있다. 표준임대차계약서는 저장 전후 같은 페이지에 같은 줄 지문이 남았지만 원본과 대조할 수 있었던 98개 문단 중 49개에서 줄 시작 위치가 달랐다. 예를 들어 첫 구역 첫 문단의 `controlIndex=2, cellIndex=4, cellParaIndex=1`은 **원본 54 → 변환 직후 51 → 재열기 51**이었다. 이 문단은 HWP 해석 단계부터 확인할 대상이다.

`--trace-lines`는 원본에 저장된 줄 시작을 `sourceTrace`에 대조한다.

- `total`은 본문 최상위 문단과 그 안의 첫 단계 표 셀 문단 합계다. `cellTotal`은 이 중 셀 문단만 센다. `matched`와 `cellsMatched`는 세 단계에서 같은 텍스트를 찾아 비교할 수 있었던 수다. `beforeDifferent`와 `afterDifferent`는 각각 변환 직후와 재열기 결과가 원본과 다른 문단 수다.
- `differences`의 `original`, `before`, `after`와 `starts`를 대조한다. 구역·문단·쪽은 1부터 센다. `cellPath`는 RHWP에 그대로 다시 입력할 수 있도록 0부터 센다. 위치를 직접 추적할 때는 `section`과 `paragraph`에서 각각 1을 뺀 뒤 `getParagraphLineMetrics`에 전달한다.
- 원본에 저장된 줄이 없는 문단, 중첩 표 내부, 제어 문자, 보조 평면 문자 등은 원본 비교에서 제외한다. 원문이 반복되면 본문과 표 셀을 구분하고 출현 횟수가 세 단계에서 같을 때 순서대로 짝짓는다. 이 경우 대응은 추정이므로 문맥을 확인한다. **미대응은 일치가 아니다.** 이 진단은 통과 판정과 분리한다.

### HWP에 저장된 줄과 직접 비교한 결과

위의 1,169쪽은 변환 직후와 저장 후 결과를 비교한 값이다. 원본과의 차이도 찾기 위해 같은 파일을 두 묶음으로 나누고 `--trace-lines --compare-windows`로 다시 실행했다. 전체 결과를 한 번에 확인할 때는 `node scripts/hwp-layout-corpus.cjs --all --trace-lines --compare-windows`를 쓴다. 첫 측정과 두 번째 측정에서 같은 단계의 쪽별 본문·표 행 수·그림 수·문단과 줄 지문이 일치했다.

변환 가능한 61개에서 조사한 문단 **49,047개 중 32,941개**를 세 단계 모두에서 찾았다. 이 중 표 셀의 문단은 27,925개다. 대응하지 못한 16,106개는 아래 집계에서 제외했다. 이 수치는 읽을 수 있는 원본 줄 정보와 정확히 대응하는 텍스트가 있는 문단에 한정된다. 짧은 한 줄 문단도 포함하므로 문서 전체의 시각적 일치율로 해석하지 않는다.

| 원본 줄 시작과 비교한 결과 | 문단 수 | 먼저 확인할 곳 |
|---|---:|---|
| 두 단계 모두 일치 | 30,725 | 기존 결과를 지키는 시험 |
| 변환 직후에만 다름 | 83 | HWP 편집용 변환이 선택한 폭·공백·줄 정책 |
| DOCX 재열기 후에만 다름 | 56 | DOCX 기록 단위·서식 상속·재가져오기 |
| 두 단계에서 모두 다름 | 2,077 | 원본 위치 대응부터 확인하고 공통 글꼴·폭·셀 규칙을 점검 |

변환 직후 원본과 달랐던 문단은 2,160개, 재열기 후는 2,133개다. **27개 감소**만 보면 새로 차이가 생긴 56개를 놓친다. 개선 여부는 두 목록을 나눠 판단한다. 마지막 행에서는 두 단계가 서로 다른 위치에서 어긋날 수도 있다. 공통 원인으로 단정하지 않는다. `--strict-lines`는 저장 전후만 검사하므로 마지막 행의 차이를 모두 찾을 수 없다.

<details>
<summary>61개 파일별 원본 대조 범위와 차이</summary>

‘대응 / 조사’는 두 인쇄본 모두 원본 문단과 짝지어진 수와 조사한 문단 수다. 오른쪽 세 열은 서로 겹치지 않는 문단 수다. 대응이 0인 행은 원본 줄 위치 판정을 보류한다.

| 파일 | 대응 / 조사 | 변환 직후만 다름 | 재열기만 다름 | 양쪽 다름 |
|---|---:|---:|---:|---:|
| [01-employment-contract.hwp](../tests/fixtures/hwp/public/01-employment-contract.hwp) | 219 / 264 | 5 | 0 | 0 |
| [02-work-rules.hwp](../tests/fixtures/hwp/public/02-work-rules.hwp) | 1,444 / 2,175 | 5 | 4 | 146 |
| [03-health-table.hwp](../tests/fixtures/hwp/public/03-health-table.hwp) | 239 / 446 | 0 | 0 | 0 |
| [04-language-plan.hwp](../tests/fixtures/hwp/public/04-language-plan.hwp) | 1,134 / 1,690 | 6 | 0 | 59 |
| [05-complex-table.hwp](../tests/fixtures/hwp/public/05-complex-table.hwp) | 350 / 434 | 0 | 0 | 0 |
| [05-return-form.hwp](../tests/fixtures/hwp/public/05-return-form.hwp) | 36 / 73 | 0 | 0 | 0 |
| [06-image.hwp](../tests/fixtures/hwp/public/06-image.hwp) | 0 / 5 | 0 | 0 | 0 |
| [06-mixed-document.hwp](../tests/fixtures/hwp/public/06-mixed-document.hwp) | 1,348 / 1,883 | 3 | 5 | 42 |
| [07-english-exam.hwp](../tests/fixtures/hwp/public/07-english-exam.hwp) | 334 / 627 | 0 | 1 | 7 |
| [07-image.hwpx](../tests/fixtures/hwp/public/07-image.hwpx) | 0 / 5 | 0 | 0 | 0 |
| [08-equation.hwp](../tests/fixtures/hwp/public/08-equation.hwp) | 0 / 5 | 0 | 0 | 0 |
| [08-math-exam.hwp](../tests/fixtures/hwp/public/08-math-exam.hwp) | 10 / 313 | 0 | 0 | 0 |
| [09-diagonal.hwpx](../tests/fixtures/hwp/public/09-diagonal.hwpx) | 0 / 14 | 0 | 0 | 0 |
| [09-korean-exam.hwp](../tests/fixtures/hwp/public/09-korean-exam.hwp) | 241 / 406 | 8 | 20 | 58 |
| [10-lh-plan.hwp](../tests/fixtures/hwp/public/10-lh-plan.hwp) | 40 / 103 | 2 | 0 | 1 |
| [10-text-align.hwp](../tests/fixtures/hwp/public/10-text-align.hwp) | 15 / 20 | 0 | 0 | 1 |
| [11-table-text.hwpx](../tests/fixtures/hwp/public/11-table-text.hwpx) | 18 / 19 | 0 | 0 | 0 |
| [daejeon-safety.hwp](../tests/fixtures/hwp/public/daejeon-safety.hwp) | 15 / 30 | 0 | 0 | 0 |
| [deposit-guarantee-consent.hwp](../tests/fixtures/hwp/deposit-guarantee-consent.hwp) | 43 / 68 | 0 | 1 | 3 |
| [fsc-disaster.hwp](../tests/fixtures/hwp/public/fsc-disaster.hwp) | 83 / 127 | 0 | 0 | 14 |
| [fsc-disaster.hwpx](../tests/fixtures/hwp/public/fsc-disaster.hwpx) | 83 / 127 | 0 | 0 | 14 |
| [fsc-fintech.hwp](../tests/fixtures/hwp/public/fsc-fintech.hwp) | 295 / 532 | 0 | 0 | 36 |
| [fsc-fintech.hwpx](../tests/fixtures/hwp/public/fsc-fintech.hwpx) | 296 / 532 | 0 | 0 | 38 |
| [fsc-ltv.hwp](../tests/fixtures/hwp/public/fsc-ltv.hwp) | 42 / 54 | 0 | 0 | 1 |
| [fsc-ltv.hwpx](../tests/fixtures/hwp/public/fsc-ltv.hwpx) | 42 / 54 | 0 | 0 | 1 |
| [fsc-remarks.hwp](../tests/fixtures/hwp/public/fsc-remarks.hwp) | 58 / 89 | 0 | 0 | 0 |
| [fsc-remarks.hwpx](../tests/fixtures/hwp/public/fsc-remarks.hwpx) | 58 / 89 | 0 | 0 | 0 |
| [gg-facility.hwp](../tests/fixtures/hwp/public/gg-facility.hwp) | 115 / 149 | 0 | 0 | 8 |
| [household-finance.hwp](../tests/fixtures/hwp/public/household-finance.hwp) | 4,859 / 5,769 | 1 | 1 | 67 |
| [household-finance.hwpx](../tests/fixtures/hwp/public/household-finance.hwpx) | 4,860 / 5,769 | 0 | 1 | 88 |
| [landscape-pagination.hwp](../tests/fixtures/hwp/landscape-pagination.hwp) | 48 / 51 | 0 | 0 | 0 |
| [landscape-pagination.hwpx](../tests/fixtures/hwp/landscape-pagination.hwpx) | 48 / 51 | 0 | 0 | 0 |
| [law-operation.hwp](../tests/fixtures/hwp/public/law-operation.hwp) | 135 / 281 | 0 | 0 | 8 |
| [law-register.hwp](../tests/fixtures/hwp/public/law-register.hwp) | 30 / 169 | 0 | 0 | 0 |
| [law-request.hwp](../tests/fixtures/hwp/public/law-request.hwp) | 51 / 74 | 0 | 0 | 5 |
| [lh-campus.hwpx](../tests/fixtures/hwp/public/lh-campus.hwpx) | 371 / 668 | 0 | 0 | 56 |
| [lh-smartcity.hwpx](../tests/fixtures/hwp/public/lh-smartcity.hwpx) | 35 / 67 | 0 | 0 | 3 |
| [manifest-relative.hwpx](../tests/fixtures/hwp/manifest-relative.hwpx) | 0 / 2 | 0 | 0 | 0 |
| [mfds-revenue.hwpx](../tests/fixtures/hwp/public/mfds-revenue.hwpx) | 879 / 1,155 | 1 | 0 | 26 |
| [moel-bid.hwp](../tests/fixtures/hwp/public/moel-bid.hwp) | 180 / 277 | 0 | 0 | 9 |
| [moel-harassment-manual.hwp](../tests/fixtures/hwp/public/moel-harassment-manual.hwp) | 2,330 / 2,889 | 9 | 1 | 85 |
| [moel-rfp.hwp](../tests/fixtures/hwp/public/moel-rfp.hwp) | 575 / 1,192 | 6 | 3 | 35 |
| [mofe-budget.hwpx](../tests/fixtures/hwp/public/mofe-budget.hwpx) | 306 / 763 | 0 | 0 | 5 |
| [mois-budget.hwpx](../tests/fixtures/hwp/public/mois-budget.hwpx) | 2,840 / 6,572 | 6 | 2 | 335 |
| [mois-sop.hwpx](../tests/fixtures/hwp/public/mois-sop.hwpx) | 3,289 / 4,936 | 14 | 8 | 541 |
| [mois-workplan.hwpx](../tests/fixtures/hwp/public/mois-workplan.hwpx) | 359 / 476 | 11 | 0 | 28 |
| [moj-lease-en.hwp](../tests/fixtures/hwp/public/moj-lease-en.hwp) | 327 / 571 | 0 | 1 | 51 |
| [moj-lease-ko.hwp](../tests/fixtures/hwp/public/moj-lease-ko.hwp) | 151 / 241 | 0 | 1 | 5 |
| [moj-lease-vi.hwp](../tests/fixtures/hwp/public/moj-lease-vi.hwp) | 314 / 522 | 0 | 1 | 65 |
| [motie-ax-notice.hwpx](../tests/fixtures/hwp/public/motie-ax-notice.hwpx) | 255 / 400 | 2 | 0 | 26 |
| [motie-ax-rfp.hwpx](../tests/fixtures/hwp/public/motie-ax-rfp.hwpx) | 58 / 69 | 0 | 0 | 8 |
| [motie-budget.hwp](../tests/fixtures/hwp/public/motie-budget.hwp) | 172 / 256 | 0 | 0 | 25 |
| [mss-funding-guidance.hwpx](../tests/fixtures/hwp/public/mss-funding-guidance.hwpx) | 2,044 / 2,403 | 2 | 5 | 69 |
| [mss-funding-notice.hwpx](../tests/fixtures/hwp/public/mss-funding-notice.hwpx) | 1,369 / 2,335 | 1 | 0 | 34 |
| [nhis-overcharge.hwp](../tests/fixtures/hwp/public/nhis-overcharge.hwp) | 67 / 104 | 0 | 0 | 5 |
| [nhis-postpone.hwp](../tests/fixtures/hwp/public/nhis-postpone.hwp) | 20 / 36 | 0 | 0 | 0 |
| [nps-fund.hwp](../tests/fixtures/hwp/public/nps-fund.hwp) | 247 / 394 | 1 | 1 | 15 |
| [nps-venture.hwp](../tests/fixtures/hwp/public/nps-venture.hwp) | 43 / 75 | 0 | 0 | 5 |
| [reader.hwp](../tests/fixtures/hwp/reader.hwp) | 5 / 8 | 0 | 0 | 0 |
| [reader.hwpx](../tests/fixtures/hwp/reader.hwpx) | 18 / 19 | 0 | 0 | 0 |
| [standard-lease.hwp](../tests/fixtures/hwp/standard-lease.hwp) | 98 / 120 | 0 | 0 | 49 |

</details>

### Windows 처리 시간

아래 시간의 단위는 초다. `open`은 원본 HWP 읽기 또는 DOCX 가져오기 시간이다. `convert`는 HWP 원본을 연 뒤 편집용 변환, 변환 미리보기, 모델 검증을 마칠 때까지다. `print`는 인쇄용 페이지 트리를 만드는 시간이다. `save`는 메모리에서 DOCX를 만드는 시간이다. `reopen`과 `reprint`는 생성한 DOCX를 다시 가져오고 재조판하는 시간이다.

| 표본 | 원본 쪽 | 열기 | 변환 | 첫 인쇄 조판 | DOCX 저장 | 재열기 + 재조판 |
|---|---:|---:|---:|---:|---:|---:|
| `deposit-guarantee-consent.hwp` | 2 | 0.489 | 0.761 | 0.179 | 0.224 | 0.500 |
| `standard-lease.hwp` | 6 | 0.467 | 1.797 | 0.809 | 0.628 | 1.557 |
| `01-employment-contract.hwp` | 7 | 0.566 | 1.715 | 0.479 | 0.645 | 1.114 |
| `moel-harassment-manual.hwp` | 97 | 0.909 | 22.358 | 14.580 | 26.231 | 18.327 |
| `mois-sop.hwpx` | 133 | 1.494 | 46.914 | 14.743 | 23.828 | 34.244 |
| `mois-budget.hwpx` | 146 | 1.360 | 85.413 | 30.376 | 42.187 | 69.338 |
| `02-work-rules.hwp` | 163 | 1.262 | 34.933 | 27.770 | 22.950 | 36.880 |
| `01-body.docx` | 1 | 0.113 | — | 0.053 | 0.056 | 0.164 |

변환 가능한 61개 문서 기준으로 변환 시간은 중앙값 **1.715초**, 95백분위 **29.157초**다. DOCX 저장 시간은 중앙값 **0.689초**, 95백분위 **22.950초**다. 95백분위에는 오름차순 58번째 값을 사용했다. 146쪽 예산서는 변환만 85초 이상이었다. 긴 표와 병합 셀을 다시 조판하는 비용을 우선 측정한다.

파일당 1회 측정했다. 앱 시작, 화면 조작, 디스크 쓰기, 별도 지문 계산 시간(`printProbe`, `reprintProbe`)은 위 표에서 제외했다. 문서별 크기와 동시 작업 부하가 다르다. 절대적인 속도 보증이나 OS별 속도 순위로 해석하지 않는다. 성능 변경을 판단할 때는 같은 장비에서 같은 파일을 준비 실행 후 여러 번 측정하고 실제 입력 지연과 첫 화면 표시도 따로 기록한다.

### 이미 확인한 것과 아직 확인할 것

- **Windows 브라우저 시험**은 이 문서에 소개한 Word·HWP 편집·인쇄·배율·행간 관련 10개 테스트 파일에서 64개가 통과했다. 혼합 표의 행간 분리 검사는 기기 배율 1·1.25·1.5에서 각각 통과했다. Android 브라우저 모의 시험은 40개가 통과했다.
- **Windows 설치본 1.4.21**에서 표시 배율 100%·125%·150% 각각 표준임대차계약서 6쪽, 미가입 동의서 2쪽, 가로 HWP·HWPX 각 4쪽을 확인했다. 네 파일의 편집·인쇄·저장 후 재열기 12조합이 통과했다. [설치본 검사 명령](VALIDATION.md#windows에서-한글-양식의-docx-저장-전후-비교)은 브라우저 측정과 구분한다.
- [직전 Windows 검증](VALIDATION.md)에서는 61개 중 원본 쪽수 일치가 37개에서 61개로 늘었다. 저장 전후 쪽별 본문·표 행 수·그림 수까지 일치한 문서는 35개에서 61개로 늘었다. 그때 비교 가능한 독립 PDF 30개 중 28개는 대응 가능한 문자열이 원래 쪽에 남았다. 나머지 두 파일은 국어 시험지와 산업부 AX 공고다.
- 같은 검증에서 Windows와 macOS 모의 경로의 전체 쪽수는 61개 모두 같았으나, 모든 쪽의 본문·표 행 수·그림 수까지 같았던 문서는 54개였다. 국어 시험지, 가계금융 2종, 괴롭힘 매뉴얼, 예산서, 베트남어 계약서, AX 공고를 우선 대조한다. Linux·Android 태블릿 모의 경로도 61개 모두 쪽수가 같았다.
- **미확인** 항목은 같은 최신 커밋의 Mac·Linux·Android 태블릿 실기기 결과와 Windows용 Microsoft Word가 직접 출력한 이번 표본의 PDF다. 과거 Mac 측정과 현재 Windows 측정 사이에 코드가 달라졌으며, 플랫폼 모의 시험으로 운영체제 자체의 글꼴 처리까지 확인할 수는 없다.

## 어디에서 OS 차이가 생기는가

기존 앱은 여러 단계에서 화면을 직접 측정한다. 같은 크기의 한글과 숫자를 서로 다른 글꼴로 그릴 때 기준선의 소수점 처리만 달라져도 표 행이 커진다. Windows 125%에서 한 행에 약 0.8 CSS px이 추가된 경우가 있었다. 30행이면 24 CSS px, 약 6.35 mm다. 좁은 머리칸의 ‘구분’이 두 줄이 되면 머리행이 반복될 때마다 본문 공간이 줄어든다.

| 확인할 곳 | 현재 동작과 옮길 부분 |
|---|---|
| [HWP 세션](../src/hwp/reader.ts) → [Worker](../src/hwp/reader-worker.ts) → [변환](../src/hwp/conversion.ts) | `HwpReaderSession.editable()`이 `windowsMetrics`를 전달한다. `editableHwp`에서 만든 HTML이 이미 달라질 수 있다. 원본의 글자·표·단위·줄 위치를 **플랫폼 보정 전**에 먼저 보관한다. |
| [흐름 보정](../src/hwp/import-flow.ts) · [편집용 변환](../src/hwp/editing.ts) | `applyHwpFlow`, `previewEditableHwp`, `importEditableHwp`, `fitMeasuredHwpLines`가 간격과 폭을 다룬다. 원래 속성과 특정 기기용 조정값에 출처를 붙여 분리한다. |
| [문서 모델](../src/types.ts) · [DOCX 입출력](../src/document-io.ts) · [메타데이터](../src/docx-metadata.ts) | `StudioDocument.content`, `PageSettings`, 구역·표·글자 스타일을 읽는다. `validateDocument`를 유지하고 DOCX 재열기 때 동일한 단위와 상속 결과로 정규화한다. |
| [글꼴 대체](../src/word-font-fallbacks.ts) · [줄 높이](../src/word-line-metrics.ts) · [표 안의 기준선](../src/hwp-cell-line-metrics.ts) | 로컬 글꼴 탐색, 브라우저 실측, Windows 보정이 섞인다. 공통 엔진은 고정된 글꼴 파일과 원본 서식으로 수치를 구한다. |
| [편집 쪽 나누기](../src/pagination.ts) · [줄 측정](../src/editor-lines.ts) · [셀 분할](../src/editor-cell-pagination.ts) | 현재 DOM의 사각형·배율에서 위치를 역산하고 ProseMirror 장식을 만든다. 공통 결과에서 위치와 쪽 간격을 읽도록 바꾼다. |
| [인쇄](../src/print-layout.ts) · [표 분할](../src/table-fragments.ts) · [데스크톱](../src/App.tsx) | `createPrintLayout`이 출력용 DOM을 새로 조판한다. 공통 결과의 쪽·줄·표 조각을 그대로 그리는 경로를 추가한다. |
| [Android 앱](../src/android/AndroidApp.tsx) · [Android 인쇄](../src/android/printing.ts) | 읽기와 인쇄가 `createPrintLayout`을 사용한다. 태블릿 편집, 화면용 가상화, 인쇄용 문서가 같은 배치 결과를 공유하도록 한다. |

**먼저 입력의 차이를 없앤다.** 두 기기에서 원본 바이트가 같은데 변환 직후 유효 자간·여백·열 폭 중 하나가 다르면, 페이지 계산기만 공통화해도 결과가 다르다. 현재 [운영체제 판별](../src/hwp/layout-platform.ts)은 기존 경로에 남겨 둔다. 단순히 `windowsMetrics=false`로 바꾸면 기존 비 Windows 경로의 보정이 선택되므로, 새 경로는 원본 추출과 보정 적용을 명시적으로 분리한다.

## Word와 HWP를 함께 개선하는 방법

**한 번의 변경으로 세 경로를 함께 검사한다.** 글자 폭, 줄을 끊는 알고리즘, 표 배치와 쪽 나누기는 한 엔진을 쓴다. 각 입력 형식은 그 엔진에 넘기는 문단·표 규칙과 원본 근거를 책임진다. 특히 `.docx` 확장자 하나만 보고 HWP 변환본의 특성을 폐기하지 않는다.

| 검사 경로 | 기준 | 실패할 때 먼저 확인할 곳 |
|---|---|---|
| A. Word에서 작성된 DOCX → Studio → DOCX 재열기 | 동일 원본을 Word에서 인쇄한 쪽과 각 줄의 범위, Studio 저장 전후 | `basedOn`·문서 기본값 상속, 글꼴 대체, 줄 간격 규칙, 탭과 호환성 옵션 |
| B. HWP/HWPX 원본 → Studio 편집·인쇄 | 원본의 용지와 쪽, 문단별 줄 끝, 표의 열·행 경계, 독립적인 같은 판본의 PDF | HWP 단위, 장평·자간, 마지막 줄 높이, 반복 머리행과 병합 셀, 원본 힌트의 유효성 |
| C. B에서 저장한 **같은 DOCX 바이트** → Studio와 Word에서 각각 열기 | B의 편집·인쇄 결과, 저장본을 두 앱이 각각 인쇄한 결과 | 내보낸 표준 OOXML 속성, 단위 반올림, Studio 전용 속성이 없어도 유지되는지 |

### 함께 실행할 명령

Word용 공개 연습 파일은 저장소의 [출처와 해시](../scripts/windows-qa/public-sources.json), [기존 Word 웹판 PDF 기록](../analysis/word-docx-priority-8h-2026-11-14/baseline.json)에서 동일한 원본 10개를 찾는다. 아래 첫 명령은 **처음 한 번만** 실행한다. Python 3으로 Microsoft Press의 공개 연습 자료를 받아 검증한 뒤 로컬 `.cache`에 둔다. 다운로드 대상 디렉터리가 이미 있으면 다시 만들지 않는다. HWP 64개는 Git에 포함되어 있다.

```sh
python3 scripts/windows-qa/fetch-public-inputs.py word .cache/hwp-layout/docx10
node scripts/hwp-layout-corpus.cjs --quick --docx10
node scripts/hwp-layout-corpus.cjs --all --docx10 --compare-windows
```

Windows에서 Python 실행 파일 이름이 `python`이면 `python3` 대신 그 이름을 쓴다. `--docx10`만 주면 Word 원본 10개만 검사한다. 이때 `wordWebPages`는 과거 PDF의 **쪽수**다. 웹판 PDF의 줄 위치를 복원하거나 현재 PC의 Word를 실행하는 명령은 아니다. 데스크톱 Word가 없어도 A와 B의 Studio 결과, C의 Studio 재열기까지 검사할 수 있다.

```sh
node scripts/hwp-layout-corpus.cjs standard-lease.hwp deposit-guarantee-consent.hwp --docx10 --emit-docx
npx playwright test tests/docx-layout.spec.ts tests/word-line-metrics.spec.ts tests/word-windows-print-density.spec.ts tests/hwp-print-platform.spec.ts tests/hwp-rental-forms.spec.ts
```

`--emit-docx`를 지정한 경우에만 결과 JSON 옆의 같은 이름 폴더에 시험용 DOCX를 남긴다. 예를 들어 `standard-lease.hwp.docx`와 `01-body.docx`가 생성된다. 일반 DOCX 원본은 `.cache/hwp-layout/docx10/`에 따로 있다. 보고서의 `sha256`은 원본, `docxSha256`은 이 실행에서 저장한 DOCX의 지문이다. 한 번 저장한 파일을 그대로 복사해 비교한다. 각 OS에서 별도로 저장하면 내보내기 차이까지 섞인다.

### 같은 기기에서 코드 변경 전후를 비교하는 방법

Mac에서 처음부터 Windows와 다른 곳이 있어도 이번 변경의 영향을 분리할 수 있다. 변경 전과 후에 같은 버전의 검사 도구, 같은 Chrome, 같은 문서 목록을 사용한다. 첫 실행에서 출력한 JSON 경로를 보관한다. 두 번째 실행 후 다음처럼 두 파일을 비교한다. `before.json`과 `after.json`은 실제 경로로 바꾼다.

```sh
node scripts/hwp-layout-corpus.cjs standard-lease.hwp deposit-guarantee-consent.hwp 01-employment-contract.hwp --docx10 --trace-lines
node scripts/hwp-layout-corpus.cjs --compare-reports before.json after.json
```

두 번째 명령에는 브라우저가 필요 없다. 원본 집합과 SHA-256이 같은지 확인한 뒤 **A의 원본과 재열기, B의 변환 직후, C의 변환 DOCX 재열기**를 구분해 최초 변경 쪽을 출력한다. 두 실행에 `--trace-lines`가 있으면 문단과 줄 시작 위치도 확인할 수 있다. 기기마다 실행한 결과 파일 두 개를 비교할 때도 쓸 수 있다. 처리 시간이나 실행 시각은 판정에 쓰지 않는다. 변경·오류가 있으면 종료 코드 1을 반환한다. 개선으로 생긴 변경도 포함하므로 원본을 보고 판정한다.

비교용 보고서는 `--compare-windows`나 `--strict-lines`를 붙이지 않은 실행에서 만든다. 두 옵션은 각각 기준과의 차이, 저장 전후의 차이를 오류로 기록한다. 변경 전후의 차이만 분리하려면 정상 측정을 마친 보고서가 필요하다. `sourceTree`는 실행 당시 Git의 `HEAD:src`이며 아직 커밋하지 않은 파일 변경까지 구별하지는 않는다. 수정한 파일과 실행 명령을 별도로 기록한다.

### Windows용 Word가 있는 PC에서 기준을 채우는 순서

1. A의 원본 DOCX와 C의 변환 DOCX를 각각 읽기 전용으로 연다. 시험에 사용한 운영체제, **Word 제품·빌드**, 설치 글꼴의 파일 버전, 호환 모드, 프린터와 용지·배율, 변경 내용 표시, 필드 갱신 조건을 기록한다. 같은 조건의 Mac용 Word 결과도 별도 열에 둔다.
2. Word가 [전체 쪽을 다시 계산](https://learn.microsoft.com/en-us/office/vba/api/word.document.repaginate)한 뒤 [인쇄 품질로 전체 PDF를 출력](https://learn.microsoft.com/en-us/office/vba/api/word.document.exportasfixedformat)한다. 같은 파일의 Studio PDF 및 B 원본과 비교한다. 원본은 덮어쓰지 않는다. Word 웹판과 Windows·Mac 데스크톱 결과는 서로 다른 기준으로 관리한다.
3. 첫 차이를 `파일 SHA-256 → 구역 → 본문/각주/머리글 → 표·셀 경로 → 문단 → 줄 시작·끝 → 쪽` 순서로 좁힌다. PDF에서 문자열이 반복되면 전후 문맥과 셀 위치로 대응한다. 찾지 못한 줄은 미대응으로 센다. 공백을 지운 문자열만으로 동일 판정을 내리지 않는다.
4. C가 **Studio에서만** 맞으면 Word가 읽을 `w:pgSz`, `w:pgMar`, `w:rFonts`, `w:spacing`, `w:ind`, `w:tblGrid`, `w:tcMar`, `w:trHeight`, `w:cantSplit`, `w:tblHeader` 순으로 확인한다. 그 뒤 Word에서 별도 DOCX 사본을 한 번 더 저장해 Studio로 되돌린다. 전용 메타데이터가 사라져도 글자·표·그림과 명시적 구분이 보존되어야 한다.
5. Windows용 Word와 Mac용 Word가 서로 다른 경우를 기록한다. 공통 엔진은 **기기마다 동일한 규칙 하나**를 골라야 한다. Word로 작성된 문서는 Windows용 Word를 우선 비교 기준으로 삼고, HWP 변환본은 원본의 줄·표와 편집 가능성을 먼저 지키는 방안을 제안한다. 어느 쪽의 차이도 점수에서 숨기지 않는다. 다른 기기에서 열었다는 이유로 규칙을 바꾸지 않는다.

### 수정 위치 결정표

| 관찰 | 변경할 계층 | 반드시 함께 확인할 항목 |
|---|---|---|
| A와 B 모두 동일한 글꼴·문자에서 같은 방향으로 어긋남 | 공통 글꼴 선택, 글자 폭, 반올림, 줄 경계 | A·B·C 전부와 4개 기기의 첫 차이 |
| A에서 자동 줄 간격만 어긋나고 B의 고정 줄 높이는 맞음 | DOCX 스타일 해석과 자동 행간 정책 | HWP 고정 줄 높이, Word 고정·최소 행간이 그대로인지 |
| B만 원본의 셀 폭·밀린 줄과 어긋남 | HWP 속성 추출 또는 원본 근거 적용 | 일반 DOCX에서 동일 모양 표가 바뀌지 않는지 |
| B는 맞고 C에서 두 앱 모두 밀림 | DOCX 기록 단위, 누락한 표준 속성 | 내보낸 XML과 Studio 재열기 입력의 첫 차이 |
| B와 C의 Studio는 맞고 Word에서만 밀림 | Word가 해석하는 표준 속성, 글꼴 유무 | 전용 힌트를 제거한 시험 사본, Word에서 저장한 사본 |
| 배치 결과는 같고 특정 기기에서 표시·커서만 어긋남 | 해당 기기의 그리기, 좌표 변환, 입력 처리 | 배치 지문과 저장된 문서가 바뀌지 않는지 |

예를 들어 Word의 `w:lineRule="auto" w:line="276"`은 기본 한 줄 높이의 1.15배다. `exact`와 `atLeast`의 276은 13.8pt로, 각각 고정값과 최솟값이다. [Word 줄 간격 단위](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines.line?view=openxml-3.0.1)에 맞춰 이 세 경우를 구분한다. HWP에서 마지막 줄 높이가 14.7 CSS px인 셀에 1.15를 다시 곱하면 안 된다.

[Word와 HWP 행간을 함께 검증하는 테스트](../tests/word-hwp-line-independence.spec.ts)는 이 네 문단을 같은 표에 넣고 실제 `createPrintLayout`으로 배치한다. Word 자동 행간을 1.15배에서 1.5배로 바꿔 다른 세 문단이 그대로인지 확인한다. 이어 HWP 마지막 줄 높이만 14.7에서 17 CSS px로 바꿔 Word 세 문단이 그대로인지 검사한다. 끝으로 원래 입력을 다시 조판해 캐시에 이전 값이 남지 않는지 확인한다. 이 시험은 형식 해석이 끝난 인쇄 입력부터 시작한다. 실제 HWP·DOCX 입출력은 위의 파일 검사로 검증한다.

```sh
npx playwright test tests/word-hwp-line-independence.spec.ts tests/hwp-authored-cell-terminal.spec.ts tests/word-line-metrics-capacity.spec.ts
```

## 공통 엔진의 입출력

새 코드는 `src/layout/` 아래에 두는 안이다. 아래 이름은 구현 시 제안하는 경계다. 기존 [문서 모델](../src/types.ts)을 편집·저장의 원본으로 유지한다.

```text
HWP/HWPX 원본 정보 ─┐
DOCX 속성과 스타일 ─┼→ normalize → shape → breakLines → paginate → LayoutPlan
신규 문서와 편집 ───┘                                      ├→ 편집·커서·선택
                                                          ├→ 태블릿 읽기
                                                          └→ 미리보기·인쇄·PDF
```

| 제안 모듈 | 책임 |
|---|---|
| `normalize.ts` | 문서 트리와 원본 속성에서 상속이 끝난 구역, 문단, 문자 구간, 표, 그림과 문서 내 위치를 만든다. |
| `units.ts` · `fonts.ts` | 단위와 반올림 규칙을 통일하고, 번들 파일에서 쓸 글꼴과 버전을 고른다. |
| `shape.ts` · `break-lines.ts` | 문자 묶음별 글리프, 다음 글자까지의 거리, 줄바꿈 후보, 줄 끝, 기준선과 커서 위치를 계산한다. |
| `tables.ts` · `paginate.ts` | 셀과 행 크기, 표 분할, 구역·단·각주·떠 있는 개체를 처리해 쪽을 확정한다. |
| `plan.ts` · `layout-worker.ts` | 변경되지 않는 결과, 취소·증분 계산, 비교용 지문을 관리한다. |
| `editor-projection.ts` · `print-projection.ts` | 계산된 배치를 화면 좌표나 인쇄 좌표로 바꾼다. 표시 결과를 재측정해 새로운 쪽 경계를 정하지 않는다. |

```ts
// 핵심 필드만 나타낸 설계 예시. 좌표 원점은 각 용지의 왼쪽 위다.
type Emu = number
type SourceRange = { story: string, path: number[], from16: number, to16: number }
type Line = {
  source: SourceRange, page: number, column: number,
  x: Emu, baseline: Emu, advance: Emu, height: Emu,
  reason: 'wrap' | 'hard' | 'paragraph' | 'source' | 'emergency',
  runs: { fontId: string, glyphs: number[], cluster16: number[], x: Emu[], y: Emu[] }[]
}
type RowFragment = {
  tablePath: number[], row: number, part: number, repeatedHeader: boolean,
  page: number, top: Emu, bottom: Emu, cells: SourceRange[]
}
type LayoutPlan = {
  revision: number, inputHash: string, rulesHash: string, fontPackHash: string,
  pages: { width: Emu, height: Emu, lines: Line[], rows: RowFragment[] }[]
}
```

- `SourceRange`는 본문, 머리글, 바닥글, 각주, 글상자를 구분한다. 구역·표·셀·문단 경로는 같은 문서 상태에서 안정적이어야 한다. 난수 ID, 화면 DOM 순서, 파일명과 작성 시각을 비교 키에서 뺀다. 쪽 번호는 1부터, 문자 범위는 문단 안 UTF-16의 `[from16, to16)`로 약속한다. 표와 단락이 다시 나뉘어도 원래 위치를 유지한다.
- 줄마다 **문자 범위**와 **시각적 출력 순서**를 둘 다 유지한다. ProseMirror의 문서 위치는 문단 경계·그림·강제 개행 등의 노드 크기도 포함하므로, 문서 위치와 원문 오프셋을 잇는 표가 필요하다. 쪽 번호, 표 머리행 복제, 줄 끝에 그린 자동 하이픈은 본문 위치를 중복 소비하지 않는다.
- 입력은 원본 문자, 유효 서식, 언어·방향, 호환성 정책, 원본 근거, 그림의 고정 크기, 글꼴 묶음과 규칙 버전이다. `navigator.platform`, `devicePixelRatio`, 브라우저 언어, 창 폭, 보이는 쪽, 화면 확대율, 로컬 글꼴 로드 순서를 입력에서 뺀다.
- 엔진 코드는 Worker와 Node에서 DOM 없이 실행할 수 있어야 한다. `getBoundingClientRect()`, `Range.getClientRects()`, `canvas.measureText()`, 시스템 폰트 조회는 기존 경로의 비교와 표시 진단에만 남긴다.

## 줄과 쪽을 계산하는 규칙

### 1. 길이는 EMU 정수로 통일한다

DOCX 그림 좌표에 쓰이는 EMU를 내부 길이 단위로 쓰면 아래 문서 단위를 정수 비율로 변환할 수 있다. 화면·글꼴 엔진에서 나온 소수는 입력 단계에서 분수로 변환한다.

| 길이 | EMU | 변환 예 |
|---|---:|---|
| 1 mm | 36,000 | A4 세로 7,560,000 × 10,692,000 |
| 1 pt | 12,700 | 11 pt = 139,700 |
| 1 twip | 635 | 20 twip = 1 pt |
| 1 HWPUNIT | 127 | 5 HWPUNIT = 1 twip |
| 1 CSS px | 9,525 | 문서 기준 96 px = 1인치 |

- 원본 정수 → EMU로 한 번만 변환한다. `Math.round(mm) → px → twip` 같은 왕복을 피한다. [activeHwpHorizontalMargin과 activeDocxPrintPaper](../src/types.ts)처럼 사용자가 여백·용지를 수정했으면 수정값을 우선한다.
- 글꼴 설계 단위에서 폭을 구할 때 `advance × fontSizeEmu / unitsPerEm`의 나머지를 누적한다. 장평, 자간, 커닝의 적용 순서를 고정한다. 누적한 위치를 반올림한 뒤 인접 위치를 빼서 각 글자의 폭을 얻는다. 글자마다 독립 반올림해 합치지 않는다.
- 공통 좌표를 정수로 확정할 때는 가장 가까운 값을 쓰고 정확한 절반은 0에서 먼 쪽을 택한다. 음수도 같은 규칙이다. 계산 중 정수 범위를 초과할 수 있는 곱셈은 `BigInt`나 범위 검사를 쓴다. DOCX에 내보낼 때 필드별로 요구되는 반올림과 기존 음수 자간 규칙은 별도 변환기로 시험한다.
- 화면 좌표는 배치가 끝난 후 `emu / 9525 × 문서 확대율`로 구한다. 캔버스의 실제 픽셀 수에만 기기 배율을 반영한다. 브라우저가 이미 반영한 DPI를 재적용하지 않는다. 확대 100% → 150% → 100%에서 원래 결과 지문이 같아야 한다.

### 2. 글꼴 파일과 글자 배치 코드를 고정한다

1. [현재 글꼴 자산 목록](../src/assets/fonts/SOURCES.json), [한글 대체 글꼴 CSS](../src/korean-font-fallbacks.css), `@fontsource/noto-sans-kr`와 `@fontsource/noto-serif-kr`를 출발점으로 한다. 배포 가능 범위를 확인한 뒤 파일별 SHA-256, 서체·굵기·기울기, 가변 축, 포함 문자 범위, 대체 순서, 라이선스를 버전으로 묶는다. CSS에 적힌 글꼴 이름만 같아서는 충분하지 않다.
2. 문서에 기록한 원래 글꼴 이름은 보존한다. 공통 모드에서는 모든 기기가 동일한 파일을 쓸 수 있는 글꼴만 선택한다. 한 기기에만 설치된 바탕·휴먼명조·맑은 고딕·AppleMyungjo가 먼저 선택되면 안 된다. 로컬 원본 서체를 요구하는 별도 모드는 동일 조판 보장 범위에서 구분한다. 대체한 서체와 적용 범위는 문서 진단에서 확인하게 한다.
3. 같은 버전의 [HarfBuzz](https://harfbuzz.github.io/what-is-harfbuzz.html)를 같은 WASM 빌드로 실행하는 안을 권한다. 같은 글꼴 바이트에서 글리프 번호와 위치를 얻는다. 방향·언어·문자 체계·글꼴 기능·가변 축·커닝·합자 규칙을 명시한다. 기기별 픽셀 맞춤과 합성 굵기 때문에 문서 폭이 바뀌지 않도록 설계 단위로 계산한다. HarfBuzz가 문서의 줄과 쪽을 골라 주지는 않는다.
4. 글꼴 대체는 한글 자모 조합, 결합 부호, 이모지 시퀀스를 쪼개지 않는 단위로 수행한다. 분할된 웹폰트는 필요한 문자 범위의 파일을 먼저 준비한다. 누락된 파일이 있으면 같은 순서의 고정 대체 글꼴을 시도하고, 어떤 기기에서만 임의 로컬 글꼴로 계산한 결과를 공통 결과로 확정하지 않는다.
5. 그릴 때도 같은 글리프 번호와 위치를 사용한다. 첫 단계는 줄 상자별로 자동 줄바꿈을 끄고 DOM의 폭과 잉크를 비교한다. 브라우저가 재배치하는 문자 구간은 고정 위치의 글리프를 그리는 경로로 옮긴다. 인쇄는 전체 쪽 이미지화로 끝내지 않고 글자 선택·검색, 접근성, 원본 유니코드 대응과 그림 해상도를 검증한다.

### 3. 줄 끝은 문단의 원문 위치로 계산한다

- [Unicode UAX #29](https://www.unicode.org/reports/tr29/)의 문자 묶음, [UAX #14](https://www.unicode.org/reports/tr14/)의 줄바꿈 후보, [UAX #9](https://www.unicode.org/reports/tr9/)의 양방향 처리, [한글 조판 요구사항](https://www.w3.org/TR/klreq/)을 구현 기준으로 삼는다. 코드와 데이터 버전을 고정한다. 실행 기기의 `Intl.Segmenter` 기본 언어·버전에 결정권을 주지 않는다.
- 한글 음절/어절 단위, 영문 단어, 숫자·통화·단위, 여는/닫는 문장부호, 줄바꿈 방지 공백, 소프트 하이픈, 명시적 개행, 문단 끝 공백을 각각 구분한다. 하이픈 사전이나 언어 정보가 없을 때의 동작도 고정한다. 스타일 구간이 바뀌는 위치가 곧 줄바꿈 후보는 아니다.
- [글리프와 원문 연결](https://harfbuzz.github.io/working-with-harfbuzz-clusters.html)을 유지한다. UTF-8 바이트, 유니코드 코드 포인트, UTF-16 오프셋을 혼용하지 않는다. 예를 들어 `가A👍🏽나`에서 문자 묶음 경계는 UTF-16 기준 `0, 1, 2, 6, 7`이다. 2와 6 사이에 줄 끝이나 커서를 만들지 않는다. 동일하게 보이는 NFC/NFD 한글도 원문에 되돌아갈 수 있어야 한다.

```text
한 줄을 배치할 때
  단·셀의 내부 폭에서 들여쓰기, 번호, 떠 있는 개체가 차지하는 영역을 제외한다.
  다음 강제 개행까지 문단 방향과 금칙을 적용한 후보를 만든다.
  누적 글자 폭으로 마지막으로 들어갈 후보를 찾는다. 정확히 맞으면 그 줄에 둔다.
  줄 경계에 따라 연결형·커닝·합자가 바뀌는 구간은 다시 계산한다.
  넘치면 앞 후보로 되돌아가며, 허용된 다음 후보도 들어가는지 확인한다.
  후보가 하나도 없으면 정책에 따라 긴 단어를 문자 묶음 단위로 나눈다.
  하나의 묶음조차 안 들어가면 잘라 버리지 않고 넘침을 기록하고 한 묶음은 소비한다.
  정해진 줄의 양쪽 맞춤, 기준선, 선택 영역과 커서 좌표를 만든다.
```

가운데·오른쪽·소수점 탭은 다음 탭이나 강제 개행 전까지의 실제 폭을 먼저 구한다. 양쪽 맞춤의 남은 정수 단위는 쓰기 방향에 맞춰 순서대로 배분한다. 글자 진행 폭과 실제 그림이 차지하는 영역을 따로 본다. 이탤릭의 끝, 밑줄, 윗첨자가 셀 경계에서 잘리는지도 확인한다.

### 4. HWP 원본 근거는 수정하지 않은 범위에서만 사용한다

- [HwpSourceWrap](../src/hwp-text-advances.ts)의 `ends`는 정규화된 글자 수를 사용하는 경우가 있다. [HwpCellInk](../src/hwp-cell-ink.ts)의 `lines`는 원문 UTF-16 위치다. `normalizeHwpWrapText`가 공백 등을 제거하므로 `ends`를 그대로 문자열 인덱스로 쓰면 안 된다. 변환할 때 원문 대응표를 만들고 중의적이면 근거를 폐기한다.
- 원문 지문, 스타일, 유효 글꼴, 글자 크기, 장평·자간, 셀 폭·여백, 병합 범위, 들여쓰기와 강제 개행을 확인한다. 모두 맞고 실제 글자와 양쪽 커서가 들어갈 때만 원본 줄 끝을 우선한다. 원본에 없는 공백, 강제 개행, 축소 서식을 넣어 쪽수만 맞추지 않는다.
- 글자를 입력하면 그 문단과 영향을 받는 뒷부분만 다시 계산한다. 셀 폭을 바꾸면 해당 열과 병합 셀을 함께 무효화한다. 서식만 바꿔도 근거를 재검사한다. 실행 취소로 조건이 돌아오면 근거를 다시 사용할 수 있다. [기존 편집기 처리](../src/hwp-text-advance-editor.ts)를 회귀 시험으로 남긴다.
- 일반 DOCX 문단에는 HWP 근거가 없다. HWP에서 변환한 DOCX 안에서도 새 문단과 변경된 셀은 현재 유효한 표준 서식으로 조판한다. 문서 전체에 HWP 보정을 계속 적용하지 않는다.

### 5. 표·그림·쪽 경계를 같은 순서로 확정한다

1. `PageSettings`와 구역 설정으로 물리적 용지, 방향, 제본 여백, 첫 쪽/홀짝 머리글·바닥글, 본문과 단을 계산한다. 표시 쪽 번호와 물리적 쪽 인덱스를 구분한다. 이어지는 구역, 홀수/짝수 시작에 필요한 빈 쪽, 명시적 쪽·단 나눔을 보존한다.
2. 문단 앞뒤 간격, 목록, 첫 줄·내어쓰기와 줄 높이를 계산한다. 기준선 위·아래 길이는 같은 글꼴 표와 문서 정책에서 얻는다. 크기가 같은 숫자와 한글을 섞었을 때 기본 줄 높이를 중복 가산하지 않는다. 빈 문단과 끝의 강제 개행도 원문에 있을 때만 소비한다.
3. 열 너비와 병합 범위를 먼저 확정하고, 공유 테두리는 한 번만 계산한다. 각 셀의 내부 폭에서 문단·중첩 표를 배치한다. 셀 최대 필요 높이, 행 최소·고정 높이, 세로 병합 제약을 순서대로 적용한다. 부족한 높이와 남은 폭의 배분 순서를 고정한다.
4. 행 분할 허용 여부, 다음 문단과 함께, 문단 묶음, 첫·끝 줄 수를 검사한다. 반복 머리행을 먼저 예약하고 적어도 본문 한 조각이 들어갈 때 붙인다. 다음 쪽에 복제한 머리행은 본문으로 두 번 저장하지 않는다. 한 쪽보다 큰 분할 금지 행은 [Word의 행 분할 규칙](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.cantsplit?view=openxml-3.0.1)을 고려해 한 번 이동한 뒤 빈 쪽에서도 넘치면 허용 가능한 셀 경계에서 나눈다.
5. 그림 크기는 문서에 기록된 물리 크기를 우선한다. 문단·단·쪽 기준 앵커와 본문 회피 영역을 계산한다. 각주가 들어오면 그 쪽의 사용 가능 높이를 줄이고 참조가 이동한 지점부터 다시 배치한다. 쪽수 필드의 자릿수 변화도 검사한다.
6. 같은 배치 상태가 반복되면 중단하고 앞에서 확인한 안전한 분할점으로 돌아간다. 빈 페이지를 무한 생성하지 않는다. 지원하지 않는 개체는 원문을 보존하고 해당 구역의 기존 경로로 되돌린 뒤 이유와 범위를 기록한다. 기존 경로가 섞인 결과를 공통 조판 통과로 집계하지 않는다.

## 편집과 출력이 다시 갈라지지 않게 하기

### 편집, 한글 입력과 터치

- ProseMirror는 문서·선택·실행 취소를 소유한다. 조판기는 원문 범위에 줄과 쪽의 위치만 붙인다. 자동 줄바꿈과 쪽 사이 빈 공간은 표시용 장식이다. [편집 장식](../src/editor-layout-decorations.ts)이 글자나 빈 문단을 추가하거나 저장 필요 상태를 바꾸지 않게 한다.
- 포인터 → 용지 좌표 → 줄 → 가장 가까운 문자 묶음의 앞/뒤 순서로 위치를 찾는다. 한 위치가 두 줄의 끝과 시작을 겸할 때 커서가 어느 줄에 붙는지 별도로 보관한다. 글꼴 대체와 배율 변경 후에도 첫 글자, 줄 끝, 표 경계에서 클릭·드래그·복사가 원문 범위와 맞아야 한다.
- 한글 IME 조합 중에는 활성 입력 노드를 교체하거나 쪽 간격 장식을 다시 붙이지 않는다. 기존 `view.composing` 검사와 `compositionend` 처리를 유지한다. 조합이 확정되면 한 번의 편집으로 다시 계산하고 선택과 스크롤을 복원한다. 직접 글리프를 그리는 단계에서도 입력기 후보 창의 기준점, 접근성 트리와 클립보드는 원문에 연결한다.
- Android 태블릿의 세로/가로 전환, 분할 화면, 핀치 줌, 키보드 표시에는 보기 변환만 갱신한다. 사용자가 용지 방향이나 여백을 바꾼 경우에만 해당 구역을 다시 조판한다. 화면에 없는 쪽을 그리지 않아도 전체 문서의 쪽 경계는 같다.

### 계산 비용과 실패 처리

1. 글꼴 파일·문자 구간·유효 서식·문맥으로 글리프 배치를 캐시한다. 줄바꿈 캐시에는 셀·단의 내부 폭과 첫 줄/후속 줄의 차이도 포함한다. 글꼴 묶음, 규칙, 문서 호환성 옵션이 바뀌면 해당 캐시를 버린다.
2. 편집한 문단에서 다시 시작하되 다음 문단과 묶인 앞 문단, 같은 병합 셀, 줄을 가로막는 그림과 각주도 포함한다. 다음 쪽의 시작 위치와 남은 표·각주·목록 번호·부동 개체 상태가 모두 같아지면 이전 결과를 이어 쓴다. 전체 재계산 결과와 같다는 자동 검사가 필요하다.
3. Worker 요청마다 문서 버전과 취소 신호를 붙인다. 오래된 계산은 화면에 반영하지 않는다. 163쪽 취업규칙과 146쪽 예산서에서 첫 쪽 표시, 전체 완료, 한 글자 수정 후 안정화, 메모리 사용량을 구분해 측정한다. [기존 작업 중단·재개 처리](../src/editor-layout-task.ts)와 함께 검증한다.
4. 인쇄는 특정 문서 버전의 전체 계산을 끝낸 뒤 시작한다. 편집 중간 결과와 다음 버전의 각주·표를 섞지 않는다. 예외·취소·창 닫기 때 임시 DOM과 글꼴·이미지 자원을 정리한다. 오류나 대체 글꼴 안내는 기존 비차단 상태 표시를 사용한다.

### DOCX 저장과 PDF 인쇄

`exportDocx`에는 원문 모델과 표준으로 표현할 수 있는 속성을 전달한다. 폰트 이름과 원본 문자, 줄·단·쪽의 명시적 구분, 여백·그림·표 구조를 보존한다. 자동 줄 끝마다 `w:br`을 삽입하거나 모든 표 높이를 고정하지 않는다. [w:lastRenderedPageBreak](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.lastrenderedpagebreak?view=openxml-3.0.1)는 직전 조판의 관찰값이다. 사용자가 입력한 강제 쪽 나눔으로 읽지 않는다.

저장은 **DOCX만**, PDF는 인쇄 경로만 유지한다. `LayoutPlan`, 진단 JSON, 보정된 글리프 위치는 사용자 저장 형식에 추가하지 않는다. 전용 원본 힌트는 기존 검증을 거쳐 선택적으로 복원하고 글자·폭·스타일이 바뀌면 다시 계산한다. 저장 → 재열기 → 재저장 때마다 반올림 오차가 커지지 않는지 확인한다.

PDF는 공통 결과에서 용지별 좌표를 사용한다. 인쇄용 브라우저가 문단을 다시 자동으로 나누거나 전체 용지를 ‘맞춤’으로 줄이지 않도록 한다. [Electron 출력](../electron/main.cjs)과 [Android 인쇄](../src/android/printing.ts) 각각에서 실제 PDF 종이 크기, 쪽수, 첫 줄·마지막 줄, 여백, 그림, 잘림과 글자 검색을 확인한다.

## 구현 순서와 통과 기준

### 첫 구현의 완료 조건

**첫 변경은 ‘같은 문단을 네 기기에서 같은 줄로 끊을 수 있는가’에 집중한다.** 기존 Windows 보정을 유지한 상태에서 결과만 비교하는 개발용 경로로 시작한다.

1. `src/layout/units.ts`, `normalize.ts`와 비교용 출력 형식을 먼저 만든다. 테스트에서 원문과 정규화된 입력을 고정하고 `1 mm`, `1 twip`, `1 HWPUNIT`, 음수 자간, 나머지 배분과 정확한 폭의 경계값을 검증한다.
2. 일반 한글·영문·숫자 혼합 문단과 고정 폭 셀 하나를 선택한다. 비교할 OS가 같은 글꼴 바이트와 같은 규칙을 받는지 기록한다. 임의의 두 기기에서 입력 지문이 다르면 글리프 측정보다 먼저 가져오기 차이를 수정한다.
3. `shape → breakLines`를 구현한다. 앞뒤 공백, 조합 중 한글, 분해된 자모, 이모지, 금칙, 긴 URL, 탭, 강제 개행을 추가한다. 폭을 1 EMU 줄이거나 늘린 시험에서 경계가 바뀌는 정확한 이유를 설명할 수 있어야 한다.
4. 테스트마다 `inputHash → fontPackHash → 문자별 누적 폭 → 줄 끝 → 쪽 경계` 순으로 최초 불일치를 남긴다. 로그에는 기본적으로 문장 원문을 남기지 않는다. 동일 입력·규칙에서 순수 계산의 정수 결과는 허용 오차 0으로 비교한다. 기존 편집 화면과 인쇄 결과에는 회귀가 없어야 한다.

### 이후 변경 단위

| 순서 | 적용 범위 | 완료를 확인할 표본과 조건 |
|---|---|---|
| 1 | 한 단 본문과 고정 폭 셀 | 위 첫 구현. 글꼴 로딩 순서와 화면 확대를 바꿔도 경계 불변 |
| 2 | 단일 구역 페이지, 편집·출력 공유 | 계약서 6쪽·동의서 2쪽, 각 쪽 첫·끝 본문, 서명란, 체크칸, 줄 끝 커서 확인 |
| 3 | 반복 머리행·병합 셀·행 분할 | 가로 양식 두 파일의 본문 24행이 각각 정확히 한 번 등장. 예산서 146쪽, 취업규칙 163쪽 유지 |
| 4 | 구역·단·각주·번호·그림·글상자 | 시험지, 공고, 매뉴얼과 가계금융 양식. 공백·문구·그림 누락 및 새 겹침 0건 |
| 5 | Word 기본 규칙과 변환 DOCX 동시 검증 | A·B·C 각각 저장 2회와 재열기, Word를 거친 사본, 실제 PDF 대조. 새 차이가 생기면 원인 계층으로 되돌아간다. |
| 6 | 기본 활성화 및 이전 보정 정리 | 네 기기 실측과 편집·접근성 검사 통과 후 해당 범위의 OS별 보정을 하나씩 제거한다. 적용 전후 입력과 결과를 보관한다. |

### 네 플랫폼에서 같은 결과인지 판정하기

| 환경 | 실기기에서 바꿔 볼 조건 |
|---|---|
| Windows 설치본 | 표시 배율 100%·125%·150%, 서로 다른 배율의 모니터 이동, 기본 프린터와 PDF 인쇄 |
| macOS 앱 | Retina·외부 모니터, 로컬 원본 서체 유무, 트랙패드 확대, 한글 조합, PDF 인쇄 |
| Linux 설치본 | 기본 글꼴이 다른 환경, 한글 추가 글꼴 유무, 배율과 한글 입력기, PDF 인쇄 |
| Android 태블릿 앱 | 실제 WebView 버전, 가로·세로, 화면 분할, 시스템 글자 크기, 소프트/하드웨어 키보드와 인쇄 서비스 |

- **같은 문서인지** 원본 SHA-256, 앱 커밋, 조판 규칙·글꼴 묶음 버전부터 확인한다. HWP와 HWPX는 각각 독립된 입력이다. 예를 들어 `household-finance.hwp`는 58쪽, `household-finance.hwpx`는 59쪽이다. 두 파일을 억지로 같은 쪽수로 만들지 않는다.
- **같게 배치했는지** 물리 쪽 번호, 구역·단, 문단 경로, UTF-16 줄 시작·끝, 표 행 조각·셀의 원문 범위, 반복 머리행, 그림 앵커, 각주 위치를 비교한다. 키를 고정된 순서로 직렬화하고 임의 ID·기기명·소요 시간은 제외한다. 편집, 미리보기, 인쇄와 재열기에서 각각 비교한다.
- **같은 오류를 반복하지 않는지** 원본 HWP와 같은 판본의 독립 PDF, 실제 Word 기준본을 따로 대조한다. 원본 글자·그림·표 손실, 겹침·잘림, 빈 쪽의 임의 삭제, 강제 개행 추가는 허용하지 않는다. 자동 검사에 빠진 문단과 지원하지 않는 기능의 수를 공개한다.
- **수정 후에도 맞는지** 마지막 줄에 한 글자를 추가하고 삭제한다. 열 너비와 글꼴을 바꾸고 실행 취소·다시 실행한다. 한글 조합 중 인쇄 요청과 저장을 검사한다. 수정된 범위의 재배치와 이전 상태 복구가 모든 환경에서 같아야 한다.
- **변경을 받아들일지** 일반 DOCX, HWP 원본, 변환 DOCX의 실패 목록을 분리한다. 한쪽 점수의 상승으로 다른 쪽의 새 실패를 상쇄하지 않는다. 기존 차이를 해소한 경우에만 해당 기대값을 근거와 함께 검토한다. 브라우저에서 플랫폼 값만 바꾼 시험은 실기기 통과로 올리지 않는다.

Mac에서 다음 변경을 공유할 때는 **사용한 커밋과 운영체제, 글꼴 묶음 버전, A·B·C별 통과 수, 처음 달라진 문서·쪽·문단·원인, 미검증 환경**을 함께 적는다. 공통 엔진의 효과와 기기별 표시 문제를 다음 작업자가 분리해 확인할 수 있다.
