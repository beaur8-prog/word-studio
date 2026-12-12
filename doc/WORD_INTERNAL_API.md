# Word Studio 내부 API 구조

**v0.1 · 2026-12-12 · 적용 범위는 편집기 내부**

사용자가 리본, 단축키, 말로 같은 수정을 요청하면 같은 문서 명령을 실행하고 같은 실행 취소 기록을 남긴다. 장기 목표는 **사용자가 만들 수 있는 문서 상태를 내부 API에서도 모두 만들고 확인하는 것**이다. 기능 대응 여부는 버튼 수 대신 같은 입력에서 문서, 화면, 출력, 이력이 동일한지로 판단한다.

[현재 사용법](#today) · [기능 대응표](#coverage) · [명령과 상태](#commands) · [확장 순서](#next) · [외부 연결 설계](WORD_STUDIO_API_MCP_DESIGN.md)

<a id="today"></a>

## 1. 지금 사용할 수 있는 범위

[찾기·바꾸기 화면](../src/App.tsx)이 새 내부 API의 첫 사용자다. 나머지 리본과 단축키는 기존 경로를 유지한다. 아래 코드에는 앱 내부의 편집기 인스턴스가 필요하다. 네트워크, 전역 객체, Electron IPC, MCP로 공개되는 기능은 없다.

```ts
import { createWordApi } from './api';

const word = createWordApi(editor);
const results = word.read.find('검토 대상');
const plan = word.edits.plan([{
  op: 'word.replaceMatches',
  results,
  expectedCount: 2,
  text: '완료 항목',
}]);

if (plan.ok) {
  // 미리보기에서 plan.value.changes를 확인한 뒤 확정한다.
  const result = word.edits.commit(plan.value);
  if (result.ok) console.log(result.value.changedCount);
}
```

| 호출 | 지금 보장하는 동작 |
|---|---|
| `read.find(query)` | 본문의 텍스트 블록과 표 안에서 대소문자를 구분하지 않는 리터럴 검색. 결과는 문서 순서이며 선택과 포커스를 바꾸지 않는다. |
| `word.replaceText` | 검색 결과, 0부터 시작하는 인덱스, 실제 원문 `expectedText`와 새 문자열을 받는다. 한 곳만 변경한다. |
| `word.replaceMatches` | 해당 검색 결과의 전체 개수가 `expectedCount`와 일치할 때만 일괄 교체한다. 빈 문자열은 삭제다. |
| `edits.plan(operations)` | 한 본문을 기준으로 대상, 기대값과 중복 범위를 검증한다. 실제로 바뀌는 항목의 원문과 변경안을 읽기 전용으로 돌려준다. |
| `edits.commit(plan)` | 발급한 인스턴스에서 본문과 편집 가능 상태를 다시 확인한다. 뒤에서부터 하나의 트랜잭션으로 적용하며 실행 취소 한 번으로 복원한다. |

기존 편집 화면에서는 사용자가 ‘바꾸기’를 누르는 동작이 확정 의사이므로 계획과 적용을 연속 호출한다. 검토를 원하는 내부 호출자는 두 호출 사이에 `changes`를 보여 줄 수 있다. 읽기와 계획만으로 문서가 바뀌지 않는다. 실제 적용은 기존 복구 저장 절차로 이어지며 파일 저장을 따로 실행하지 않는다.

**현재 경계** — 검색 결과와 계획은 같은 API 인스턴스에 속한다. 불변 본문 객체를 기준으로 검사하므로 선택·스크롤은 이동해도 되고 본문 교체 후에는 다시 검색해야 한다. 이 검사만으로 제목·메모·페이지 설정까지 포괄하는 버전을 보장할 수 없다. 검색은 한 텍스트 블록 안에서 이루어진다. 머리글과 바닥글, HWP 원본은 포함하지 않는다. 혼합 서식을 걸치는 교체에는 기존 편집기의 서식 처리 규칙을 사용한다. 부분 서식 보존이 필요한 외부 자동화는 추가 검증 뒤에 개방한다.

### 소스와 책임

| 위치 | 책임 |
|---|---|
| [src/api/contract.ts](../src/api/contract.ts) | 계획·적용·결과·오류 타입. 다른 편집 엔진에서 재사용할 때도 본문 구조를 가정하지 않는다. |
| [src/api/index.ts](../src/api/index.ts) | `createWordApi(editor)` 진입점, 검색 결과와 계획의 소유권, 재검증과 적용 |
| [src/api/text.ts](../src/api/text.ts) | 워드 텍스트 연산의 입력, 검색, 변경 전후 값 |
| [src/document-history.ts](../src/document-history.ts) | 본문과 페이지 설정·메모를 복원하는 기존 실행 취소 기록 |
| [tests/word-api.spec.ts](../tests/word-api.spec.ts) | 실제 편집기에서 API 직접 호출, 적용 전후 상태와 잘못된 요청 검사 |

<a id="coverage"></a>

## 2. 워드 기능과 내부 API 대응표

아래는 데스크톱의 [리본과 파일 화면](../src/App.tsx), [표 메뉴](../src/TableContextMenu.tsx), [편집 확장](../src/extensions.ts), [데스크톱 연동](../src/desktop.d.ts)을 기준으로 작성한 이관 목록이다. **‘연결’만 현재 새 API를 통해 실행된다.** ‘이관’은 기존 기능, ‘확장’은 추가로 설계하거나 엔진 지원을 확인해야 하는 기능이다. 편집 명령의 `word.` 접두사는 표에서 생략했다.

| 기능 | 조회 또는 실행할 명령 | 확인할 결과 | 상태 |
|---|---|---|---|
| 본문 찾기, 한 곳과 전체 바꾸기 | `read.find`, `replaceText`, `replaceMatches` | 정확한 원문·건수, 한 번의 실행 취소 | 연결 |
| 새 문서·템플릿·열기·다른 창 | `documents.create`, `documents.open`, `documents.list` | 여는 파일과 이전 문서의 편집 상태 분리 | 이관 |
| 제목·저장·사본·복구 | `setTitle`, `files.save`, `files.saveAs`, `recovery.list`, `recovery.restore` | 원본, 복구본, 명시 저장 결과 구분 | 이관 |
| 실행 취소·다시 실행 | `history.undo`, `history.redo`, `history.inspect` | 본문과 메모·페이지 설정의 순서 보존 | 이관 |
| 선택·복사·잘라내기·붙여넣기 | `view.select`, `clipboard.copy`, `clipboard.cut`, `clipboard.paste` | 표와 이미지의 구조와 붙여넣기 범위, 클립보드 접근 권한 | 이관 |
| 입력·삭제·새 문단·페이지 나누기 | `insertText`, `deleteRange`, `splitParagraph`, `joinParagraphs`, `setPageBreak` | 입력 조합 종료, 커서·목록·표 경계 | 이관 |
| 글꼴·크기·굵기·기울임·밑줄·취소선·첨자·글자색·강조 | `read.format`, `formatText`, `clearDirectFormatting` | 부분 선택의 혼합 상태, 실제 적용값과 상속값 | 이관 |
| 정렬·줄 간격·들여쓰기·제목·글머리표·번호 | `formatParagraph`, `setIndent`, `applyStyle`, `setList` | 목록 단계와 다른 문단 보존 | 이관 |
| 기본·클래식·모던 문서 서식 | `applyDocumentStyle` | 문서 전체 영향과 예외 영역 표시 | 이관 |
| 그림·가로줄·링크·날짜·기호 삽입 | `insertImage`, `insertRule`, `setLink`, `removeLink`, `insertDate`, `insertSymbol` | 자산 출처, 표시 문구, 날짜 기준과 특수문자 | 이관 |
| 표 생성·삭제·행과 열 추가 및 삭제 | `insertBlocks`, `deleteTable`, `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns` | 변경 후 격자와 삭제될 내용 확인 | 이관 |
| 표 셀 선택·내용 변경·비우기 | `read.table`, `view.selectCells`, `setCells`, `clearCells` | 논리 셀과 병합 대표 셀, 중첩 표 구분 | 이관 |
| 병합·분할·머리글 행·열 너비·행 높이 | `mergeCells`, `splitCell`, `setHeaderRow`, `resizeColumns`, `resizeRows` | 병합 해제와 각 셀 분할 구별, 너비 합과 행 높이 검사 | 이관 |
| 셀 글자·정렬·배경·테두리·내부 여백 | `formatText`, `formatParagraph`, `formatCells`, `setCellBorders` | 선택한 셀과 면만 변경, 인접한 테두리와 출력 확인 | 이관 |
| 용지·방향·여백·머리글·바닥글·쪽 번호 | `read.section`, `setPage`, `setHeaderFooter`, `setPageNumbering` | 제본 여백, 첫 쪽·홀짝 구분, 구역별 연결 | 이관 |
| 통계·메모·해결·삭제 | `read.stats`, `read.comments`, `addComment`, `resolveComment`, `deleteComment` | 인용 위치, 본문과 메모의 복원 | 이관 |
| 제목·검색 결과 이동·현재 쪽·확대·읽기 | `read.outline`, `view.get`, `view.reveal`, `view.setZoom`, `view.setMode` | 커서와 화면 구분, 배율 조절로 내용은 불변 | 이관 |
| 미리보기·PDF·인쇄 | `layout.measure`, `outputs.prepare`, `outputs.save`, `print.request` | 실제 출력 범위, 취소·중복 방지와 인쇄 승인 | 이관 |
| DOCX·편집본·HTML·TXT 등 파일 입출력 | `files.inspect`, `documents.open`, `outputs.prepare`, `outputs.save` | 형식별 지원 방향과 손실 경고, 저장 후 재열기 | 이관 |
| HWP·HWPX 읽기·변환·저장 | `conversion.inspect`, `conversion.createCopy`, `conversion.report`, `outputs.prepare` | 원본과 사본의 관계, 누락·쪽 차이, 원본 보존 | 이관 |
| 여러 범위 교정·블록 재배치·문단 유지 | `replaceRanges`, `moveBlocks`, `duplicateBlocks`, `deleteBlocks`, `setKeepWithNext`, `setKeepLines` | 제목 고립, 문단 순서, 변경하지 않을 문구 | 확장 |
| 스타일 복사·번호 재시작·탭·구역 나누기 | `copyStyle`, `restartNumbering`, `setTabs`, `insertSectionBreak`, `setParagraphSpacing` | 직접 서식과 상속, 구역 연쇄 변경 | 확장 |
| 표의 인쇄 흐름·그림 재배치 | `repeatHeaderRows`, `setRowSplit`, `replaceImage`, `resizeImage`, `setWrap`, `setAnchor`, `setCaption` | 분할 조각, 그림 비율, 위치와 본문 가림 | 확장 |
| 원인 분석·변경안 비교·메모 답글·부분 복원 | `read.inspect`, `layout.capture`, `documents.compare`, `replyComment`, `history.revertParts` | 근거 위치, 변경 전후 차이, 이후의 사용자 수정 보호 | 확장 |

메뉴 펼치기, 대화상자 닫기, 테마와 앱 업데이트는 문서 편집 명령에서 제외한다. 화면 이동과 배율, 보기 옵션은 문서가 바뀌지 않는 별도 동작이다. 인쇄·저장·클립보드·외부 파일 열기는 실제 부작용을 가지므로 문서 편집 계획에 섞지 않는다.

<a id="commands"></a>

## 3. 앞으로 모든 명령에 적용할 규칙

### 3.1 입구와 실행 책임

```text
리본, 단축키, 표 메뉴        테스트           향후 Office MCP
        │                    │                    │
        │                    │         권한, 대상, 버전, 요청 ID 검사
        └────────────────────┴────────────────────┘
                             ↓
                 해당 창의 WordApi
    ┌───────────┬────────────┼──────────────┬─────────────┐
  read       edits         view          layout       files / outputs
  조회       계획·적용      화면 이동      배치 분석    파일·인쇄 요청
                ↓
    앱의 편집 엔진과 기존 실행 취소 기록
```

- **입력 해석** — UI가 토글과 현재 선택을 구체적인 값과 범위로 바꾼다. “굵게”는 `bold: true`로 전달한다. 혼합 상태라면 변경할 속성만 확정한다. 누른 키를 모델에 전달하거나 현재 활성 창에 키를 재생하지 않는다.
- **대상 해석** — 현재의 검색 결과 배열은 로컬 참조다. 외부 호출을 도입할 때는 문서와 버전에 묶인 `anchorId`를 내부 참조로 해석한다. 편집기 내부의 위치값과 검색 문단 전체를 외부에 넘기지 않는다.
- **한 묶음 처리** — 처리할 대상 전체를 같은 버전에서 먼저 확인한다. 연산이 늘어나면 기능별 모듈이 검증과 변경 단계를 만들고, 최종 디스패치는 한 곳에서 수행한다. 지원하지 않는 조합을 여러 번의 부분 성공으로 쪼개지 않는다.
- **상태 분리** — 문서 변경은 실행 취소 대상이다. 화면 이동은 보기 상태, 출력은 별도 작업이다. 미리보기와 검증은 편집 중인 문서의 포커스·선택·이력을 건드리지 않는다.
- **검증 가능성** — 기능 하나에 적용 전 조회, 바뀌는 값과 유지할 값, 적용 후 재조회, 실행 취소 시험을 함께 정의한다. 저장이나 인쇄처럼 되돌릴 수 없는 동작은 명시 승인과 중복 방지를 둔다.

### 3.2 말로 단계별 수정하기

> “이 표에서 오후 장소만 도서관으로 바꾸고 첫 줄은 다른 표처럼 해 줘. 나머지는 그대로 둬.”

1. `view.get`으로 보이는 쪽과 커서가 있는 쪽을 따로 읽는다. 보이는 표가 여러 개면 표 제목 또는 시간대로 구분한다.
2. `read.table`에서 ‘오후’ 행과 ‘장소’ 열의 교점을 찾는다. 참조할 다른 표와 그 표의 머리행을 읽는다. 여러 후보가 남으면 먼저 묻는다.
3. `setCells`와 `formatCells`를 하나의 계획에 묶는다. 기준 행의 문구는 복사하지 않는다. 셀 배경·글자·테두리 중 복사할 항목만 포함하고 다른 셀 값과 표 너비를 유지한다.
4. 임시 배치에서 표 경계와 쪽 수를 확인한다. 검토된 계획만 한 번 반영한다. “색깔만 다시 돌려 줘”라는 요청에는 직후 값과 현재 값을 비교하고 해당 속성의 복원안만 제시한다.

이 예시는 목표 동작이다. 지금 가능한 작업은 사용자가 검색 결과에서 특정 위치를 골라 문구를 바꾸는 단계까지다.

### 3.3 실패와 확정 기준

| 코드 | 처리 |
|---|---|
| `DOCUMENT_GONE`, `READ_ONLY`, `EDITOR_BUSY` | 닫힌 편집기, 읽기 모드, 한글 등 입력 조합 중에는 쓰기를 막는다. |
| `REVISION_CONFLICT`, `TARGET_CHANGED` | 본문이나 결과 소유자, 기대한 원문과 수량을 다시 확인한다. 같은 제목의 다른 문서에 재시도하지 않는다. |
| `OVERLAPPING_EDITS`, `INVALID_ARGUMENT`, `UNSUPPORTED_OPERATION` | 겹치는 범위, 잘못된 교체값, 지원하지 않는 연산은 반영 전에 거절한다. |
| `INVALID_PLAN` | 다른 인스턴스의 계획, 복제한 객체, 이미 사용한 계획으로 재적용하지 않는다. |

로컬 계획의 일회성 검사와 외부 요청 재시도 처리는 별개다. 향후 외부 연결 계층은 권한을 확인한 뒤 동일한 요청 ID에 기존 결과를 돌려준다. 읽기 범위 격리, 문서 전체 버전, 승인과 요청 중복 처리가 갖춰지기 전에는 이 내부 모듈을 외부로 직접 노출하지 않는다.

<a id="next"></a>

## 4. 다음 이관 순서와 완료 조건

| 순서 | 작업 단위 | 완료 판정 |
|---|---|---|
| 1 | 본문과 메타데이터 버전, 창별 선택·쪽·구역, 범위 읽기 | 같은 문서의 두 창, 원본과 사본, 구역별 인쇄 번호를 구분한다. |
| 2 | 글자와 문단 서식, 스타일, 목록, 링크 | 리본·단축키·직접 호출에서 문서 구조와 실행 취소 결과가 같다. 선택 밖의 서식은 유지된다. |
| 3 | 표·그림·쪽 배치·메모 | 표 메뉴와 리본이 같은 명령을 호출한다. 병합·셀 테두리·제목 시작 쪽·그림 위치·메모 앵커를 재검사한다. |
| 4 | 분석, 변경점 선택, 부분 복원 | 문구 보존, 여러 곳 수정, 이후 사람의 변경 보호와 취소를 재현한다. |
| 5 | 열기·저장·복구·변환·인쇄 | 원본 보호, 사본 재열기, 저장 취소, 인쇄 중복 방지와 실제 출력 확인을 통과한다. |
| 6 | 외부 연결 | 앱별 기능 및 제한 조회, 허용 범위를 벗어나는 읽기·쓰기 거부, 승인 취소와 재시도 검증을 통과한다. |

새 명령은 기능별 타입과 처리 로직, 실제 UI 연결, 직접 호출 시험과 UI 회귀 시험을 함께 추가한다. 이관 후에는 같은 동작의 기존 구현을 제거한다. 슬라이드와 시트에는 공통 결과·계획의 규칙만 공유하고 각 앱의 개체·수식·이력 처리는 해당 엔진에 둔다.

### 확인 명령

```sh
npm run build
npx playwright test tests/word-api.spec.ts tests/editor.spec.ts tests/user-workflows.spec.ts tests/workspace-ux.spec.ts
```

위 시험은 브라우저 편집기와 내부 API를 다룬다. 설치본·실물 인쇄·외부 MCP 호스트의 검증은 각각 별도로 진행한다.
