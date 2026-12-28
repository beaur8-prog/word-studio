# HWP reader fixtures

## 네 플랫폼 조판 비교

[웹 Word와 Windows의 최신 조판 비교](../../../doc/WINDOWS_WORD_WEB_LAYOUT.md)에 아래 두 Windows 결과의 측정 조건과 해석을 정리했다. 계약서·동의서 3종의 `minSourceMatches`는 `--strict-source-lines`에서 필요한 최소 대응 문단 수다.

[Mac에서 시작하는 절차와 Windows 측정값](../../../doc/CROSS_PLATFORM_LAYOUT.md) · [64개 파일 목록과 출처](layout-corpus.json) · [Windows HWP 결과](windows-layout.json) · [Windows DOCX 결과](windows-docx-layout.json)

이 디렉터리의 기존 7개와 [public/](public/)의 공개 원본 57개를 합쳐 HWP 42개, HWPX 22개다. 앱에 포함하지 않는다. 별도로 만든 개인 계약서나 갱신 문서는 넣지 않았다. 저장소 루트에서 다음 명령을 사용한다.

```sh
node scripts/hwp-layout-corpus.cjs --verify
node scripts/hwp-layout-corpus.cjs --quick
node scripts/hwp-layout-corpus.cjs --all --compare-windows
```

첫 명령은 브라우저나 네트워크 없이 파일 크기, SHA-256, 중복과 누락을 확인한다. 다음 두 명령은 의존성과 로컬 Chrome이 필요하다. 측정 결과는 Git에서 제외된 `.cache/hwp-layout/`에 남긴다.

- 변환할 61개는 원본 뷰어 합계 1,169쪽이다. 같은 제목의 HWP와 HWPX도 바이트와 쪽수가 다를 수 있으므로 목록의 각 파일을 독립적으로 검사한다.
- `public/12-encrypted.hwp`의 실제 시작 문자열은 `HWP Document File V3.0`이다. 이 표본은 HWP 5.x 헤더 검사에서 거부된다. 파일명만 보고 암호 처리 성공으로 집계하지 않는다.
- `public/kisa-iot.hwp`와 `public/moj-lease-zh.hwp`는 원본 읽기를 허용하고 변경 추적 때문에 편집 변환은 차단한다. 다른 오류로 실패하면 시험을 통과하지 못한다.
- `03-health-duties.hwp`는 `public/03-health-table.hwp`와 SHA-256이 같아 한 번만 보관한다. `layout-corpus.json`의 `aliases`로 이전 목록을 대조할 수 있다.
- 출처는 [Windows 입력 목록](../../../scripts/windows-qa/public-sources.json), [정부 문서 목록](../../../HWP_GOVERNMENT_SOURCE_MANIFEST.json), [읽기 표본](../../hwp-samples.json), [변환 표본](../../hwp-conversion-samples.json), 법무부 [주택임대차 표준계약서](https://www.moj.go.kr/bbs/moj/118/564974/artclView.do)와 [외국어 번역본](https://www.moj.go.kr/bbs/moj/118/604192/artclView.do)이다. 파일별 게시처와 원본 주소는 목록에 기록했다. RHWP 표본은 [해당 리비전](https://github.com/edwardkim/rhwp/tree/1a76570e833917d15817415a53c09ad61ab3203f/samples)과 [라이선스](../../../vendor/rhwp-core/LICENSE)를 참고한다.
- 원본 문서의 권리와 이용 조건은 각 제공처를 따른다. 일반 DOCX 10개와 기준 PDF는 이 폴더에 배포하지 않는다. `windows-docx-layout.json`에는 기존 Word 웹판 기준 쪽수와 Word Studio의 측정값이 있다.

## Existing and generated fixtures

Large conversion fixtures are generated at test time by `tests/large-hwp-fixture.cjs`.
Three incompressible PNGs create real ~21 MB HWP/HWPX files whose editable HTML
exceeds the former 24 MiB cap. A separate ~21 MB PNG covers individual-picture
retention and Word Studio backups above 40 MiB. These generated files stay in
ignored test/cache directories and are not committed.

Passing `4` as the fixture generator's second argument creates 12 pictures,
~85 MB source files and >100 MiB of editable HTML for the expanded limits.
`tests/hwp-scroll-fixture.cjs` generates a 1,000-page text document to verify
continuous scrolling, direct seeking and text-only search with bounded SVG paint.

`reader.hwp` is a synthetic text/table document created with @rhwp/core 0.8.7. `reader.hwpx` uses the format/style shell of the upstream MIT-licensed `samples/표-텍스트.hwpx`, with all document text replaced by synthetic test strings and scripts/previews removed.

Source and exact upstream revision: see the matching entry in `tests/hwp-samples.json`. Legacy checks may populate the ignored `analysis/hwp-validation/` directory. The public comparison inputs under `public/` are test data only.

RHWP copyright (c) 2025-2026 Edward Kim. MIT license: https://github.com/edwardkim/rhwp/blob/main/LICENSE

`manifest-relative.hwpx` uses the same style shell with two synthetic paragraphs
on A4 paper. Its container points to `Contents/content.hpf`; the manifest uses
`href="section0.xml"` and the only section is `Contents/section0.xml`. There is
no root-level section copy. Scripts, previews and the table are removed, and
version.xml identifies it as a Word Studio synthetic fixture. It tests package
path resolution, independently of page-layout changes. The Node tests generate
root-path controls, a conflicting root copy, subdirectories and missing/unsafe
paths from this fixture.

`landscape-pagination.hwpx` reuses the same synthetic style/section shell, with
landscape A4, a repeated two-column header, and 24 numbered table rows alternating
6,000/6,750 HWP units (80/90 px). Header height is 3,000 units. Page margins are
6,000 units left/right and 3,000 top/bottom/header/footer. Every cell has local
line origin zero and 141-unit padding. Text after the table is retained to test
flow into the final page. `landscape-pagination.hwp` was exported from this HWPX
using the **unpatched** upstream 0.8.7 writer. Both produce three pages and clipped
rows 15/16 with the upstream engine, four pages with all 48 numbered cells exactly
once with the patched engine. These files contain only synthetic test text.

## Rental forms

These unfilled forms from 민간임대주택에 관한 특별법 시행규칙 are comparison inputs for
`tests/hwp-rental-forms.spec.ts`. They are not shipped with the editor.

- `standard-lease.hwp` — 별지 제24호서식 표준임대차계약서, 2025. 10. 31. revision, 6 pages.
- `deposit-guarantee-consent.hwp` — 별지 제25호의2서식 임대보증금 보증 미가입에 대한 임차인 동의서, 2023. 11. 20. revision, 2 pages.
