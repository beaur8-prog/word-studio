# Word Studio 호환 글꼴과 배포 확인

Word Studio는 원래 글꼴의 설치 여부를 서체별로 조사한다. 대체 글꼴은 앱 안에서만 사용하며 시스템에 설치하지 않는다. 문서의 글꼴 이름을 유지하고 DOCX에 대체 글꼴 바이너리를 추가하지 않는다. 표의 첫 열은 문서가 요청하는 이름이다. Microsoft 글꼴 파일은 이 묶음에 포함하지 않는다.

| 문서에서 요청한 이름 | 앱에서 대체할 때 쓰는 글꼴 | 출처와 조건 |
|---|---|---|
| Calibri | Studio Plain 4종 | Carlito 라틴 부분집합에서 이름을 변경. SIL OFL 1.1 |
| Calibri Light | Studio Book 보통체, 나머지는 Studio Plain | Carlito 기반 너비 조정. SIL OFL 1.1 |
| Candara | Studio Leaf 보통체와 굵은체, 기울임은 Studio Plain | Carlito 기반 너비 조정. SIL OFL 1.1 |
| Gill Sans MT | Studio Humanist 4종 | Cabin 기반 수정본. SIL OFL 1.1 |
| Century Gothic | TeX Gyre Adventor 2.501 4종 | 원본 그대로. GUST Font License 1.0 및 LPPL 1.3c 이상 |

위 조합은 macOS, Linux 및 Android의 누락 글꼴 처리에 해당한다. Windows 데스크톱은 기존의 글꼴 선택과 빌드 구성을 유지한다. 라틴 대체 범위에는 한글이 포함되지 않는다. 기존 Noto Sans KR 및 Noto Serif KR은 같은 서체의 WOFF2가 있을 때 중복 WOFF만 생략한다.

## 저작권 표시와 수정본

- [Carlito 저작권 및 라이선스](../src/assets/fonts/compat/latin/Carlito-OFL.txt)는 Carlito를 예약 이름으로 명시한다. 부분집합에도 별도의 내부 패밀리명, 전체 이름, PostScript 이름을 쓴다. 원작자와 라이선스 정보는 보존한다. [OFL 원문](https://openfontlicense.org/open-font-license-official-text/)과 [OFL FAQ](https://openfontlicense.org/ofl-faq/)를 참고한다.
- OFL 글꼴은 수정본도 OFL로 제공하며 글꼴 자체를 단독 판매하지 않는다. 글꼴과 함께 저작권 표시 및 라이선스를 전달한다. 앱 소스의 라이선스와 글꼴의 라이선스는 별도다.
- [Studio Humanist 및 Noto 고지, TeX Gyre Adventor의 GFL·LPPL·README](../electron/licenses/)를 데스크톱에 포함한다. Android는 웹 빌드만 복사하므로 같은 고지를 `assets/public/licenses/`에도 포함한다. Carlito 고지는 웹 빌드의 `latin/Carlito-OFL.txt`에 있다.
- [파일별 출처 및 SHA-256](../src/assets/fonts/SOURCES.json)을 참고한다. Studio Plain 생성에는 `@fontsource/carlito@6.0.1`의 `files` 디렉터리를 사용한다. `fonttools[woff]==4.69.1` 및 `brotli==1.2.1` 환경에서 `python3 scripts/build-studio-latin.py --source <files>`를 실행한다. 입력 해시가 다르면 중단한다. 인자 없이 실행하면 저장소의 Studio Plain으로 Book·Leaf만 재생성한다.

## 확인 방법

1. 데스크톱은 각 대상 OS에서 `npm run build`, Android는 호스트와 무관하게 `npm run build:android`로 빌드한다. Android는 `dist` 전체를 앱의 `assets/public`으로 복사한다. Windows에서 만든 일반 데스크톱 번들은 Android에 사용하지 않는다.
2. `node --test tests/symbol-fonts.test.cjs`로 글꼴과 고지 파일을 확인한다. `npm run test:android-ui`는 별도 인쇄 화면에서 다섯 패밀리의 20개 서체가 로드되는지 확인한다. Linux 패키지 검사는 설치된 앱 안의 일곱 WOFF2 해시와 고지 원문, 실제 공백 폭 및 한글 제외 여부를 확인한다.
3. 출시 전에는 별도 Android 앱의 고정 소스 커밋과 최종 APK의 고지 파일을 확인한다. 앱 버전과 배포 이력은 이 저장소의 웹 빌드와 별도로 관리한다.
