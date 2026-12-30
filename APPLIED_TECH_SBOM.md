# APPLIED_TECH_SBOM — Universal DocCraft Studio (`/zzsota` & `/zzopensource` Clean-Room SBOM)

- **작성일**: 2026-12-30 KST
- **적용 과업**: `SOW-20261230-004` (`합법_로컬완결_5포맷_동적웹앱_동적PDF_공공한글_통합변환기`)
- **공식 대표 ID**: `01865657`
- **유료 API 의존성**: **`$0.00` (0건)**
- **GPL / AGPL / 비상업(NC) 본체 혼입**: **`0건` (완전 배제)**

---

## 1. 채택 오픈소스 및 공개 표준 SBOM (100% Permissive)

| 구성 요소 | 채택 기술 / 패키지 | 라이선스 | 용도 및 채택 근거 |
|---|---|---|---|
| **핵심 런타임 & ZIP/XML/OLE2** | Python 3 Standard Library (`zipfile`, `xml.etree.ElementTree`, `zlib`, `struct`, `json`, `html`) | **PSF License** | 외부 의존성 0개 DOCX·PPTX·HWPX·HWP5 파서 및 Clean-Room EPUB 3.0 / OWPML HWPX 빌더 |
| **비보호 PDF 검사 & 파싱** | `pypdf` (`6.9.2`) | **BSD-3-Clause** | PDF `/Encrypt` DRM 자동 차단 및 텍스트 레이어 추출 (`AGPL` PyMuPDF 완전 배제) |
| **동적 인터랙티브 PDF 엔진** | `ReportLab` (`4.4.10`) | **BSD-3-Clause** | 에디토리얼 및 공공한글 동적 PDF (`/GoTo` 클릭 버튼 · `AcroForm` 체크/입력 위젯 · `/Outlines` 북마크) |
| **자립 동적 웹앱 코어** | W3C HTML5 · CSS3 · ES2024 · `DecompressionStream` API | **W3C / ECMA Standard** | 외부 CDN `0건` 브라우저 내 ZIP 해제·DRM 검사·4종 테마 프리뷰·EPUB3/HWPX/HTML 즉시 생성 |
| **한글 0-Tofu 임베딩 폰트** | `HANBatang` · `Malgun Gothic` · `D2Coding` | **로컬 시스템 TTF / SIL OFL** | PDF 서브셋 임베딩 한글 깨짐(Tofu) `0건` |
| **자동 QA & 브라우저 실측** | `Playwright` (`channel="chrome"`) · `zzcraft_dpdf_engine` · `zzcraft_dhtml_engine` | **Apache-2.0 / PSF** | 0-에러 실측, `/Link`·`/Widget`·`dangling=0`·`ext_cdn=0` 검증 |

---

## 2. Clean-Room 5중 방어 및 법적 준수 근거

1. **타사 코드·상표·저작물 침해 `0건`**: 모든 파서(OLE2 HWP5, OWPML HWPX, OOXML DOCX/PPTX)와 빌더(EPUB 3.0, HWPX, Dynamic PDF, WebApp)를 공개 국제/국가 표준(W3C EPUB 3.0, ECMA-376 OOXML, KS X 6101 OWPML, ISO 32000 PDF 1.7)에 따라 100% Clean-Room 독자 구현함.
2. **Copyleft(`GPL`/`AGPL`) 본체 미혼입**: `PyMuPDF(AGPL-3.0)`, `Marker(GPL-3.0)`, `Calibre(GPL-3.0)` 등 강제 전파형 라이선스를 본체에서 완전 배제하여 배포·재배포·상업화 자유를 100% 보전함.
3. **DRM 우회 원천 차단 (저작권법 제104조의2)**: PDF `/Encrypt`, OOXML `EncryptedPackage`, ZIP 암호화 비트, HWP5 암호화 플래그 감지 시 변환을 즉시 거부함.
4. **서버 무저장 & 사적 이용 보호 (저작권법 제30조)**: 외부 서버 업로드 `0바이트`, 변환 전 필수 법적 동의 게이트 강제, 모든 출력물 내 무단 판매·재배포 금지 판권 자동 삽입.
5. **원커맨드 감사 통과**: `zzsota_engine.py verify --dir "<result폴더>" --with-opensource` 실측 PASS.
