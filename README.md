# Universal DocCraft Studio

**합법 · 로컬 완결 5포맷 통합 문서 변환 스튜디오** (`PDF · HWP/HWPX · PPTX · DOCX · Markdown` → `동적 전자책 HTML · 표준 EPUB 3.0 · 대한민국 행정표준 공공한글(.hwpx) · 동적 인터랙티브 PDF`)

![Universal DocCraft Studio 3D Thumbnail](./thumbnail.png)

## 5대 합법 방탄 안전장치
1. **100% 로컬 메모리 처리 (서버 전송 `0 bytes`)**: 외부 서버에 사용자 파일을 전송하거나 보관하지 않으며, 외부 CDN `0건`으로 오프라인에서도 즉시 동작합니다.
2. **DRM · 암호화 파일 원천 차단**: PDF `/Encrypt`, OOXML `EncryptedPackage`, ZIP 암호 비트, HWP5 암호화 플래그 감지 시 변환을 즉시 거부합니다 (`저작권법 제104조의2` 준수).
3. **공공누리(KOGL) 제2·3·4유형 자동 거절**: 상업적 이용 금지 또는 변경 금지(2·3·4유형, `CC BY-NC/ND`) 문서 탐지 시 법적 규정(`저작권법 제24조의2`)을 제시하며 전환을 원천 거절합니다.
4. **표지 명확 기준서 확인·승인 게이트**: 표지 버튼으로 허용·조건부·거절 기준을 확인하고 3항목 서약 승인 후에만 출고 기능이 열립니다.
5. **사적 이용·출처표시 판권 자동 봉인**: 모든 출력물에 무단 판매·재배포 금지 및 출처표시 판권이 자동 삽입됩니다.

## 100% Permissive `$0` Clean-Room 스택
- `Python 3 stdlib` (`PSF`) · `pypdf` (`BSD-3`) · `ReportLab` (`BSD-3`) · `W3C HTML5 / CSS3 / ES2024` · `DecompressionStream` (`Web Standard`)
- `GPL` / `AGPL` 본체 혼입 `0건` · 유료 API `$0.00` (상세: `APPLIED_TECH_SBOM.md`)

## 로컬 장인 엔진 실행 (AcroForm 동적 PDF · 공공한글 HWPX 일괄 변환)
```bash
python doccraft_converter.py --input "<내문서.pdf|.hwpx|.hwp|.pptx|.docx|.md>" --out-dir "./out" --format all --accept-legal-terms
```
