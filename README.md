# PPT 애니메이션 단계 분할 PDF 변환기

=============================================
윈도우10/11(64비트) PC에
PPT 프로그램이 설치돼있으면,
<PPT애니메이션PDF변환기.exe> 이 파일 하나로 프로그램이 실행됩니다.
=============================================

Microsoft PowerPoint(`.pptx`) 슬라이드의 클릭(`OnClick`) 애니메이션을 표준 PDF 뷰어에서도 단계별로 재현할 수 있도록 변환하는 Windows 데스크톱 애플리케이션입니다.

## 핵심 동작 원리

범용 PDF 뷰어(Chrome, Edge, 모바일 리더 등)에서 차단되는 내장 JavaScript/OCG 방식 대신 **클릭별 단계 분할(Build-Split) + ISO 32000 메타데이터 주입** 아키텍처를 사용합니다.

1. **원본 무결성 보장**: 원본 `.pptx`는 수정하지 않으며, 격리된 임시 디렉터리 사본에서만 COM 자동화를 수행합니다.
2. **클릭 그룹 단위 분해**: `Slide.TimeLine.MainSequence`의 `OnClick` 트리거를 기준으로 스냅샷 경계를 나누고, 직후 이어지는 `WithPrevious` / `AfterPrevious` 효과를 동일 단계에 병합합니다. 슬라이드 진입 직후 자동 실행 효과(`Before OnClick`)는 첫 베이스 페이지에 반영합니다.
3. **레이아웃 흔들림 방지 (Zero-Jitter)**:
   - 도형 등장(`Entrance`) 및 퇴장(`Exit`) 가시성을 단계별로 제어합니다.
   - 문단별 글머리 기호 순차 등장(`Effect.Paragraph > 0`) 시 텍스트를 삭제하지 않고 `AutoSize` 고정(`msoAutoSizeNone`), 번호 매기기 시작값 고정, 불릿 공백 치환 및 글꼴 투명도 `100%` 처리를 적용하여 단계 간 글자 크기·줄바꿈·위치가 1픽셀도 흔들리지 않습니다.
4. **PDF 메타데이터 무손실 후처리 (`pikepdf`)**:
   - 같은 슬라이드에서 분할된 연속 단계 페이지에 `/Trans` 전환 사전(`Fade`, `Wipe`, `Dissolve`, `Replace`, 지속 시간 `0.10` - `1.00`초)을 주입합니다.
   - 문서 루트에 `/PageLabels` 사전을 주입하여 물리 페이지가 늘어나도 논리 슬라이드 번호(`1, 1, 1, 2, 2, 3` 또는 `1-1, 1-2, 1-3, 2-1, 2-2, 3`)를 원본과 일관되게 유지합니다.

## 시스템 요구 사항

- **운영체제**: Windows 10 / 11 (64-bit)
- **필수 프로그램**: 로컬 설치형 **Microsoft PowerPoint 데스크톱 버전** (COM 자동화 및 고품질 벡터 PDF 출력에 사용)
- **개발 환경**: Python 3.11 이상

## 설치 및 실행 방법

```powershell
# 가상환경 생성 및 패키지 설치
uv venv .venv
uv pip install --python .venv\Scripts\python.exe -e ".[dev]"

# 데스크톱 GUI 실행
.venv\Scripts\python.exe main.py
```

## 테스트 실행

```powershell
# 전체 단위·통합·GUI 테스트 및 커버리지 검증
.venv\Scripts\pytest.exe -v --cov=animpdf --cov-report=term-missing
```

## 단일 실행 파일(`.exe`) 패키징

```powershell
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```

빌드가 완료되면 `dist\PPT애니메이션PDF변환기.exe` 단일 실행 파일이 생성됩니다.

## 알려진 한계

- 로컬 PC에 Microsoft PowerPoint 데스크톱 버전이 설치되어 있지 않으면 변환 시 안내 대화상자가 표시됩니다.
- 곡선 이동 경로(`Motion Path`) 애니메이션은 COM 객체만으로 최종 곡선 좌표를 역산하는 데 한계가 있으므로, 오류 없이 원본 좌표를 유지하는 안전 폴백으로 처리되고 로그에 안내됩니다.
