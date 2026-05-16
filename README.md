# Headless Office Document Extractor

문서(Word, Excel, PowerPoint, PDF) 및 스트리밍 미디어(YouTube)로부터 LLM 소비에 적합한 데이터(마크다운 형태)를 추출하기 위한 파이썬 기반 자동화 추출기입니다.

이 프로젝트는 특히 문서 내에 민감한 라이선스나 **문서 보안(Digital Rights Management, DRM) / 비밀번호가 결려있는 파일들을 안전하게 파싱하기 위해, Windows Native COM Automation (pywin32) 기술을 활용**하여 Headless 모드로 실제 애플리케이션을 제어하기 위해 제작되었습니다.

---

## 💡 주요 기능

- **네이티브 오피스 추출**: Microsoft Office(Click-to-Run 등) COM 객체(Word, Excel, PowerPoint)를 보이지 않는 백그라운드 환경으로 작동시켜 문서를 파싱.
- **안전한 DRM 및 암호 처리**: 문서가 비밀번호로 보호되어있는 경우 `--password` 인자를 통해 암호를 주입하고 안전하게 읽어옵니다.
- **다양한 파일 지원**:
  - `Word (.docx, .doc)`: 문단 텍스트 및 정밀한 표(Table) 추출.
  - `Excel (.xlsx, .xls)`: 시트 탭 단위 마크다운 변환.
  - `PowerPoint (.pptx, .ppt)`: 슬라이드별 분리 및 도형, 표 데이터 추출.
  - `PDF (.pdf)`: Word를 통하거나 (Fallback) Adobe Acrobat 객체를 통해 직접 텍스트 추출.
- **YouTube 추출 지원**: `yt-dlp`와 `youtube-transcript-api`를 사용해 메타데이터 및 자막 데이터를 수집.
- **최종 타겟 포맷**: 파일 확장자에 관계 없이 결과물은 항상 깔끔한 마크다운(`*.md`) 파일로 출력됩니다.

## 🛠 필수 요구 사항
> **경고!** 이 프로그램은 Windows 전용으로 제작되었습니다.
- **운영체제**: Windows 10/11
- **필수 프로그램**:
  - Microsoft Office (Word, Excel, PowerPoint) 데스크톱 버젼 (클릭투런/C2R 완벽 지원)
  - (선택) Adobe Acrobat (PDF 전용 고속 추출 옵션 사용 시)
- **언어**: Python 3.9+ 

## 📦 설치 방법

```bash
# 레포지토리 클론
git clone https://github.com/SonWY2/doc_md_extractor.git
cd doc_md_extractor

# 의존성 모듈 설치
pip install -r requirements.txt
```

## 🚀 사용법

프로그램의 주요 진입점은 `main.py`입니다. 

### 단일 파일 추출
```bash
python main.py path/to/report.pdf
```

### 암호(DRM) 적용 문서 추출
```bash
python main.py path/to/secure.xlsx --password "my_secret_password"
```

### 대규모 배치 추출 (디렉토리 일괄 처리)
```bash
# 대상 폴더 하위의 모든 지원 포맷 파일들이 연속으로 자동 처리됩니다.
python main.py --dir path/to/documents/ 
```

### 유튜브 영상 자막 추출
```bash
# 기본으로 한글(ko), 영문(en) 자막을 탐색하여 메타데이터와 마크다운으로 추출
python main.py "https://www.youtube.com/watch?v=dQw4w9WgXcQ"
```

### PDF 추출 관련 설정
용량이 매우 큰 PDF 변환 시 최대 120초의 안전장치(타임아웃) 세팅이 포함되어 있으며 조정할 수 있습니다.
```bash
python main.py report.pdf --prefer-word --pdf-timeout 180
```

기본 PDF 엔진은 Windows Native COM 기반 `win32`입니다. 암호화/DRM PDF는 항상 Word COM 경로로 처리되어야 하므로, `--password` 또는 `--prefer-word`가 전달되면 OpenDataLoader를 사용하지 않습니다.

비암호화 PDF에서 구조화된 Markdown 품질을 높이고 싶다면 선택적으로 OpenDataLoader PDF를 사용할 수 있습니다. 이 경로는 기본 출력 포맷을 `markdown`으로 고정하며, JSON/HTML 같은 부가 산출물은 만들지 않습니다. 이 기능은 필수 의존성이 아니며 별도 설치가 필요합니다.
```bash
pip install opendataloader-pdf
java -version  # Java 11+ 필요

# OpenDataLoader만 사용
python main.py report.pdf --pdf-engine opendataloader

# OpenDataLoader를 먼저 시도하고 실패하면 기존 win32 경로로 폴백
python main.py report.pdf --pdf-engine auto
```

---

## 🏗 설계 및 아키텍처

`nasca_data_extractor`는 `src/` 하위에 여러 도메인 익스트랙터 객체들을 위임 관리하는 객체지향적 구조로 이루어져 있습니다:

- `src/extractor.py` - 오케스트레이터(라우터). 파일명/확장자에 대응되는 익스트랙터를 찾아 분배합니다.
- `src/extractors`
    - `excel_extractor.py`, `ppt_extractor.py`, `word_extractor.py`, `pdf_extractor.py`
        - COM 기반 제어 파일 처리기 
    - `youtube_extractor.py` - 유튜브 파이프라인 처리기
- `src/utils/com_utils.py` - 안전한 COM 메모리 회수 제어를 위한 컨텍스트 매니저 제공 (좀비 프로세스 방지).
