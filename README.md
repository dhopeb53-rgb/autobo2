# 📄 PDF 페이지 추출기 & 엑셀 목록 자동화 (v1.01)

![Python Version](https://img.shields.io/badge/python-3.10%2B-blue)
![PyMuPDF](https://img.shields.io/badge/PyMuPDF-1.23%2B-green)
![Tkinter](https://img.shields.io/badge/GUI-Tkinter-orange)
![License](https://img.shields.io/badge/license-MIT-brightgreen)

> **PDF 페이지 미리보기, 회전, 확대/축소 기능**과 함께 필요한 페이지만 지정하여 추출하고, **대상자 정보 및 산출내역 요척을 엑셀(`추출목록_리스트.xlsx`)에 자동으로 기록**해 주는 스마트 GUI 툴입니다.

---

## 🌟 주요 기능 (Key Features)

1. **🔍 PDF 미리보기 & 자유로운 Zoom / Rotate**
   - PDF 페이지 실시간 렌더링
   - 90도 회전(시계/반시계방향) 및 회전각 유지 추출
   - 줌 인/아웃, 배율 맞춤 및 `Ctrl + 마우스 휠` 줌 기능 지원

2. **✂️ 유연한 범위 지정 추출**
   - 단일 페이지, 콤마 분리, 범위 지정(`1, 3, 5-10`) 지원
   - 클릭 한 번으로 현재 페이지 빠르게 추가 및 전체 선택/초기화

3. **📁 동명 폴더 자동 생성 및 PDF 저장**
   - 입력한 `성명(생년월일)` 명칭으로 서브폴더가 자동 생성되어 정리 정돈이 용이합니다.

4. **📊 엑셀 자동 기록 (Openpyxl 연동)**
   - 추출 시 `성명(생년월일)`, `청구내용`, `지장물 상세내역`, `영업권 상세내역`, `비고`, `처리결과` 칼럼으로 구성된 `추출목록_리스트.xlsx` 파일에 1행씩 누적 기록됩니다.

---

## 📁 프로젝트 구조 (Repository Structure)

```text
├── pdf_preview_extractor.py  # 메인 Tkinter GUI & PDF/엑셀 처리 소스코드
├── run.bat                   # 윈도우 원클릭 파이썬 실행 배치 파일
├── requirements.txt          # 필요 파이썬 라이브러리 목록
├── .gitignore                # GitHub 업로드 제외 설정 파일
├── LICENSE                   # MIT 라이선스
└── README.md                 # 프로젝트 안내 문서
```

---

## 🛠️ 설치 및 실행 방법 (Installation & Usage)

### 1. 파이썬 환경에서 실행하기

1. **저장소 클론 (Repository Clone)**:
   ```bash
   git clone https://github.com/your-username/pdf-page-extractor.git
   cd pdf-page-extractor
   ```

2. **의존성 라이브러리 설치**:
   ```bash
   pip install -r requirements.txt
   ```

3. **프로그램 실행**:
   ```bash
   python pdf_preview_extractor.py
   ```
   *또는 윈도우 환경에서는 `run.bat` 파일을 더블클릭하여 바로 실행할 수 있습니다.*

---

### 2. Standalone `.exe` 단독 실행 파일 빌드하기

파이썬이 설치되어 있지 않은 사용자에게 전달하기 위한 단일 실행 파일(.exe)은 PyInstaller로 빌드할 수 있습니다.

```bash
pip install pyinstaller
python -m PyInstaller --clean --noconfirm --onefile --windowed --exclude-module numpy --exclude-module scipy --exclude-module torch --exclude-module pandas --name "페이지추출기_ver1.01" pdf_preview_extractor.py
```
*빌드가 완료되면 `dist/페이지추출기_ver1.01.exe` 생성 파일이 위치합니다.*

---

## 📊 엑셀 자동 출력 양식 (`추출목록_리스트.xlsx`)

| 성명(생년월일) | 청구내용 | 지장물 상세내역 | 영업권 상세내역 | 비고 | 처리결과 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| 홍길동(850101) | 보상 명세서 청구 | 원함 | | 특이사항 작성 | *(수기 입력용)* |

---

## 📜 라이선스 (License)

이 프로젝트는 [MIT License](LICENSE)를 따릅니다.
