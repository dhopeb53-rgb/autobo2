import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# ---------------------------------------------------------
# 1. 의존성 라이브러리 검사 및 안내
# ---------------------------------------------------------
missing_libs = []
try:
    import fitz  # PyMuPDF
except ImportError:
    missing_libs.append("pymupdf")

try:
    import pypdf
except ImportError:
    missing_libs.append("pypdf")

try:
    from PIL import Image, ImageTk
except ImportError:
    missing_libs.append("Pillow")

try:
    import openpyxl
except ImportError:
    missing_libs.append("openpyxl")

if missing_libs:
    root = tk.Tk()
    root.withdraw()
    libs_str = " ".join(missing_libs)
    messagebox.showerror(
        "라이브러리 누락 안내",
        f"프로그램 실행을 위해 필요한 라이브러리가 설치되어 있지 않습니다.\n\n"
        f"터미널(명령 프롬프트)에서 아래 명령어를 실행한 후 다시 실행해 주세요:\n\n"
        f"   pip install {libs_str}"
    )
    sys.exit(1)

# ---------------------------------------------------------
# 2. UI 스타일 및 테마 상수
# ---------------------------------------------------------
BG_COLOR = "#F4F6F9"
PANEL_BG = "#FFFFFF"
PRIMARY_COLOR = "#2B6CB0"      # 딥 블루
PRIMARY_HOVER = "#2C5282"
ACCENT_COLOR = "#276749"       # 그린 (저장 버튼)
ACCENT_HOVER = "#22543D"
TEXT_DARK = "#1A202C"
TEXT_MUTED = "#718096"
BORDER_COLOR = "#E2E8F0"

# ---------------------------------------------------------
# 3. 엑셀 파일 기록 유틸리티 함수
# ---------------------------------------------------------
def append_to_excel(excel_path, name_dob, req_info, jijangmul_wanted, yeongup_wanted, note):
    """
    성명(생년월일)/청구내용/지장물 상세내역/영업권 상세내역/비고/처리결과 칼럼으로 구성된 엑셀 파일에 1행 추가
    """
    try:
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font, PatternFill, Alignment

        headers = ["성명(생년월일)", "청구내용", "지장물 상세내역", "영업권 상세내역", "비고", "처리결과"]

        if os.path.exists(excel_path):
            wb = load_workbook(excel_path)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "추출목록"
            ws.append(headers)

            # 헤더 디자인 적용 (6개 컬럼)
            header_fill = PatternFill(start_color="2B6CB0", end_color="2B6CB0", fill_type="solid")
            header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")

            for col in range(1, 7):
                cell = ws.cell(row=1, column=col)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")

        jijangmul_str = "원함" if jijangmul_wanted else ""
        yeongup_str = "원함" if yeongup_wanted else ""

        # 새로운 행 데이터 기록 (처리결과는 수기 입력을 위해 빈 칸)
        ws.append([name_dob, req_info, jijangmul_str, yeongup_str, note, ""])

        # 열 너비 자동 조정
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = max(max_len + 6, 14)

        wb.save(excel_path)
        return True, None
    except Exception as e:
        return False, str(e)

# ---------------------------------------------------------
# 4. 페이지 범위 파싱 유틸리티 함수
# ---------------------------------------------------------
def parse_page_range(range_str, total_pages):
    """
    '1, 3, 5-8' 형태의 사용자 입력 문자열을 0-based index 리스트로 변환합니다.
    """
    pages = set()
    parts = range_str.split(',')
    for part in parts:
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            try:
                start_str, end_str = part.split('-')
                start_idx = int(start_str.strip()) - 1
                end_idx = int(end_str.strip()) - 1
                if start_idx <= end_idx:
                    for p in range(max(0, start_idx), min(total_pages, end_idx + 1)):
                        pages.add(p)
            except ValueError:
                continue
        elif part.isdigit():
            idx = int(part) - 1
            if 0 <= idx < total_pages:
                pages.add(idx)
    return sorted(list(pages))

def format_page_list(page_indices):
    """0-based index 리스트를 '1, 3, 5-8' 형태의 문자열로 가독성 있게 정리합니다."""
    if not page_indices:
        return ""
    sorted_pages = sorted(list(set(page_indices)))
    ranges = []
    start = sorted_pages[0]
    end = start

    for p in sorted_pages[1:]:
        if p == end + 1:
            end = p
        else:
            if start == end:
                ranges.append(str(start + 1))
            else:
                ranges.append(f"{start + 1}-{end + 1}")
            start = p
            end = p
    if start == end:
        ranges.append(str(start + 1))
    else:
        ranges.append(f"{start + 1}-{end + 1}")
    return ", ".join(ranges)

# ---------------------------------------------------------
# 5. 메인 PDF 뷰어 & 추출기 애플리케이션
# ---------------------------------------------------------
class PDFViewerExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("내폴더 PDF 미리보기 & 지정 페이지 추출기 ver1.01")
        self.root.geometry("1300x920")
        self.root.minsize(1080, 750)
        self.root.configure(bg=BG_COLOR)

        # 기본 디렉토리: 스크립트 실행 위치(내 폴더)
        try:
            if getattr(sys, 'frozen', False):
                self.current_dir = os.path.dirname(sys.executable)
            else:
                self.current_dir = os.path.dirname(os.path.abspath(__file__))
        except Exception:
            self.current_dir = os.getcwd()

        self.pdf_files = []
        self.current_pdf_path = None
        self.doc = None
        self.current_page_idx = 0
        self.total_pages = 0
        
        # 뷰어 확대/축소 및 회전 상태
        self.zoom_level = 1.0         # 배율 (1.0 = 맞춤)
        self.page_rotations = {}      # page_index -> rotation angle (0, 90, 180, 270)
        
        # 선택된 페이지 목록 (0-based indices set)
        self.selected_pages = set()
        self.current_tk_img = None

        self.setup_styles()
        self.create_layout()
        self.refresh_pdf_list()

    def setup_styles(self):
        style = ttk.Style()
        style.theme_use("clam")
        
        style.configure("TCombobox", font=("Malgun Gothic", 10))
        style.configure("TButton", font=("Malgun Gothic", 9), background="#EDF2F7")
        style.configure("Primary.TButton", font=("Malgun Gothic", 10, "bold"), background=PRIMARY_COLOR, foreground="white")
        style.map("Primary.TButton", background=[("active", PRIMARY_HOVER)])
        
        style.configure("Accent.TButton", font=("Malgun Gothic", 11, "bold"), background=ACCENT_COLOR, foreground="white")
        style.map("Accent.TButton", background=[("active", ACCENT_HOVER)])

    def create_layout(self):
        # 1. 상단 툴바 (폴더 및 파일 선택)
        toolbar = tk.Frame(self.root, bg=PANEL_BG, bd=1, relief="solid")
        toolbar.pack(fill=tk.X, padx=15, pady=(15, 10))

        # 폴더 위치 표시
        folder_frame = tk.Frame(toolbar, bg=PANEL_BG)
        folder_frame.pack(side=tk.LEFT, padx=15, pady=10)
        
        folder_icon_lbl = tk.Label(folder_frame, text="📁 현재 폴더:", font=("Malgun Gothic", 10, "bold"), bg=PANEL_BG, fg=TEXT_DARK)
        folder_icon_lbl.pack(side=tk.LEFT)

        self.folder_lbl = tk.Label(folder_frame, text=self.current_dir, font=("Malgun Gothic", 9), bg=PANEL_BG, fg=PRIMARY_COLOR, wraplength=400, justify="left")
        self.folder_lbl.pack(side=tk.LEFT, padx=(5, 10))

        change_folder_btn = ttk.Button(folder_frame, text="다른 폴더 선택", command=self.browse_folder)
        change_folder_btn.pack(side=tk.LEFT)

        # PDF 파일 선택 드롭다운
        file_select_frame = tk.Frame(toolbar, bg=PANEL_BG)
        file_select_frame.pack(side=tk.RIGHT, padx=15, pady=10)

        file_lbl = tk.Label(file_select_frame, text="PDF 파일 선택:", font=("Malgun Gothic", 10, "bold"), bg=PANEL_BG, fg=TEXT_DARK)
        file_lbl.pack(side=tk.LEFT, padx=(0, 5))

        self.pdf_combo = ttk.Combobox(file_select_frame, state="readonly", width=40)
        self.pdf_combo.pack(side=tk.LEFT, padx=(0, 5))
        self.pdf_combo.bind("<<ComboboxSelected>>", self.on_pdf_selected)

        refresh_btn = ttk.Button(file_select_frame, text="🔄 새로고침", width=8, command=self.refresh_pdf_list)
        refresh_btn.pack(side=tk.LEFT)

        # 2. 메인 컨테이너 (좌: 뷰어 / 우: 추출 및 정보 입력 옵션)
        main_container = tk.Frame(self.root, bg=BG_COLOR)
        main_container.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 15))

        # --- 좌측 미리보기 뷰어 영역 ---
        left_panel = tk.Frame(main_container, bg=PANEL_BG, bd=1, relief="solid")
        left_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        # 뷰어 상단 상태바 & 조작 툴바 (확대/축소 및 회전)
        viewer_header = tk.Frame(left_panel, bg="#EDF2F7", pady=6)
        viewer_header.pack(fill=tk.X)

        self.page_info_lbl = tk.Label(viewer_header, text="PDF 파일을 선택해 주세요", font=("Malgun Gothic", 10, "bold"), bg="#EDF2F7", fg=TEXT_DARK)
        self.page_info_lbl.pack(side=tk.LEFT, padx=15)

        # 우측 확대/축소/회전 조작 버튼 그룹
        view_tools_frame = tk.Frame(viewer_header, bg="#EDF2F7")
        view_tools_frame.pack(side=tk.RIGHT, padx=10)

        rot_left_btn = ttk.Button(view_tools_frame, text="↺ 90°", width=6, command=lambda: self.rotate_current_page(-90))
        rot_left_btn.pack(side=tk.LEFT, padx=2)

        rot_right_btn = ttk.Button(view_tools_frame, text="↻ 90°", width=6, command=lambda: self.rotate_current_page(90))
        rot_right_btn.pack(side=tk.LEFT, padx=2)

        tk.Label(view_tools_frame, text="|", bg="#EDF2F7", fg=TEXT_MUTED).pack(side=tk.LEFT, padx=4)

        zoom_out_btn = ttk.Button(view_tools_frame, text="🔍 -", width=5, command=self.zoom_out)
        zoom_out_btn.pack(side=tk.LEFT, padx=2)

        self.zoom_lbl = tk.Label(view_tools_frame, text="100%", font=("Malgun Gothic", 9, "bold"), bg="#EDF2F7", fg=TEXT_DARK, width=5)
        self.zoom_lbl.pack(side=tk.LEFT)

        zoom_in_btn = ttk.Button(view_tools_frame, text="🔍 +", width=5, command=self.zoom_in)
        zoom_in_btn.pack(side=tk.LEFT, padx=2)

        zoom_reset_btn = ttk.Button(view_tools_frame, text="맞춤", width=5, command=self.zoom_reset)
        zoom_reset_btn.pack(side=tk.LEFT, padx=(2, 5))

        # 뷰어 캔버스 (가로/세로 스크롤 가능)
        canvas_frame = tk.Frame(left_panel, bg="#CBD5E0")
        canvas_frame.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(canvas_frame, bg="#CBD5E0", highlightthickness=0)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        v_scrollbar = ttk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        h_scrollbar = ttk.Scrollbar(left_panel, orient=tk.HORIZONTAL, command=self.canvas.xview)
        h_scrollbar.pack(fill=tk.X)

        self.canvas.config(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        self.img_on_canvas = self.canvas.create_image(0, 0, anchor="nw")
        
        self.canvas.bind("<Configure>", self.on_canvas_resize)
        self.canvas.bind_all("<MouseWheel>", self.on_mousewheel)

        # 뷰어 하단 페이지 이동 컨트롤러
        viewer_controls = tk.Frame(left_panel, bg=PANEL_BG, pady=8)
        viewer_controls.pack(fill=tk.X)

        self.prev_btn = ttk.Button(viewer_controls, text="◀ 이전 페이지", width=12, command=self.prev_page)
        self.prev_btn.pack(side=tk.LEFT, padx=15)

        self.page_entry_var = tk.StringVar(value="0 / 0")
        self.page_num_entry = tk.Entry(viewer_controls, textvariable=self.page_entry_var, font=("Malgun Gothic", 10, "bold"), width=10, justify="center")
        self.page_num_entry.pack(side=tk.LEFT, padx=5)
        self.page_num_entry.bind("<Return>", self.on_page_entry_submit)

        self.next_btn = ttk.Button(viewer_controls, text="다음 페이지 ▶", width=12, command=self.next_page)
        self.next_btn.pack(side=tk.LEFT, padx=5)

        # 현재 페이지 저장 목록에 추가 버튼
        self.add_curr_btn = ttk.Button(
            viewer_controls, 
            text="➕ 현재 페이지 목록에 추가", 
            style="Primary.TButton", 
            command=self.add_current_page_to_select
        )
        self.add_curr_btn.pack(side=tk.RIGHT, padx=15)

        # --- 우측 지정 페이지 및 정보 입력 패널 ---
        right_panel = tk.Frame(main_container, bg=PANEL_BG, bd=1, relief="solid", width=410)
        right_panel.pack(side=tk.RIGHT, fill=tk.Y)
        right_panel.pack_propagate(False)

        panel_title = tk.Label(right_panel, text="📋 페이지 추출 & 엑셀 기록 (ver1.01)", font=("Malgun Gothic", 12, "bold"), bg=PANEL_BG, fg=TEXT_DARK)
        panel_title.pack(anchor="w", padx=15, pady=(12, 8))

        ttk.Separator(right_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, padx=15, pady=3)

        # 1. 수동 범위 직접 입력
        input_lbl = tk.Label(right_panel, text="1. 저장할 페이지 범위 지정", font=("Malgun Gothic", 10, "bold"), bg=PANEL_BG, fg=TEXT_DARK)
        input_lbl.pack(anchor="w", padx=15, pady=(6, 2))

        input_guide = tk.Label(right_panel, text="예: 1, 3, 5-10", font=("Malgun Gothic", 9), bg=PANEL_BG, fg=TEXT_MUTED)
        input_guide.pack(anchor="w", padx=15, pady=(0, 3))

        self.range_var = tk.StringVar()
        self.range_var.trace_add("write", self.on_range_var_changed)
        
        self.range_entry = tk.Entry(right_panel, textvariable=self.range_var, font=("Malgun Gothic", 10), bd=1, relief="solid")
        self.range_entry.pack(fill=tk.X, padx=15, ipady=3)

        # 빠른 선택 버튼 그룹
        quick_btn_frame = tk.Frame(right_panel, bg=PANEL_BG)
        quick_btn_frame.pack(fill=tk.X, padx=15, pady=5)

        select_all_btn = ttk.Button(quick_btn_frame, text="전체 선택", width=10, command=self.select_all)
        select_all_btn.pack(side=tk.LEFT, padx=(0, 5))

        clear_btn = ttk.Button(quick_btn_frame, text="초기화", width=8, command=self.clear_selection)
        clear_btn.pack(side=tk.LEFT)

        ttk.Separator(right_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, padx=15, pady=8)

        # 2. 대상자 정보 입력란 (성명(생년월일) / 청구내용 / 요청옵션 체크박스 / 비고)
        info_title = tk.Label(right_panel, text="2. 대상자 정보 입력 (엑셀 자동기록용)", font=("Malgun Gothic", 10, "bold"), bg=PANEL_BG, fg=TEXT_DARK)
        info_title.pack(anchor="w", padx=15, pady=(0, 4))

        info_form_frame = tk.Frame(right_panel, bg=PANEL_BG)
        info_form_frame.pack(fill=tk.X, padx=15, pady=2)

        # 성명(생년월일)
        lbl_name = tk.Label(info_form_frame, text="성명(생년월일):", font=("Malgun Gothic", 9), bg=PANEL_BG, fg=TEXT_DARK, width=13, anchor="w")
        lbl_name.grid(row=0, column=0, pady=3, sticky="w")
        self.entry_name = tk.Entry(info_form_frame, font=("Malgun Gothic", 9), bd=1, relief="solid")
        self.entry_name.grid(row=0, column=1, pady=3, sticky="ew")

        # 청구내용
        lbl_req = tk.Label(info_form_frame, text="청구내용:", font=("Malgun Gothic", 9), bg=PANEL_BG, fg=TEXT_DARK, width=13, anchor="w")
        lbl_req.grid(row=1, column=0, pady=3, sticky="w")
        self.entry_req = tk.Entry(info_form_frame, font=("Malgun Gothic", 9), bd=1, relief="solid")
        self.entry_req.grid(row=1, column=1, pady=3, sticky="ew")

        # 비고 (선택사항)
        lbl_note = tk.Label(info_form_frame, text="비고:", font=("Malgun Gothic", 9), bg=PANEL_BG, fg=TEXT_DARK, width=13, anchor="w")
        lbl_note.grid(row=2, column=0, pady=3, sticky="w")
        self.entry_note = tk.Entry(info_form_frame, font=("Malgun Gothic", 9), bd=1, relief="solid")
        self.entry_note.grid(row=2, column=1, pady=3, sticky="ew")

        info_form_frame.columnconfigure(1, weight=1)

        # 요청 상세 내역 체크박스 그룹
        chk_group_frame = tk.Frame(right_panel, bg="#F7FAFC", bd=1, relief="solid")
        chk_group_frame.pack(fill=tk.X, padx=15, pady=6)

        chk_title = tk.Label(chk_group_frame, text="세부 산출내역 요청 선택 (엑셀 기록용):", font=("Malgun Gothic", 9, "bold"), bg="#F7FAFC", fg=TEXT_MUTED)
        chk_title.pack(anchor="w", padx=8, pady=(4, 2))

        self.jijangmul_var = tk.BooleanVar(value=False)
        self.jijangmul_check = tk.Checkbutton(
            chk_group_frame, 
            text="지장물 상세내역 (원함)", 
            variable=self.jijangmul_var,
            font=("Malgun Gothic", 9),
            bg="#F7FAFC",
            activebackground="#F7FAFC",
            fg=TEXT_DARK,
            selectcolor="white"
        )
        self.jijangmul_check.pack(anchor="w", padx=10, pady=2)

        self.yeongup_var = tk.BooleanVar(value=False)
        self.yeongup_check = tk.Checkbutton(
            chk_group_frame, 
            text="영업권 상세내역 (원함)", 
            variable=self.yeongup_var,
            font=("Malgun Gothic", 9),
            bg="#F7FAFC",
            activebackground="#F7FAFC",
            fg=TEXT_DARK,
            selectcolor="white"
        )
        self.yeongup_check.pack(anchor="w", padx=10, pady=(0, 4))

        # 엑셀 저장 동의 체크박스
        self.excel_save_var = tk.BooleanVar(value=True)
        self.excel_check = tk.Checkbutton(
            right_panel, 
            text="엑셀 파일(추출목록_리스트.xlsx)에 자동 기록", 
            variable=self.excel_save_var,
            font=("Malgun Gothic", 9, "bold"),
            bg=PANEL_BG,
            activebackground=PANEL_BG,
            fg=PRIMARY_COLOR,
            selectcolor="white"
        )
        self.excel_check.pack(anchor="w", padx=15, pady=(3, 3))

        ttk.Separator(right_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, padx=15, pady=8)

        # 3. 선택된 페이지 현황 요약
        summary_title = tk.Label(right_panel, text="📌 최종 추출 대상 페이지", font=("Malgun Gothic", 9), bg=PANEL_BG, fg=TEXT_DARK)
        summary_title.pack(anchor="w", padx=15, pady=(0, 2))

        self.summary_box = tk.Text(right_panel, font=("Malgun Gothic", 9), height=4, bd=1, relief="solid", wrap="word", bg="#F8FAFC")
        self.summary_box.pack(fill=tk.BOTH, expand=True, padx=15, pady=2)
        self.summary_box.config(state="disabled")

        self.total_selected_lbl = tk.Label(right_panel, text="총 0개 페이지 선택됨", font=("Malgun Gothic", 9), bg=PANEL_BG, fg=PRIMARY_COLOR)
        self.total_selected_lbl.pack(anchor="e", padx=15, pady=2)

        # 4. 메인 저장 버튼
        save_frame = tk.Frame(right_panel, bg=PANEL_BG)
        save_frame.pack(fill=tk.X, padx=15, pady=(4, 10))

        self.save_btn = ttk.Button(
            save_frame, 
            text="💾 동명 폴더 생성 저장 & 엑셀 기록", 
            style="Accent.TButton", 
            command=self.save_extracted_pdf
        )
        self.save_btn.pack(fill=tk.X, ipady=8)

    # ---------------------------------------------------------
    # 6. 로직 및 조작 메서드
    # ---------------------------------------------------------
    def rotate_current_page(self, angle_delta):
        """현재 페이지 회전 (시계/반시계 90도)"""
        if not self.doc or self.total_pages == 0:
            return
        curr_rot = self.page_rotations.get(self.current_page_idx, 0)
        new_rot = (curr_rot + angle_delta) % 360
        self.page_rotations[self.current_page_idx] = new_rot
        self.render_current_page()

    def zoom_in(self):
        """미리보기 확대"""
        if not self.doc:
            return
        self.zoom_level = min(self.zoom_level * 1.25, 4.0)
        self.zoom_lbl.config(text=f"{int(self.zoom_level * 100)}%")
        self.render_current_page()

    def zoom_out(self):
        """미리보기 축소"""
        if not self.doc:
            return
        self.zoom_level = max(self.zoom_level / 1.25, 0.3)
        self.zoom_lbl.config(text=f"{int(self.zoom_level * 100)}%")
        self.render_current_page()

    def zoom_reset(self):
        """배율 맞춤 초기화"""
        if not self.doc:
            return
        self.zoom_level = 1.0
        self.zoom_lbl.config(text="100%")
        self.render_current_page()

    def browse_folder(self):
        """탐색할 폴더 변경"""
        folder = filedialog.askdirectory(initialdir=self.current_dir, title="PDF가 들어있는 폴더 선택")
        if folder:
            self.current_dir = os.path.abspath(folder)
            self.folder_lbl.config(text=self.current_dir)
            self.refresh_pdf_list()

    def refresh_pdf_list(self):
        """현재 폴더 내 PDF 목록 갱신"""
        if not os.path.exists(self.current_dir):
            return
            
        try:
            files = os.listdir(self.current_dir)
            self.pdf_files = sorted([f for f in files if f.lower().endswith(".pdf")])
            
            self.pdf_combo["values"] = self.pdf_files
            if self.pdf_files:
                self.pdf_combo.current(0)
                self.on_pdf_selected()
            else:
                self.pdf_combo.set("")
                self.clear_viewer()
                self.page_info_lbl.config(text="현재 폴더에 PDF 파일이 없습니다.")
        except Exception as e:
            messagebox.showerror("오류", f"폴더를 읽을 수 없습니다:\n{str(e)}")

    def on_pdf_selected(self, event=None):
        """드롭다운에서 PDF 변경 시"""
        selected_file = self.pdf_combo.get()
        if not selected_file:
            return
            
        file_path = os.path.join(self.current_dir, selected_file)
        self.load_pdf(file_path)

    def load_pdf(self, file_path):
        """PDF 문서 로드 및 첫 페이지 렌더링"""
        try:
            if self.doc:
                self.doc.close()
                
            self.current_pdf_path = file_path
            self.doc = fitz.open(file_path)
            self.total_pages = len(self.doc)
            self.current_page_idx = 0
            
            self.zoom_level = 1.0
            self.page_rotations = {}
            self.zoom_lbl.config(text="100%")
            
            self.selected_pages.clear()
            self.range_var.set("")
            self.update_summary_ui()

            filename = os.path.basename(file_path)
            self.page_info_lbl.config(text=f"📄 {filename} (총 {self.total_pages} 페이지)")
            
            self.render_current_page()
        except Exception as e:
            messagebox.showerror("PDF 로드 오류", f"PDF를 읽는 중 오류가 발생했습니다:\n{str(e)}")
            self.clear_viewer()

    def render_current_page(self):
        """현재 선택된 페이지 미리보기 렌더링 (배율 및 회전 반영)"""
        if not self.doc or self.total_pages == 0:
            return

        page = self.doc[self.current_page_idx]
        
        cw = max(400, self.canvas.winfo_width() - 25)
        ch = max(500, self.canvas.winfo_height() - 25)
        
        rect = page.rect
        base_zoom = min(cw / rect.width, ch / rect.height, 2.0)
        base_zoom = max(base_zoom, 0.5)
        
        final_zoom = base_zoom * self.zoom_level
        curr_rot = self.page_rotations.get(self.current_page_idx, 0)
        
        mat = fitz.Matrix(final_zoom, final_zoom).prerotate(curr_rot)
        pix = page.get_pixmap(matrix=mat)
        
        pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        self.current_tk_img = ImageTk.PhotoImage(pil_img)
        
        self.canvas.itemconfig(self.img_on_canvas, image=self.current_tk_img)
        self.canvas.config(scrollregion=(0, 0, pix.width, pix.height))
        
        rot_text = f" ({curr_rot}°)" if curr_rot != 0 else ""
        self.page_entry_var.set(f"{self.current_page_idx + 1} / {self.total_pages}{rot_text}")
        
        self.prev_btn.config(state="normal" if self.current_page_idx > 0 else "disabled")
        self.next_btn.config(state="normal" if self.current_page_idx < self.total_pages - 1 else "disabled")

    def prev_page(self):
        if self.current_page_idx > 0:
            self.current_page_idx -= 1
            self.render_current_page()

    def next_page(self):
        if self.current_page_idx < self.total_pages - 1:
            self.current_page_idx += 1
            self.render_current_page()

    def on_page_entry_submit(self, event=None):
        """페이지 번호 직접 입력 후 Enter 입력 시"""
        text = self.page_num_entry.get().split('/')[0].strip()
        if text.isdigit():
            val = int(text) - 1
            if 0 <= val < self.total_pages:
                self.current_page_idx = val
                self.render_current_page()

    def add_current_page_to_select(self):
        """현재 보고 있는 페이지를 추출 목록에 추가"""
        if not self.doc:
            return
        self.selected_pages.add(self.current_page_idx)
        formatted = format_page_list(list(self.selected_pages))
        
        self.range_entry.delete(0, tk.END)
        self.range_entry.insert(0, formatted)
        self.update_summary_ui()

    def on_range_var_changed(self, *args):
        """텍스트 입력창 변경 시 추출 대상 페이지 갱신"""
        if not self.doc:
            return
        val = self.range_var.get()
        parsed = parse_page_range(val, self.total_pages)
        self.selected_pages = set(parsed)
        self.update_summary_ui()

    def select_all(self):
        """전체 페이지 선택"""
        if not self.doc:
            return
        self.range_var.set(f"1-{self.total_pages}")

    def clear_selection(self):
        """선택 초기화"""
        self.selected_pages.clear()
        self.range_var.set("")
        self.update_summary_ui()

    def update_summary_ui(self):
        """우측 요약 정보 갱신"""
        self.summary_box.config(state="normal")
        self.summary_box.delete("1.0", tk.END)
        
        if not self.selected_pages:
            self.summary_box.insert(tk.END, "추출할 페이지가 지정되지 않았습니다.")
            self.total_selected_lbl.config(text="총 0개 페이지 선택됨")
        else:
            formatted_str = format_page_list(list(self.selected_pages))
            self.summary_box.insert(tk.END, f"선택된 페이지: {formatted_str}")
            self.total_selected_lbl.config(text=f"총 {len(self.selected_pages)}개 페이지 선택됨")
            
        self.summary_box.config(state="disabled")

    def save_extracted_pdf(self):
        """파일명과 동일한 이름의 폴더를 생성하고 회전각을 유지하여 PDF 저장 + 엑셀 기록"""
        if not self.doc or not self.current_pdf_path:
            messagebox.showwarning("경고", "PDF 파일을 먼저 선택해 주세요.")
            return
            
        if not self.selected_pages:
            messagebox.showwarning("경고", "저장할 페이지를 하나 이상 지정해 주세요.")
            return

        sorted_indices = sorted(list(self.selected_pages))
        
        input_name = self.entry_name.get().strip()
        orig_name = os.path.splitext(os.path.basename(self.current_pdf_path))[0]
        
        # 폴더명 및 파일명 기본값 세팅
        if input_name:
            base_folder_name = input_name
            default_filename = f"{input_name}.pdf"
        else:
            page_str = format_page_list(sorted_indices).replace(" ", "").replace(",", "_")
            base_folder_name = f"{orig_name}_p{page_str}"
            default_filename = f"{base_folder_name}.pdf"

        # 파일명과 동명의 저장 폴더 자동 생성
        target_dir = os.path.join(self.current_dir, base_folder_name)
        if not os.path.exists(target_dir):
            try:
                os.makedirs(target_dir, exist_ok=True)
            except Exception as e:
                print(f"Folder creation notice: {e}")

        # 저장 위치 지정 창 (생성된 폴더 내부가 기본값)
        save_path = filedialog.asksaveasfilename(
            title=f"'{base_folder_name}' 폴더 내 저장 위치 및 파일명 확인",
            initialdir=target_dir,
            initialfile=default_filename,
            filetypes=[("PDF 파일", "*.pdf")],
            defaultextension=".pdf"
        )
        
        if not save_path:
            return

        # 저장 대상 상위 폴더 생성 보장
        save_folder = os.path.dirname(save_path)
        if not os.path.exists(save_folder):
            os.makedirs(save_folder, exist_ok=True)

        try:
            # 1. PDF 페이지 자르기 & 회전각 적용 저장
            doc_in = fitz.open(self.current_pdf_path)
            doc_out = fitz.open()

            for p_idx in sorted_indices:
                doc_out.insert_pdf(doc_in, from_page=p_idx, to_page=p_idx)
                
                rot_angle = self.page_rotations.get(p_idx, 0)
                if rot_angle != 0:
                    out_page = doc_out[-1]
                    out_page.set_rotation((out_page.rotation + rot_angle) % 360)

            doc_out.save(save_path)
            doc_out.close()
            doc_in.close()

            # 2. 엑셀 파일 기록 (옵션 체크 시) - 성명(생년월일) / 청구내용 / 지장물 / 영업권 / 비고 / 처리결과
            excel_msg = ""
            if self.excel_save_var.get():
                excel_path = os.path.join(self.current_dir, "추출목록_리스트.xlsx")
                name_dob_val = self.entry_name.get().strip()
                req_val = self.entry_req.get().strip()
                jijangmul_val = self.jijangmul_var.get()
                yeongup_val = self.yeongup_var.get()
                note_val = self.entry_note.get().strip()
                
                success, err = append_to_excel(excel_path, name_dob_val, req_val, jijangmul_val, yeongup_val, note_val)
                if success:
                    excel_msg = f"\n\n📊 엑셀 기록 추가 완료!\n파일: {os.path.basename(excel_path)}"
                else:
                    excel_msg = f"\n\n⚠️ 엑셀 저장 실패: {err}"

            folder_name = os.path.basename(save_folder)
            messagebox.showinfo("저장 완료", f"동명 폴더('{folder_name}') 생성 및 파일 저장이 완료되었습니다!\n\n저장 경로:\n{save_path}{excel_msg}")
            
            # 다음 작업을 위해 입력란 정리
            self.entry_name.delete(0, tk.END)
            self.entry_req.delete(0, tk.END)
            self.entry_note.delete(0, tk.END)
            self.jijangmul_var.set(False)
            self.yeongup_var.set(False)

        except Exception as e:
            messagebox.showerror("저장 오류", f"파일 저장 중 오류가 발생했습니다:\n{str(e)}")

    def clear_viewer(self):
        self.doc = None
        self.current_pdf_path = None
        self.total_pages = 0
        self.current_page_idx = 0
        self.zoom_level = 1.0
        self.page_rotations = {}
        self.canvas.itemconfig(self.img_on_canvas, image="")
        self.page_info_lbl.config(text="PDF를 선택해 주세요")
        self.page_entry_var.set("0 / 0")
        self.clear_selection()

    def on_canvas_resize(self, event):
        if self.doc:
            self.render_current_page()

    def on_mousewheel(self, event):
        if event.state & 0x0004:
            if event.delta > 0:
                self.zoom_in()
            else:
                self.zoom_out()
        else:
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

# ---------------------------------------------------------
# 7. 메인 실행부
# ---------------------------------------------------------
if __name__ == "__main__":
    root = tk.Tk()
    app = PDFViewerExtractorApp(root)
    root.mainloop()
