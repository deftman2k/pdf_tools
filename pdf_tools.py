import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import PyPDF2
import os
from pathlib import Path
from PIL import Image, ImageTk
from concurrent.futures import ThreadPoolExecutor
import threading
import io
import sv_ttk

__version__ = "1.1"

# Patch to hide console window on Windows when running subprocesses
if os.name == 'nt':
    import subprocess
    
    # Store the original Popen
    _original_popen = subprocess.Popen

    # Define a new Popen
    def _new_popen(*args, **kwargs):
        # Add creationflags to hide the console window
        if 'creationflags' not in kwargs:
            kwargs['creationflags'] = subprocess.CREATE_NO_WINDOW
        return _original_popen(*args, **kwargs)

    # Overwrite Popen with the new one
    subprocess.Popen = _new_popen
    
import pdf2image

class PDFManager:
    def __init__(self, root):
        self.root = root
        self.root.title(f"PDF_Tools v{__version__}")
        self.root.geometry("1200x700")
        self.root.configure(bg='#f0f0f0')
        
        # 파일 리스트 저장
        self.pdf_files = []
        self.image_files_for_pdf = []
        self.current_preview_file = None
        self.current_page = 0
        self.total_pages = 0
        self.preview_images = []  # 사용하지 않지만 호환 유지
        # 미리보기 렌더 캐시 및 실행기
        self.preview_cache = {}            # page_index -> PIL.Image (렌더 결과 폭 기준)
        self.preview_cache_width = {}      # page_index -> int(rendered_width)
        self.max_cache_pages = 5           # 현재 캐시 크기는 5페이지. 필요시ㅣ 증감
        self.render_futures = {}           # (page,width) -> Future
        self.render_token = 0              # 렌더 세대 토큰 (파일 교체 시 증가)
        self.executor = ThreadPoolExecutor(max_workers=2)
        self._lock = threading.Lock()
        # (삭제됨) 드래그 앤 드롭 상태 변수 사용 안 함
        
        self.setup_ui()
        
    def setup_ui(self):
        # 메인 컨테이너
        main_container = ttk.Frame(self.root)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 좌측 프레임 (기능 탭들)
        left_frame = ttk.Frame(main_container)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=(0, 10))
        
        # 우측 프레임 (미리보기)
        right_frame = ttk.LabelFrame(main_container, text="PDF 미리보기", padding="10")
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # 좌측 프레임 설정
        self.setup_left_panel(left_frame)
        
        # 우측 미리보기 설정
        self.setup_preview_panel(right_frame)
        
    def setup_left_panel(self, parent):
        # 탭 생성
        notebook = ttk.Notebook(parent)
        notebook.pack(fill=tk.BOTH, expand=True)
        
        # 병합 탭
        merge_frame = ttk.Frame(notebook, padding="10")
        notebook.add(merge_frame, text="PDF 병합")
        self.setup_merge_tab(merge_frame)
        
        # 분리 탭
        split_frame = ttk.Frame(notebook, padding="10")
        notebook.add(split_frame, text="PDF 분리")
        self.setup_split_tab(split_frame)
        
        # 회전 탭
        rotate_frame = ttk.Frame(notebook, padding="10")
        notebook.add(rotate_frame, text="PDF 회전")
        self.setup_rotate_tab(rotate_frame)

        # 변환 탭
        conversion_frame = ttk.Frame(notebook, padding="10")
        notebook.add(conversion_frame, text="PDF 변환")
        self.setup_conversion_tab(conversion_frame)
        
        # 좌측 패널 너비 고정
        parent.configure(width=500)
        
    def setup_preview_panel(self, parent):
        # 미리보기 컨트롤 프레임
        control_frame = ttk.Frame(parent)
        control_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 파일 선택 버튼
        ttk.Button(control_frame, text="미리보기할 파일 선택", 
                  command=self.select_preview_file).pack(side=tk.LEFT, padx=(0, 10))
        
        # 현재 파일 표시
        self.preview_file_label = ttk.Label(control_frame, text="파일이 선택되지 않았습니다.")
        self.preview_file_label.pack(side=tk.LEFT, padx=(0, 10))
        
        # 저해상도 우선 옵션
        self.lowres_first = tk.BooleanVar(value=True)
        ttk.Checkbutton(control_frame, text="저해상도 우선", variable=self.lowres_first, command=self.update_page_display).pack(side=tk.RIGHT, padx=(10,0))

        # 미리보기 설정 도움말 버튼 추가
        ttk.Button(control_frame, text="미리보기 설정 도움말", 
                  command=self.show_preview_setup_help).pack(side=tk.RIGHT)
        
        # 페이지 네비게이션 프레임
        nav_frame = ttk.Frame(parent)
        nav_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Button(nav_frame, text="◀ 이전", command=self.prev_page).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(nav_frame, text="다음 ▶", command=self.next_page).pack(side=tk.LEFT, padx=(0, 10))
        
        self.page_label = ttk.Label(nav_frame, text="페이지: 0 / 0")
        self.page_label.pack(side=tk.LEFT, padx=(0, 10))
        
        # 줌 컨트롤
        ttk.Label(nav_frame, text="줌:").pack(side=tk.LEFT, padx=(10, 5))
        self.zoom_var = tk.StringVar(value="100")
        zoom_combo = ttk.Combobox(nav_frame, textvariable=self.zoom_var, 
                                 values=["50", "75", "100", "125", "150", "200"], 
                                 width=8, state="readonly")
        zoom_combo.pack(side=tk.LEFT, padx=(0, 5))
        zoom_combo.bind('<<ComboboxSelected>>', self.on_zoom_change)
        
        ttk.Button(nav_frame, text="새로고침", command=self.refresh_preview).pack(side=tk.LEFT, padx=(10, 0))
        
        # 미리보기 이미지 프레임 (스크롤 가능)
        canvas_frame = ttk.Frame(parent)
        canvas_frame.pack(fill=tk.BOTH, expand=True)
        
        # 캔버스와 스크롤바
        self.preview_canvas = tk.Canvas(canvas_frame, bg='white', highlightthickness=0)
        v_scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.preview_canvas.yview)
        h_scrollbar = ttk.Scrollbar(canvas_frame, orient="horizontal", command=self.preview_canvas.xview)
        
        self.preview_canvas.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # 그리드 배치
        self.preview_canvas.grid(row=0, column=0, sticky="nsew")
        v_scrollbar.grid(row=0, column=1, sticky="ns")
        h_scrollbar.grid(row=1, column=0, sticky="ew")
        
        canvas_frame.grid_rowconfigure(0, weight=1)
        canvas_frame.grid_columnconfigure(0, weight=1)
        
        # 마우스 휠 스크롤 바인딩
        self.preview_canvas.bind("<MouseWheel>", self.on_mousewheel)
        
    def setup_merge_tab(self, parent):
        # 파일 선택 프레임
        file_frame = ttk.LabelFrame(parent, text="PDF 파일 선택", padding="10")
        file_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # 파일 리스트박스
        listbox_frame = ttk.Frame(file_frame)
        listbox_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        self.merge_listbox = tk.Listbox(listbox_frame, height=8, selectmode=tk.SINGLE)
        self.merge_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.merge_listbox.bind('<<ListboxSelect>>', self.on_merge_file_select)
        
        # 스크롤바
        scrollbar = ttk.Scrollbar(listbox_frame, orient="vertical", command=self.merge_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.merge_listbox.configure(yscrollcommand=scrollbar.set)
        
        # 버튼 프레임
        btn_frame = ttk.Frame(file_frame)
        btn_frame.pack(fill=tk.X)
        
        ttk.Button(btn_frame, text="파일 추가", command=self.add_files_to_merge).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="파일 제거", command=self.remove_files_from_merge).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="위로", command=self.move_up).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(btn_frame, text="아래로", command=self.move_down).pack(side=tk.LEFT, padx=(0, 5))
        
        # 병합 실행 프레임
        merge_exec_frame = ttk.LabelFrame(parent, text="병합 실행", padding="10")
        merge_exec_frame.pack(fill=tk.X)
        
        ttk.Button(merge_exec_frame, text="PDF 병합하기", command=self.merge_pdfs).pack()
        
    def setup_split_tab(self, parent):
        # 파일 선택 프레임
        split_file_frame = ttk.LabelFrame(parent, text="분리할 PDF 파일 선택", padding="10")
        split_file_frame.pack(fill=tk.X, pady=(0, 10))
        
        file_select_frame = ttk.Frame(split_file_frame)
        file_select_frame.pack(fill=tk.X)
        
        self.split_file_var = tk.StringVar()
        entry = ttk.Entry(file_select_frame, textvariable=self.split_file_var, state="readonly")
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(file_select_frame, text="파일 선택", command=self.select_file_to_split).pack(side=tk.RIGHT)
        
        # 분리 옵션 프레임
        split_options_frame = ttk.LabelFrame(parent, text="분리 옵션", padding="10")
        split_options_frame.pack(fill=tk.BOTH, expand=True)
        
        # 분리 방식 선택
        self.split_method = tk.StringVar(value="pages")
        ttk.Radiobutton(split_options_frame, text="페이지별 분리", variable=self.split_method, 
                       value="pages").pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(split_options_frame, text="범위별 분리", variable=self.split_method, 
                       value="range").pack(anchor=tk.W, pady=2)
        
        # 범위 입력
        ttk.Label(split_options_frame, text="페이지 범위 (예: 1-5, 10-15):").pack(anchor=tk.W, pady=(10, 2))
        self.page_range_var = tk.StringVar()
        ttk.Entry(split_options_frame, textvariable=self.page_range_var).pack(fill=tk.X, pady=(0, 10))
        
        # 분리 실행
        ttk.Button(split_options_frame, text="PDF 분리하기", command=self.split_pdf).pack()
        
    def setup_rotate_tab(self, parent):
        # 파일 선택 프레임
        rotate_file_frame = ttk.LabelFrame(parent, text="회전할 PDF 파일 선택", padding="10")
        rotate_file_frame.pack(fill=tk.X, pady=(0, 10))
        
        file_select_frame = ttk.Frame(rotate_file_frame)
        file_select_frame.pack(fill=tk.X)
        
        self.rotate_file_var = tk.StringVar()
        entry = ttk.Entry(file_select_frame, textvariable=self.rotate_file_var, state="readonly")
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(file_select_frame, text="파일 선택", command=self.select_file_to_rotate).pack(side=tk.RIGHT)
        
        # 회전 옵션 프레임
        rotate_options_frame = ttk.LabelFrame(parent, text="회전 옵션", padding="10")
        rotate_options_frame.pack(fill=tk.BOTH, expand=True)
        
        # 회전 각도
        ttk.Label(rotate_options_frame, text="회전 각도:").pack(anchor=tk.W, pady=(0, 5))
        self.rotation_angle = tk.StringVar(value="90")
        angle_frame = ttk.Frame(rotate_options_frame)
        angle_frame.pack(anchor=tk.W, pady=(0, 10))
        
        ttk.Radiobutton(angle_frame, text="90°", variable=self.rotation_angle, value="90").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(angle_frame, text="180°", variable=self.rotation_angle, value="180").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(angle_frame, text="270°", variable=self.rotation_angle, value="270").pack(side=tk.LEFT, padx=(0, 10))
        
        # 페이지 범위
        ttk.Label(rotate_options_frame, text="회전할 페이지 (예: 1-3, 5, 7-9, 전체는 공백):").pack(anchor=tk.W, pady=(0, 5))
        self.rotate_pages_var = tk.StringVar()
        ttk.Entry(rotate_options_frame, textvariable=self.rotate_pages_var).pack(fill=tk.X, pady=(0, 10))
        
        # 회전 실행
        ttk.Button(rotate_options_frame, text="PDF 회전하기", command=self.rotate_pdf).pack()

    def setup_conversion_tab(self, parent):
        # PDF -> 이미지 변환 프레임
        pdf_to_img_frame = ttk.LabelFrame(parent, text="PDF를 이미지로 변환", padding="10")
        pdf_to_img_frame.pack(fill=tk.X, pady=(0, 10))

        # PDF 파일 선택
        self.p2i_file_var = tk.StringVar()
        p2i_file_frame = ttk.Frame(pdf_to_img_frame)
        p2i_file_frame.pack(fill=tk.X, pady=(0, 5))
        ttk.Entry(p2i_file_frame, textvariable=self.p2i_file_var, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(p2i_file_frame, text="PDF 파일 선택", command=self.select_p2i_file).pack(side=tk.RIGHT)

        # 저장 폴더 선택
        self.p2i_folder_var = tk.StringVar()
        p2i_folder_frame = ttk.Frame(pdf_to_img_frame)
        p2i_folder_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Entry(p2i_folder_frame, textvariable=self.p2i_folder_var, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(p2i_folder_frame, text="저장 폴더 선택", command=self.select_p2i_folder).pack(side=tk.RIGHT)
        
        # 변환 실행
        ttk.Button(pdf_to_img_frame, text="PDF를 이미지로 변환 실행", command=self.convert_pdf_to_images).pack(pady=(5,0))

        # 이미지 -> PDF 변환 프레임
        img_to_pdf_frame = ttk.LabelFrame(parent, text="이미지를 PDF로 변환", padding="10")
        img_to_pdf_frame.pack(fill=tk.BOTH, expand=True)

        # 이미지 파일 리스트
        i2p_list_frame = ttk.Frame(img_to_pdf_frame)
        i2p_list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        self.i2p_listbox = tk.Listbox(i2p_list_frame, height=6, selectmode=tk.SINGLE)
        self.i2p_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        i2p_scrollbar = ttk.Scrollbar(i2p_list_frame, orient="vertical", command=self.i2p_listbox.yview)
        i2p_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.i2p_listbox.configure(yscrollcommand=i2p_scrollbar.set)

        # 드래그 앤 드롭 사용 안 함 (위/아래 버튼으로 순서 변경)

        # 버튼 프레임
        i2p_btn_frame = ttk.Frame(img_to_pdf_frame)
        i2p_btn_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Button(i2p_btn_frame, text="이미지 추가", command=self.add_images_to_convert).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(i2p_btn_frame, text="이미지 제거", command=self.remove_images_from_convert).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(i2p_btn_frame, text="위로", command=self.move_images_up).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(i2p_btn_frame, text="아래로", command=self.move_images_down).pack(side=tk.LEFT, padx=(0, 5))

        # 변환 실행
        ttk.Button(img_to_pdf_frame, text="이미지를 PDF로 변환 실행", command=self.convert_images_to_pdf).pack()
        
    def select_preview_file(self):
        file = filedialog.askopenfilename(
            title="미리보기할 PDF 파일 선택",
            filetypes=[("PDF files", "*.pdf")]
        )
        if file:
            self.load_preview(file)
            
    def load_preview(self, file_path):
        try:
            self.preview_file_label.config(text="로딩 중...")
            self.root.update()

            # 페이지 수만 빠르게 계산
            try:
                with open(file_path, 'rb') as f:
                    reader = PyPDF2.PdfReader(f)
                    self.total_pages = len(reader.pages)
            except Exception:
                self.total_pages = 0

            # 상태 초기화
            self.preview_images = []
            self.current_preview_file = file_path
            self.current_page = 0
            self.preview_cache.clear()
            self.preview_cache_width.clear()
            with self._lock:
                self.render_token += 1
                self.render_futures.clear()

            # 줌 초기화 및 라벨 업데이트
            self.zoom_var.set("100")
            self.preview_file_label.config(text=f"파일: {os.path.basename(file_path)}")
            
            # 첫 페이지 렌더 요청
            self.update_page_display()

        except Exception as e:
            error_msg = str(e)
            if "poppler" in error_msg.lower() or "pdf2image" in error_msg.lower():
                self.show_preview_setup_help()
            else:
                messagebox.showerror("오류", f"PDF 미리보기 로드 중 오류가 발생했습니다:\n{error_msg}")
            self.preview_file_label.config(text="미리보기 사용 불가")

                
    def update_page_display(self):
        if not self.current_preview_file or self.total_pages == 0:
            return

        try:
            # 현재 캔버스 폭과 줌 기반 목표 폭 계산
            self.preview_canvas.update_idletasks()
            canvas_width = self.preview_canvas.winfo_width()
            if canvas_width <= 1:
                canvas_width = 800
            zoom_str = self.zoom_var.get()
            zoom_ratio = 1.0 if zoom_str == "100" else int(zoom_str) / 100.0
            target_width = max(200, int(canvas_width * zoom_ratio))

            # 캐시 조회
            cached = self.preview_cache.get(self.current_page)
            cached_w = self.preview_cache_width.get(self.current_page, 0)
            token = self.render_token

            # 캐시가 있으면 우선 표시 (필요 시 리사이즈)
            if cached is not None:
                display_img = cached if abs(cached_w - target_width) < 30 else cached.resize(
                    (int(target_width), int(cached.height * (target_width / cached.width))),
                    Image.Resampling.LANCZOS,
                )
                self._draw_image(display_img)

            # 렌더 요청 (저해상도 우선 옵션 적용)
            need_render = (cached is None) or (abs(cached_w - target_width) >= 30)
            if need_render:
                if self.lowres_first.get() and cached is None:
                    low_w = max(300, target_width // 2)
                    self._submit_render(self.current_page, low_w, token)
                self._submit_render(self.current_page, target_width, token)

            # 페이지 라벨 업데이트
            self.page_label.config(text=f"페이지: {self.current_page + 1} / {self.total_pages}")

            # 인접 페이지 프리페치
            next_idx = self.current_page + 1
            prev_idx = self.current_page - 1
            if next_idx < self.total_pages:
                self._submit_render(next_idx, target_width, token, prefetch=True)
            if prev_idx >= 0:
                self._submit_render(prev_idx, target_width, token, prefetch=True)

        except Exception as e:
            messagebox.showerror("오류", f"페이지 표시 중 오류가 발생했습니다:\n{str(e)}")

            
    def prev_page(self):
        if self.current_page > 0:
            self.current_page -= 1
            self.update_page_display()
            
    def next_page(self):
        if self.current_page < self.total_pages - 1:
            self.current_page += 1
            self.update_page_display()
            
    def on_zoom_change(self, event=None):
        self.update_page_display()
        
    def refresh_preview(self):
        if self.current_preview_file:
            # 캐시만 비우고 현재 페이지 재렌더
            self.preview_cache.clear()
            self.preview_cache_width.clear()
            with self._lock:
                self.render_token += 1
                self.render_futures.clear()
            self.update_page_display()
    
    # 내부 도우미: Poppler 경로
    def _get_poppler_path(self):
        poppler_dir = Path(__file__).parent / "poppler" / "Library" / "bin"
        return str(poppler_dir) if poppler_dir.exists() else None

    # 내부 도우미: 페이지 렌더링 (동기)
    def _render_page_sync(self, page_index, width):
        poppler_path = self._get_poppler_path()
        kwargs = {
            'first_page': page_index + 1,
            'last_page': page_index + 1,
            'size': width,
            'fmt': 'jpeg',
        }
        if poppler_path:
            kwargs['poppler_path'] = poppler_path
        pages = pdf2image.convert_from_path(self.current_preview_file, **kwargs)
        img = pages[0]
        if img.mode == 'RGBA':
            img = img.convert('RGB')
        return img

    # 내부 도우미: 이미지 그리기
    def _draw_image(self, pil_image):
        self.current_photo = ImageTk.PhotoImage(pil_image)
        self.preview_canvas.delete("all")
        self.preview_canvas.create_image(0, 0, anchor=tk.NW, image=self.current_photo)
        self.preview_canvas.configure(scrollregion=self.preview_canvas.bbox("all"))

    # 내부 도우미: 캐시에 저장 (LRU 관리)
    def _cache_put(self, page_index, img):
        # 기존 이미지 폐기
        if page_index in self.preview_cache:
            try:
                old = self.preview_cache[page_index]
                if hasattr(old, 'close'):
                    old.close()
            except Exception:
                pass
        self.preview_cache[page_index] = img
        self.preview_cache_width[page_index] = img.width
        # LRU: 페이지 수 초과 시 가장 오래된 항목 제거
        while len(self.preview_cache) > self.max_cache_pages:
            # 단순히 가장 작은 인덱스 제거 (충분)
            remove_key = next(iter(self.preview_cache))
            try:
                old = self.preview_cache.pop(remove_key)
                self.preview_cache_width.pop(remove_key, None)
                if hasattr(old, 'close'):
                    old.close()
            except Exception:
                break

    # 렌더 작업 제출
    def _submit_render(self, page_index, width, token, prefetch=False):
        key = (page_index, width, token)
        if key in self.render_futures:
            return
        def task():
            try:
                return self._render_page_sync(page_index, width), page_index, width, token
            except Exception as e:
                return e, page_index, width, token
        future = self.executor.submit(task)
        self.render_futures[key] = future
        def on_done(f):
            result, pidx, w, t = f.result()
            if isinstance(result, Exception):
                return
            def apply():
                # 토큰이 최신인지 확인
                if t != self.render_token:
                    return
                self._cache_put(pidx, result)
                # 현재 보여주는 페이지면 새로 그리기
                if pidx == self.current_page and not prefetch:
                    self.update_page_display()
            self.root.after(0, apply)
        future.add_done_callback(on_done)
            
    def on_mousewheel(self, event):
        self.preview_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        
    def on_merge_file_select(self, event):
        selection = self.merge_listbox.curselection()
        if selection and self.pdf_files:
            selected_index = selection[0]
            if selected_index < len(self.pdf_files):
                selected_file = self.pdf_files[selected_index]
                try:
                    self.load_preview(selected_file)
                except Exception as e:
                    # 미리보기가 실패해도 선택은 유지
                    print(f"미리보기 로드 실패: {e}")
                    self.preview_file_label.config(text=f"미리보기 불가: {os.path.basename(selected_file)}")
        
    def add_files_to_merge(self):
        files = filedialog.askopenfilenames(
            title="병합할 PDF 파일 선택",
            filetypes=[("PDF files", "*.pdf")]
        )
        for file in files:
            if file not in self.pdf_files:
                self.pdf_files.append(file)
                self.merge_listbox.insert(tk.END, os.path.basename(file))
                
    def remove_files_from_merge(self):
        selected_indices = self.merge_listbox.curselection()
        for i in reversed(selected_indices):
            self.merge_listbox.delete(i)
            del self.pdf_files[i]
            
    def move_up(self):
        selected = self.merge_listbox.curselection()
        if selected and selected[0] > 0:
            idx = selected[0]
            # 리스트박스에서 이동
            item = self.merge_listbox.get(idx)
            self.merge_listbox.delete(idx)
            self.merge_listbox.insert(idx-1, item)
            self.merge_listbox.selection_set(idx-1)
            
            # 파일 리스트에서도 이동
            self.pdf_files[idx], self.pdf_files[idx-1] = self.pdf_files[idx-1], self.pdf_files[idx]
            
    def move_down(self):
        selected = self.merge_listbox.curselection()
        if selected and selected[0] < self.merge_listbox.size() - 1:
            idx = selected[0]
            # 리스트박스에서 이동
            item = self.merge_listbox.get(idx)
            self.merge_listbox.delete(idx)
            self.merge_listbox.insert(idx+1, item)
            self.merge_listbox.selection_set(idx+1)
            
            # 파일 리스트에서도 이동
            self.pdf_files[idx], self.pdf_files[idx+1] = self.pdf_files[idx+1], self.pdf_files[idx]
            
    def select_file_to_split(self):
        file = filedialog.askopenfilename(
            title="분리할 PDF 파일 선택",
            filetypes=[("PDF files", "*.pdf")]
        )
        if file:
            self.split_file_var.set(file)
            try:
                self.load_preview(file)
            except Exception as e:
                print(f"미리보기 로드 실패: {e}")
            
    def select_file_to_rotate(self):
        file = filedialog.askopenfilename(
            title="회전할 PDF 파일 선택",
            filetypes=[("PDF files", "*.pdf")]
        )
        if file:
            self.rotate_file_var.set(file)
            try:
                self.load_preview(file)
            except Exception as e:
                print(f"미리보기 로드 실패: {e}")
                
    def show_preview_setup_help(self):
        help_msg = """PDF 미리보기 기능을 사용하려면 추가 설정이 필요합니다.\n\n필요한 라이브러리:\n 1. pdf 파일의 처리를 위해 Poppler 가 필요하며, 내장되어 있습니다.\n 2. 해당파일이 누락되면 미리보기가 되지 않습니다. \n \n(누락시)Windows 사용자 - Poppler 설치:\n방법 1: conda install -c conda-forge poppler\n방법 2: https://github.com/oschwartz10612/poppler-windows\n        에서 다운로드 후 PATH에 추가\n\n미리보기 없이도 PDF 병합/분리/회전 기능은 정상 작동합니다.\n2025.6.20,  Make by. Chris"""
        
        messagebox.showinfo("미리보기 설정 안내", help_msg)
            
    def merge_pdfs(self):
        if not self.pdf_files:
            messagebox.showwarning("경고", "병합할 PDF 파일을 선택해주세요.")
            return
            
        output_file = filedialog.asksaveasfilename(
            title="병합된 PDF 저장",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")]
        )
        
        if not output_file:
            return
            
        try:
            merger = PyPDF2.PdfMerger()
            
            for file_path in self.pdf_files:
                merger.append(file_path)
                
            with open(output_file, 'wb') as output:
                merger.write(output)
                
            merger.close()
            messagebox.showinfo("완료", f"PDF 병합이 완료되었습니다.\n저장 위치: {output_file}")
            
        except Exception as e:
            messagebox.showerror("오류", f"PDF 병합 중 오류가 발생했습니다:\n{str(e)}")

    # (삭제됨) 병합 리스트 DnD 함수들 — 위/아래 버튼으로 정렬

    def split_pdf(self):
        if not self.split_file_var.get():
            messagebox.showwarning("경고", "분리할 PDF 파일을 선택해주세요.")
            return
            
        input_file = self.split_file_var.get()
        
        try:
            with open(input_file, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                total_pages = len(reader.pages)
                
                if self.split_method.get() == "pages":
                    # 페이지별 분리
                    output_dir = filedialog.askdirectory(title="분리된 파일들을 저장할 폴더 선택")
                    if not output_dir:
                        return
                        
                    base_name = Path(input_file).stem
                    
                    for i, page in enumerate(reader.pages):
                        writer = PyPDF2.PdfWriter()
                        writer.add_page(page)
                        
                        output_path = os.path.join(output_dir, f"{base_name}_page_{i+1}.pdf")
                        with open(output_path, 'wb') as output_file:
                            writer.write(output_file)
                            
                    messagebox.showinfo("완료", f"PDF가 {total_pages}개 파일로 분리되었습니다.\n저장 위치: {output_dir}")
                    
                else:
                    # 범위별 분리
                    page_ranges = self.page_range_var.get().strip()
                    if not page_ranges:
                        messagebox.showwarning("경고", "페이지 범위를 입력해주세요.")
                        return
                        
                    output_file = filedialog.asksaveasfilename(
                        title="분리된 PDF 저장",
                        defaultextension=".pdf",
                        filetypes=[("PDF files", "*.pdf")]
                    )
                    
                    if not output_file:
                        return
                        
                    writer = PyPDF2.PdfWriter()
                    page_numbers = self.parse_page_ranges(page_ranges, total_pages)
                    
                    for page_num in page_numbers:
                        writer.add_page(reader.pages[page_num - 1])
                        
                    with open(output_file, 'wb') as output:
                        writer.write(output)
                        
                    messagebox.showinfo("완료", f"지정된 페이지가 분리되었습니다.\n저장 위치: {output_file}")
                    
        except Exception as e:
            messagebox.showerror("오류", f"PDF 분리 중 오류가 발생했습니다:\n{str(e)}")
            
    def rotate_pdf(self):
        if not self.rotate_file_var.get():
            messagebox.showwarning("경고", "회전할 PDF 파일을 선택해주세요.")
            return
            
        input_file = self.rotate_file_var.get()
        angle = int(self.rotation_angle.get())
        
        output_file = filedialog.asksaveasfilename(
            title="회전된 PDF 저장",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")]
        )
        
        if not output_file:
            return
            
        try:
            with open(input_file, 'rb') as file:
                reader = PyPDF2.PdfReader(file)
                writer = PyPDF2.PdfWriter()
                
                total_pages = len(reader.pages)
                pages_to_rotate = self.rotate_pages_var.get().strip()
                
                if not pages_to_rotate:
                    # 전체 페이지 회전
                    page_numbers = list(range(1, total_pages + 1))
                else:
                    # 지정된 페이지만 회전
                    page_numbers = self.parse_page_ranges(pages_to_rotate, total_pages)
                
                for i, page in enumerate(reader.pages):
                    if (i + 1) in page_numbers:
                        rotated_page = page.rotate(angle)
                        writer.add_page(rotated_page)
                    else:
                        writer.add_page(page)
                        
                with open(output_file, 'wb') as output:
                    writer.write(output)
                    
                messagebox.showinfo("완료", f"PDF 회전이 완료되었습니다.\n저장 위치: {output_file}")
                
        except Exception as e:
            messagebox.showerror("오류", f"PDF 회전 중 오류가 발생했습니다:\n{str(e)}")

    def select_p2i_file(self):
        file = filedialog.askopenfilename(
            title="이미지로 변환할 PDF 파일 선택",
            filetypes=[("PDF files", "*.pdf")]
        )
        if file:
            self.p2i_file_var.set(file)
            self.load_preview(file)

    def select_p2i_folder(self):
        folder = filedialog.askdirectory(title="이미지를 저장할 폴더 선택")
        if folder:
            self.p2i_folder_var.set(folder)

    def convert_pdf_to_images(self):
        pdf_path = self.p2i_file_var.get()
        output_folder = self.p2i_folder_var.get()

        if not pdf_path or not output_folder:
            messagebox.showwarning("경고", "PDF 파일과 저장할 폴더를 모두 선택해주세요.")
            return

        try:
            self.root.config(cursor="wait")
            self.root.update()
            
            poppler_dir = Path(__file__).parent / "poppler" / "Library" / "bin"
            poppler_path = str(poppler_dir) if poppler_dir.exists() else None
            
            if poppler_path:
                images = pdf2image.convert_from_path(pdf_path, poppler_path=poppler_path)
            else:
                images = pdf2image.convert_from_path(pdf_path)

            base_name = Path(pdf_path).stem
            for i, image in enumerate(images):
                image_path = os.path.join(output_folder, f"{base_name}_page_{i + 1}.png")
                image.save(image_path, "PNG")

            messagebox.showinfo("완료", f"{len(images)}개의 이미지가 성공적으로 변환되었습니다.\n저장 위치: {output_folder}")

        except Exception as e:
            messagebox.showerror("오류", f"PDF를 이미지로 변환하는 중 오류가 발생했습니다:\n{str(e)}")
        finally:
            self.root.config(cursor="")

    def add_images_to_convert(self):
        files = filedialog.askopenfilenames(
            title="PDF로 변환할 이미지 파일 선택",
            filetypes=[("Image files", "*.jpg *.jpeg *.png *.bmp *.gif")]
        )
        for file in files:
            if file not in self.image_files_for_pdf:
                self.image_files_for_pdf.append(file)
                self.i2p_listbox.insert(tk.END, os.path.basename(file))

    def remove_images_from_convert(self):
        selected_indices = self.i2p_listbox.curselection()
        for i in reversed(selected_indices):
            self.i2p_listbox.delete(i)
            del self.image_files_for_pdf[i]

    # 이미지 리스트: 위로/아래로 이동 (다중 선택 지원)
    def move_images_up(self):
        sel = list(self.i2p_listbox.curselection())
        if not sel:
            return
        sel_set = set(sel)
        new_sel = []
        for i in sel:
            if i > 0 and (i - 1) not in sel_set:
                # swap in underlying list
                self.image_files_for_pdf[i - 1], self.image_files_for_pdf[i] = (
                    self.image_files_for_pdf[i], self.image_files_for_pdf[i - 1]
                )
                new_sel.append(i - 1)
            else:
                new_sel.append(i)
        # refresh listbox
        self.i2p_listbox.delete(0, tk.END)
        for p in self.image_files_for_pdf:
            self.i2p_listbox.insert(tk.END, os.path.basename(p))
        # reselect
        self.i2p_listbox.selection_clear(0, tk.END)
        for i in new_sel:
            self.i2p_listbox.selection_set(i)

    def move_images_down(self):
        sel = list(self.i2p_listbox.curselection())
        if not sel:
            return
        sel_set = set(sel)
        new_sel = []
        size = self.i2p_listbox.size()
        # iterate reversed for safe swap down
        for i in reversed(sel):
            if i < size - 1 and (i + 1) not in sel_set:
                self.image_files_for_pdf[i + 1], self.image_files_for_pdf[i] = (
                    self.image_files_for_pdf[i], self.image_files_for_pdf[i + 1]
                )
                new_sel.append(i + 1)
            else:
                new_sel.append(i)
        # refresh listbox
        self.i2p_listbox.delete(0, tk.END)
        for p in self.image_files_for_pdf:
            self.i2p_listbox.insert(tk.END, os.path.basename(p))
        # reselect
        self.i2p_listbox.selection_clear(0, tk.END)
        for i in new_sel:
            self.i2p_listbox.selection_set(i)

    def convert_images_to_pdf(self):
        if not self.image_files_for_pdf:
            messagebox.showwarning("경고", "PDF로 변환할 이미지를 추가해주세요.")
            return

        output_file = filedialog.asksaveasfilename(
            title="변환된 PDF 저장",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")]
        )

        if not output_file:
            return

        try:
            self.root.config(cursor="wait")
            self.root.update()

            pil_images = []
            for file_path in self.image_files_for_pdf:
                img = Image.open(file_path)
                if img.mode == 'RGBA':
                    img = img.convert('RGB')
                pil_images.append(img)
            
            if pil_images:
                pil_images[0].save(output_file, save_all=True, append_images=pil_images[1:])
            
            messagebox.showinfo("완료", f"이미지 파일들이 PDF로 성공적으로 변환되었습니다.\n저장 위치: {output_file}")

        except Exception as e:
            messagebox.showerror("오류", f"이미지를 PDF로 변환하는 중 오류가 발생했습니다:\n{str(e)}")
        finally:
            self.root.config(cursor="")
            
    def parse_page_ranges(self, ranges_str, total_pages):
        """페이지 범위 문자열을 파싱하여 페이지 번호 리스트 반환"""
        page_numbers = set()
        
        for range_part in ranges_str.split(','):
            range_part = range_part.strip()
            
            if '-' in range_part:
                # 범위 (예: 1-5)
                start, end = map(int, range_part.split('-'))
                start = max(1, start)
                end = min(total_pages, end)
                page_numbers.update(range(start, end + 1))
            else:
                # 단일 페이지 (예: 3)
                page_num = int(range_part)
                if 1 <= page_num <= total_pages:
                    page_numbers.add(page_num)
                    
        return sorted(list(page_numbers))

def main():
    root = tk.Tk()
    app = PDFManager(root)
    root.mainloop()

if __name__ == "__main__":
    main()
