# -*- coding: utf-8 -*-
"""
계량확인서 OCR 프로그램 v18
CustomTkinter 모던 UI + Google Cloud Vision API + Claude API 하이브리드 검수
9개 항목: NO, 일자, 차량번호, 거래처, 품명, 총중량, 공차중량, 실중량, 인수량
수기 영역 자동 차단 | 유연한 정규식 | 자동 엑셀 누적 저장
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import customtkinter as ctk
from PIL import Image, ImageTk, ImageOps
import base64
import json
import re
import os
import sys
import io
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from datetime import datetime
import threading
import webbrowser

try:
    import requests
except ImportError:
    import subprocess
    subprocess.check_call(['pip', 'install', 'requests'])
    import requests

try:
    import pandas as pd
except ImportError:
    import subprocess
    subprocess.check_call(['pip', 'install', 'pandas'])
    import pandas as pd

try:
    import anthropic
except ImportError:
    try:
        import subprocess as _sp
        _sp.check_call(['pip', 'install', 'anthropic'])
        import anthropic
    except Exception:
        anthropic = None

# PyInstaller exe 실행 시 exe 옆 경로 사용, 개발 시 스크립트 옆 경로 사용
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
    ASSET_DIR = getattr(sys, '_MEIPASS', BASE_DIR)
else:
    BASE_DIR = os.path.dirname(__file__)
    ASSET_DIR = BASE_DIR

CONFIG_FILE = os.path.join(BASE_DIR, 'ocr_config.json')
AUTO_SAVE_FILE = os.path.join(BASE_DIR, '계량확인서_데이터.xlsx')
LOGO_PATH = os.path.join(ASSET_DIR, 'logo', 'p33_logo.jpg')

# CustomTkinter 테마 설정
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

# 색상 상수
COLORS = {
    'bg': '#F5F7FA',
    'card': '#FFFFFF',
    'primary': '#2563EB',
    'primary_hover': '#1D4ED8',
    'text': '#1E293B',
    'text_secondary': '#64748B',
    'border': '#E2E8F0',
    'success': '#059669',
    'warning': '#D97706',
    'danger': '#DC2626',
    'accent_green': '#2D6B3F',
}


def fmt(value):
    """숫자에 1,000단위 콤마"""
    if not value:
        return ''
    clean = str(value).replace(',', '').replace(' ', '')
    if clean.isdigit():
        return f"{int(clean):,}"
    return value


class 계량확인서OCR(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("보성유지바이오 OCR 시스템")
        self.geometry("1500x900")
        self.configure(fg_color=COLORS['bg'])

        try:
            self.state('zoomed')
        except:
            pass

        self.extracted_data = []
        self.current_image_path = None
        self.image_list = []
        self.current_index = 0
        self.rotation_angle = 0
        self.photo = None
        self.logo_image = None
        self.api_key = ""
        self.claude_api_key = ""

        self.load_config()
        self.setup_ui()
        self.status_label.configure(text="준비 완료 — API 키를 입력하고 이미지를 선택하세요")

    # ============================================================
    # 설정
    # ============================================================
    def load_config(self):
        try:
            if os.path.exists(CONFIG_FILE):
                with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                    self.api_key = cfg.get('api_key', '')
                    self.claude_api_key = cfg.get('claude_api_key', '')
        except:
            pass

    def save_config(self):
        try:
            with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump({
                    'api_key': self.api_key,
                    'claude_api_key': self.claude_api_key
                }, f, ensure_ascii=False, indent=2)
        except:
            pass

    # ============================================================
    # UI 구성
    # ============================================================
    def setup_ui(self):
        # ── 헤더 (로고 + 제목) ──
        header = ctk.CTkFrame(self, fg_color=COLORS['card'], corner_radius=0, height=60)
        header.pack(fill=tk.X, side=tk.TOP)
        header.pack_propagate(False)

        header_inner = ctk.CTkFrame(header, fg_color='transparent')
        header_inner.pack(fill=tk.X, padx=20, pady=8)

        # 로고
        try:
            logo_pil = Image.open(LOGO_PATH).resize((44, 44), Image.Resampling.LANCZOS)
            self.logo_image = ctk.CTkImage(light_image=logo_pil, dark_image=logo_pil, size=(44, 44))
            ctk.CTkLabel(header_inner, image=self.logo_image, text="").pack(side=tk.LEFT, padx=(0, 10))
        except:
            pass

        ctk.CTkLabel(header_inner, text="보성유지바이오 OCR 시스템",
                     font=ctk.CTkFont(family='맑은 고딕', size=20, weight='bold'),
                     text_color=COLORS['accent_green']).pack(side=tk.LEFT)

        # ── 상단 툴바 (액션 버튼) ──
        toolbar = ctk.CTkFrame(self, fg_color='#EAF0F7', corner_radius=0, height=48)
        toolbar.pack(fill=tk.X, side=tk.TOP)
        toolbar.pack_propagate(False)

        tb = ctk.CTkFrame(toolbar, fg_color='transparent')
        tb.pack(fill=tk.X, padx=10, pady=6)

        btn_s = dict(height=34, corner_radius=8, font=ctk.CTkFont(size=12, weight='bold'))

        ctk.CTkButton(tb, text="이미지 선택", width=110, **btn_s,
                      command=self.select_images).pack(side=tk.LEFT, padx=(0, 4))
        ctk.CTkButton(tb, text="OCR 실행", width=95, **btn_s,
                      command=self.run_ocr).pack(side=tk.LEFT, padx=(0, 4))
        ctk.CTkButton(tb, text="데이터 추가", width=110,
                      fg_color=COLORS['success'], hover_color='#047857',
                      **btn_s, command=self.add_data).pack(side=tk.LEFT, padx=(0, 4))
        ctk.CTkButton(tb, text="확인 저장", width=95,
                      fg_color='#7C3AED', hover_color='#6D28D9',
                      **btn_s, command=self.save_to_excel).pack(side=tk.LEFT, padx=(0, 10))

        # 세퍼레이터
        ctk.CTkFrame(tb, fg_color=COLORS['border'], width=2, height=26).pack(side=tk.LEFT, padx=(0, 10))

        # 회전 버튼
        ctk.CTkButton(tb, text="↺ 90°", width=55, height=34, corner_radius=8,
                      font=ctk.CTkFont(size=11), fg_color='#F1F5F9', text_color=COLORS['text'],
                      hover_color='#E2E8F0', command=lambda: self.rotate_image(90)).pack(side=tk.LEFT, padx=(0, 3))
        ctk.CTkButton(tb, text="↻ 90°", width=55, height=34, corner_radius=8,
                      font=ctk.CTkFont(size=11), fg_color='#F1F5F9', text_color=COLORS['text'],
                      hover_color='#E2E8F0', command=lambda: self.rotate_image(-90)).pack(side=tk.LEFT, padx=(0, 10))

        # 세퍼레이터
        ctk.CTkFrame(tb, fg_color=COLORS['border'], width=2, height=26).pack(side=tk.LEFT, padx=(0, 10))

        # 이미지 네비게이션
        ctk.CTkButton(tb, text="◀", width=34, height=34, corner_radius=8,
                      fg_color='#F1F5F9', text_color=COLORS['text'], hover_color='#E2E8F0',
                      command=self.prev_image).pack(side=tk.LEFT, padx=(0, 3))
        self.image_counter = ctk.CTkLabel(tb, text="0 / 0",
                                          font=ctk.CTkFont(size=12, weight='bold'), width=60)
        self.image_counter.pack(side=tk.LEFT, padx=3)
        ctk.CTkButton(tb, text="▶", width=34, height=34, corner_radius=8,
                      fg_color='#F1F5F9', text_color=COLORS['text'], hover_color='#E2E8F0',
                      command=self.next_image).pack(side=tk.LEFT, padx=(0, 10))

        # 세퍼레이터
        ctk.CTkFrame(tb, fg_color=COLORS['border'], width=2, height=26).pack(side=tk.LEFT, padx=(0, 10))

        # 전체 자동처리
        ctk.CTkButton(tb, text="전체 자동처리", width=120,
                      fg_color=COLORS['warning'], hover_color='#B45309',
                      **btn_s, command=self.process_all_images).pack(side=tk.LEFT, padx=(0, 4))

        # 우측: 수기입력(초기화)
        ctk.CTkButton(tb, text="초기화", width=80,
                      fg_color='#FEE2E2', text_color=COLORS['danger'], hover_color='#FECACA',
                      **btn_s, command=self.clear_data).pack(side=tk.RIGHT)

        # ── 메인 컨테이너 ──
        container = ctk.CTkFrame(self, fg_color='transparent')
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(8, 5))

        # ── API 설정 카드 ──
        api_card = ctk.CTkFrame(container, fg_color=COLORS['card'], corner_radius=10)
        api_card.pack(fill=tk.X, pady=(0, 8))

        api_inner = ctk.CTkFrame(api_card, fg_color='transparent')
        api_inner.pack(fill=tk.X, padx=12, pady=8)

        # Vision API 행
        gv_row = ctk.CTkFrame(api_inner, fg_color='transparent')
        gv_row.pack(fill=tk.X, pady=2)

        ctk.CTkLabel(gv_row, text="Vision API", font=ctk.CTkFont(size=12, weight='bold'),
                     width=85, anchor='e').pack(side=tk.LEFT, padx=(0, 6))
        self.api_key_entry = ctk.CTkEntry(gv_row, width=280, height=30,
                                          font=ctk.CTkFont(size=11), show="●",
                                          corner_radius=6, placeholder_text="Google Cloud Vision API 키 입력")
        self.api_key_entry.pack(side=tk.LEFT, padx=(0, 4))
        if self.api_key:
            self.api_key_entry.insert(0, self.api_key)

        self.show_key_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(gv_row, text="보기", variable=self.show_key_var,
                        command=lambda: self.api_key_entry.configure(
                            show="" if self.show_key_var.get() else "●"),
                        width=50, font=ctk.CTkFont(size=10)).pack(side=tk.LEFT, padx=(0, 10))

        ctk.CTkLabel(gv_row, text="Google Cloud Vision API 키가 필요합니다.",
                     font=ctk.CTkFont(size=10), text_color=COLORS['text_secondary']).pack(side=tk.LEFT, padx=(0, 4))
        ctk.CTkButton(gv_row, text="발급받기 →", width=75, height=22, corner_radius=5,
                      font=ctk.CTkFont(size=10), fg_color='transparent',
                      text_color=COLORS['primary'], hover_color='#EFF6FF',
                      command=lambda: webbrowser.open('https://console.cloud.google.com/')).pack(side=tk.LEFT)

        # Claude API 행
        cl_row = ctk.CTkFrame(api_inner, fg_color='transparent')
        cl_row.pack(fill=tk.X, pady=2)

        ctk.CTkLabel(cl_row, text="Claude API", font=ctk.CTkFont(size=12, weight='bold'),
                     width=85, anchor='e').pack(side=tk.LEFT, padx=(0, 6))
        self.claude_key_entry = ctk.CTkEntry(cl_row, width=280, height=30,
                                             font=ctk.CTkFont(size=11), show="●",
                                             corner_radius=6, placeholder_text="Claude API 키 입력 (선택)")
        self.claude_key_entry.pack(side=tk.LEFT, padx=(0, 4))
        if self.claude_api_key:
            self.claude_key_entry.insert(0, self.claude_api_key)

        self.show_claude_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(cl_row, text="보기", variable=self.show_claude_var,
                        command=lambda: self.claude_key_entry.configure(
                            show="" if self.show_claude_var.get() else "●"),
                        width=50, font=ctk.CTkFont(size=10)).pack(side=tk.LEFT, padx=(0, 10))

        ctk.CTkLabel(cl_row, text="보조 검수용 (선택사항)",
                     font=ctk.CTkFont(size=10), text_color=COLORS['text_secondary']).pack(side=tk.LEFT, padx=(0, 4))
        ctk.CTkButton(cl_row, text="발급받기 →", width=75, height=22, corner_radius=5,
                      font=ctk.CTkFont(size=10), fg_color='transparent',
                      text_color=COLORS['primary'], hover_color='#EFF6FF',
                      command=lambda: webbrowser.open('https://console.anthropic.com/')).pack(side=tk.LEFT)

        # 버튼 행
        btn_row = ctk.CTkFrame(api_inner, fg_color='transparent')
        btn_row.pack(fill=tk.X, pady=(4, 0))

        ctk.CTkButton(btn_row, text="설명서 보기", width=100, height=28, corner_radius=6,
                      font=ctk.CTkFont(size=11), fg_color='#F1F5F9', text_color=COLORS['text'],
                      hover_color='#E2E8F0', command=self._show_api_guide).pack(side=tk.LEFT, padx=(0, 6))
        ctk.CTkButton(btn_row, text="키 저장", width=80, height=28, corner_radius=6,
                      font=ctk.CTkFont(size=11, weight='bold'),
                      command=self._save_key).pack(side=tk.LEFT)

        # ── 메인 2분할 영역 ──
        main_area = ctk.CTkFrame(container, fg_color='transparent')
        main_area.pack(fill=tk.BOTH, expand=True)
        main_area.grid_columnconfigure(0, weight=1)
        main_area.grid_columnconfigure(1, weight=1)
        main_area.grid_rowconfigure(0, weight=1)

        # ── 왼쪽: 이미지 미리보기 ──
        left_card = ctk.CTkFrame(main_area, fg_color=COLORS['card'], corner_radius=10)
        left_card.grid(row=0, column=0, sticky='nsew', padx=(0, 4), pady=0)

        left_header = ctk.CTkFrame(left_card, fg_color='transparent')
        left_header.pack(fill=tk.X, padx=10, pady=(8, 4))
        ctk.CTkLabel(left_header, text="이미지 미리보기",
                     font=ctk.CTkFont(size=13, weight='bold')).pack(side=tk.LEFT)

        # 캔버스
        canvas_frame = ctk.CTkFrame(left_card, fg_color='#F8FAFC', corner_radius=8)
        canvas_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        self.canvas = tk.Canvas(canvas_frame, bg='#F8FAFC', highlightthickness=0)
        self.canvas.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)

        # ── 오른쪽: 결과 영역 ──
        right_card = ctk.CTkFrame(main_area, fg_color=COLORS['card'], corner_radius=10)
        right_card.grid(row=0, column=1, sticky='nsew', padx=(4, 0), pady=0)

        right_scroll = ctk.CTkFrame(right_card, fg_color='transparent')
        right_scroll.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)

        # 추출 데이터 필드
        field_section = ctk.CTkFrame(right_scroll, fg_color='#F8FAFC', corner_radius=8)
        field_section.pack(fill=tk.X, pady=(0, 6))

        ctk.CTkLabel(field_section, text="추출된 데이터 (수정 가능)",
                     font=ctk.CTkFont(size=12, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))

        fields_grid = ctk.CTkFrame(field_section, fg_color='transparent')
        fields_grid.pack(fill=tk.X, padx=10, pady=(0, 8))

        self.fields = {}
        field_defs = [
            ("no", "NO", 0, 0), ("date", "일자", 0, 1),
            ("vehicle_no", "차량번호", 1, 0), ("origin", "거래처", 1, 1),
            ("product", "품명", 2, 0), ("total_weight", "총중량(kg)", 2, 1),
            ("empty_weight", "공차중량(kg)", 3, 0), ("net_weight", "실중량(kg)", 3, 1),
            ("received", "인수량(kg)", 4, 0),
        ]
        for key, label, r, c in field_defs:
            cell = ctk.CTkFrame(fields_grid, fg_color='transparent')
            cell.grid(row=r, column=c, sticky='ew', padx=3, pady=2)
            fields_grid.grid_columnconfigure(c, weight=1)

            ctk.CTkLabel(cell, text=label, font=ctk.CTkFont(size=11, weight='bold'),
                         text_color=COLORS['text_secondary'], width=85, anchor='e').pack(side=tk.LEFT, padx=(0, 4))
            e = ctk.CTkEntry(cell, height=28, corner_radius=6, font=ctk.CTkFont(size=11))
            e.pack(side=tk.LEFT, fill=tk.X, expand=True)
            self.fields[key] = e

        # OCR 텍스트 박스
        ocr_section = ctk.CTkFrame(right_scroll, fg_color='#F8FAFC', corner_radius=8)
        ocr_section.pack(fill=tk.X, pady=(0, 6))

        ctk.CTkLabel(ocr_section, text="OCR 인식 텍스트 (참고용)",
                     font=ctk.CTkFont(size=12, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))
        self.ocr_text = ctk.CTkTextbox(ocr_section, height=80, corner_radius=6,
                                       font=ctk.CTkFont(family='맑은 고딕', size=10))
        self.ocr_text.pack(fill=tk.X, padx=10, pady=(0, 8))

        # 데이터 목록 (TreeView)
        tree_section = ctk.CTkFrame(right_scroll, fg_color='#F8FAFC', corner_radius=8)
        tree_section.pack(fill=tk.BOTH, expand=True)

        ctk.CTkLabel(tree_section, text="저장된 데이터 목록",
                     font=ctk.CTkFont(size=12, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))

        tree_frame = ctk.CTkFrame(tree_section, fg_color='transparent')
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))

        # TreeView 스타일
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Modern.Treeview',
                        font=('맑은 고딕', 9), rowheight=26,
                        background='#FFFFFF', fieldbackground='#FFFFFF',
                        foreground='#1E293B', borderwidth=0)
        style.configure('Modern.Treeview.Heading',
                        font=('맑은 고딕', 9, 'bold'),
                        background='#F1F5F9', foreground='#475569',
                        borderwidth=0, relief='flat')
        style.map('Modern.Treeview', background=[('selected', '#DBEAFE')],
                  foreground=[('selected', '#1E40AF')])

        cols = ("no", "date", "vehicle_no", "origin", "product",
                "total_weight", "empty_weight", "net_weight", "received")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show='headings',
                                 height=6, style='Modern.Treeview')
        for col, name, w in [
            ("no", "NO", 50), ("date", "일자", 85), ("vehicle_no", "차량", 50),
            ("origin", "거래처", 70), ("product", "품명", 50), ("total_weight", "총중량", 70),
            ("empty_weight", "공차중량", 70), ("net_weight", "실중량", 70), ("received", "인수량", 70)]:
            self.tree.heading(col, text=name)
            self.tree.column(col, width=w, anchor=tk.CENTER)
        tsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tsb.pack(side=tk.RIGHT, fill=tk.Y)

        # 목록 조작 버튼
        tree_btn = ctk.CTkFrame(tree_section, fg_color='transparent')
        tree_btn.pack(fill=tk.X, padx=10, pady=(0, 8))
        ctk.CTkButton(tree_btn, text="선택 삭제", width=80, height=26, corner_radius=6,
                      font=ctk.CTkFont(size=10), fg_color='#FEE2E2', text_color=COLORS['danger'],
                      hover_color='#FECACA', command=self.delete_selected).pack(side=tk.LEFT, padx=(0, 4))
        ctk.CTkButton(tree_btn, text="선택 수정", width=80, height=26, corner_radius=6,
                      font=ctk.CTkFont(size=10), fg_color='#F1F5F9', text_color=COLORS['text'],
                      hover_color='#E2E8F0', command=self.edit_selected).pack(side=tk.LEFT)

        # ── 상태 바 ──
        status_bar = ctk.CTkFrame(self, fg_color=COLORS['card'], corner_radius=0, height=28)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        self.status_label = ctk.CTkLabel(status_bar, text="준비 중...",
                                         font=ctk.CTkFont(size=10),
                                         text_color=COLORS['text_secondary'], anchor='w')
        self.status_label.pack(side=tk.LEFT, padx=12)
        self.data_count_label = ctk.CTkLabel(status_bar, text="저장: 0건",
                                             font=ctk.CTkFont(size=10, weight='bold'),
                                             text_color=COLORS['primary'])
        self.data_count_label.pack(side=tk.RIGHT, padx=12)

    # ============================================================
    # 설명서 팝업 (CustomTkinter)
    # ============================================================
    def _show_api_guide(self):
        popup = ctk.CTkToplevel(self)
        popup.title("API 키 발급 가이드")
        popup.geometry("720x640")
        popup.resizable(True, True)
        popup.transient(self)
        popup.grab_set()

        popup.update_idletasks()
        pw, ph = 720, 640
        sx = (popup.winfo_screenwidth() - pw) // 2
        sy = (popup.winfo_screenheight() - ph) // 2
        popup.geometry(f"{pw}x{ph}+{sx}+{sy}")

        # 스크롤 가능한 텍스트 (tk.Text 사용 - 태그 지원)
        frame = ctk.CTkFrame(popup, fg_color='transparent')
        frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(15, 5))

        text_widget = tk.Text(frame, wrap=tk.WORD, font=('맑은 고딕', 11),
                              padx=20, pady=20, spacing2=4, spacing3=6,
                              relief='flat', borderwidth=0, bg='#FFFFFF')
        scrollbar = ctk.CTkScrollbar(frame, command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 태그
        text_widget.tag_configure('title', font=('맑은 고딕', 18, 'bold'), spacing3=14)
        text_widget.tag_configure('section', font=('맑은 고딕', 13, 'bold'), spacing1=12, spacing3=4)
        text_widget.tag_configure('body', font=('맑은 고딕', 11), spacing2=3, lmargin1=10, lmargin2=25)
        text_widget.tag_configure('warning', font=('맑은 고딕', 11, 'bold'), foreground='#DC2626',
                                  spacing1=6, spacing3=10, lmargin1=10, lmargin2=25)
        text_widget.tag_configure('bold_inline', font=('맑은 고딕', 11, 'bold'))

        text_widget.insert(tk.END, "💡 10분 만에 끝내는 API 키 발급 가이드\n\n", 'title')

        text_widget.insert(tk.END, "📌 1. 구글 비전 (Google Cloud Vision API) 발급\n", 'section')
        text_widget.insert(tk.END,
            "① 메인 화면 우측의 [발급받기] 링크를 클릭하여 구글 클라우드 접속 및 로그인합니다.\n"
            "② 화면 좌측 상단의 [☰ (햄버거 메뉴)]를 클릭 ➔ [API 및 서비스] ➔ [사용자 인증 정보]를 클릭합니다.\n"
            "③ 화면 상단의 [+ 사용자 인증 정보 만들기] ➔ [API 키]를 클릭합니다.\n"
            "④ 화면에 나타난 'AIza...' 로 시작하는 긴 영문/숫자 키를 복사하여 프로그램 좌측 [Vision API] 칸에 붙여넣습니다.\n", 'body')
        text_widget.insert(tk.END,
            "🚨 [필수 주의사항] 요금 폭탄을 막기 위해 발급된 키의 이름을 클릭한 후, "
            "화면 하단의 'API 제한사항'에서 반드시 'Cloud Vision API'만 허용하도록 체크하고 [저장]해 주세요!\n\n", 'warning')

        text_widget.insert(tk.END, "📌 2. 클로드 (Claude API) 보조 검수용 발급\n", 'section')
        text_widget.insert(tk.END,
            "① 메인 화면 우측의 [발급받기] 링크를 클릭하여 앤스로픽(Anthropic) 콘솔 가입 및 로그인합니다.\n"
            "② 로그인 후 첫 화면 중앙에 있는 [Get API Key] 버튼을 누르거나, 좌측 메뉴에서 [API keys]를 클릭합니다.\n"
            "③ 우측 상단의 검은색 [+ Create Key] 버튼을 클릭하고, 사용할 이름(예: 보성유지)을 적어 키를 생성합니다.\n"
            "④ 화면에 나타난 'sk-ant-...' 로 시작하는 키를 복사하여 프로그램 좌측 [Claude API] 칸에 붙여넣습니다.\n", 'body')
        text_widget.insert(tk.END,
            "🚨 [필수 주의사항] 클로드 API 키는 보안상 생성 직후 '딱 한 번만' 화면에 표시됩니다. "
            "창을 닫기 전에 반드시 복사해서 프로그램에 붙여넣어 주시고, 외부에 유출되지 않도록 주의해 주세요!", 'warning')

        # Bold 처리
        for target in ['[☰ (햄버거 메뉴)]', '[사용자 인증 정보]', '[API 키]', '[API keys]']:
            start = '1.0'
            while True:
                pos = text_widget.search(target, start, stopindex=tk.END)
                if not pos:
                    break
                end = f"{pos}+{len(target)}c"
                text_widget.tag_add('bold_inline', pos, end)
                start = end

        text_widget.configure(state=tk.DISABLED)

        ctk.CTkButton(popup, text="닫기", width=120, height=36, corner_radius=10,
                      font=ctk.CTkFont(size=13, weight='bold'),
                      command=popup.destroy).pack(pady=(5, 15))

    def _save_key(self):
        self.api_key = self.api_key_entry.get().strip()
        self.claude_api_key = self.claude_key_entry.get().strip()
        if self.api_key:
            self.save_config()
            claude_msg = " + Claude API" if self.claude_api_key else ""
            self.status_label.configure(text=f"✅ API 키 저장 완료 (Vision{claude_msg})")
        else:
            messagebox.showwarning("알림", "Vision API 키를 입력해주세요.")

    def _get_key(self):
        k = self.api_key_entry.get().strip()
        if not k:
            messagebox.showwarning("알림", "API 키를 입력해주세요.")
        return k

    # ============================================================
    # Vision API 호출 (단어 좌표 포함)
    # ============================================================
    def call_vision_api(self, pil_image):
        api_key = self.api_key_entry.get().strip()
        if not api_key:
            return None, []

        buf = io.BytesIO()
        pil_image.save(buf, format='JPEG', quality=95)
        b64 = base64.b64encode(buf.getvalue()).decode('utf-8')

        url = f"https://vision.googleapis.com/v1/images:annotate?key={api_key}"
        body = {
            "requests": [{
                "image": {"content": b64},
                "features": [{"type": "DOCUMENT_TEXT_DETECTION"}]
            }]
        }

        resp = requests.post(url, json=body, timeout=60)
        if resp.status_code != 200:
            msg = resp.json().get('error', {}).get('message', '알 수 없는 오류')
            raise Exception(f"API 오류 ({resp.status_code}): {msg}")

        data = resp.json().get('responses', [{}])[0]
        anns = data.get('textAnnotations', [])

        if not anns:
            return '', []

        full_text = anns[0].get('description', '')

        words = []
        for ann in anns[1:]:
            desc = ann.get('description', '')
            verts = ann.get('boundingPoly', {}).get('vertices', [])
            if desc and len(verts) >= 4:
                xs = [v.get('x', 0) for v in verts]
                ys = [v.get('y', 0) for v in verts]
                words.append({
                    'text': desc,
                    'cx': sum(xs) / 4, 'cy': sum(ys) / 4,
                    'x1': min(xs), 'y1': min(ys),
                    'x2': max(xs), 'y2': max(ys),
                    'h': max(ys) - min(ys)
                })

        return full_text, words

    # ============================================================
    # 좌표 기반 행 그룹핑 + 줄 재구성
    # ============================================================
    def group_into_rows(self, words):
        if not words:
            return []

        avg_h = sum(w['h'] for w in words) / len(words) if words else 20
        threshold = avg_h * 0.45

        sorted_w = sorted(words, key=lambda w: w['cy'])
        rows = []
        cur_row = [sorted_w[0]]
        cur_y_sum = sorted_w[0]['cy']

        for w in sorted_w[1:]:
            cur_avg_y = cur_y_sum / len(cur_row)
            if abs(w['cy'] - cur_avg_y) < threshold:
                cur_row.append(w)
                cur_y_sum += w['cy']
            else:
                cur_row.sort(key=lambda x: x['x1'])
                rows.append(cur_row)
                cur_row = [w]
                cur_y_sum = w['cy']

        if cur_row:
            cur_row.sort(key=lambda x: x['x1'])
            rows.append(cur_row)

        return rows

    def reconstruct_text(self, words):
        rows = self.group_into_rows(words)
        lines = []
        for row_words in rows:
            parts = []
            prev_x2 = None
            for w in row_words:
                if prev_x2 is not None:
                    gap = w['x1'] - prev_x2
                    avg_char_w = (w['x2'] - w['x1']) / max(len(w['text']), 1)
                    if gap > avg_char_w * 1.5:
                        parts.append('  ')
                    elif gap > avg_char_w * 0.3:
                        parts.append(' ')
                parts.append(w['text'])
                prev_x2 = w['x2']
            lines.append(''.join(parts))
        return '\n'.join(lines)

    def row_text(self, row_words):
        return ''.join(w['text'] for w in row_words)

    def row_value_after_label(self, row_words, label_pattern):
        full = self.row_text(row_words)
        m = re.search(label_pattern, full)
        if not m:
            return ''
        label_end_char = m.end()
        char_count = 0
        label_end_x = 0
        label_end_idx = 0
        for i, w in enumerate(row_words):
            char_count += len(w['text'])
            if char_count >= label_end_char:
                label_end_x = w['x2']
                label_end_idx = i
                break
        value_parts = []
        for w in row_words[label_end_idx + 1:]:
            value_parts.append(w['text'])
        result = ''.join(value_parts).strip()
        result = re.sub(r'^[시분:\s]+', '', result)
        return result

    # ============================================================
    # 유틸리티: 숫자 클렌징
    # ============================================================
    @staticmethod
    def _clean_number(text):
        if not text:
            return ''
        cleaned = re.sub(r'[^\d]', '', str(text))
        if cleaned and cleaned.isdigit() and int(cleaned) >= 10:
            return str(int(cleaned))
        return ''

    # ============================================================
    # 유틸리티: 라벨→값 추출 (행 내 X좌표 기반)
    # ============================================================
    LABEL_NOISE = {'시', '분', 'kg', 'KG', 'Kg', '%', '원', ':', '.', '(', ')'}

    def _extract_text_value(self, row_words, label_last_char):
        label_end_idx = -1
        for i, w in enumerate(row_words):
            if label_last_char in w['text']:
                label_end_idx = i
                break
        if label_end_idx < 0:
            return ''
        label_word = row_words[label_end_idx]
        label_cy = label_word['cy']
        label_h = label_word['h'] if label_word['h'] > 0 else 20
        result_parts = []
        for w in row_words[label_end_idx + 1:]:
            t = w['text'].strip()
            if not t:
                continue
            if t in self.LABEL_NOISE:
                if result_parts:
                    break
                continue
            if re.match(r'^[\d,.\s]+$', t):
                if result_parts:
                    break
                continue
            if re.search(r'[가-힣]', t):
                if abs(w['cy'] - label_cy) > label_h * 0.7:
                    if result_parts:
                        break
                    continue
                result_parts.append(t)
            else:
                if result_parts:
                    break
        return ''.join(result_parts)

    # ============================================================
    # 노이즈 경계 감지
    # ============================================================
    NOISE_MARKERS = ['단가', '총액', '운전자', '운전', '계량자', '상기와', '증명', '보성유지']

    def _find_noise_cutoff(self, rows):
        for row_words in rows:
            rt = ''.join(w['text'] for w in row_words).replace(' ', '')
            if any(marker in rt for marker in self.NOISE_MARKERS):
                return sum(w['cy'] for w in row_words) / len(row_words)
        return float('inf')

    # ============================================================
    # 좌표 근접 검색 v2
    # ============================================================
    def find_nearest_value(self, words, label_text, noise_y=float('inf')):
        label_word = None
        for w in words:
            if w['cy'] >= noise_y:
                continue
            if label_text in w['text']:
                label_word = w
                break
        if not label_word and len(label_text) >= 2:
            last_char = label_text[-1]
            prev_char = label_text[-2]
            for w in words:
                if w['cy'] >= noise_y:
                    continue
                if last_char in w['text'] and len(w['text'].strip()) <= 2:
                    for w2 in words:
                        if (prev_char in w2['text'] and
                            w2['x2'] <= w['x1'] + w['h'] * 3 and
                            abs(w2['cy'] - w['cy']) < w['h'] * 3):
                            label_word = w
                            break
                    if label_word:
                        break
        if not label_word:
            return ''
        avg_h = label_word['h'] if label_word['h'] > 0 else 20
        candidates = []
        for w in words:
            if (w['x1'] > label_word['x2'] - 5 and
                w['cy'] < noise_y and
                abs(w['cy'] - label_word['cy']) < avg_h * 2.0 and
                w is not label_word):
                x_dist = max(0, w['x1'] - label_word['x2'])
                candidates.append((x_dist, w))
        if not candidates:
            return ''
        candidates.sort(key=lambda x: x[0])
        first_word = None
        result_parts = []
        for _, cand in candidates:
            val = cand['text'].strip()
            if not val:
                continue
            if val in self.LABEL_NOISE:
                if result_parts:
                    break
                continue
            if re.match(r'^[\d,.\s]+$', val):
                if result_parts:
                    break
                continue
            if re.search(r'[가-힣]', val):
                if not first_word:
                    first_word = cand
                    result_parts.append(val)
                else:
                    gap = cand['x1'] - first_word['x2']
                    if gap < first_word['h'] * 3:
                        result_parts.append(val)
                        first_word = cand
                    else:
                        break
            else:
                if result_parts:
                    break
        return ''.join(result_parts)

    # ============================================================
    # 파싱 - 3단계 폴백 + 노이즈 차단
    # ============================================================
    def parse_ocr_results(self, full_text, words):
        ext = {
            'no': '', 'date': '', 'vehicle_no': '', 'origin': '', 'product': '',
            'total_weight': '', 'empty_weight': '', 'net_weight': '', 'received': ''
        }
        if not words:
            return ext

        rows = self.group_into_rows(words)
        noise_y = self._find_noise_cutoff(rows)

        # Phase 1: 행 기반 파싱
        for row_idx, row_words in enumerate(rows):
            avg_y = sum(w['cy'] for w in row_words) / len(row_words)
            if avg_y >= noise_y:
                continue

            rt = self.row_text(row_words)

            if not ext['no'] and re.search(r'N\s*O', rt, re.IGNORECASE):
                m = re.search(r'(\d{4,})', rt)
                if m:
                    ext['no'] = m.group(1).zfill(4)

            if not ext['date'] and re.search(r'[일날짜자]|년|월', rt):
                m = re.search(r'(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일?', rt)
                if not m:
                    m = re.search(r'(\d{4})[./-](\d{1,2})[./-](\d{1,2})', rt)
                if m:
                    try:
                        ext['date'] = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
                    except ValueError:
                        pass

            if not ext['vehicle_no'] and re.search(r'차\s*량', rt):
                m = re.search(r'(\d{4})', rt)
                if m:
                    ext['vehicle_no'] = m.group(1)

            if not ext['origin'] and re.search(r'거\s*래\s*처', rt):
                val = self._extract_text_value(row_words, '처')
                if val:
                    ext['origin'] = val

            if not ext['product'] and re.search(r'품\s*명', rt):
                val = self._extract_text_value(row_words, '명')
                if val:
                    ext['product'] = val

            if not ext['product']:
                for wi, w in enumerate(row_words):
                    if '품' not in w['text']:
                        continue
                    品_cy = w['cy']
                    品_h = w['h'] if w['h'] > 0 else 20
                    for w2 in row_words[wi + 1:]:
                        t2 = w2['text'].strip()
                        if t2 == '명' or t2 in self.LABEL_NOISE:
                            continue
                        if re.match(r'^[\d,.\s]+$', t2):
                            continue
                        if re.search(r'[가-힣]', t2):
                            if abs(w2['cy'] - 品_cy) <= 品_h * 0.7:
                                ext['product'] = t2
                            break
                    if not ext['product'] and row_idx + 1 < len(rows):
                        next_row = rows[row_idx + 1]
                        next_avg_y = sum(nw['cy'] for nw in next_row) / len(next_row)
                        if next_avg_y < noise_y:
                            for nw in next_row:
                                nt = nw['text'].strip()
                                if nt in ('명',) or nt in self.LABEL_NOISE:
                                    continue
                                if re.match(r'^[\d,.\s]+$', nt):
                                    continue
                                if re.search(r'[가-힣]', nt):
                                    ext['product'] = nt
                                    break
                    break

        # Phase 2: 좌표 근접 폴백
        if not ext['origin']:
            val = self.find_nearest_value(words, '거래처', noise_y)
            if val:
                ext['origin'] = val
        if not ext['product']:
            val = self.find_nearest_value(words, '품명', noise_y)
            if val:
                ext['product'] = val

        # Phase 2.5: 품명 전용 직접 스캔
        if not ext['product']:
            for w in words:
                if w['cy'] >= noise_y:
                    continue
                wt = w['text'].strip()
                if wt not in ('품', '명', '품명'):
                    continue
                avg_h = w['h'] if w['h'] > 0 else 20
                right_cands = []
                for w2 in words:
                    if (w2['x1'] > w['x2'] - 5 and
                        w2['cy'] < noise_y and
                        abs(w2['cy'] - w['cy']) < avg_h * 3 and
                        w2 is not w):
                        right_cands.append((w2['x1'] - w['x2'], w2))
                right_cands.sort(key=lambda x: x[0])
                for _, cand in right_cands:
                    val = cand['text'].strip()
                    if not val or val in self.LABEL_NOISE:
                        continue
                    if val in ('품', '명'):
                        continue
                    if re.match(r'^[\d,.\s]+$', val):
                        continue
                    if re.search(r'[가-힣]', val):
                        ext['product'] = val
                        break
                if ext['product']:
                    break

        if not ext['vehicle_no']:
            val = self.find_nearest_value(words, '번호', noise_y)
            if val:
                m = re.search(r'(\d{4})', val)
                if m:
                    ext['vehicle_no'] = m.group(1)

        # Phase 3: 전체 텍스트 폴백
        if not ext['date']:
            m = re.search(r'(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일?', full_text)
            if not m:
                m = re.search(r'(\d{4})[./-](\d{1,2})[./-](\d{1,2})', full_text)
            if m:
                try:
                    ext['date'] = f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
                except ValueError:
                    pass
        if not ext['no']:
            m = re.search(r'NO\s*[:.]?\s*(\d+)', full_text, re.IGNORECASE)
            if m:
                ext['no'] = m.group(1).zfill(4)

        # 중량 추출
        kg_values_by_y = []
        for row_words in rows:
            avg_y = sum(w['cy'] for w in row_words) / len(row_words)
            if avg_y >= noise_y:
                continue
            rt = self.row_text(row_words)
            for m in re.finditer(r'([\d][,\d]*[\d])\s*kg', rt, re.IGNORECASE):
                raw = self._clean_number(m.group(1))
                if raw:
                    kg_values_by_y.append((avg_y, raw))
        if not kg_values_by_y:
            for m in re.finditer(r'([\d][,\d]*[\d])\s*kg', full_text, re.IGNORECASE):
                raw = self._clean_number(m.group(1))
                if raw:
                    kg_values_by_y.append((0, raw))

        kg_values_by_y.sort(key=lambda x: x[0])
        kg_values = [v for _, v in kg_values_by_y]

        if len(kg_values) >= 1:
            ext['total_weight'] = kg_values[0]
        if len(kg_values) >= 2:
            ext['empty_weight'] = kg_values[1]
        if len(kg_values) >= 3:
            ext['net_weight'] = kg_values[2]
        if len(kg_values) >= 4:
            net = ext.get('net_weight', '')
            found = False
            for v in kg_values[3:]:
                if v == net:
                    ext['received'] = v
                    found = True
                    break
            if not found:
                ext['received'] = kg_values[-1]
        if not ext['received'] and ext['net_weight']:
            ext['received'] = ext['net_weight']

        for k in ['total_weight', 'empty_weight', 'net_weight', 'received']:
            ext[k] = fmt(ext[k])

        return ext

    # ============================================================
    # Claude API 보조 검수
    # ============================================================
    FIELD_NAMES = {
        'no': 'NO(일련번호)', 'date': '일자', 'vehicle_no': '차량번호',
        'origin': '거래처', 'product': '품명',
        'total_weight': '총중량(kg)', 'empty_weight': '공차중량(kg)',
        'net_weight': '실중량(kg)', 'received': '인수량(kg)'
    }

    def _fill_missing_with_claude(self, ext, ocr_text):
        if anthropic is None:
            return ext
        claude_key = self.claude_key_entry.get().strip()
        if not claude_key:
            return ext
        missing = {k: v for k, v in self.FIELD_NAMES.items() if not ext.get(k)}
        if not missing:
            return ext

        try:
            client = anthropic.Anthropic(api_key=claude_key)
            missing_list = '\n'.join(f'- {name}' for name in missing.values())
            json_keys = ', '.join(f'"{name}": "값"' for name in missing.values())

            prompt = (
                "너는 OCR 전문 교정가야. 아래는 '계량확인서'를 OCR로 인식한 텍스트야.\n"
                "이 텍스트에서 다음 누락된 항목의 값을 찾아줘.\n\n"
                f"[누락 항목]\n{missing_list}\n\n"
                f"[OCR 텍스트]\n{ocr_text}\n\n"
                f"반드시 다음 JSON 형식으로만 응답해 (다른 설명 절대 금지):\n"
                f"{{{json_keys}}}\n"
                "찾을 수 없는 항목은 빈 문자열 \"\"로 써. "
                "숫자는 콤마 없이 순수 숫자만 써."
            )

            message = client.messages.create(
                model="claude-haiku-4-5-20251001",
                max_tokens=256,
                messages=[{"role": "user", "content": prompt}]
            )

            response_text = message.content[0].text.strip()
            if '```' in response_text:
                response_text = re.sub(r'```\w*\n?', '', response_text).strip()

            result = json.loads(response_text)
            name_to_key = {v: k for k, v in self.FIELD_NAMES.items()}
            filled = []
            for name, value in result.items():
                key = name_to_key.get(name)
                if key and not ext.get(key) and value and value != '없음':
                    if key in ('total_weight', 'empty_weight', 'net_weight', 'received'):
                        cleaned = self._clean_number(value)
                        if cleaned:
                            ext[key] = fmt(cleaned)
                            filled.append(name)
                    else:
                        ext[key] = value.strip()
                        filled.append(name)
            if filled:
                print(f"  [Claude 보조] 보완된 항목: {', '.join(filled)}")
        except Exception as e:
            print(f"  [Claude API 오류] {e}")

        return ext

    # ============================================================
    # 이미지 관리
    # ============================================================
    def open_image(self, path):
        img = Image.open(path)
        try:
            img = ImageOps.exif_transpose(img)
        except:
            pass
        if self.rotation_angle != 0:
            img = img.rotate(-self.rotation_angle, expand=True)
        return img

    def select_images(self):
        files = filedialog.askopenfilenames(
            title="계량확인서 이미지 선택",
            filetypes=[("이미지 파일", "*.jpg *.jpeg *.png *.bmp"), ("모든 파일", "*.*")])
        if files:
            self.image_list = list(files)
            self.current_index = 0
            self.rotation_angle = 0
            self.display_current_image()
            self.update_image_counter()
            self.status_label.configure(text=f"📂 {len(self.image_list)}개 이미지 선택됨")
            self.run_ocr()

    def display_current_image(self):
        if not self.image_list:
            return
        self.current_image_path = self.image_list[self.current_index]
        try:
            img = self.open_image(self.current_image_path)
            self.update()
            cw = self.canvas.winfo_width() or 600
            ch = self.canvas.winfo_height() or 600
            ratio = min(cw / img.width, ch / img.height) * 0.95
            disp = img.resize((int(img.width * ratio), int(img.height * ratio)), Image.Resampling.LANCZOS)
            self.photo = ImageTk.PhotoImage(disp)
            self.canvas.delete("all")
            self.canvas.create_image(cw // 2, ch // 2, image=self.photo, anchor=tk.CENTER)
        except Exception as e:
            self.status_label.configure(text=f"이미지 오류: {e}")

    def rotate_image(self, angle):
        self.rotation_angle = (self.rotation_angle + angle) % 360
        self.display_current_image()
        self.status_label.configure(text=f"🔄 회전 {self.rotation_angle}° — OCR 실행을 눌러주세요")

    def prev_image(self):
        if self.image_list and self.current_index > 0:
            self.current_index -= 1
            self.rotation_angle = 0
            self.display_current_image()
            self.update_image_counter()
            self.clear_fields()
            self.run_ocr()

    def next_image(self):
        if self.image_list and self.current_index < len(self.image_list) - 1:
            self.current_index += 1
            self.rotation_angle = 0
            self.display_current_image()
            self.update_image_counter()
            self.clear_fields()
            self.run_ocr()

    def update_image_counter(self):
        t = len(self.image_list)
        c = self.current_index + 1 if t > 0 else 0
        self.image_counter.configure(text=f"{c} / {t}")

    # ============================================================
    # OCR 실행
    # ============================================================
    KEYS = ['no', 'date', 'vehicle_no', 'origin', 'product',
            'total_weight', 'empty_weight', 'net_weight', 'received']

    def run_ocr(self):
        if not self.current_image_path:
            messagebox.showwarning("알림", "이미지를 먼저 선택해주세요.")
            return
        if not self._get_key():
            return

        self.status_label.configure(text="🔄 Vision API OCR 처리 중...")
        self.update()

        def _work():
            try:
                img = self.open_image(self.current_image_path)
                full_text, words = self.call_vision_api(img)
                if full_text is None:
                    return

                ext = self.parse_ocr_results(full_text, words)

                missing_before = [k for k in self.KEYS if not ext.get(k)]
                if missing_before:
                    self.after(0, lambda: self.status_label.configure(
                        text="🤖 Claude API 보조 검수 중..."))
                    ext = self._fill_missing_with_claude(ext, full_text)

                reconstructed = self.reconstruct_text(words) if words else full_text
                claude_used = bool(missing_before) and self.claude_key_entry.get().strip()
                self.after(0, lambda: self._show_result(ext, reconstructed, claude_used))

            except Exception as e:
                self.after(0, lambda: self.status_label.configure(text=f"❌ 오류: {e}"))
                self.after(0, lambda: self._show_ocr_text(f"오류: {e}"))

        threading.Thread(target=_work, daemon=True).start()

    def _show_result(self, ext, display_text, claude_used=False):
        self.update_fields(ext)
        self._show_ocr_text(display_text)
        suffix = " (Claude 보조 검수 적용)" if claude_used else ""
        self.status_label.configure(text=f"✅ OCR 완료{suffix} — 결과 확인 후 '데이터 추가' 클릭")

    def _show_ocr_text(self, text):
        self.ocr_text.delete("1.0", tk.END)
        self.ocr_text.insert(tk.END, text)

    # ============================================================
    # 데이터 관리
    # ============================================================
    def update_fields(self, data):
        for k, v in data.items():
            if k in self.fields:
                self.fields[k].delete(0, tk.END)
                self.fields[k].insert(0, str(v))

    def clear_fields(self):
        for e in self.fields.values():
            e.delete(0, tk.END)
        self.ocr_text.delete("1.0", tk.END)

    def add_data(self):
        data = {k: self.fields[k].get().strip() for k in self.KEYS}
        if not data.get('no') and not data.get('total_weight'):
            messagebox.showwarning("알림", "NO 또는 총중량을 입력해야 합니다.")
            return

        self.extracted_data.append(data)
        self.tree.insert('', tk.END, values=tuple(data[k] for k in self.KEYS))
        self.data_count_label.configure(text=f"저장: {len(self.extracted_data)}건")
        self.clear_fields()

        try:
            total, new = self.auto_save_to_excel([data])
            save_msg = f" | 자동저장 완료 (전체 {total}건)"
        except Exception as e:
            save_msg = f" | 자동저장 실패: {e}"

        if self.current_index < len(self.image_list) - 1:
            self.next_image()
            self.status_label.configure(text=f"➕ 데이터 추가됨 — 다음 이미지{save_msg}")
        else:
            self.status_label.configure(text=f"✅ 모든 이미지 처리 완료!{save_msg}")

    def delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        if not messagebox.askyesno("확인", "삭제하시겠습니까?"):
            return
        for item in reversed(sel):
            idx = self.tree.index(item)
            self.tree.delete(item)
            if idx < len(self.extracted_data):
                del self.extracted_data[idx]
        self.data_count_label.configure(text=f"저장: {len(self.extracted_data)}건")

    def edit_selected(self):
        sel = self.tree.selection()
        if not sel or len(sel) > 1:
            return
        item = sel[0]
        idx = self.tree.index(item)
        if idx < len(self.extracted_data):
            self.update_fields(self.extracted_data[idx])
            self.tree.delete(item)
            del self.extracted_data[idx]
            self.data_count_label.configure(text=f"저장: {len(self.extracted_data)}건")

    def process_all_images(self):
        if not self.image_list:
            messagebox.showwarning("알림", "이미지를 먼저 선택해주세요.")
            return
        if not self._get_key():
            return
        if not messagebox.askyesno("확인", f"{len(self.image_list)}개 이미지를 자동 처리하시겠습니까?"):
            return

        self.status_label.configure(text="⚡ 전체 처리 중...")
        self.update()

        def _work():
            count = 0
            for i, path in enumerate(self.image_list):
                try:
                    self.after(0, lambda idx=i: self.status_label.configure(
                        text=f"⚡ 처리 중... ({idx + 1}/{len(self.image_list)})"))

                    img = Image.open(path)
                    try:
                        img = ImageOps.exif_transpose(img)
                    except:
                        pass

                    full_text, words = self.call_vision_api(img)
                    if not full_text:
                        continue

                    tc = full_text.replace(' ', '')
                    kw_count = sum(1 for kw in ['계량확인서', 'NO:', '총중량', '공차중량', '실중량', '인수량']
                                   if kw in tc)
                    if kw_count < 2:
                        continue

                    ext = self.parse_ocr_results(full_text, words)

                    if any(not ext.get(k) for k in self.KEYS):
                        ext = self._fill_missing_with_claude(ext, full_text)

                    if ext.get('no') or ext.get('total_weight'):
                        self.extracted_data.append(ext)
                        vals = tuple(ext[k] for k in self.KEYS)
                        self.after(0, lambda v=vals: self.tree.insert('', tk.END, values=v))
                        count += 1

                except Exception as e:
                    print(f"Error: {path}: {e}")

            auto_msg = ""
            if count > 0:
                try:
                    total, new = self.auto_save_to_excel(self.extracted_data[-count:])
                    auto_msg = f"\n자동저장 완료 (전체 {total}건, 신규 {new}건)\n파일: 계량확인서_데이터.xlsx"
                except Exception as e:
                    auto_msg = f"\n자동저장 실패: {e}"

            self.after(0, lambda: self.data_count_label.configure(text=f"저장: {len(self.extracted_data)}건"))
            self.after(0, lambda: self.status_label.configure(text=f"✅ 완료! {count}건 추출됨 | 자동저장 완료"))
            self.after(0, lambda: messagebox.showinfo("완료", f"{count}건 추출 완료!{auto_msg}"))

            if self.image_list:
                self.after(0, lambda: setattr(self, 'current_index', 0))
                self.after(0, lambda: setattr(self, 'rotation_angle', 0))
                self.after(0, self.display_current_image)
                self.after(0, self.update_image_counter)

        threading.Thread(target=_work, daemon=True).start()

    # ============================================================
    # 자동 엑셀 누적 저장
    # ============================================================
    HEADERS = ["NO", "일자", "차량번호", "거래처", "품명", "총중량(kg)", "공차중량(kg)", "실중량(kg)", "인수량(kg)"]

    def auto_save_to_excel(self, new_data_list):
        new_rows = []
        for d in new_data_list:
            new_rows.append([d.get(k, '') for k in self.KEYS])
        df_new = pd.DataFrame(new_rows, columns=self.HEADERS)

        if os.path.exists(AUTO_SAVE_FILE):
            try:
                df_old = pd.read_excel(AUTO_SAVE_FILE, dtype=str)
                df_old.columns = self.HEADERS[:len(df_old.columns)]
                before_count = len(df_old)
                df_all = pd.concat([df_old, df_new], ignore_index=True)
            except Exception:
                before_count = 0
                df_all = df_new
        else:
            before_count = 0
            df_all = df_new

        df_all = df_all.fillna('')
        df_all = df_all.drop_duplicates(
            subset=['NO', '일자', '총중량(kg)'], keep='last'
        ).reset_index(drop=True)

        df_all['_sort_date'] = pd.to_datetime(df_all['일자'], errors='coerce')
        df_all = df_all.sort_values(by='_sort_date', ascending=True, na_position='last')
        df_all = df_all.drop(columns=['_sort_date']).reset_index(drop=True)

        wb = Workbook()
        ws = wb.active
        ws.title = "계량확인서"

        hf = Font(bold=True, size=11)
        ca = Alignment(horizontal='center', vertical='center')
        bd = Border(left=Side(style='thin'), right=Side(style='thin'),
                    top=Side(style='thin'), bottom=Side(style='thin'))

        for ci, h in enumerate(self.HEADERS, 1):
            c = ws.cell(row=1, column=ci, value=h)
            c.font = hf
            c.alignment = ca
            c.border = bd

        for ri, (_, row) in enumerate(df_all.iterrows(), 2):
            for ci, val in enumerate(row, 1):
                c = ws.cell(row=ri, column=ci, value=str(val) if val else '')
                c.alignment = ca
                c.border = bd

        for i, w in enumerate([8, 14, 10, 12, 8, 12, 12, 12, 12], 1):
            ws.column_dimensions[chr(64 + i)].width = w

        wb.save(AUTO_SAVE_FILE)
        new_count = len(df_all) - before_count
        return len(df_all), max(new_count, 0)

    # ============================================================
    # 수동 엑셀 저장
    # ============================================================
    def save_to_excel(self):
        if not self.extracted_data:
            messagebox.showwarning("알림", "저장할 데이터가 없습니다.")
            return

        path = filedialog.asksaveasfilename(
            title="엑셀 저장", defaultextension=".xlsx",
            initialfile=f"계량확인서_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "계량확인서"

            hf = Font(bold=True, size=11)
            ca = Alignment(horizontal='center', vertical='center')
            bd = Border(left=Side(style='thin'), right=Side(style='thin'),
                        top=Side(style='thin'), bottom=Side(style='thin'))

            for ci, h in enumerate(self.HEADERS, 1):
                c = ws.cell(row=1, column=ci, value=h)
                c.font = hf
                c.alignment = ca
                c.border = bd

            for ri, d in enumerate(self.extracted_data, 2):
                for ci, k in enumerate(self.KEYS, 1):
                    c = ws.cell(row=ri, column=ci, value=d.get(k, ''))
                    c.alignment = ca
                    c.border = bd

            for i, w in enumerate([8, 14, 10, 12, 8, 12, 12, 12, 12], 1):
                ws.column_dimensions[chr(64 + i)].width = w

            wb.save(path)
            if messagebox.askyesno("완료", "저장 완료!\n파일을 열어보시겠습니까?"):
                os.startfile(path)
        except Exception as e:
            messagebox.showerror("오류", f"저장 오류: {e}")

    def clear_data(self):
        if self.extracted_data and not messagebox.askyesno("확인", "초기화하시겠습니까?"):
            return
        self.extracted_data = []
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.clear_fields()
        self.data_count_label.configure(text="저장: 0건")


def main():
    app = 계량확인서OCR()
    app.mainloop()


if __name__ == "__main__":
    main()
