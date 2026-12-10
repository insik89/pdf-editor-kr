# ============================================================
# 목적    : 창에서 쓰는 간단한 PDF 편집기 (병합·삭제·회전·끌어서 순서변경·추출·도장·쪽번호·미리보기 확대/축소)
# 입력파일: 사용자가 [열기]로 고른 PDF / 이미지(JPG·PNG) 파일 여러 개, 도장 그림 파일 또는 도장이 찍힌 다른 PDF
# 출력파일: [저장] 또는 [선택 페이지만 저장]으로 지정한 새 PDF (원본은 건드리지 않음)
# 사용법  : pip install pymupdf  →  python pdf_editor.py  (파일을 인자로 넘기면 바로 열림)
# 라이선스: AGPL-3.0 (PDF 처리에 AGPL 라이선스인 PyMuPDF를 사용하므로 같은 라이선스로 공개)
# ============================================================


# ============================================================
# [1단계: 모듈 호출]
# ============================================================
import base64                      # 이미지(PNG) 바이트를 tkinter가 읽는 글자형식으로 바꿀 때 사용
import copy                        # 되돌리기용으로 페이지 목록을 통째로 복사할 때 사용
import sys                         # 실행할 때 넘긴 파일 이름(sys.argv)을 읽을 때 사용
from pathlib import Path           # 파일 경로를 다루는 표준 모듈
import tkinter as tk               # 파이썬 기본 창(GUI) 모듈
from tkinter import ttk, filedialog, messagebox, simpledialog

import pymupdf                     # PDF를 읽고·그리고·저장하는 라이브러리 (예전 이름: fitz)


# ============================================================
# [2단계: 환경 설정]  ← 사람이 바꿀 값
# ============================================================
WINDOW_SIZE = "1400x900"           # 처음 뜨는 창 크기 (가로x세로)
THUMB_WIDTH = 150                  # 썸네일 한 장의 가로 픽셀
THUMB_COLUMNS = 4                  # 썸네일을 한 줄에 몇 장씩 놓을지
DEFAULT_SAVE_DIR = Path.home() / "Documents"   # 저장 창이 처음 여는 폴더

# 한글 글꼴: 윈도우 기본 '맑은 고딕'. 파일이 없으면 PyMuPDF 내장 한글 글꼴을 씀
KOREAN_FONT_FILE = Path(r"C:\Windows\Fonts\malgun.ttf")

PREVIEW_ZOOM_MIN = 25              # 미리보기 최소 배율(%)
PREVIEW_ZOOM_MAX = 400             # 미리보기 최대 배율(%). 너무 크면 그리는 데 오래 걸림
PREVIEW_ZOOM_STEP = 1.25           # 한 번 확대/축소할 때 곱하는 배수 (1.25 = 25%씩)
SCREEN_DPI = 96                    # 100% = 실제 종이 크기로 보이게 하는 화면 기준 해상도


# ============================================================
# [3단계: 규칙 정의]
#  - 회계 판단이 들어가는 값은 없음. 대신 도장·쪽번호의 모양 규칙을 여기 모음
# ============================================================
STAMP_DEFAULT_TEXT = "검토완료"     # 도장 기본 문구
STAMP_FONT_SIZE = 14
STAMP_COLOR = (0.85, 0, 0)         # 빨강 (R, G, B 를 0~1 사이 값으로)
STAMP_MARGIN = 25                  # 페이지 오른쪽 위 모서리에서 떨어지는 거리(pt)
STAMP_PADDING = 5                  # 글자와 테두리 사이 여백(pt)
STAMP_GAP = 6                      # 도장을 여러 개 찍을 때 위아래 간격(pt)

# 쪽번호 모양 후보. {n}=현재 번호, {total}=그 구간의 마지막 번호 ([쪽번호 설정] 창에서 고름)
PAGE_NUMBER_FORMATS = ["- {n} -", "{n}", "{n} / {total}", "- {n} / {total} -", "p.{n}"]
PAGE_NUMBER_POSITIONS = ["아래 가운데", "아래 오른쪽", "위 가운데", "위 오른쪽"]
PAGE_NUMBER_DEFAULT = {             # 프로그램을 켰을 때의 쪽번호 설정
    "enabled": False,               # 쪽번호를 넣을지
    "format": "- {n} -",
    "position": "아래 가운데",
    "size": 10,                     # 글자 크기(pt)
}
PAGE_NUMBER_MARGIN = 20            # 페이지 가장자리에서 떨어지는 거리(pt)

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}   # PDF로 바꿔서 여는 이미지

IMAGE_STAMP_DEFAULT_MM = 30        # 그림 도장 기본 가로 크기(mm). 세로는 그림 비율대로 자동
MM_TO_PT = 72 / 25.4               # 1mm = 약 2.83pt (PDF 길이 단위는 pt, 1인치 = 72pt)
WHITE_THRESHOLD = 225              # R·G·B가 모두 이 값보다 밝으면 '흰 배경'으로 보고 투명 처리 (0~255)
CROP_DPI = 300                     # 다른 PDF에서 도장을 잘라 올 때의 해상도 (높을수록 선명, 느림)


# ============================================================
# [4단계: 단위 작업 함수]
#  4-1. PDF를 다루는 함수   4-2. 화면(창)을 만드는 클래스
# ============================================================

# ---------- 4-1. PDF를 다루는 함수 ----------

def open_any_file(path):
    """PDF 또는 이미지를 열어서 PDF 문서(pymupdf.Document)로 돌려준다."""
    path = Path(path)
    # .suffix 는 확장자(".pdf"), .lower() 는 소문자로 바꿔 ".PDF"도 같이 처리
    if path.suffix.lower() in IMAGE_EXTENSIONS:
        img = pymupdf.open(path)          # 이미지도 일단 열 수는 있음
        pdf_bytes = img.convert_to_pdf()  # 이미지를 PDF 바이트로 변환
        img.close()
        # pymupdf.open("pdf", 바이트) = 파일이 아니라 메모리에 있는 PDF를 연다
        return pymupdf.open("pdf", pdf_bytes)
    return pymupdf.open(path)


def render_page_png(doc, page_no, extra_rot, max_w, max_h=None):
    """페이지를 (max_w × max_h) 상자 안에 들어가게 그려서 PNG 바이트로 돌려준다.
    extra_rot : 사용자가 화면에서 추가로 돌린 각도(0/90/180/270)"""
    page = doc[page_no]
    # page.rect 는 원본에 이미 들어 있는 회전까지 반영된 '보이는' 크기
    w, h = page.rect.width, page.rect.height
    if extra_rot % 180 != 0:   # 90도나 270도로 더 돌리면 가로·세로가 바뀜
        w, h = h, w
    zoom = max_w / w
    if max_h is not None:
        zoom = min(zoom, max_h / h)       # 상자 안에 다 들어가도록 더 작은 배율 선택
    # Matrix(가로배율, 세로배율).prerotate(각도) = 확대 + 회전을 한 번에 지정
    mat = pymupdf.Matrix(zoom, zoom).prerotate(extra_rot)
    pix = page.get_pixmap(matrix=mat, alpha=False)   # alpha=False : 투명 배경 없이 흰 바탕
    return pix.tobytes("png")


def png_to_photo(png_bytes):
    """PNG 바이트를 tkinter 화면에 띄울 수 있는 PhotoImage로 바꾼다."""
    # tkinter는 base64 글자로 바꾼 이미지를 data= 로 받을 수 있음
    return tk.PhotoImage(data=base64.b64encode(png_bytes).decode("ascii"))


def _font_args():
    """한글 글꼴 지정값을 돌려준다. 맑은 고딕 파일이 있으면 그것, 없으면 내장 한글 글꼴."""
    if KOREAN_FONT_FILE.exists():
        return {"fontname": "malgun", "fontfile": str(KOREAN_FONT_FILE)}
    return {"fontname": "korea"}


def _text_width(text, size):
    """글자를 그렸을 때의 가로 길이(pt)를 잰다. 가운데 정렬·도장 테두리 계산에 필요."""
    if KOREAN_FONT_FILE.exists():
        font = pymupdf.Font(fontfile=str(KOREAN_FONT_FILE))
    else:
        font = pymupdf.Font("korea")
    return font.text_length(text, fontsize=size)


def put_text(page, x, y, text, size, color):
    """'눈에 보이는' 좌표 (x, y)에 글자를 쓴다. 페이지가 회전돼 있어도 똑바로 보이게 처리.
    (x, y)는 글자의 왼쪽 아래(기준선) 위치"""
    # PDF 내부 좌표는 회전 전 기준이라, 보이는 좌표 × derotation_matrix 로 되돌려 줘야 함
    point = pymupdf.Point(x, y) * page.derotation_matrix
    # rotate=page.rotation : 글자도 페이지 회전만큼 같이 돌려야 화면에서 똑바로 보임
    page.insert_text(point, text, fontsize=size, color=color,
                     rotate=page.rotation, **_font_args())
    # **_font_args() : 딕셔너리를 풀어서 fontname=..., fontfile=... 인자로 넘기는 문법


def add_stamp(page, text, order=0):
    """페이지 오른쪽 위에 빨간 테두리 도장을 찍는다. order는 몇 번째 도장인지(아래로 쌓임)."""
    vis = page.rect                                  # 보이는 페이지 크기
    box_w = _text_width(text, STAMP_FONT_SIZE) + STAMP_PADDING * 2
    box_h = STAMP_FONT_SIZE + STAMP_PADDING * 2
    right = vis.width - STAMP_MARGIN
    top = STAMP_MARGIN + order * (box_h + STAMP_GAP)
    box = pymupdf.Rect(right - box_w, top, right, top + box_h)   # Rect(왼, 위, 오른, 아래)
    # 테두리도 회전 전 좌표로 바꿔서 그린다
    page.draw_rect(box * page.derotation_matrix, color=STAMP_COLOR, width=1.5)
    # 글자 기준선은 상자 아래에서 여백 + 약간(글자 아래 꼬리 공간) 올린 위치
    put_text(page, box.x0 + STAMP_PADDING, box.y1 - STAMP_PADDING - 2,
             text, STAMP_FONT_SIZE, STAMP_COLOR)


def compute_page_labels(items, settings):
    """페이지마다 붙일 쪽번호 글자를 계산한다. 번호가 없는 페이지는 None.
    규칙 (페이지 칸의 "num" 값으로 표시)
      - "num" 이 숫자 k 인 페이지 : 거기서부터 k 번으로 (다시) 시작
      - "num" 이 "skip" 인 페이지 : 번호 없음, 번호도 소모하지 않음 (간지 등)
      - 숫자 표시가 하나라도 있으면 첫 표시 페이지 앞(표지·목차)은 번호 없음
        하나도 없으면 첫 페이지부터 1 로 시작"""
    if not settings["enabled"]:
        return [None] * len(items)                   # [None] * 5 = [None, None, None, None, None]
    has_start = any(isinstance(it.get("num"), int) for it in items)   # any : 하나라도 참이면 참
    n = None if has_start else 1                     # 지금 붙일 번호 (None = 아직 시작 전)
    numbers, section = [], []                        # 페이지별 번호, 페이지별 구간 번호
    sec = 0
    for it in items:
        mark = it.get("num")
        if isinstance(mark, int):                    # 여기서 (다시) 시작
            n = mark
            sec += 1
        if n is None or mark == "skip":
            numbers.append(None)
        else:
            numbers.append(n)
            n += 1
        section.append(sec)
    # {total} = 같은 구간에서 가장 큰 번호
    last = {}
    for num, sc in zip(numbers, section):
        if num is not None:
            last[sc] = num                           # 딕셔너리: 구간번호 → 마지막 번호
    return [None if num is None else settings["format"].format(n=num, total=last[sc])
            for num, sc in zip(numbers, section)]


def add_page_number(page, text, settings):
    """설정한 위치에 쪽번호 글자(text)를 쓴다."""
    size = settings["size"]
    width = _text_width(text, size)
    vis = page.rect
    pos = settings["position"]
    # 가로 위치: '가운데'면 가운데 정렬, 아니면 오른쪽 여백에 맞춤
    x = (vis.width - width) / 2 if "가운데" in pos else vis.width - PAGE_NUMBER_MARGIN - width
    # 세로 위치: '아래'면 아래 여백, '위'면 위 여백 + 글자 높이
    y = vis.height - PAGE_NUMBER_MARGIN if pos.startswith("아래") else PAGE_NUMBER_MARGIN + size
    put_text(page, x, y, text, size, (0, 0, 0))


def load_stamp_image(source, white_to_clear):
    """도장 그림을 (PNG 바이트, 세로/가로 비율)로 돌려준다.
    source        : 그림 파일 경로, 또는 이미 만들어진 Pixmap(다른 PDF에서 잘라 온 그림)
    white_to_clear: True 이면 흰(또는 거의 흰) 배경을 투명하게 바꿈"""
    # isinstance(값, 종류) : 값이 그 종류인지 검사. Pixmap이면 그대로, 아니면 파일에서 읽기
    pix = source if isinstance(source, pymupdf.Pixmap) else pymupdf.Pixmap(str(source))
    # CMYK 등은 PNG로 저장이 안 되므로 RGB로 통일 (투명 PNG의 투명 정보는 그대로 유지됨)
    if pix.colorspace is None or pix.colorspace.n not in (1, 3) or (white_to_clear and pix.colorspace.n != 3):
        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
    if white_to_clear:
        if pix.alpha:
            pix = pymupdf.Pixmap(pix, 0)       # (pix, 0) = 투명 채널 떼기
        s = pix.samples                        # 픽셀 값이 R,G,B,R,G,B,... 순서로 든 바이트
        t = WHITE_THRESHOLD
        # s[0::3] = 0번째부터 3칸씩 건너뛰기 → 모든 R 값. zip으로 (R,G,B)를 한 묶음씩 꺼냄
        # 세 값이 모두 밝으면 투명(0), 아니면 불투명(255)
        alpha = bytes(0 if (r > t and g > t and b > t) else 255
                      for r, g, b in zip(s[0::3], s[1::3], s[2::3]))
        pix = pymupdf.Pixmap(pix, 1)           # (pix, 1) = 투명 채널 새로 붙이기
        pix.set_alpha(alpha, premultiply=False)
    return pix.tobytes("png"), pix.height / pix.width


def crop_page_area(doc, page_no, vis_rect, dpi=CROP_DPI):
    """페이지의 '보이는 좌표' 영역(vis_rect, pt 단위)을 고해상도 그림(Pixmap)으로 잘라 온다."""
    page = doc[page_no]
    zoom = dpi / 72                                   # 72pt = 1인치이므로 dpi/72 배 확대
    full = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)   # 페이지 전체(회전 반영)
    # 잘라 낼 픽셀 사각형. IRect = 정수(픽셀) 사각형, & 는 '겹치는 부분만'(페이지 밖은 버림)
    box = pymupdf.IRect(int(vis_rect.x0 * zoom), int(vis_rect.y0 * zoom),
                        int(vis_rect.x1 * zoom), int(vis_rect.y1 * zoom)) & full.irect
    part = pymupdf.Pixmap(full.colorspace, box, False)   # 그 크기의 빈 그림
    part.copy(full, box)                                  # 전체 그림에서 그 부분만 복사
    part.set_origin(0, 0)                                 # 좌표 기준점을 (0,0)으로 정리
    return part


def add_image_stamp(page, stamp):
    """그림 도장 하나를 찍는다.
    stamp = {"png": 그림바이트, "ratio": 세로/가로, "fx": 가로위치비율, "fy": 세로위치비율, "w": 가로pt}
    fx, fy 는 '보이는 페이지'에서 그림 가운데가 올 위치를 0~1 비율로 적은 것"""
    vis = page.rect
    w = stamp["w"]
    h = w * stamp["ratio"]
    cx, cy = stamp["fx"] * vis.width, stamp["fy"] * vis.height
    box = pymupdf.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)
    # 글자 도장과 같은 원리: 보이는 좌표 → 회전 전 좌표로 바꾸고, 그림도 페이지 회전만큼 돌림
    page.insert_image(box * page.derotation_matrix, stream=stamp["png"],
                      rotate=page.rotation, overlay=True)


def build_output(docs, items, labels=None, settings=None):
    """화면의 페이지 목록(items) 순서대로 새 PDF를 만든다. 원본 파일은 바뀌지 않음.
    items 의 한 칸 = {"doc": 원본번호, "page": 쪽번호, "rot": 추가회전,
                      "stamps": [글자도장들], "images": [그림도장들], "num": 쪽번호 표시}
    labels  : 페이지마다 쓸 쪽번호 글자 목록 (compute_page_labels 결과). None 이면 쪽번호 없음"""
    out = pymupdf.open()                             # 빈 PDF
    for it in items:
        src = docs[it["doc"]]
        # insert_pdf : 원본의 from_page~to_page 를 새 문서 끝에 복사
        out.insert_pdf(src, from_page=it["page"], to_page=it["page"])
        page = out[-1]                               # [-1] = 방금 붙인 마지막 페이지
        page.set_rotation((page.rotation + it["rot"]) % 360)   # % 360 : 360 넘으면 다시 0부터
        # enumerate : (순번, 값)을 같이 꺼내 줌 → 도장을 몇 번째로 찍는지 알 수 있음
        for order, text in enumerate(it["stamps"]):
            add_stamp(page, text, order)
        # .get("images", []) : "images" 칸이 없으면 빈 목록으로 취급
        for stamp in it.get("images", []):
            add_image_stamp(page, stamp)
    if labels:
        for page, text in zip(out, labels):          # zip : 페이지와 번호 글자를 짝지어 꺼냄
            if text:
                add_page_number(page, text, settings)
    return out


# ---------- 4-2. 화면(창)을 만드는 클래스 ----------

class PdfEditorApp:
    """창 하나를 담당하는 클래스. self.xxx 에 프로그램의 상태를 모두 담아 둔다."""

    SEL_COLOR = "#2f6fdf"      # 선택된 썸네일 테두리색
    DROP_COLOR = "#ff8c00"     # 끌어다 놓을 자리 표시색 (주황)
    NORMAL_COLOR = "#d0d0d0"   # 보통 썸네일 테두리색

    def __init__(self, root):
        self.root = root
        self.docs = []            # 열어 둔 원본 문서들
        self.doc_names = []       # 원본 파일 이름 (썸네일 설명용)
        self.doc_paths = []       # 원본 파일 전체 경로 (원본 덮어쓰기 방지용)
        self.items = []           # 화면에 보이는 페이지 목록 (이 순서대로 저장됨)
        self.selected = set()     # 선택된 칸 번호들. set = 중복 없는 모음
        self.anchor = None        # Shift 범위 선택의 시작점
        self.drag = None          # 끌기 상태 {"x":시작x, "y":시작y, "active":끄는중?, "collapse":칸번호}
        self.drop_at = None       # 지금 놓으면 들어갈 자리(0 ~ 전체쪽수)
        self.focus = None         # 오른쪽 미리보기에 띄울 칸 번호
        self.undo_stack = []      # 되돌리기용 과거 상태들
        self.thumb_cache = {}     # 이미 그린 썸네일 저장소 (다시 그리지 않으려고)
        self.cells = []           # 화면의 썸네일 칸(Frame)들
        self.preview_photo = None # 미리보기 이미지 (변수에 붙잡아 두지 않으면 화면에서 사라짐)
        self.pn = dict(PAGE_NUMBER_DEFAULT)               # 쪽번호 설정 (dict(...) = 복사본)
        self.pending_image = None # 위치 클릭을 기다리는 그림 도장 (없으면 None)
        self.last_image = None    # 지난번에 쓴 그림 도장 (다시 쓸 때 묻지 않으려고)
        self.preview_box = None   # 미리보기 그림이 캔버스 어디에 그려졌는지 (x0, y0, 가로, 세로)
        self.preview_scale = 1.0  # 미리보기에서 1pt가 몇 픽셀인지 (도장 크기를 화면 크기로 바꿀 때)
        self.stamp_drag = None    # 미리보기에서 끌고 있는 그림 도장 정보
        self.zoom_mode = "page"   # 미리보기 배율 방식: "page"=쪽 맞춤, "width"=폭 맞춤, "custom"=직접 지정
        self.zoom_pct = 100.0     # "custom" 일 때의 배율(%)
        self.preview_key = None   # 지난번에 그린 페이지 (페이지가 바뀌면 스크롤을 맨 위로)
        self._build_ui()
        self._bind_keys()
        self.update_status()

    # ----- 화면 배치 -----
    def _build_ui(self):
        self.root.title("PDF 편집기")
        self.root.geometry(WINDOW_SIZE)

        # 버튼이 많아서 두 줄로 나눔: 1줄 = 열기·페이지 편집, 2줄 = 도장·저장
        bar1 = ttk.Frame(self.root, padding=(4, 4, 4, 0))
        bar1.pack(side="top", fill="x")
        bar2 = ttk.Frame(self.root, padding=4)
        bar2.pack(side="top", fill="x")
        # (놓을 줄, 버튼글자, 눌렀을 때 실행할 함수) 목록을 만들고 반복문으로 버튼을 찍어 냄
        buttons = [
            (bar1, "열기/추가 (Ctrl+O)", self.open_files),
            (bar1, "삭제 (Del)", self.delete_selected),
            (bar1, "⟲ 왼쪽 회전", lambda: self.rotate_selected(-90)),
            (bar1, "⟳ 오른쪽 회전", lambda: self.rotate_selected(90)),
            (bar1, "◀ 앞으로", lambda: self.move_selected(-1)),
            (bar1, "뒤로 ▶", lambda: self.move_selected(1)),
            (bar1, "⏮ 맨 앞", lambda: self.move_block_to(0)),
            (bar1, "맨 뒤 ⏭", lambda: self.move_block_to(len(self.items))),
            (bar1, "위치 지정 이동", self.move_to_number),
            (bar1, "되돌리기 (Ctrl+Z)", self.undo),
            (bar2, "글자 도장", self.stamp_selected),
            (bar2, "그림 도장", self.image_stamp_selected),
            (bar2, "다른 PDF에서 도장 가져오기", self.grab_stamp_from_pdf),
            (bar2, "선택 페이지만 저장", self.save_selected),
            (bar2, "전체 저장 (Ctrl+S)", self.save_all),
        ]
        # lambda: ... 는 '나중에 실행할 짧은 함수'. 인자를 미리 정해 둘 때 씀
        for bar, text, cmd in buttons:
            ttk.Button(bar, text=text, command=cmd).pack(side="left", padx=2)
        self.pn_button = ttk.Button(bar2, command=self.page_number_dialog)
        self.pn_button.pack(side="left", padx=8)
        self._update_pn_button()
        ttk.Label(bar2, foreground="#666",
                  text="  ※ 썸네일을 끌어다 놓으면 순서가 바뀝니다 (Ctrl·Shift로 여러 장 같이)").pack(side="left")

        self.status = ttk.Label(self.root, anchor="w", padding=(6, 2))
        self.status.pack(side="bottom", fill="x")

        pane = ttk.PanedWindow(self.root, orient="horizontal")
        pane.pack(fill="both", expand=True)

        # 왼쪽: 스크롤되는 썸네일 영역 (Canvas 안에 Frame을 넣는 tkinter 관용 구조)
        left = ttk.Frame(pane)
        self.canvas = tk.Canvas(left, bg="#f4f4f4", highlightthickness=0)
        vbar = ttk.Scrollbar(left, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=vbar.set)
        vbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.grid_frame = tk.Frame(self.canvas, bg="#f4f4f4")
        self.canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        # 안쪽 내용 크기가 바뀌면 스크롤 범위를 다시 계산
        self.grid_frame.bind("<Configure>",
                             lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._on_wheel))
        self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))
        pane.add(left, weight=3)

        # 오른쪽: 크게 보기
        right = ttk.Frame(pane)
        # 미리보기 위의 작은 도구줄: 확대·축소
        zbar = ttk.Frame(right, padding=(4, 2))
        zbar.pack(side="top", fill="x")
        ttk.Button(zbar, text="−", width=3, command=lambda: self.zoom_step(1 / PREVIEW_ZOOM_STEP)).pack(side="left")
        ttk.Button(zbar, text="+", width=3, command=lambda: self.zoom_step(PREVIEW_ZOOM_STEP)).pack(side="left", padx=2)
        ttk.Button(zbar, text="쪽 맞춤", command=lambda: self.set_zoom_mode("page")).pack(side="left", padx=2)
        ttk.Button(zbar, text="폭 맞춤", command=lambda: self.set_zoom_mode("width")).pack(side="left", padx=2)
        ttk.Button(zbar, text="100%", command=lambda: self.set_zoom_pct(100)).pack(side="left", padx=2)
        self.zoom_label = ttk.Label(zbar, text="", width=8, anchor="e")
        self.zoom_label.pack(side="left", padx=6)
        ttk.Label(zbar, foreground="#666", text="Ctrl+휠 = 확대/축소").pack(side="left")
        # 캔버스 + 세로·가로 스크롤바 (확대하면 페이지가 창보다 커지므로)
        pframe = ttk.Frame(right)
        pframe.pack(fill="both", expand=True)
        self.preview = tk.Canvas(pframe, bg="#808080", highlightthickness=0)
        pv = ttk.Scrollbar(pframe, orient="vertical", command=self.preview.yview)
        ph = ttk.Scrollbar(pframe, orient="horizontal", command=self.preview.xview)
        self.preview.configure(yscrollcommand=pv.set, xscrollcommand=ph.set)
        pv.pack(side="right", fill="y")
        ph.pack(side="bottom", fill="x")
        self.preview.pack(fill="both", expand=True)
        self.preview.bind("<Configure>", lambda e: self.show_preview())
        # 마우스가 미리보기 위에 있을 때만 휠을 미리보기가 받음 (썸네일 영역과 같은 방식)
        self.preview.bind("<Enter>", lambda e: self.preview.bind_all("<MouseWheel>", self._on_preview_wheel))
        self.preview.bind("<Leave>", lambda e: self.preview.unbind_all("<MouseWheel>"))
        self.preview.bind("<Button-1>", self.on_preview_click)        # 도장 위치 클릭 / 도장 집기
        self.preview.bind("<B1-Motion>", self.on_preview_drag)         # 도장 끌기
        self.preview.bind("<ButtonRelease-1>", self.on_preview_release)  # 도장 놓기
        self.preview.bind("<Motion>", self.on_preview_hover)           # 도장 위에서 마우스 모양 바꾸기
        self.preview.bind("<Button-3>", self.on_preview_right_click)   # 오른쪽 클릭 메뉴
        pane.add(right, weight=2)

        self.empty_label = tk.Label(self.grid_frame, bg="#f4f4f4", fg="#777",
                                    text="[열기/추가] 를 눌러 PDF나 이미지 파일을 여세요.\n"
                                         "여러 파일을 열면 순서대로 이어 붙여집니다.",
                                    font=("맑은 고딕", 12), pady=40, padx=40)

    def _bind_keys(self):
        self.root.bind("<Delete>", lambda e: self.delete_selected())
        self.root.bind("<Control-z>", lambda e: self.undo())
        self.root.bind("<Control-a>", lambda e: self.select_all())
        self.root.bind("<Control-o>", lambda e: self.open_files())
        self.root.bind("<Control-s>", lambda e: self.save_all())
        self.root.bind("<Escape>", lambda e: self.cancel_image_stamp())
        # Ctrl + '+' / '-' / '0' : 확대 / 축소 / 쪽 맞춤 (키보드 배열에 따라 이름이 달라서 여러 개 연결)
        for key in ("<Control-plus>", "<Control-equal>", "<Control-KP_Add>"):
            self.root.bind(key, lambda e: self.zoom_step(PREVIEW_ZOOM_STEP))
        for key in ("<Control-minus>", "<Control-KP_Subtract>"):
            self.root.bind(key, lambda e: self.zoom_step(1 / PREVIEW_ZOOM_STEP))
        self.root.bind("<Control-Key-0>", lambda e: self.set_zoom_mode("page"))

    def _on_wheel(self, event):
        # 윈도우에서 휠 한 칸 = delta 120. 아래로 굴리면 음수라서 - 를 붙임
        self.canvas.yview_scroll(int(-event.delta / 120), "units")

    # ----- 파일 열기 -----
    def open_files(self, paths=None):
        if paths is None:
            paths = filedialog.askopenfilenames(
                title="열 파일 선택 (여러 개 가능)",
                filetypes=[("PDF·이미지", "*.pdf *.jpg *.jpeg *.png *.bmp *.tif *.tiff"),
                           ("모든 파일", "*.*")])
        if not paths:
            return
        self.push_undo()
        for p in paths:
            try:
                doc = open_any_file(p)
            except Exception as e:            # 깨진 파일 등은 알려 주고 건너뜀
                messagebox.showerror("열기 실패", f"{p}\n\n{e}")
                continue
            if doc.needs_pass:                # 암호 걸린 PDF
                pw = simpledialog.askstring("암호", f"{Path(p).name} 의 암호:", show="*")
                if not pw or not doc.authenticate(pw):
                    messagebox.showerror("암호 오류", f"{Path(p).name} 을(를) 열지 못했습니다.")
                    doc.close()
                    continue
            doc_idx = len(self.docs)
            self.docs.append(doc)
            self.doc_names.append(Path(p).name)
            self.doc_paths.append(Path(p).resolve())
            # 리스트 컴프리헨션: 페이지 수만큼 칸을 한 번에 만듦
            self.items.extend([{"doc": doc_idx, "page": i, "rot": 0, "stamps": [], "images": [], "num": None}
                               for i in range(len(doc))])
        self.refresh()

    # ----- 썸네일 다시 그리기 -----
    def _thumb(self, it):
        key = (it["doc"], it["page"], it["rot"])      # 원본·쪽·회전이 같으면 같은 그림
        if key not in self.thumb_cache:
            png = render_page_png(self.docs[it["doc"]], it["page"], it["rot"], THUMB_WIDTH)
            self.thumb_cache[key] = png_to_photo(png)
        return self.thumb_cache[key]

    def refresh(self):
        for w in self.grid_frame.winfo_children():
            w.grid_forget()
            if w is not self.empty_label:
                w.destroy()
        self.cells = []
        if not self.items:
            self.empty_label.grid(row=0, column=0)
        labels = compute_page_labels(self.items, self.pn)
        for idx, it in enumerate(self.items):
            cell = tk.Frame(self.grid_frame, bg=self.NORMAL_COLOR, padx=3, pady=3)
            # divmod(a, b) = (몫, 나머지) → 몇째 줄, 몇째 칸
            row, col = divmod(idx, THUMB_COLUMNS)
            cell.grid(row=row, column=col, padx=6, pady=6, sticky="n")
            img = tk.Label(cell, image=self._thumb(it), bg="white")
            img.pack()
            caption = f"{idx + 1}쪽 · {self.doc_names[it['doc']][:18]} p.{it['page'] + 1}"
            if it["stamps"]:
                caption += "\n[도장] " + ", ".join(it["stamps"])
            if it["images"]:
                caption += f"\n[그림 도장 {len(it['images'])}개]"
            if self.pn["enabled"]:
                mark = it.get("num")
                note = " (여기서 시작)" if isinstance(mark, int) else ""
                caption += f"\n쪽번호: {labels[idx] or '없음'}{note}"
            cap = tk.Label(cell, text=caption, bg=self.NORMAL_COLOR, font=("맑은 고딕", 8),
                           wraplength=THUMB_WIDTH, justify="center")
            cap.pack(fill="x")
            for w in (cell, img, cap):
                w.idx = idx   # 위젯에 '몇 번째 칸인지' 꼬리표를 붙여 둠 (놓을 자리 찾을 때 사용)
                # idx=idx : 반복문 변수 값을 그 순간 값으로 묶어 두는 관용 문법
                w.bind("<ButtonPress-1>", lambda e, idx=idx: self.on_press(idx, e))
                w.bind("<B1-Motion>", self.on_drag)            # 누른 채로 움직일 때
                w.bind("<ButtonRelease-1>", self.on_release)   # 버튼을 뗄 때
                w.bind("<Button-3>", lambda e, idx=idx: self.on_thumb_menu(idx, e))   # 오른쪽 클릭
            self.cells.append((cell, cap))
        self.paint_selection()
        self.show_preview()
        self.update_status()

    def paint_selection(self):
        for idx, (cell, cap) in enumerate(self.cells):
            color = self.SEL_COLOR if idx in self.selected else self.NORMAL_COLOR
            fg = "white" if idx in self.selected else "black"
            cell.configure(bg=color, padx=3)
            cap.configure(bg=color, fg=fg)
        # 끄는 중이면 놓일 자리 옆 칸의 왼쪽(또는 오른쪽) 테두리를 굵은 주황색으로 표시
        if self.drop_at is not None and self.cells:
            if self.drop_at < len(self.cells):
                cell, _ = self.cells[self.drop_at]        # 이 칸 '앞'에 들어감
            else:
                cell, _ = self.cells[-1]                  # 맨 끝 = 마지막 칸 '뒤'
            cell.configure(bg=self.DROP_COLOR, padx=8)

    # ----- 선택 + 끌어다 놓기 -----
    def on_press(self, idx, event):
        """마우스를 누른 순간. 이미 선택된 칸을 누르면 여러 장을 같이 끌 수 있게 선택을 유지한다."""
        plain = not (event.state & 0x0005)            # Ctrl(0x4)·Shift(0x1) 둘 다 안 눌림
        self.drag = {"x": event.x_root, "y": event.y_root, "active": False, "collapse": None}
        if plain and idx in self.selected and len(self.selected) > 1:
            # 끌지 않고 그냥 떼면 그때 이 칸 하나만 선택되도록 미뤄 둠
            self.drag["collapse"] = idx
            self.focus = idx
            self.show_preview()
        else:
            self.on_click(idx, event)

    def on_drag(self, event):
        """누른 채 움직이는 동안. 일정 거리 이상 움직이면 '끌기'로 보고 놓을 자리를 계산한다."""
        if self.drag is None or not self.selected:
            return
        if not self.drag["active"]:
            # abs = 절댓값. 손떨림 정도(6픽셀 미만)는 클릭으로 취급
            if abs(event.x_root - self.drag["x"]) + abs(event.y_root - self.drag["y"]) < 6:
                return
            self.drag["active"] = True
            self.root.configure(cursor="fleur")       # 마우스 모양을 '이동' 모양으로
        self._autoscroll(event.y_root)
        self.drop_at = self._drop_index(event.x_root, event.y_root)
        self.paint_selection()
        if self.drop_at is not None:
            self.status.configure(text=f"놓으면 선택한 {len(self.selected)}쪽이 "
                                       f"{self.drop_at + 1}번째 자리로 들어갑니다")

    def on_release(self, event):
        """버튼을 뗀 순간. 끌던 중이면 그 자리로 옮기고, 아니면 보통 클릭으로 처리."""
        drag, self.drag = self.drag, None
        self.root.configure(cursor="")
        if drag and drag["active"]:
            target, self.drop_at = self.drop_at, None
            if target is not None:
                self.move_block_to(target)
            else:
                self.paint_selection()
                self.update_status()
        elif drag and drag["collapse"] is not None:
            self.selected = {drag["collapse"]}
            self.anchor = drag["collapse"]
            self.paint_selection()
            self.update_status()

    def _drop_index(self, x_root, y_root):
        """화면 좌표 아래 칸을 찾아, 칸의 왼쪽 절반이면 그 앞, 오른쪽 절반이면 그 뒤 자리를 돌려준다."""
        w = self.root.winfo_containing(x_root, y_root)   # 마우스 밑에 있는 위젯
        # getattr(객체, "이름", 기본값) : 꼬리표가 없으면 기본값 None
        while w is not None and getattr(w, "idx", None) is None:
            if w is self.grid_frame or w is self.canvas:   # 칸 사이 빈 곳 → 맨 끝으로 간주
                return len(self.items)
            w = w.master                                   # 바깥 위젯으로 한 단계 올라감
        if w is None:
            return None                                    # 썸네일 영역 밖
        cell, _ = self.cells[w.idx]
        middle = cell.winfo_rootx() + cell.winfo_width() / 2
        return w.idx if x_root < middle else w.idx + 1

    def _autoscroll(self, y_root):
        """끌면서 썸네일 영역 위·아래 끝에 가까이 가면 자동으로 스크롤."""
        top = self.canvas.winfo_rooty()
        bottom = top + self.canvas.winfo_height()
        if y_root < top + 30:
            self.canvas.yview_scroll(-1, "units")
        elif y_root > bottom - 30:
            self.canvas.yview_scroll(1, "units")

    def on_click(self, idx, event):
        ctrl = event.state & 0x0004     # 비트 검사: Ctrl 키가 눌려 있으면 0이 아님
        shift = event.state & 0x0001    # Shift 키
        if shift and self.anchor is not None:
            lo, hi = sorted((self.anchor, idx))
            self.selected = set(range(lo, hi + 1))
        elif ctrl:
            self.selected ^= {idx}      # ^= : 있으면 빼고 없으면 넣기 (토글)
            self.anchor = idx
        else:
            self.selected = {idx}
            self.anchor = idx
        self.focus = idx
        self.paint_selection()
        self.show_preview()
        self.update_status()

    def select_all(self):
        self.selected = set(range(len(self.items)))
        self.paint_selection()
        self.update_status()

    def _need_selection(self):
        if not self.selected:
            messagebox.showinfo("안내", "먼저 페이지를 선택하세요.\n(Ctrl+클릭 여러 개, Shift+클릭 범위)")
            return False
        return True

    # ----- 편집 -----
    def push_undo(self):
        # deepcopy : 안쪽 리스트(stamps)까지 통째로 복사해야 나중에 바뀌지 않음
        self.undo_stack.append(copy.deepcopy(self.items))
        if len(self.undo_stack) > 50:   # 너무 많이 쌓이지 않게 오래된 것 버림
            self.undo_stack.pop(0)

    def undo(self):
        if not self.undo_stack:
            return
        self.items = self.undo_stack.pop()
        self.selected.clear()
        self.focus = None
        self.refresh()

    def delete_selected(self):
        if not self._need_selection():
            return
        self.push_undo()
        self.items = [it for i, it in enumerate(self.items) if i not in self.selected]
        self.selected.clear()
        self.focus = None
        self.refresh()

    def rotate_selected(self, angle):
        if not self._need_selection():
            return
        self.push_undo()
        for i in self.selected:
            self.items[i]["rot"] = (self.items[i]["rot"] + angle) % 360
        self.refresh()

    def move_selected(self, step):
        """선택한 페이지들을 한 칸 앞(-1) 또는 뒤(+1)로 옮긴다."""
        if not self._need_selection():
            return
        order = sorted(self.selected, reverse=(step > 0))   # 뒤로 옮길 땐 뒤쪽부터 처리
        if (step < 0 and order[0] == 0) or (step > 0 and order[0] == len(self.items) - 1):
            return                                           # 이미 맨 앞/맨 뒤
        self.push_undo()
        for i in order:
            j = i + step
            self.items[i], self.items[j] = self.items[j], self.items[i]   # 두 칸 맞바꾸기
        self.selected = {i + step for i in self.selected}
        if self.focus is not None:
            self.focus += step
        self.anchor = None
        self.refresh()

    def move_block_to(self, target):
        """선택한 페이지들을 순서 그대로 묶어서 target 자리(0=맨 앞, 전체쪽수=맨 뒤)에 끼워 넣는다."""
        if not self._need_selection():
            return
        chosen = sorted(self.selected)
        block = [self.items[i] for i in chosen]                       # 옮길 페이지들
        rest = [it for i, it in enumerate(self.items) if i not in self.selected]   # 나머지
        # 빼낸 페이지 중 target보다 앞에 있던 것 수만큼 끼울 자리가 앞당겨짐
        k = target - sum(1 for i in chosen if i < target)
        new_items = rest[:k] + block + rest[k:]                       # 리스트 자르기 + 이어 붙이기
        if new_items == self.items:
            self.refresh()                                            # 제자리면 표시만 원래대로
            return
        self.push_undo()
        self.items = new_items
        self.selected = set(range(k, k + len(block)))                 # 옮긴 페이지를 계속 선택 상태로
        self.focus = k
        self.anchor = k
        self.refresh()
        self._scroll_to(k)

    def move_to_number(self):
        """선택한 페이지를 'n쪽 앞'으로 옮긴다 (번호로 지정)."""
        if not self._need_selection():
            return
        n = simpledialog.askinteger(
            "위치 지정 이동",
            f"선택한 {len(self.selected)}쪽을 몇 쪽 앞에 넣을까요?\n"
            f"(1 = 맨 앞, {len(self.items) + 1} = 맨 뒤)",
            minvalue=1, maxvalue=len(self.items) + 1)
        if n:
            self.move_block_to(n - 1)

    def _scroll_to(self, idx):
        """idx 번째 칸이 화면에 보이도록 스크롤."""
        self.root.update_idletasks()                  # 새로 그린 칸들의 위치를 먼저 확정
        total_h = self.grid_frame.winfo_height()
        if total_h > 0 and idx < len(self.cells):
            y = self.cells[idx][0].winfo_y()
            self.canvas.yview_moveto(max(0, (y - 20) / total_h))

    def stamp_selected(self):
        if not self._need_selection():
            return
        text = simpledialog.askstring("도장 넣기", "선택한 페이지 오른쪽 위에 넣을 문구:",
                                      initialvalue=STAMP_DEFAULT_TEXT)
        if not text:
            return
        self.push_undo()
        for i in self.selected:
            self.items[i]["stamps"].append(text)
        self.refresh()

    def image_stamp_selected(self):
        """그림 도장 1단계: 파일·크기를 정하고, 미리보기에서 위치 클릭을 기다린다."""
        if not self._need_selection():
            return
        img = None
        if self.last_image and messagebox.askyesno(
                "그림 도장", f"지난번 그림({self.last_image['name']})을 그대로 쓸까요?\n"
                             "[아니요]를 누르면 새 파일을 고릅니다."):
            img = self.last_image
        if img is None:
            path = filedialog.askopenfilename(
                title="도장 그림 선택 (투명 배경 PNG 권장)",
                filetypes=[("그림", "*.png *.jpg *.jpeg *.bmp"), ("모든 파일", "*.*")])
            if not path:
                return
            clear = messagebox.askyesno("흰 배경", "그림의 흰 배경을 투명하게 할까요?\n"
                                        "(JPG 스캔 도장이면 [예], 이미 투명한 PNG면 [아니요])")
            try:
                png, ratio = load_stamp_image(path, clear)
            except Exception as e:
                messagebox.showerror("그림 열기 실패", str(e))
                return
            mm = simpledialog.askfloat("크기", "도장 가로 크기(mm):",
                                       initialvalue=IMAGE_STAMP_DEFAULT_MM, minvalue=3, maxvalue=300)
            if not mm:
                return
            img = {"name": Path(path).name, "png": png, "ratio": ratio, "w": mm * MM_TO_PT}
            self.last_image = img
        self._begin_placement(img)

    def _begin_placement(self, img):
        """그림 도장을 들고 '미리보기에서 위치 클릭'을 기다리는 상태로 들어간다."""
        # 위치를 보여 줄 페이지가 미리보기에 떠 있어야 함
        if self.focus not in self.selected:
            self.focus = min(self.selected)
            self.show_preview()
        self.pending_image = img
        self.preview.configure(cursor="crosshair")      # 마우스 모양을 십자로
        self.status.configure(text=f"오른쪽 미리보기에서 도장 가운데가 올 위치를 클릭하세요 "
                                   f"(선택한 {len(self.selected)}쪽에 같은 위치로 찍힘, Esc = 취소)")

    def grab_stamp_from_pdf(self):
        """다른 PDF를 작은 창으로 열고, 마우스로 긁은 영역을 그림 도장으로 가져온다."""
        path = filedialog.askopenfilename(title="도장이 찍혀 있는 PDF(또는 이미지) 선택",
                                          filetypes=[("PDF·이미지", "*.pdf *.jpg *.jpeg *.png"),
                                                     ("모든 파일", "*.*")])
        if not path:
            return
        try:
            src = open_any_file(path)
            if src.needs_pass:
                pw = simpledialog.askstring("암호", f"{Path(path).name} 의 암호:", show="*")
                if not pw or not src.authenticate(pw):
                    messagebox.showerror("암호 오류", "파일을 열지 못했습니다.")
                    return
        except Exception as e:
            messagebox.showerror("열기 실패", str(e))
            return
        # StampGrabber 창이 끝나면 on_grabbed 를 불러 달라고 넘겨 줌 (콜백)
        StampGrabber(self.root, src, Path(path).name, on_done=self._on_grabbed)

    def _on_grabbed(self, img):
        """도장 가져오기 창에서 영역을 골랐을 때 불리는 함수."""
        self.last_image = img                     # 다음 [그림 도장]에서도 다시 쓸 수 있게 기억
        if self.selected:
            self._begin_placement(img)            # 선택된 페이지가 있으면 바로 위치 클릭 단계로
        else:
            messagebox.showinfo("도장 준비 완료",
                                "도장을 가져왔습니다.\n붙일 페이지를 선택한 뒤 [그림 도장]을 누르고 "
                                "'지난번 그림 그대로' 에 [예] 를 누르세요.")

    def on_preview_click(self, event):
        """미리보기 왼쪽 클릭.
        - 그림 도장 찍기를 기다리는 중이면: 클릭한 위치에 찍는다 (그림 도장 2단계)
        - 아니면: 누른 곳에 그림 도장이 있으면 끌기를 시작한다"""
        if self.preview_box is None:
            return
        if self.pending_image is None:
            self._start_stamp_drag(event)
            return
        x0, y0, w, h = self.preview_box
        cx, cy = self._pxy(event)
        fx, fy = (cx - x0) / w, (cy - y0) / h             # 페이지 안에서의 위치 (0~1)
        if not (0 <= fx <= 1 and 0 <= fy <= 1):
            return                                          # 페이지 바깥 클릭은 무시
        self.push_undo()
        img = self.pending_image
        for i in self.selected:
            # {**img, ...} : img 딕셔너리를 복사하면서 위치 값만 덧붙이는 문법
            self.items[i]["images"].append({**img, "fx": fx, "fy": fy})
        self.cancel_image_stamp()
        self.refresh()

    # ----- 미리보기에서 그림 도장 끌기·크기·지우기 (보고 있는 그 페이지만 적용) -----
    def _stamp_box_on_screen(self, stamp):
        """그림 도장이 미리보기 화면에서 차지하는 사각형 (왼, 위, 오른, 아래) 픽셀 좌표."""
        x0, y0, pw, ph = self.preview_box
        w = stamp["w"] * self.preview_scale            # pt → 화면 픽셀
        h = w * stamp["ratio"]
        cx, cy = x0 + stamp["fx"] * pw, y0 + stamp["fy"] * ph
        return cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2

    def _stamp_at(self, x, y):
        """화면 좌표 (x, y) 밑에 있는 그림 도장 번호를 찾는다. 없으면 None.
        나중에 찍은 도장이 위에 그려지므로 뒤에서부터 검사"""
        if self.focus is None or self.focus >= len(self.items) or self.preview_box is None:
            return None
        stamps = self.items[self.focus]["images"]
        # range(시작, 끝, -1) : 뒤에서부터 거꾸로 세기 (마지막 번호 → 0)
        for k in range(len(stamps) - 1, -1, -1):
            l, t, r, b = self._stamp_box_on_screen(stamps[k])
            if l <= x <= r and t <= y <= b:
                return k
        return None

    def on_preview_hover(self, event):
        if self.pending_image is not None or self.stamp_drag is not None:
            return
        self.preview.configure(cursor="fleur" if self._stamp_at(*self._pxy(event)) is not None else "")

    def _start_stamp_drag(self, event):
        x, y = self._pxy(event)
        k = self._stamp_at(x, y)
        if k is None:
            return
        l, t, r, b = self._stamp_box_on_screen(self.items[self.focus]["images"][k])
        # 끄는 동안 보여 줄 주황 점선 상자. tags 로 이름을 붙여 두면 나중에 찾아 움직일 수 있음
        self.preview.create_rectangle(l, t, r, b, outline=self.DROP_COLOR, width=2,
                                      dash=(4, 2), tags="dragbox")
        self.stamp_drag = {"k": k, "last_x": x, "last_y": y,
                           "cx": (l + r) / 2, "cy": (t + b) / 2}
        self.status.configure(text="끌어서 원하는 자리에 놓으세요 (이 페이지의 도장만 움직입니다)")

    def on_preview_drag(self, event):
        d = self.stamp_drag
        if d is None:
            return
        x, y = self._pxy(event)
        dx, dy = x - d["last_x"], y - d["last_y"]               # 지난번 위치에서 움직인 거리
        self.preview.move("dragbox", dx, dy)                     # 점선 상자를 그만큼 이동
        d["cx"] += dx
        d["cy"] += dy
        d["last_x"], d["last_y"] = x, y

    def on_preview_release(self, event):
        d, self.stamp_drag = self.stamp_drag, None
        if d is None:
            return
        x0, y0, pw, ph = self.preview_box
        # 새 가운데 위치를 페이지 비율로. min/max 로 0~1 밖으로 못 나가게 막음
        fx = min(max((d["cx"] - x0) / pw, 0), 1)
        fy = min(max((d["cy"] - y0) / ph, 0), 1)
        stamp = self.items[self.focus]["images"][d["k"]]
        if abs(fx - stamp["fx"]) < 0.002 and abs(fy - stamp["fy"]) < 0.002:
            self.preview.delete("dragbox")                      # 거의 안 움직였으면 취소
            self.update_status()
            return
        self.push_undo()
        stamp = self.items[self.focus]["images"][d["k"]]        # 이 페이지의 도장 하나만 수정
        stamp["fx"], stamp["fy"] = fx, fy
        self.show_preview()
        self.update_status()

    def on_preview_right_click(self, event):
        """도장 위에서 오른쪽 클릭 → [크기 바꾸기 / 지우기] 메뉴."""
        k = self._stamp_at(*self._pxy(event))
        if k is None:
            return
        menu = tk.Menu(self.root, tearoff=0)                    # tearoff=0 : 점선 떼기 항목 없앰
        menu.add_command(label="크기 바꾸기 (mm)", command=lambda: self._resize_stamp(k))
        menu.add_command(label="이 도장 지우기", command=lambda: self._delete_stamp(k))
        menu.tk_popup(event.x_root, event.y_root)               # 마우스 위치에 메뉴 띄우기

    def _resize_stamp(self, k):
        stamp = self.items[self.focus]["images"][k]
        mm = simpledialog.askfloat("크기", "이 도장의 가로 크기(mm):",
                                   initialvalue=round(stamp["w"] / MM_TO_PT, 1),
                                   minvalue=3, maxvalue=300)
        if not mm:
            return
        self.push_undo()
        self.items[self.focus]["images"][k]["w"] = mm * MM_TO_PT
        self.show_preview()

    def _delete_stamp(self, k):
        self.push_undo()
        del self.items[self.focus]["images"][k]                 # del 목록[번호] : 그 칸 삭제
        self.refresh()                                          # 썸네일 설명의 도장 개수도 갱신

    def cancel_image_stamp(self):
        self.pending_image = None
        self.preview.configure(cursor="")
        self.update_status()

    # ----- 미리보기·상태줄 -----
    def _pxy(self, event):
        """마우스 위치(창 기준)를 캔버스 위의 실제 좌표로 바꾼다.
        확대해서 스크롤하면 둘이 달라지므로, 미리보기의 모든 마우스 처리는 이 값을 씀"""
        return self.preview.canvasx(event.x), self.preview.canvasy(event.y)

    def show_preview(self, anchor=None):
        """오른쪽 미리보기를 다시 그린다.
        anchor = (화면x, 화면y, 페이지비율x, 페이지비율y) 를 주면,
                 확대·축소 뒤에도 그 페이지 지점이 같은 화면 위치에 오도록 스크롤을 맞춤"""
        # 같은 페이지를 다시 그리는 거면 지금 스크롤 위치를 기억해 둠
        keep = (self.preview.xview()[0], self.preview.yview()[0])
        self.preview.delete("all")
        if self.focus is None or self.focus >= len(self.items):
            self.preview_box = None
            self.preview.configure(scrollregion=(0, 0, 0, 0))
            self.zoom_label.configure(text="")
            return
        it = self.items[self.focus]
        W, H = self.preview.winfo_width(), self.preview.winfo_height()
        if W < 50 or H < 50:
            return
        # 도장까지 찍힌 모습을 보여 주려고, 이 한 쪽만 임시 PDF로 만들어서 그림
        label = compute_page_labels(self.items, self.pn)[self.focus]
        tmp = build_output(self.docs, [it], [label], self.pn)
        vw, vh = tmp[0].rect.width, tmp[0].rect.height      # 회전까지 반영된 보이는 크기(pt)
        base = SCREEN_DPI / 72                              # 100%일 때 1pt = 몇 픽셀
        # 배율 방식에 따라 '1pt = 몇 픽셀'(zoom)을 정함
        if self.zoom_mode == "page":
            zoom = min((W - 20) / vw, (H - 20) / vh)        # 페이지 전체가 보이게
        elif self.zoom_mode == "width":
            zoom = (W - 20) / vw                            # 가로를 꽉 채우게 (세로는 스크롤)
        else:
            zoom = self.zoom_pct / 100 * base
        # 너무 작거나 크지 않게 제한
        zoom = min(max(zoom, PREVIEW_ZOOM_MIN / 100 * base), PREVIEW_ZOOM_MAX / 100 * base)
        self.zoom_pct = zoom / base * 100                   # 지금 배율(%)을 기억 (+/− 의 출발점)
        png = render_page_png(tmp, 0, 0, vw * zoom)
        tmp.close()
        self.preview_photo = png_to_photo(png)
        pw, ph = self.preview_photo.width(), self.preview_photo.height()
        # 창보다 작으면 가운데, 크면 왼쪽 위에서 10픽셀 띄워서 놓음
        x0 = (W - pw) / 2 if pw + 20 <= W else 10
        y0 = (H - ph) / 2 if ph + 20 <= H else 10
        total_w, total_h = max(W, pw + 20), max(H, ph + 20)
        self.preview.configure(scrollregion=(0, 0, total_w, total_h))   # 스크롤할 수 있는 전체 크기
        self.preview.create_image(x0, y0, image=self.preview_photo, anchor="nw")
        # 그림의 왼쪽 위 위치와 크기를 기억 → 클릭 좌표를 페이지 비율로 바꿀 때 사용
        self.preview_box = (x0, y0, pw, ph)
        self.preview_scale = pw / vw                        # 1pt = 몇 픽셀 (도장 크기 계산용)
        # 스크롤 위치 정하기
        if anchor is not None:
            sx, sy, fx, fy = anchor
            # 페이지의 그 지점이 화면 (sx, sy)에 오려면 화면 왼쪽 끝이 캔버스 어디여야 하나
            left = x0 + fx * pw - sx
            top = y0 + fy * ph - sy
            self.preview.xview_moveto(max(0, left) / total_w)
            self.preview.yview_moveto(max(0, top) / total_h)
        elif self.preview_key == self.focus:
            self.preview.xview_moveto(keep[0])                # 같은 페이지 → 보던 위치 유지
            self.preview.yview_moveto(keep[1])
        else:
            self.preview.xview_moveto(0)                      # 다른 페이지 → 맨 위부터
            self.preview.yview_moveto(0)
        self.preview_key = self.focus
        names = {"page": " (쪽)", "width": " (폭)"}
        self.zoom_label.configure(text=f"{self.zoom_pct:.0f}%{names.get(self.zoom_mode, '')}")

    # ----- 미리보기 확대·축소 -----
    def _anchor_at(self, sx, sy):
        """화면 좌표 (sx, sy) 밑의 페이지 지점을 비율로 기억 → 확대 후에도 그 지점이 제자리에 오게."""
        if self.preview_box is None:
            return None
        x0, y0, pw, ph = self.preview_box
        cx, cy = self.preview.canvasx(sx), self.preview.canvasy(sy)
        fx = min(max((cx - x0) / pw, 0), 1)
        fy = min(max((cy - y0) / ph, 0), 1)
        return (sx, sy, fx, fy)

    def zoom_step(self, factor, sx=None, sy=None):
        """지금 배율에 factor를 곱한다. (sx, sy)가 없으면 미리보기 가운데를 기준으로."""
        if sx is None:
            sx, sy = self.preview.winfo_width() / 2, self.preview.winfo_height() / 2
        anchor = self._anchor_at(sx, sy)
        self.zoom_mode = "custom"
        self.zoom_pct = min(max(self.zoom_pct * factor, PREVIEW_ZOOM_MIN), PREVIEW_ZOOM_MAX)
        self.show_preview(anchor)

    def set_zoom_pct(self, pct):
        anchor = self._anchor_at(self.preview.winfo_width() / 2, self.preview.winfo_height() / 2)
        self.zoom_mode = "custom"
        self.zoom_pct = pct
        self.show_preview(anchor)

    def set_zoom_mode(self, mode):
        self.zoom_mode = mode
        self.preview_key = None                    # 맞춤 보기는 맨 위부터 보여 줌
        self.show_preview()

    def _on_preview_wheel(self, event):
        """미리보기 위 마우스 휠: Ctrl = 확대/축소, Shift = 가로 이동, 그냥 = 세로 이동."""
        if event.state & 0x0004:                   # Ctrl 눌림
            factor = PREVIEW_ZOOM_STEP if event.delta > 0 else 1 / PREVIEW_ZOOM_STEP
            # 마우스가 가리키는 지점을 기준으로 확대 (event.x/y 는 캔버스 창 기준 화면 좌표)
            self.zoom_step(factor, event.x, event.y)
        elif event.state & 0x0001:                 # Shift 눌림
            self.preview.xview_scroll(int(-event.delta / 120) * 3, "units")
        else:
            self.preview.yview_scroll(int(-event.delta / 120) * 3, "units")

    def update_status(self):
        self.status.configure(
            text=f"총 {len(self.items)}쪽  |  선택 {len(self.selected)}쪽  |  "
                 f"열린 파일 {len(self.docs)}개  |  미리보기의 그림 도장: 끌어서 이동, 오른쪽 클릭 = 크기·지우기")

    # ----- 쪽번호 -----
    def _update_pn_button(self):
        state = "켜짐" if self.pn["enabled"] else "꺼짐"
        self.pn_button.configure(text=f"쪽번호 설정… ({state})")

    def _first_start(self):
        """번호가 처음 시작되는 페이지 위치와 시작 번호. 표시가 없으면 (0, 1)."""
        for i, it in enumerate(self.items):
            if isinstance(it.get("num"), int):
                return i, it["num"]
        return 0, 1

    def page_number_dialog(self):
        """[쪽번호 설정] 창: 켜기/끄기, 시작 페이지·시작 번호, 형식, 위치, 글자 크기."""
        win = tk.Toplevel(self.root)
        win.title("쪽번호 설정")
        win.transient(self.root)
        win.grab_set()                                 # 이 창을 닫기 전엔 주 창 조작 못 하게
        f = ttk.Frame(win, padding=14)
        f.pack(fill="both", expand=True)
        start_idx, start_no = self._first_start()

        on = tk.BooleanVar(value=self.pn["enabled"])
        ttk.Checkbutton(f, text="쪽번호 넣기", variable=on).grid(row=0, column=0, columnspan=3, sticky="w")

        ttk.Label(f, text="번호를 시작할 페이지").grid(row=1, column=0, sticky="w", pady=4)
        page_var = tk.IntVar(value=start_idx + 1)
        ttk.Spinbox(f, from_=1, to=max(1, len(self.items)), textvariable=page_var,
                    width=6).grid(row=1, column=1, sticky="w")
        def use_focus():
            if self.focus is not None:
                page_var.set(self.focus + 1)
        ttk.Button(f, text="지금 보고 있는 페이지로", command=use_focus).grid(row=1, column=2, padx=6)

        ttk.Label(f, text="그 페이지의 번호").grid(row=2, column=0, sticky="w", pady=4)
        no_var = tk.IntVar(value=start_no)
        ttk.Spinbox(f, from_=0, to=9999, textvariable=no_var, width=6).grid(row=2, column=1, sticky="w")

        ttk.Label(f, text="형식").grid(row=3, column=0, sticky="w", pady=4)
        fmt_var = tk.StringVar(value=self.pn["format"])
        ttk.Combobox(f, textvariable=fmt_var, values=PAGE_NUMBER_FORMATS,
                     width=16).grid(row=3, column=1, columnspan=2, sticky="w")

        ttk.Label(f, text="위치").grid(row=4, column=0, sticky="w", pady=4)
        pos_var = tk.StringVar(value=self.pn["position"])
        ttk.Combobox(f, textvariable=pos_var, values=PAGE_NUMBER_POSITIONS, state="readonly",
                     width=16).grid(row=4, column=1, columnspan=2, sticky="w")

        ttk.Label(f, text="글자 크기").grid(row=5, column=0, sticky="w", pady=4)
        size_var = tk.IntVar(value=self.pn["size"])
        ttk.Spinbox(f, from_=6, to=20, textvariable=size_var, width=6).grid(row=5, column=1, sticky="w")

        ttk.Label(f, foreground="#555", justify="left", text=(
            "· 시작 페이지 앞(표지·목차)에는 번호가 붙지 않습니다.\n"
            "· 중간에 번호를 다시 시작하거나 특정 페이지 번호를 빼려면\n"
            "  왼쪽 썸네일에서 오른쪽 클릭하세요.\n"
            "· 형식의 {n} = 번호, {total} = 그 구간 마지막 번호")
        ).grid(row=6, column=0, columnspan=3, sticky="w", pady=(10, 6))

        def ok():
            try:
                pg, no, size = page_var.get(), no_var.get(), size_var.get()
            except tk.TclError:                        # 칸에 숫자가 아닌 것이 들어 있을 때
                messagebox.showerror("입력 오류", "숫자를 확인하세요.", parent=win)
                return
            if "{n}" not in fmt_var.get():
                messagebox.showerror("입력 오류", "형식에 {n} 이 들어가야 합니다.", parent=win)
                return
            self.push_undo()
            # 기존 '첫 시작' 표시를 지우고 새 시작 페이지에 표시
            if self.items:
                old_idx, _ = self._first_start()
                if isinstance(self.items[old_idx].get("num"), int):
                    self.items[old_idx]["num"] = None
                pg = min(max(pg, 1), len(self.items))
                # 1쪽부터 1로 시작이면 표시가 필요 없음 (기본 동작과 같으므로)
                self.items[pg - 1]["num"] = None if (pg == 1 and no == 1) else no
            self.pn.update(enabled=on.get(), format=fmt_var.get(),
                           position=pos_var.get(), size=size)
            self._update_pn_button()
            win.destroy()
            self.refresh()

        btns = ttk.Frame(f)
        btns.grid(row=7, column=0, columnspan=3, sticky="e")
        ttk.Button(btns, text="확인", command=ok).pack(side="left", padx=4)
        ttk.Button(btns, text="취소", command=win.destroy).pack(side="left")

    def on_thumb_menu(self, idx, event):
        """썸네일 오른쪽 클릭 메뉴: 번호 다시 시작 / 번호 빼기 / 표시 지우기."""
        if idx not in self.selected:                   # 선택 안 된 칸이면 그 칸만 선택
            self.selected = {idx}
            self.anchor = idx
        self.focus = idx
        self.paint_selection()
        self.show_preview()
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label=f"{idx + 1}번째 페이지부터 번호 다시 시작…",
                         command=lambda: self._restart_number(idx))
        menu.add_command(label="선택한 페이지 번호 빼기 / 다시 넣기",
                         command=self._toggle_skip)
        menu.add_command(label="선택한 페이지의 번호 표시 지우기",
                         command=self._clear_num_marks)
        menu.tk_popup(event.x_root, event.y_root)

    def _restart_number(self, idx):
        no = simpledialog.askinteger("번호 다시 시작",
                                     f"{idx + 1}번째 페이지를 몇 번으로 시작할까요?",
                                     initialvalue=1, minvalue=0, maxvalue=9999)
        if no is None:
            return
        self.push_undo()
        self.items[idx]["num"] = no
        self._turn_on_numbers()

    def _toggle_skip(self):
        self.push_undo()
        for i in self.selected:
            it = self.items[i]
            it["num"] = None if it.get("num") == "skip" else "skip"
        self._turn_on_numbers()

    def _clear_num_marks(self):
        self.push_undo()
        for i in self.selected:
            self.items[i]["num"] = None
        self.refresh()

    def _turn_on_numbers(self):
        """번호 관련 표시를 했으면 쪽번호를 자동으로 켬 (켜 두지 않으면 효과가 안 보이므로)."""
        self.pn["enabled"] = True
        self._update_pn_button()
        self.refresh()

    # ----- 저장 -----
    def _ask_save_path(self, title):
        path = filedialog.asksaveasfilename(title=title, defaultextension=".pdf",
                                            initialdir=DEFAULT_SAVE_DIR,
                                            filetypes=[("PDF", "*.pdf")])
        if not path:
            return None
        if Path(path).resolve() in self.doc_paths:
            # 열려 있는 원본에 덮어쓰면 윈도우에서 오류가 나고 원본이 망가질 수 있음
            messagebox.showwarning("저장 불가", "열려 있는 원본 파일에는 덮어쓸 수 없습니다.\n다른 이름을 지정하세요.")
            return None
        return path

    def _write(self, indices, title):
        if not indices:
            messagebox.showinfo("안내", "저장할 페이지가 없습니다.")
            return
        # 쪽번호는 '전체 문서 기준' 번호를 그대로 씀 (일부만 저장해도 보고서 속 번호 유지)
        all_labels = compute_page_labels(self.items, self.pn)
        items = [self.items[i] for i in indices]
        labels = [all_labels[i] for i in indices]
        path = self._ask_save_path(title)
        if not path:
            return
        try:
            out = build_output(self.docs, items, labels, self.pn)
            out.save(path, garbage=3, deflate=True)   # garbage·deflate : 군더더기 정리 + 압축
            out.close()
        except Exception as e:
            messagebox.showerror("저장 실패", str(e))
            return
        messagebox.showinfo("저장 완료", f"{len(items)}쪽을 저장했습니다.\n{path}")

    def save_all(self):
        self._write(list(range(len(self.items))), "전체 저장")

    def save_selected(self):
        if not self._need_selection():
            return
        self._write(sorted(self.selected), "선택 페이지만 저장")

    def close_all(self):
        for d in self.docs:
            d.close()


class StampGrabber:
    """다른 PDF에서 도장 영역을 잘라 오는 작은 창 (Toplevel = 주 창에 딸린 보조 창)."""

    def __init__(self, master, doc, name, on_done):
        self.doc, self.name, self.on_done = doc, name, on_done
        self.page_no = 0
        self.start = None                      # 긁기 시작점
        self.win = tk.Toplevel(master)
        self.win.title(f"도장 가져오기 - {name}")
        self.win.geometry("900x950")
        self.win.transient(master)             # 주 창 위에 붙어 있게
        bar = ttk.Frame(self.win, padding=4)
        bar.pack(side="top", fill="x")
        ttk.Button(bar, text="◀ 이전 쪽", command=lambda: self.go(-1)).pack(side="left")
        ttk.Button(bar, text="다음 쪽 ▶", command=lambda: self.go(1)).pack(side="left", padx=4)
        self.zoom_var = tk.DoubleVar(value=1.0)                # 확대 배율
        ttk.Label(bar, text="  확대").pack(side="left")
        for z in (1.0, 2.0, 3.0):
            ttk.Radiobutton(bar, text=f"{z:g}배", value=z, variable=self.zoom_var,
                            command=self.show).pack(side="left")
        self.info = ttk.Label(bar, padding=(10, 0))
        self.info.pack(side="left")
        ttk.Label(self.win, padding=4, foreground="#b00",
                  text="도장 부분을 마우스로 네모나게 긁으세요. 도장 주변 글자가 같이 들어가지 않게 "
                       "딱 맞게 긁는 것이 좋습니다.").pack(side="top", fill="x")
        frame = ttk.Frame(self.win)
        frame.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(frame, bg="#808080", highlightthickness=0, cursor="crosshair")
        vs = ttk.Scrollbar(frame, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(frame, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_move)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.win.bind("<Prior>", lambda e: self.go(-1))       # PageUp
        self.win.bind("<Next>", lambda e: self.go(1))         # PageDown
        self.win.protocol("WM_DELETE_WINDOW", self.close)     # X 버튼 눌렀을 때
        self.win.after(50, self.show)

    def go(self, step):
        n = self.page_no + step
        if 0 <= n < len(self.doc):
            self.page_no = n
            self.show()

    def show(self):
        page = self.doc[self.page_no]
        H = max(self.canvas.winfo_height(), 400) - 10
        # 1배 = 페이지 세로가 창 높이에 맞는 크기. 2·3배는 그만큼 크게 (스크롤로 이동)
        self.scale = H / page.rect.height * self.zoom_var.get()   # 1pt = 몇 픽셀
        png = render_page_png(self.doc, self.page_no, 0, page.rect.width * self.scale)
        self.photo = png_to_photo(png)
        self.canvas.delete("all")
        self.canvas.create_image(5, 5, image=self.photo, anchor="nw")
        self.canvas.configure(scrollregion=(0, 0, self.photo.width() + 10, self.photo.height() + 10))
        self.info.configure(text=f"{self.page_no + 1} / {len(self.doc)} 쪽")

    def _xy(self, event):
        # 스크롤된 만큼을 더해 '그림 위의 실제 좌표'로 바꿈
        return self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)

    def on_press(self, event):
        self.start = self._xy(event)
        self.canvas.delete("band")
        self.canvas.create_rectangle(*self.start, *self.start, outline="#ff8c00",
                                     width=2, dash=(4, 2), tags="band")
        # *목록 : 목록을 풀어서 인자 여러 개로 넘김 → (x, y, x, y)

    def on_move(self, event):
        if self.start:
            self.canvas.coords("band", *self.start, *self._xy(event))   # 사각형 크기 갱신

    def on_release(self, event):
        if not self.start:
            return
        (x1, y1), (x2, y2) = self.start, self._xy(event)
        self.start = None
        if abs(x2 - x1) < 8 or abs(y2 - y1) < 8:
            self.canvas.delete("band")
            return                                       # 너무 작으면 실수로 보고 무시
        # 화면 픽셀 → 페이지 pt 좌표 (그림을 (5,5)에 그렸으므로 5를 빼고 배율로 나눔)
        r = pymupdf.Rect(min(x1, x2) - 5, min(y1, y2) - 5,
                         max(x1, x2) - 5, max(y1, y2) - 5) / self.scale
        clear = messagebox.askyesno("흰 배경", "도장 주변의 흰 배경을 투명하게 할까요?\n"
                                    "(보통 [예] — 그래야 붙일 문서의 글자가 가려지지 않습니다)",
                                    parent=self.win)
        try:
            part = crop_page_area(self.doc, self.page_no, r)
            png, ratio = load_stamp_image(part, clear)
        except Exception as e:
            messagebox.showerror("가져오기 실패", str(e), parent=self.win)
            return
        if messagebox.askyesno("PNG로 보관", "이 도장을 PNG 파일로도 저장해 둘까요?\n"
                               "(다음부터 [그림 도장]에서 바로 쓸 수 있습니다)", parent=self.win):
            out = filedialog.asksaveasfilename(parent=self.win, defaultextension=".png",
                                               initialdir=DEFAULT_SAVE_DIR,
                                               filetypes=[("PNG", "*.png")])
            if out:
                Path(out).write_bytes(png)               # 바이트를 그대로 파일로 씀
        # 원래 문서에 찍혀 있던 실제 크기(pt) 그대로 가져옴
        img = {"name": f"{self.name} {self.page_no + 1}쪽에서 가져온 도장",
               "png": png, "ratio": ratio, "w": r.width}
        self.close()
        self.on_done(img)

    def close(self):
        self.win.destroy()
        self.doc.close()


# ============================================================
# [5단계: 실행]  ← 여기서부터 실제로 돌아간다
# ============================================================
if __name__ == "__main__":
    root = tk.Tk()
    # 창 왼쪽 위 아이콘. exe 안에 같이 묶인 경우 sys._MEIPASS(임시 풀림 폴더)에 있음
    icon = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "pdf_editor.ico"
    try:
        root.iconbitmap(default=str(icon))
    except Exception:
        pass                              # 아이콘이 없거나 윈도우가 아니면 그냥 기본 아이콘
    app = PdfEditorApp(root)
    if len(sys.argv) > 1:                 # python pdf_editor.py a.pdf b.pdf 처럼 넘긴 파일
        root.after(100, lambda: app.open_files(sys.argv[1:]))
    root.mainloop()                       # 창을 닫을 때까지 여기서 계속 대기

# ============================================================
# [6단계: 결과 저장]
#  - 저장은 창의 [전체 저장]/[선택 페이지만 저장] 버튼에서 일어남
#    (PdfEditorApp._write → 4단계 build_output → out.save)
#  - 창을 닫은 뒤에는 열어 둔 원본 파일을 정리(닫기)만 한다
# ============================================================
    app.close_all()
