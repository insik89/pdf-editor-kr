# ============================================================
# 목적    : 더블클릭 한 번으로 PDF 편집기를 실행 (처음 한 번만 필요한 부품을 자동 설치)
# 입력파일: 같은 폴더의 pdf_editor.py
# 출력파일: 같은 폴더의 .venv 폴더 (파이썬 가상환경, 처음 실행할 때 자동으로 만들어짐)
# 사용법  : 파이썬 설치 후 이 파일을 더블클릭. PDF를 이 파일 위로 끌어다 놓아도 열림
# ============================================================
# .pyw 확장자 = 검은 명령 창 없이 실행되는 파이썬 파일.
# 서명된 파이썬(pythonw.exe)이 이 파일을 읽어 실행하므로, 서명 없는 exe·bat를 막는
# 윈도우 '스마트 앱 컨트롤'에도 막히지 않는다.


# ============================================================
# [1단계: 모듈 호출]
# ============================================================
import os                          # 운영체제 종류(윈도우인지) 확인
import queue                       # 설치 작업(뒤에서 도는 일)과 화면 사이에 메시지를 주고받는 통로
import subprocess                  # 다른 프로그램(파이썬, pip)을 실행
import sys                         # 지금 실행 중인 파이썬 위치, 넘겨받은 파일 이름
import threading                   # 설치를 뒤에서 돌려 화면이 멈추지 않게 함
from pathlib import Path
import tkinter as tk
from tkinter import messagebox


# ============================================================
# [2단계: 환경 설정]  ← 사람이 바꿀 값
# ============================================================
HERE = Path(__file__).resolve().parent         # 이 파일이 있는 폴더
EDITOR = HERE / "pdf_editor.py"                # 실행할 편집기 본체
VENV_DIR = HERE / ".venv"                      # 부품을 설치할 가상환경 폴더
PACKAGES = ["pymupdf"]                         # 설치할 부품 목록


# ============================================================
# [3단계: 규칙 정의]
#  - 회계 판단 값은 없음. 대신 '스마트 앱 컨트롤이 막았다'고 판단할 오류 문구를 모음
# ============================================================
BLOCK_HINTS = ["DLL load failed", "애플리케이션 제어", "Application Control",
               "WinError 4551", "이 앱에 대한 정책"]


# ============================================================
# [4단계: 단위 작업 함수]
# ============================================================
NO_WINDOW = 0x08000000 if os.name == "nt" else 0   # 윈도우에서 검은 창을 띄우지 않는 옵션 값


def venv_python(windowed):
    """가상환경 안의 파이썬 경로. windowed=True 면 창 없는 pythonw."""
    if os.name == "nt":
        return VENV_DIR / "Scripts" / ("pythonw.exe" if windowed else "python.exe")
    return VENV_DIR / "bin" / "python"           # 윈도우가 아닌 경우(시험용)


def base_python():
    """가상환경을 만들 '원래' 파이썬. 이 파일은 pythonw로 돌므로 같은 폴더의 python.exe를 찾음."""
    exe = Path(sys.executable)                   # sys.executable = 지금 이 코드를 실행 중인 파이썬
    if os.name == "nt" and exe.name.lower() == "pythonw.exe":
        candidate = exe.with_name("python.exe")  # with_name = 같은 폴더의 다른 파일 이름
        if candidate.exists():
            return candidate
    return exe


def run(cmd):
    """명령을 실행하고 결과(성공 여부, 출력 글자)를 돌려준다. 검은 창은 띄우지 않음."""
    r = subprocess.run([str(c) for c in cmd], capture_output=True, text=True,
                       encoding="utf-8", errors="replace", creationflags=NO_WINDOW)
    # capture_output=True : 화면에 찍힐 글자를 변수로 받아 둠 / errors="replace" : 깨진 글자는 ?로
    return r.returncode == 0, (r.stdout or "") + (r.stderr or "")


def looks_blocked(text):
    """오류 문구가 스마트 앱 컨트롤 차단처럼 보이는지 검사."""
    return any(h.lower() in text.lower() for h in BLOCK_HINTS)   # any = 하나라도 맞으면 참


def check_ready():
    """이미 설치가 끝나서 바로 실행할 수 있는지 확인. (준비됐나, 오류글자)"""
    if not venv_python(False).exists():
        return False, ""
    return run([venv_python(False), "-c", "import pymupdf"])


def launch_editor(files):
    """편집기를 띄우고(창 없는 pythonw로) 이 실행기는 바로 끝낸다."""
    subprocess.Popen([str(venv_python(True)), str(EDITOR), *files], cwd=str(HERE),
                     creationflags=NO_WINDOW)
    # Popen = 실행만 시키고 기다리지 않음 (run 은 끝날 때까지 기다림)


def show_blocked_message(detail):
    messagebox.showerror(
        "스마트 앱 컨트롤이 막았습니다",
        "PDF 처리 부품(PyMuPDF)을 윈도우의 '스마트 앱 컨트롤'이 차단했습니다.\n\n"
        "이 경우에는 스마트 앱 컨트롤을 꺼야 쓸 수 있습니다.\n"
        "Windows 보안 → 앱 및 브라우저 컨트롤 → 스마트 앱 컨트롤 → 끔\n\n"
        f"(자세한 오류)\n{detail[-500:]}")       # [-500:] = 끝의 500글자만


class SetupWindow:
    """처음 실행할 때 설치 과정을 보여 주는 작은 창."""

    def __init__(self, root, files):
        self.root, self.files = root, files
        self.q = queue.Queue()                   # 설치 작업 → 화면 으로 보내는 메시지 통로
        root.title("PDF 편집기 - 처음 실행 준비")
        root.geometry("560x320")
        tk.Label(root, font=("맑은 고딕", 11), justify="left", anchor="w",
                 text="처음 한 번만 필요한 부품을 설치하고 있습니다. (1~2분, 인터넷 필요)\n"
                      "끝나면 편집기가 저절로 열립니다.").pack(fill="x", padx=12, pady=(12, 6))
        self.log = tk.Text(root, height=12, font=("Consolas", 9), bg="#f6f6f6")
        self.log.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        # 실제 설치는 뒤에서(스레드) 돌리고, 화면은 0.2초마다 메시지를 확인
        threading.Thread(target=self.work, daemon=True).start()
        root.after(200, self.poll)

    def say(self, text):
        self.q.put(("log", text))                # 뒤의 작업은 화면을 직접 건드리지 않고 통로에 넣기만 함

    def work(self):
        """[뒤에서 도는 일] 가상환경 만들기 → 부품 설치 → 확인."""
        try:
            if not venv_python(False).exists():
                self.say("1/3 가상환경 만드는 중...")
                ok, out = run([base_python(), "-m", "venv", VENV_DIR])
                if not ok:
                    self.q.put(("fail", "가상환경을 만들지 못했습니다.\n\n" + out))
                    return
            self.say("2/3 PDF 처리 부품(pymupdf) 설치 중... (가장 오래 걸립니다)")
            ok, out = run([venv_python(False), "-m", "pip", "install",
                           "--disable-pip-version-check", *PACKAGES])
            self.say(out.strip().splitlines()[-1] if out.strip() else "")
            if not ok:
                self.q.put(("fail", "부품 설치에 실패했습니다. 인터넷 연결을 확인하세요.\n\n" + out))
                return
            self.say("3/3 설치 확인 중...")
            ok, out = check_ready()
            if not ok:
                self.q.put(("blocked" if looks_blocked(out) else "fail", out))
                return
            self.q.put(("done", ""))
        except Exception as e:                   # 예상 못 한 오류도 화면에 알려 줌
            self.q.put(("fail", str(e)))

    def poll(self):
        """[화면 쪽] 통로에 쌓인 메시지를 꺼내 처리."""
        try:
            while True:
                kind, text = self.q.get_nowait()   # 쌓인 게 없으면 queue.Empty 예외
                if kind == "log":
                    self.log.insert("end", text + "\n")
                    self.log.see("end")            # 맨 아래로 스크롤
                elif kind == "done":
                    launch_editor(self.files)
                    self.root.destroy()
                    return
                elif kind == "blocked":
                    show_blocked_message(text)
                    self.root.destroy()
                    return
                else:                              # "fail"
                    messagebox.showerror("설치 실패", text[-1500:])
                    self.root.destroy()
                    return
        except queue.Empty:
            pass
        self.root.after(200, self.poll)            # 0.2초 뒤에 다시 확인


# ============================================================
# [5단계: 실행]  ← 여기서부터 실제로 돌아간다
# ============================================================
if __name__ == "__main__":
    files = sys.argv[1:]                           # 이 파일 위로 끌어다 놓은 PDF들
    ready, err = check_ready()
    if ready:
        launch_editor(files)                       # 설치가 끝난 상태 → 바로 편집기
    else:
        root = tk.Tk()
        if venv_python(False).exists() and looks_blocked(err):
            root.withdraw()                        # 빈 창은 숨기고 안내 창만
            show_blocked_message(err)
            root.destroy()
        else:
            SetupWindow(root, files)
            root.mainloop()

# ============================================================
# [6단계: 결과 저장]
#  - 해당 없음 (이 파일은 실행기일 뿐, 저장은 편집기 창에서 함)
# ============================================================
