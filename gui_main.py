# -*- coding: utf-8 -*-
"""
등기부 로스터 엔진 — GUI 실행기
폴더 선택 → 실행 버튼 → 진행 로그를 창에서 확인
"""
import os
import sys
import queue
import threading

# PyInstaller exe에서 main 모듈 경로
if getattr(sys, "frozen", False):
    _app_dir = os.path.dirname(sys.executable)
else:
    _app_dir = os.path.dirname(os.path.abspath(__file__))
if _app_dir not in sys.path:
    sys.path.insert(0, _app_dir)
os.chdir(_app_dir)

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# 색/폰트 — 깔끔한 라이트 테마
COLORS = {
    "bg": "#f5f7fa",
    "card": "#ffffff",
    "card_border": "#e4e7ed",
    "primary": "#2563eb",
    "primary_hover": "#1d4ed8",
    "text": "#1e293b",
    "text_muted": "#64748b",
    "log_bg": "#1e293b",
    "log_text": "#e2e8f0",
    "success": "#059669",
    "danger": "#dc2626",
}

FONT_UI = ("Malgun Gothic", 10)
FONT_TITLE = ("Malgun Gothic", 14, "bold")
FONT_LOG = ("Consolas", 9)


def run_app():
    root = tk.Tk()
    root.title("등기부 명부 엔진 — 재건축/재개발 선택")
    root.geometry("720x560")
    root.minsize(560, 400)
    root.configure(bg=COLORS["bg"])

    # 로그 메시지 큐 (워커 스레드 → 메인 스레드)
    log_queue = queue.Queue()
    running = [False]  # list so closure can mutate

    # 상단 카드
    card = tk.Frame(root, bg=COLORS["card"], padx=20, pady=16)
    card.pack(fill=tk.X, padx=16, pady=16)
    # 제목
    title = tk.Label(
        card,
        text="등기부등본 PDF → 명부 엑셀",
        font=FONT_TITLE,
        fg=COLORS["text"],
        bg=COLORS["card"],
    )
    title.pack(anchor=tk.W)

    # ----- 1단계: 명부 종류 선택 (재건축 / 재개발) -----
    step1 = tk.LabelFrame(card, text="  ① 명부 종류 선택  ", font=("Malgun Gothic", 10, "bold"), fg=COLORS["primary"], bg=COLORS["card"], labelanchor=tk.N)
    step1.pack(fill=tk.X, pady=(0, 12))
    template_var = tk.StringVar(value="reconstruction")
    row_template = tk.Frame(step1, bg=COLORS["card"])
    row_template.pack(fill=tk.X, padx=12, pady=10)
    tk.Radiobutton(
        row_template, text="재건축 명부", variable=template_var, value="reconstruction",
        font=FONT_UI, fg=COLORS["text"], bg=COLORS["card"], selectcolor=COLORS["card"],
        activebackground=COLORS["card"], activeforeground=COLORS["text"],
    ).pack(side=tk.LEFT, padx=(0, 24))
    tk.Radiobutton(
        row_template, text="재개발 명부", variable=template_var, value="redevelopment",
        font=FONT_UI, fg=COLORS["text"], bg=COLORS["card"], selectcolor=COLORS["card"],
        activebackground=COLORS["card"], activeforeground=COLORS["text"],
    ).pack(side=tk.LEFT)

    # ----- 2단계: 폴더 선택 -----
    step2 = tk.LabelFrame(card, text="  ② PDF 폴더 선택  ", font=("Malgun Gothic", 10, "bold"), fg=COLORS["primary"], bg=COLORS["card"], labelanchor=tk.N)
    step2.pack(fill=tk.X, pady=(0, 12))
    path_var = tk.StringVar(value="")
    row_path = tk.Frame(step2, bg=COLORS["card"])
    row_path.pack(fill=tk.X, padx=12, pady=10)

    def choose_folder():
        d = filedialog.askdirectory(title="등기부 PDF가 있는 폴더 선택")
        if d:
            path_var.set(d)

    entry_path = tk.Entry(
        row_path,
        textvariable=path_var,
        font=FONT_UI,
        state="readonly",
        readonlybackground=COLORS["bg"],
        fg=COLORS["text"],
        relief=tk.FLAT,
        bd=0,
        highlightthickness=1,
        highlightbackground=COLORS["card_border"],
        highlightcolor=COLORS["primary"],
    )
    entry_path.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=8, ipadx=10, padx=(0, 10))
    btn_browse = tk.Button(
        row_path,
        text="폴더 선택",
        font=FONT_UI,
        fg="white",
        bg=COLORS["primary"],
        activebackground=COLORS["primary_hover"],
        activeforeground="white",
        relief=tk.FLAT,
        padx=16,
        pady=8,
        cursor="hand2",
        command=choose_folder,
    )
    btn_browse.pack(side=tk.RIGHT)

    # 실행 버튼
    btn_run = tk.Button(
        card,
        text="실행",
        font=("Malgun Gothic", 11, "bold"),
        fg="white",
        bg=COLORS["success"],
        activebackground="#047857",
        activeforeground="white",
        relief=tk.FLAT,
        padx=24,
        pady=10,
        cursor="hand2",
    )
    btn_run.pack(anchor=tk.W, pady=(4, 0))

    # 로그 영역
    log_frame = tk.Frame(root, bg=COLORS["bg"])
    log_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 16))
    log_label = tk.Label(
        log_frame,
        text="진행 로그",
        font=FONT_UI,
        fg=COLORS["text_muted"],
        bg=COLORS["bg"],
    )
    log_label.pack(anchor=tk.W, pady=(0, 6))
    log_container = tk.Frame(log_frame, bg=COLORS["log_bg"], highlightthickness=0)
    log_container.pack(fill=tk.BOTH, expand=True)
    log_text = scrolledtext.ScrolledText(
        log_container,
        font=FONT_LOG,
        fg=COLORS["log_text"],
        bg=COLORS["log_bg"],
        insertbackground=COLORS["log_text"],
        relief=tk.FLAT,
        padx=12,
        pady=12,
        wrap=tk.WORD,
    )
    log_text.pack(fill=tk.BOTH, expand=True)

    def append_log(msg):
        log_text.configure(state=tk.NORMAL)
        log_text.insert(tk.END, msg + "\n")
        log_text.see(tk.END)
        log_text.configure(state=tk.DISABLED)

    def poll_log():
        try:
            while True:
                msg = log_queue.get_nowait()
                append_log(msg)
        except queue.Empty:
            pass
        root.after(150, poll_log)

    def run_worker():
        folder = path_var.get().strip()
        if not folder:
            root.after(0, lambda: messagebox.showwarning("안내", "먼저 PDF 폴더를 선택해 주세요."))
            root.after(0, lambda: set_run_buttons(True))
            return
        if not os.path.isdir(folder):
            root.after(0, lambda: messagebox.showerror("오류", f"폴더를 찾을 수 없습니다:\n{folder}"))
            root.after(0, lambda: set_run_buttons(True))
            return
        try:
            import main as engine
            kind = template_var.get()
            if kind not in ("reconstruction", "redevelopment"):
                kind = "reconstruction"
            ok = engine.run_folder_mode(folder, lambda m: log_queue.put(m), template_key=kind)
            if ok:
                out_file = "out\\filled_redevelopment.xlsx" if kind == "redevelopment" else "out\\filled.xlsx"
                root.after(0, lambda f=out_file: messagebox.showinfo("완료", f"처리가 끝났습니다.\n결과: {f}"))
        except Exception as e:
            log_queue.put(f"오류: {e}")
            root.after(0, lambda: messagebox.showerror("오류", str(e)))
        finally:
            root.after(0, lambda: set_run_buttons(True))

    def set_run_buttons(enabled):
        running[0] = not enabled
        btn_run.configure(state=tk.NORMAL if enabled else tk.DISABLED)
        btn_browse.configure(state=tk.NORMAL if enabled else tk.DISABLED)
        if enabled:
            btn_run.configure(cursor="hand2")
        else:
            btn_run.configure(cursor="wait")

    def start_run():
        if running[0]:
            return
        set_run_buttons(False)
        log_text.configure(state=tk.NORMAL)
        log_text.delete(1.0, tk.END)
        log_text.configure(state=tk.DISABLED)
        t = threading.Thread(target=run_worker, daemon=True)
        t.start()

    btn_run.configure(command=start_run)
    poll_log()

    root.mainloop()


if __name__ == "__main__":
    run_app()
