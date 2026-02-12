"""
Excel-연동 매크로 도구
pip install pandas openpyxl pyautogui pynput pyperclip
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
import pandas as pd
import pyautogui
from pynput import mouse as pynput_mouse
from pynput import keyboard as pynput_keyboard
import pyperclip
import threading
import json
import time
import os
import traceback
from datetime import datetime

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.05
MEMO_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "macro_memo.txt")


class MacroToolApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel-연동 매크로 도구")
        self.root.geometry("780x980")
        self.root.resizable(True, True)
        self.FONT_FAMILY = "맑은 고딕"
        self.FONT = (self.FONT_FAMILY, 10)
        self.FONT_BOLD = (self.FONT_FAMILY, 10, "bold")
        self.FONT_HEADER = (self.FONT_FAMILY, 12, "bold")
        self.FONT_SMALL = (self.FONT_FAMILY, 9)
        self.FONT_LOG = (self.FONT_FAMILY, 9)
        style = ttk.Style(); style.theme_use("clam")
        style.configure("TButton", font=self.FONT, padding=4)
        style.configure("TLabel", font=self.FONT)
        style.configure("TLabelframe", font=self.FONT_BOLD)
        style.configure("TLabelframe.Label", font=self.FONT_BOLD)
        style.configure("Status.TLabel", font=self.FONT_SMALL)
        style.configure("Run.TButton", font=(self.FONT_FAMILY, 11, "bold"))

        # 상태 변수
        self.calib_points = []
        self.reference_center = None
        self.is_calibrating = False
        self.calib_click_listener = None
        self.recorded_actions = []
        self.is_recording = False
        self.mouse_listener = None
        self.keyboard_listener = None
        self.excel_path = ""
        self.df = None
        self.is_running = False
        self.is_paused = False
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.pause_event.set()
        self.execution_thread = None
        self.topmost_var = tk.BooleanVar(value=True)
        self.root.attributes('-topmost', True)
        self.no_excel_var = tk.BooleanVar(value=False)
        self.direct_key_var = tk.BooleanVar(value=False)
        self.delay_var = tk.StringVar(value="0.2")


        self._build_gui()
        self._load_memo()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.log("프로그램이 시작되었습니다.")
        self.log("※ 긴급 중단: 마우스를 화면 좌상단(0,0)으로 이동")

    def _on_close(self):
        self._save_memo_to_file()
        self.root.destroy()

    # ═══════ GUI ═══════
    def _build_gui(self):
        m = ttk.Frame(self.root, padding=10)
        m.pack(fill=tk.BOTH, expand=True)
        top = ttk.Frame(m); top.pack(fill=tk.X, pady=(0,6))
        ttk.Checkbutton(top, text="📌 항상 위에 표시", variable=self.topmost_var,
                         command=self._toggle_topmost).pack(side=tk.LEFT)
        self._build_calibration(m)
        self._build_recording(m)
        self._build_excel(m)
        self._build_execution(m)
        self._build_log(m)

    def _toggle_topmost(self):
        self.root.attributes('-topmost', self.topmost_var.get())
        self.log(f"항상 위: {'ON' if self.topmost_var.get() else 'OFF'}")

    # ── ① 캘리브레이션 ──
    def _build_calibration(self, p):
        f = ttk.LabelFrame(p, text=" ① 초기 세팅 (캘리브레이션) ", padding=8)
        f.pack(fill=tk.X, pady=(0,6))
        r = ttk.Frame(f); r.pack(fill=tk.X)
        self.btn_calib = ttk.Button(r, text="기준점 설정 (4점 클릭)", command=self._start_calibration)
        self.btn_calib.pack(side=tk.LEFT, padx=(0,6))
        self.btn_calib_drag = ttk.Button(r, text="기준점 설정 (드래그)", command=self._start_calibration_drag)
        self.btn_calib_drag.pack(side=tk.LEFT, padx=(0,10))
        self.calib_status_var = tk.StringVar(value="미설정")
        ttk.Label(r, textvariable=self.calib_status_var, style="Status.TLabel").pack(side=tk.LEFT)
        self.calib_detail_var = tk.StringVar(value="")
        ttk.Label(f, textvariable=self.calib_detail_var, style="Status.TLabel", foreground="gray").pack(anchor=tk.W, pady=(4,0))

    # ── ② 매크로 기록 ──
    def _build_recording(self, p):
        f = ttk.LabelFrame(p, text=" ② 매크로 기록 ", padding=8)
        f.pack(fill=tk.X, pady=(0,6))
        br = ttk.Frame(f); br.pack(fill=tk.X)
        self.btn_rec_start = ttk.Button(br, text="▶ 기록 시작", command=self._start_recording)
        self.btn_rec_start.pack(side=tk.LEFT, padx=(0,4))
        self.btn_rec_stop = ttk.Button(br, text="■ 기록 중지", command=self._stop_recording, state=tk.DISABLED)
        self.btn_rec_stop.pack(side=tk.LEFT, padx=(0,4))
        ttk.Separator(br, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(br, text="💾 저장", command=self._save_macro).pack(side=tk.LEFT, padx=(0,4))
        ttk.Button(br, text="📂 불러오기", command=self._load_macro).pack(side=tk.LEFT, padx=(0,4))

        # 옵션 행: 직접입력 모드 + 상태
        opt_row = ttk.Frame(f); opt_row.pack(fill=tk.X, pady=(6,0))
        ttk.Checkbutton(opt_row, text="⌨ 키보드 직접 입력 모드", variable=self.direct_key_var).pack(side=tk.LEFT, padx=(0,12))
        self.rec_status_var = tk.StringVar(value="대기 중")
        ttk.Label(opt_row, textvariable=self.rec_status_var, style="Status.TLabel").pack(side=tk.LEFT)
        self.rec_count_var = tk.StringVar(value="기록된 액션: 0개")
        ttk.Label(opt_row, textvariable=self.rec_count_var, style="Status.TLabel", foreground="gray").pack(side=tk.RIGHT)

        # 안내문
        self.info_label_var = tk.StringVar()
        self._update_info_label()
        self.direct_key_var.trace_add("write", lambda *_: self._update_info_label())
        ttk.Label(f, textvariable=self.info_label_var, style="Status.TLabel", foreground="#555", wraplength=720).pack(anchor=tk.W, pady=(4,0))

    def _update_info_label(self):
        if self.direct_key_var.get():
            self.info_label_var.set(
                "[ 직접 입력 모드 ]  키보드 입력이 그대로 기록·재생됩니다. 마우스 좌/우클릭도 기록됩니다.\n"
                "F3 = 엑셀 매핑 모드로 전환 | F1=0.5초 대기 | F2=1초 대기")
        else:
            self.info_label_var.set(
                "[ 엑셀 매핑 모드 ]  소문자(a~z) → 붙여넣기 | Shift+알파벳(A~Z) → 한글자씩 타이핑\n"
                "F3 = 직접 입력 모드로 전환 | Enter/방향키/Tab → 그대로 기록 | Ctrl+A/C/V, Alt+Tab → 단축키 | F1=0.5초 대기 | F2=1초 대기")

    # ── ③ 엑셀 ──
    def _build_excel(self, p):
        f = ttk.LabelFrame(p, text=" ③ 엑셀 데이터 소스 ", padding=8)
        f.pack(fill=tk.X, pady=(0,6))
        # 옵션 행
        opt = ttk.Frame(f); opt.pack(fill=tk.X)
        ttk.Checkbutton(opt, text="엑셀 없이 단순 매크로", variable=self.no_excel_var,
                         command=self._toggle_excel_mode).pack(side=tk.LEFT, padx=(0,12))
        # 반복 횟수 (엑셀 미사용 시)
        self.repeat_frame = ttk.Frame(opt)
        ttk.Label(self.repeat_frame, text="반복 횟수:", style="Status.TLabel").pack(side=tk.LEFT, padx=(0,4))
        self.repeat_var = tk.StringVar(value="1")
        ttk.Entry(self.repeat_frame, textvariable=self.repeat_var, width=6, font=self.FONT).pack(side=tk.LEFT)
        # 기본 숨김
        # 엑셀 선택 행
        self.excel_frame = ttk.Frame(f)
        self.excel_frame.pack(fill=tk.X, pady=(4,0))
        ttk.Button(self.excel_frame, text="엑셀 파일 선택", command=self._select_excel).pack(side=tk.LEFT, padx=(0,8))
        self.excel_path_var = tk.StringVar(value="선택된 파일 없음")
        ttk.Label(self.excel_frame, textvariable=self.excel_path_var, style="Status.TLabel", foreground="blue").pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.excel_info_var = tk.StringVar(value="")
        self.excel_info_label = ttk.Label(f, textvariable=self.excel_info_var, style="Status.TLabel", foreground="gray")
        self.excel_info_label.pack(anchor=tk.W, pady=(4,0))

    def _toggle_excel_mode(self):
        if self.no_excel_var.get():
            self.excel_frame.pack_forget()
            self.excel_info_label.pack_forget()
            self.repeat_frame.pack(side=tk.LEFT, padx=(0,4))
            self.log("모드: 엑셀 없이 단순 매크로 (반복 횟수 지정)")
        else:
            self.repeat_frame.pack_forget()
            self.excel_frame.pack(fill=tk.X, pady=(4,0))
            self.excel_info_label.pack(anchor=tk.W, pady=(4,0))
            self.log("모드: 엑셀 데이터 연동")

    # ── ④ 실행 ──
    def _build_execution(self, p):
        f = ttk.LabelFrame(p, text=" ④ 실행 ", padding=8)
        f.pack(fill=tk.X, pady=(0,6))
        r1 = ttk.Frame(f); r1.pack(fill=tk.X)
        ttk.Label(r1, text="시작 행 번호:").pack(side=tk.LEFT, padx=(0,4))
        self.start_row_var = tk.StringVar(value="1")
        ttk.Entry(r1, textvariable=self.start_row_var, width=8, font=self.FONT).pack(side=tk.LEFT, padx=(0,4))
        ttk.Button(r1, text="▶▶ 다음 행", command=self._next_row).pack(side=tk.LEFT, padx=(0,12))
        self.auto_continue_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(r1, text="자동 연속 실행", variable=self.auto_continue_var).pack(side=tk.LEFT)
        br = ttk.Frame(f); br.pack(fill=tk.X, pady=(6,0))
        self.btn_run = ttk.Button(br, text="▶ 실행 (Run)", command=self._start_execution, style="Run.TButton")
        self.btn_run.pack(side=tk.LEFT, padx=(0,4))
        self.btn_pause = ttk.Button(br, text="⏸ 일시 정지", command=self._toggle_pause, state=tk.DISABLED)
        self.btn_pause.pack(side=tk.LEFT, padx=(0,4))
        self.btn_stop = ttk.Button(br, text="⏹ 중단", command=self._stop_execution, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT, padx=(0,8))
        ttk.Separator(br, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=4)
        ttk.Label(br, text="액션 딜레이:", style="Status.TLabel").pack(side=tk.LEFT, padx=(4,2))
        ttk.Entry(br, textvariable=self.delay_var, width=5, font=self.FONT).pack(side=tk.LEFT, padx=(0,2))
        ttk.Label(br, text="초", style="Status.TLabel").pack(side=tk.LEFT)
        self.exec_status_var = tk.StringVar(value="")
        ttk.Label(f, textvariable=self.exec_status_var, style="Status.TLabel", foreground="green").pack(anchor=tk.W, pady=(2,0))
        # 메모 (여백 축소)
        ttk.Separator(f, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(2,1))
        mr = ttk.Frame(f); mr.pack(fill=tk.X)
        ttk.Label(mr, text="📝 메모:", style="Status.TLabel").pack(side=tk.LEFT)
        ttk.Button(mr, text="메모 저장", command=self._save_memo_to_file).pack(side=tk.RIGHT)
        self.memo_text = tk.Text(f, height=3, font=self.FONT_SMALL, wrap=tk.WORD, relief=tk.GROOVE, bd=1)
        self.memo_text.pack(fill=tk.X, pady=(2,0))

    # ── ⑤ 로그 ──
    def _build_log(self, p):
        f = ttk.LabelFrame(p, text=" ⑤ 실시간 로그 ", padding=8)
        f.pack(fill=tk.BOTH, expand=True)
        self.log_text = ScrolledText(f, height=12, font=self.FONT_LOG, state=tk.DISABLED,
                                      wrap=tk.WORD, bg="#1e1e1e", fg="#d4d4d4", relief=tk.FLAT)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        for tag, color in [("INFO","#d4d4d4"),("SUCCESS","#6adb6a"),("WARN","#e6db74"),("ERROR","#f44747")]:
            self.log_text.tag_configure(tag, foreground=color)
        self.log_text.tag_configure("HEADER", foreground="#569cd6", font=(self.FONT_FAMILY, 9, "bold"))
        ttk.Button(f, text="로그 지우기", command=self._clear_log).pack(anchor=tk.E, pady=(4,0))

    # ═══════ 유틸 ═══════
    def log(self, msg, level="INFO"):
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}\n"
        def _a():
            self.log_text.configure(state=tk.NORMAL)
            self.log_text.insert(tk.END, line, level)
            self.log_text.see(tk.END)
            self.log_text.configure(state=tk.DISABLED)
        self.root.after(0, _a)

    def _clear_log(self):
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _next_row(self):
        try:
            v = int(self.start_row_var.get())
            self.start_row_var.set(str(v + 1))
            self.log(f"시작 행 → {v+1}")
        except ValueError:
            self.start_row_var.set("1")

    def _load_memo(self):
        try:
            if os.path.exists(MEMO_FILE):
                with open(MEMO_FILE, "r", encoding="utf-8") as f:
                    self.memo_text.insert("1.0", f.read())
        except Exception:
            pass

    def _save_memo_to_file(self):
        try:
            with open(MEMO_FILE, "w", encoding="utf-8") as f:
                f.write(self.memo_text.get("1.0", tk.END).rstrip())
            self.log("메모 저장 완료", "SUCCESS")
        except Exception as e:
            self.log(f"메모 저장 실패: {e}", "ERROR")

    # ═══════ 캘리브레이션 ═══════
    def _start_calibration(self):
        if self.is_recording or self.is_running:
            messagebox.showwarning("경고", "기록/실행 중에는 불가"); return
        self.calib_points.clear()
        self.is_calibrating = True
        self.calib_status_var.set("⏳ (0/4)")
        self.calib_detail_var.set("좌상단 → 우상단 → 우하단 → 좌하단 순서로 클릭")
        self.btn_calib.configure(state=tk.DISABLED)
        self.btn_calib_drag.configure(state=tk.DISABLED)
        self.log("캘리브레이션: 4점 클릭 (좌상→우상→우하→좌하)", "HEADER")
        self.root.after(500, self._calib_listen)

    def _calib_listen(self):
        labels = ["좌상단","우상단","우하단","좌하단"]
        def on_click(x, y, button, pressed):
            if not pressed or button != pynput_mouse.Button.left: return
            self.calib_points.append((int(x), int(y)))
            n = len(self.calib_points)
            self.log(f"  기준점 {n}/4 ({labels[n-1]}): ({x},{y})", "SUCCESS")
            self.root.after(0, lambda: self.calib_status_var.set(f"⏳ ({n}/4)"))
            if n >= 4:
                self._finish_calib(); return False
        self.calib_click_listener = pynput_mouse.Listener(on_click=on_click)
        self.calib_click_listener.start()

    # ── 드래그 방식 캘리브레이션 ──
    def _start_calibration_drag(self):
        if self.is_recording or self.is_running:
            messagebox.showwarning("경고", "기록/실행 중에는 불가"); return
        self.calib_points.clear()
        self.is_calibrating = True
        self.calib_status_var.set("⏳ 드래그 대기...")
        self.calib_detail_var.set("좌상단에서 우하단으로 드래그해 주세요")
        self.btn_calib.configure(state=tk.DISABLED)
        self.btn_calib_drag.configure(state=tk.DISABLED)
        self.log("캘리브레이션(드래그): 좌상단→우하단으로 드래그", "HEADER")
        self.root.after(500, self._calib_drag_listen)

    def _calib_drag_listen(self):
        drag_start = [None]

        def on_click(x, y, button, pressed):
            if button != pynput_mouse.Button.left:
                return
            if pressed:
                drag_start[0] = (int(x), int(y))
                self.log(f"  드래그 시작: ({x},{y})")
                self.root.after(0, lambda: self.calib_status_var.set("⏳ 드래그 중..."))
            else:
                if drag_start[0] is None:
                    return
                sx, sy = drag_start[0]
                ex, ey = int(x), int(y)
                # 좌상단, 우하단 정규화
                left = min(sx, ex)
                top = min(sy, ey)
                right = max(sx, ex)
                bottom = max(sy, ey)
                if abs(right - left) < 10 or abs(bottom - top) < 10:
                    self.log("  ⚠ 드래그 영역이 너무 작습니다. 다시 드래그해 주세요.", "WARN")
                    drag_start[0] = None
                    return
                # 4개 꼭짓점: 좌상, 우상, 우하, 좌하
                self.calib_points = [
                    (left, top),
                    (right, top),
                    (right, bottom),
                    (left, bottom)
                ]
                self.log(f"  좌상단: ({left},{top})", "SUCCESS")
                self.log(f"  우상단: ({right},{top})", "SUCCESS")
                self.log(f"  우하단: ({right},{bottom})", "SUCCESS")
                self.log(f"  좌하단: ({left},{bottom})", "SUCCESS")
                self._finish_calib()
                return False

        self.calib_click_listener = pynput_mouse.Listener(on_click=on_click)
        self.calib_click_listener.start()

    def _finish_calib(self):
        cx = sum(p[0] for p in self.calib_points) / 4.0
        cy = sum(p[1] for p in self.calib_points) / 4.0
        self.reference_center = (cx, cy)
        self.is_calibrating = False
        self.root.after(0, lambda: (self.calib_status_var.set("✅ 설정됨"),
                                     self.calib_detail_var.set(f"중심점: ({cx:.0f},{cy:.0f})"),
                                     self.btn_calib.configure(state=tk.NORMAL),
                                     self.btn_calib_drag.configure(state=tk.NORMAL)))
        self.log(f"캘리브레이션 완료! 중심점: ({cx:.0f},{cy:.0f})", "SUCCESS")

    # ═══════ 매크로 기록 ═══════
    def _start_recording(self):
        if self.reference_center is None:
            messagebox.showwarning("경고", "먼저 기준점 설정"); return
        if self.is_running:
            messagebox.showwarning("경고", "실행 중 불가"); return
        self.recorded_actions.clear()
        self.is_recording = True
        self.rec_status_var.set("🔴 기록 중...")
        self.btn_rec_start.configure(state=tk.DISABLED)
        self.btn_rec_stop.configure(state=tk.NORMAL)
        mode = "직접 입력" if self.direct_key_var.get() else "엑셀 매핑"
        self.log(f"매크로 기록 시작 [{mode} 모드]", "HEADER")
        self.root.after(500, self._start_listeners)

    def _start_listeners(self):
        ref_cx, ref_cy = self.reference_center
        ctrl_held = [False]
        alt_held = [False]
        shift_held = [False]

        # ── 마우스 (클릭 + 드래그 + 더블클릭 감지) ──
        press_info = [None]  # (x, y, button)
        DRAG_THRESHOLD = 5
        DOUBLECLICK_THRESHOLD = 0.4  # 더블클릭 인식 감도 (초)
        DOUBLECLICK_DIST = 10  # 더블클릭 허용 위치 차이 (px)
        last_click_info = [None]  # (x, y, button, time, action_index)

        def on_mouse(x, y, button, pressed):
            if not self.is_recording: return False
            if button not in (pynput_mouse.Button.left, pynput_mouse.Button.right): return
            btn_name = "left" if button == pynput_mouse.Button.left else "right"

            if pressed:
                press_info[0] = (int(x), int(y), button)
            else:
                if press_info[0] is None: return
                sx, sy, pbtn = press_info[0]
                press_info[0] = None
                if pbtn != button: return
                ex, ey = int(x), int(y)
                dist = abs(ex - sx) + abs(ey - sy)
                if dist > DRAG_THRESHOLD:
                    # 드래그
                    sdx = sx - ref_cx; sdy = sy - ref_cy
                    edx = ex - ref_cx; edy = ey - ref_cy
                    self.recorded_actions.append({"type": "drag", "start_dx": sdx, "start_dy": sdy,
                                                  "end_dx": edx, "end_dy": edy, "button": btn_name})
                    self.log(f"  [기록] {btn_name}드래그 ({sx},{sy})→({ex},{ey})")
                    last_click_info[0] = None  # 드래그 후 더블클릭 리셋
                else:
                    # 클릭 — 더블클릭 판정
                    dx = sx - ref_cx; dy = sy - ref_cy
                    now = time.time()

                    if (last_click_info[0] is not None
                            and last_click_info[0][2] == btn_name
                            and (now - last_click_info[0][3]) <= DOUBLECLICK_THRESHOLD
                            and abs(sx - last_click_info[0][0]) <= DOUBLECLICK_DIST
                            and abs(sy - last_click_info[0][1]) <= DOUBLECLICK_DIST):
                        # 더블클릭: 직전 클릭 액션을 더블클릭으로 교체
                        prev_idx = last_click_info[0][4]
                        self.recorded_actions[prev_idx] = {"type": "doubleclick", "dx": dx, "dy": dy, "button": btn_name}
                        self.log(f"  [기록] {'좌' if btn_name=='left' else '우'}더블클릭 dx={dx:.0f} dy={dy:.0f} (이전 클릭→더블클릭 변환)")
                        last_click_info[0] = None  # 리셋
                    else:
                        # 일반 클릭
                        action_idx = len(self.recorded_actions)
                        self.recorded_actions.append({"type": "click", "dx": dx, "dy": dy, "button": btn_name})
                        self.log(f"  [기록] {'좌' if btn_name=='left' else '우'}클릭 dx={dx:.0f} dy={dy:.0f}")
                        last_click_info[0] = (sx, sy, btn_name, now, action_idx)
                self._upd_cnt()

        self.mouse_listener = pynput_mouse.Listener(on_click=on_mouse)
        self.mouse_listener.start()

        # ── 키보드 ──
        def on_key_press(key):
            if not self.is_recording: return False

            # Modifier tracking
            if key in (pynput_keyboard.Key.ctrl_l, pynput_keyboard.Key.ctrl_r):
                ctrl_held[0] = True; return
            if key in (pynput_keyboard.Key.alt_l, pynput_keyboard.Key.alt_r, pynput_keyboard.Key.alt_gr):
                alt_held[0] = True; return
            if key in (pynput_keyboard.Key.shift, pynput_keyboard.Key.shift_r):
                shift_held[0] = True; return

            # F-keys (both modes)
            if key == pynput_keyboard.Key.f1:
                self.recorded_actions.append({"type": "wait", "duration": 0.5})
                self.log("  [기록] 대기 0.5초"); self._upd_cnt(); return
            if key == pynput_keyboard.Key.f2:
                self.recorded_actions.append({"type": "wait", "duration": 1.0})
                self.log("  [기록] 대기 1.0초"); self._upd_cnt(); return
            if key == pynput_keyboard.Key.f3:
                # F3: 모드 전환 토글 (직접입력 ↔ 엑셀매핑)
                cur = self.direct_key_var.get()
                self.direct_key_var.set(not cur)
                new_mode = "직접 입력" if not cur else "엑셀 매핑"
                self.log(f"  [모드 전환] → {new_mode} 모드 (F3)", "HEADER")
                self.root.after(0, lambda: self.rec_status_var.set(f"🔴 기록 중 [{new_mode}]"))
                return

            # Enter (both modes)
            if key == pynput_keyboard.Key.enter:
                self.recorded_actions.append({"type": "key", "key_name": "enter"})
                self.log("  [기록] Enter"); self._upd_cnt(); return

            # Tab / Alt+Tab (both modes)
            if key == pynput_keyboard.Key.tab:
                if alt_held[0]:
                    self.recorded_actions.append({"type": "hotkey", "keys": ["alt", "tab"]})
                    self.log("  [기록] Alt+Tab")
                else:
                    self.recorded_actions.append({"type": "key", "key_name": "tab"})
                    self.log("  [기록] Tab")
                self._upd_cnt(); return

            # Arrow keys (both modes)
            arrow_map = {pynput_keyboard.Key.up: "up", pynput_keyboard.Key.down: "down",
                         pynput_keyboard.Key.left: "left", pynput_keyboard.Key.right: "right"}
            if key in arrow_map:
                d = arrow_map[key]
                self.recorded_actions.append({"type": "key", "key_name": d})
                self.log(f"  [기록] 방향키 {d}"); self._upd_cnt(); return


            # Other special keys (both modes)
            sp = {pynput_keyboard.Key.esc: "escape", pynput_keyboard.Key.delete: "delete",
                  pynput_keyboard.Key.backspace: "backspace", pynput_keyboard.Key.home: "home",
                  pynput_keyboard.Key.end: "end", pynput_keyboard.Key.page_up: "pageup",
                  pynput_keyboard.Key.page_down: "pagedown", pynput_keyboard.Key.space: "space"}
            if key in sp:
                kn = sp[key]
                self.recorded_actions.append({"type": "key", "key_name": kn})
                self.log(f"  [기록] {kn}"); self._upd_cnt(); return

            # Character keys
            try:
                char = key.char
                if char is None: return

                # Ctrl+key (both modes)
                if ctrl_held[0]:
                    real = None; c = ord(char)
                    if 1 <= c <= 26: real = chr(c + 96)
                    else: real = char.lower()
                    if real:
                        self.recorded_actions.append({"type": "hotkey", "keys": ["ctrl", real]})
                        self.log(f"  [기록] Ctrl+{real.upper()}")
                    self._upd_cnt(); return

                # Alt+key (both modes)
                if alt_held[0]:
                    self.recorded_actions.append({"type": "hotkey", "keys": ["alt", char.lower()]})
                    self.log(f"  [기록] Alt+{char}"); self._upd_cnt(); return

                # ── 모드 분기 (F3으로 실시간 전환 가능) ──
                if self.direct_key_var.get():
                    # 직접 입력 모드: 글자 그대로 기록 (대소문자 구분)
                    is_upper = shift_held[0] and char.isalpha()
                    actual_char = char.upper() if is_upper else char
                    self.recorded_actions.append({"type": "direct_key", "char": actual_char})
                    if is_upper:
                        self.log(f"  [기록] 직접입력 '{actual_char}' (Shift+{char.lower()})")
                    else:
                        self.log(f"  [기록] 직접입력 '{actual_char}'")
                else:
                    # 엑셀 매핑 모드: Shift+알파벳 = 대문자(typewrite), 알파벳 = 소문자(paste)
                    is_upper = shift_held[0] and char.isalpha()
                    if is_upper:
                        # Shift+알파벳 → 대문자 → 타이핑 모드
                        actual_char = char.upper() if not char.isupper() else char
                        ci = ord(actual_char) - ord('A')
                        self.recorded_actions.append({"type": "typewrite", "col_index": ci})
                        self.log(f"  [기록] Shift+{char.lower()} → 타이핑 (열 {actual_char})")
                    elif char.isupper():
                        # 이미 대문자로 들어온 경우 (일부 키보드/OS)
                        ci = ord(char) - ord('A')
                        self.recorded_actions.append({"type": "typewrite", "col_index": ci})
                        self.log(f"  [기록] 타이핑 (열 {char})")
                    elif char.islower():
                        ci = ord(char) - ord('a')
                        self.recorded_actions.append({"type": "paste", "col_index": ci})
                        self.log(f"  [기록] 붙여넣기 (열 {char.upper()})")
                self._upd_cnt()
            except AttributeError:
                pass

        def on_key_release(key):
            if key in (pynput_keyboard.Key.ctrl_l, pynput_keyboard.Key.ctrl_r): ctrl_held[0] = False
            if key in (pynput_keyboard.Key.alt_l, pynput_keyboard.Key.alt_r, pynput_keyboard.Key.alt_gr): alt_held[0] = False
            if key in (pynput_keyboard.Key.shift, pynput_keyboard.Key.shift_r): shift_held[0] = False

        self.keyboard_listener = pynput_keyboard.Listener(
            on_press=on_key_press, on_release=on_key_release, suppress=True)
        self.keyboard_listener.start()

    def _stop_recording(self):
        self.is_recording = False
        if self.mouse_listener: self.mouse_listener.stop(); self.mouse_listener = None
        if self.keyboard_listener: self.keyboard_listener.stop(); self.keyboard_listener = None
        self.rec_status_var.set("대기 중")
        self.btn_rec_start.configure(state=tk.NORMAL)
        self.btn_rec_stop.configure(state=tk.DISABLED)
        self.log(f"기록 완료! {len(self.recorded_actions)}개 액션", "SUCCESS")

    def _upd_cnt(self):
        n = len(self.recorded_actions)
        self.root.after(0, lambda: self.rec_count_var.set(f"기록된 액션: {n}개"))

    # ═══════ 저장/불러오기 ═══════
    def _save_macro(self):
        if not self.recorded_actions:
            messagebox.showinfo("안내", "저장할 매크로 없음"); return
        path = filedialog.asksaveasfilename(title="매크로 저장", defaultextension=".json",
                                             filetypes=[("JSON","*.json")], initialfile="macro.json")
        if not path: return
        try:
            d = {"reference_center": list(self.reference_center) if self.reference_center else None,
                 "calib_points": [list(p) for p in self.calib_points], "actions": self.recorded_actions}
            with open(path, "w", encoding="utf-8") as f:
                json.dump(d, f, ensure_ascii=False, indent=2)
            self.log(f"매크로 저장: {path}", "SUCCESS")
        except Exception as e:
            self.log(f"저장 실패: {e}", "ERROR")

    def _load_macro(self):
        path = filedialog.askopenfilename(title="매크로 불러오기", filetypes=[("JSON","*.json")])
        if not path: return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self.recorded_actions = data.get("actions", [])
            sc = data.get("reference_center")
            if sc:
                self.reference_center = tuple(sc)
                self.calib_status_var.set("✅ 설정됨 (불러옴)")
                self.calib_detail_var.set(f"중심점: ({sc[0]:.0f},{sc[1]:.0f}) [복원]")
            sp = data.get("calib_points")
            if sp: self.calib_points = [tuple(p) for p in sp]
            n = len(self.recorded_actions)
            self.rec_count_var.set(f"기록된 액션: {n}개")
            self.log(f"불러오기 완료: {n}개 ({os.path.basename(path)})", "SUCCESS")
        except Exception as e:
            self.log(f"불러오기 실패: {e}", "ERROR")

    # ═══════ 엑셀 ═══════
    def _select_excel(self):
        path = filedialog.askopenfilename(title="엑셀 선택",
                                           filetypes=[("Excel","*.xlsx *.xls *.csv"),("All","*.*")])
        if not path: return
        try:
            ext = os.path.splitext(path)[1].lower()
            self.df = pd.read_csv(path, dtype=str) if ext == ".csv" else pd.read_excel(path, dtype=str, engine="openpyxl")
            self.excel_path = path
            fn = os.path.basename(path)
            self.excel_path_var.set(fn)
            cols = list(self.df.columns)
            cl = [f"{chr(65+i)}:{c}" for i, c in enumerate(cols)]
            self.excel_info_var.set(f"{len(self.df)}행 × {len(cols)}열 | {', '.join(cl)}")
            self.log(f"엑셀 로드: {fn} ({len(self.df)}행×{len(cols)}열)", "SUCCESS")
        except Exception as e:
            self.log(f"엑셀 로드 실패: {e}", "ERROR")
            self.excel_path_var.set("실패"); self.excel_info_var.set("")

    # ═══════ 실행 ═══════
    def _start_execution(self):
        if self.is_running: return
        if not self.reference_center:
            messagebox.showwarning("경고", "기준점 미설정"); return
        if not self.recorded_actions:
            messagebox.showwarning("경고", "매크로 없음"); return

        no_excel = self.no_excel_var.get()
        if not no_excel and (self.df is None or self.df.empty):
            messagebox.showwarning("경고", "엑셀 미로드 (또는 '엑셀 없이 단순 매크로' 옵션 선택)"); return

        if no_excel:
            try:
                repeat = int(self.repeat_var.get())
                if repeat < 1: raise ValueError
            except ValueError:
                messagebox.showwarning("경고", "반복 횟수를 올바르게 입력하세요 (1 이상)"); return
        else:
            try:
                sr = int(self.start_row_var.get())
                if sr < 1: raise ValueError
            except ValueError:
                messagebox.showwarning("경고", "시작 행 번호 오류"); return

        self.is_running = True; self.is_paused = False
        self.stop_event.clear(); self.pause_event.set()
        self._set_exec_ui(True)
        self.log(f"{'='*40}", "HEADER")

        if no_excel:
            repeat = int(self.repeat_var.get())
            self.log(f"실행 시작 (단순 매크로, {repeat}회 반복)", "HEADER")
            self.execution_thread = threading.Thread(target=self._exec_loop_simple, args=(repeat,), daemon=True)
        else:
            sr = int(self.start_row_var.get())
            self.log(f"실행 시작 (엑셀 행 {sr}부터)", "HEADER")
            self.execution_thread = threading.Thread(target=self._exec_loop_excel, args=(sr,), daemon=True)
        self.execution_thread.start()

    def _get_delay(self):
        """사용자 설정 딜레이 값 반환."""
        try:
            d = float(self.delay_var.get())
            return max(d, 0.0)
        except ValueError:
            return 0.2

    def _run_action(self, act, row_label, row_data=None):
        """단일 액션 실행. row_data가 None이면 엑셀 없는 모드."""
        at = act["type"]
        ref_cx, ref_cy = self.reference_center
        delay = self._get_delay()

        if at == "click":
            tx = int(ref_cx + act["dx"]); ty = int(ref_cy + act["dy"])
            btn = act.get("button", "left")
            if btn == "right":
                pyautogui.rightClick(tx, ty); self.log(f"  {row_label}: 우클릭 ({tx},{ty})")
            else:
                pyautogui.click(tx, ty); self.log(f"  {row_label}: 좌클릭 ({tx},{ty})")
            time.sleep(delay)

        elif at == "doubleclick":
            tx = int(ref_cx + act["dx"]); ty = int(ref_cy + act["dy"])
            btn = act.get("button", "left")
            # 더블클릭: 두 번 클릭, 간격 0.1초
            pyautogui.click(tx, ty, button=btn)
            time.sleep(0.1)
            pyautogui.click(tx, ty, button=btn)
            self.log(f"  {row_label}: {'좌' if btn=='left' else '우'}더블클릭 ({tx},{ty})")
            time.sleep(delay)

        elif at == "drag":
            sx = int(ref_cx + act["start_dx"]); sy = int(ref_cy + act["start_dy"])
            ex = int(ref_cx + act["end_dx"]); ey = int(ref_cy + act["end_dy"])
            btn = act.get("button", "left")
            pyautogui.moveTo(sx, sy)
            time.sleep(0.05)
            pyautogui.mouseDown(button=btn)
            time.sleep(0.05)
            pyautogui.moveTo(ex, ey, duration=0.3)
            time.sleep(0.05)
            pyautogui.mouseUp(button=btn)
            self.log(f"  {row_label}: 드래그 ({sx},{sy})→({ex},{ey})")
            time.sleep(delay)

        elif at == "paste":
            if row_data is None:
                self.log(f"  {row_label}: ⚠ 엑셀 없음 – 붙여넣기 건너뜀", "WARN"); return
            ci = act["col_index"]
            if ci >= len(row_data):
                self.log(f"  {row_label}: ⚠ 열{ci} 범위초과", "WARN"); return
            v = str(row_data.iloc[ci]) if pd.notna(row_data.iloc[ci]) else ""
            pyperclip.copy(v); time.sleep(0.05)
            pyautogui.hotkey("ctrl", "v")
            self.log(f"  {row_label}: 붙여넣기 (열{chr(65+ci)}) \"{v}\"")
            time.sleep(delay)

        elif at == "typewrite":
            if row_data is None:
                self.log(f"  {row_label}: ⚠ 엑셀 없음 – 타이핑 건너뜀", "WARN"); return
            ci = act["col_index"]
            if ci >= len(row_data):
                self.log(f"  {row_label}: ⚠ 열{ci} 범위초과", "WARN"); return
            v = str(row_data.iloc[ci]) if pd.notna(row_data.iloc[ci]) else ""
            # 직접 키입력 가능한 문자 집합 (클립보드 경쟁조건 방지)
            DIRECT_TYPEABLE = set('0123456789`-=[]\\;\',./~!@#$%^&*()_+{}|:"<>?')
            for ch in v:
                if ch.isalpha():
                    if ch.isupper():
                        # 대문자: Shift+소문자키 조합으로 입력
                        pyautogui.hotkey("shift", ch.lower())
                    else:
                        # 소문자: 그냥 키 입력
                        pyautogui.press(ch)
                elif ch == ' ':
                    pyautogui.press('space')
                elif ch in DIRECT_TYPEABLE:
                    # 숫자·특수문자: 직접 키 입력 (클립보드 경쟁조건 방지)
                    pyautogui.press(ch)
                else:
                    # 그 외 (한글 등): 클립보드 붙여넣기
                    pyperclip.copy(ch); time.sleep(0.08)
                    pyautogui.hotkey("ctrl", "v")
                time.sleep(0.08)  # 글자 간 안정적 대기
            self.log(f"  {row_label}: 타이핑 (열{chr(65+ci)}) \"{v}\" [한글자씩 키입력]")
            time.sleep(delay)

        elif at == "direct_key":
            ch = act["char"]
            pyperclip.copy(ch); time.sleep(0.03)
            pyautogui.hotkey("ctrl", "v")
            self.log(f"  {row_label}: 직접입력 '{ch}'")
            time.sleep(delay)

        elif at == "wait":
            dur = act.get("duration", 0.5)
            self.log(f"  {row_label}: 대기 {dur}초"); time.sleep(dur)

        elif at == "key":
            kn = act["key_name"]
            pyautogui.press(kn)
            self.log(f"  {row_label}: 키 [{kn}]"); time.sleep(delay)

        elif at == "hotkey":
            ks = act["keys"]
            pyautogui.hotkey(*ks)
            self.log(f"  {row_label}: 단축키 {'+'.join(ks)}"); time.sleep(delay)

        elif at == "enter":
            pyautogui.press("enter"); self.log(f"  {row_label}: Enter"); time.sleep(delay)
        elif at == "tab":
            pyautogui.press("tab"); self.log(f"  {row_label}: Tab"); time.sleep(delay)


    def _exec_loop_simple(self, repeat_count):
        """엑셀 없이 단순 반복 실행."""
        try:
            for i in range(repeat_count):
                if self.stop_event.is_set():
                    self.log(f"중단됨 ({i+1}회차)", "WARN"); break
                self.pause_event.wait()
                label = f"{i+1}회"
                self.log(f"── {i+1}/{repeat_count}회 ──", "HEADER")
                self.root.after(0, lambda a=i+1, b=repeat_count: self.exec_status_var.set(f"{a}/{b}회"))

                for ai, act in enumerate(self.recorded_actions):
                    if self.stop_event.is_set(): break
                    self.pause_event.wait()
                    try:
                        self._run_action(act, label, row_data=None)
                    except pyautogui.FailSafeException:
                        self.log("🚨 긴급 중단!", "ERROR"); self.stop_event.set(); break
                    except Exception as e:
                        self.log(f"  {label} 액션{ai+1} 오류: {e}", "ERROR")

                if not self.stop_event.is_set():
                    self.log(f"  {i+1}회 ✅", "SUCCESS")
                    if not self.auto_continue_var.get() and i < repeat_count - 1:
                        self.log("  ⏸ 일시정지", "WARN")
                        self.is_paused = True; self.pause_event.clear()
                        self.root.after(0, lambda: self.btn_pause.configure(text="▶ 계속"))
                        self.pause_event.wait()
                    time.sleep(0.2)

            if not self.stop_event.is_set():
                self.log("🎉 모든 반복 완료!", "SUCCESS")
        except Exception as e:
            self.log(f"예외: {e}", "ERROR"); self.log(traceback.format_exc(), "ERROR")
        finally:
            self.is_running = False
            self.root.after(0, lambda: self._set_exec_ui(False))

    def _exec_loop_excel(self, start_row):
        """엑셀 데이터 연동 실행."""
        total = len(self.df)
        auto = self.auto_continue_var.get()
        si = start_row - 1
        if si >= total:
            self.log(f"시작행({start_row}) 범위({total})초과", "ERROR")
            self.root.after(0, lambda: self._set_exec_ui(False)); self.is_running = False; return
        try:
            for ri in range(si, total):
                if self.stop_event.is_set():
                    self.log(f"중단됨 (행 {ri+1})", "WARN"); break
                self.pause_event.wait()
                rn = ri + 1
                self.log(f"── {rn}행 ({rn}/{total}) ──", "HEADER")
                self.root.after(0, lambda r=rn, t=total: self.exec_status_var.set(f"{r}/{t}행"))
                rd = self.df.iloc[ri]

                for ai, act in enumerate(self.recorded_actions):
                    if self.stop_event.is_set(): break
                    self.pause_event.wait()
                    try:
                        self._run_action(act, f"{rn}행", row_data=rd)
                    except pyautogui.FailSafeException:
                        self.log("🚨 긴급 중단!", "ERROR"); self.stop_event.set(); break
                    except Exception as e:
                        self.log(f"  {rn}행 액션{ai+1} 오류: {e}", "ERROR")

                if not self.stop_event.is_set():
                    self.log(f"  {rn}행 ✅", "SUCCESS")
                    if not auto and ri < total - 1:
                        self.log("  ⏸ 일시정지", "WARN")
                        self.is_paused = True; self.pause_event.clear()
                        self.root.after(0, lambda: self.btn_pause.configure(text="▶ 계속"))
                        self.pause_event.wait()
                    time.sleep(0.2)

            if not self.stop_event.is_set():
                self.log("🎉 모든 행 완료!", "SUCCESS")
        except Exception as e:
            self.log(f"예외: {e}", "ERROR"); self.log(traceback.format_exc(), "ERROR")
        finally:
            self.is_running = False
            self.root.after(0, lambda: self._set_exec_ui(False))

    def _toggle_pause(self):
        if self.is_paused:
            self.is_paused = False; self.pause_event.set()
            self.btn_pause.configure(text="⏸ 일시 정지"); self.log("▶ 재개", "SUCCESS")
        else:
            self.is_paused = True; self.pause_event.clear()
            self.btn_pause.configure(text="▶ 계속"); self.log("⏸ 일시정지", "WARN")

    def _stop_execution(self):
        self.stop_event.set(); self.pause_event.set(); self.log("⏹ 중단 요청", "WARN")

    def _set_exec_ui(self, running):
        if running:
            self.btn_run.configure(state=tk.DISABLED)
            self.btn_pause.configure(state=tk.NORMAL)
            self.btn_stop.configure(state=tk.NORMAL)
            self.exec_status_var.set("실행 중...")
        else:
            self.is_running = False
            self.btn_run.configure(state=tk.NORMAL)
            self.btn_pause.configure(state=tk.DISABLED, text="⏸ 일시 정지")
            self.btn_stop.configure(state=tk.DISABLED)
            self.exec_status_var.set("")


if __name__ == "__main__":
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    try:
        root.option_add("*Font", "맑은고딕 10")
    except Exception:
        pass
    MacroToolApp(root)
    root.mainloop()
