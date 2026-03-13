"""
DWG 工程圖面解析工具 - 程式入口
讀取營造產業 AutoCAD DWG 檔，解析電氣、弱電、給排水、消防系統，產出 Excel 報表。
"""

import sys
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import time
from pathlib import Path

# 將專案根目錄加入 sys.path，確保子模組可被引用
PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT))


class DwgParserApp:
    """主應用程式類別，負責建立 UI 並協調各模組運作。"""

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("DWG 工程圖面解析工具")
        self.root.geometry("780x620")
        self.root.minsize(680, 520)

        # ── 狀態變數 ──
        self.source_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.thread_count = tk.IntVar(value=4)
        self.progress_var = tk.DoubleVar(value=0.0)
        self.current_file_var = tk.StringVar(value="尚未開始")
        self.elapsed_var = tk.StringVar(value="00:00:00")

        self._running = False
        self._stop_event = threading.Event()
        self._start_time: float | None = None

        self._build_ui()

    # ================================================================
    # UI 建構
    # ================================================================
    def _build_ui(self):
        """建構完整的使用者介面。"""
        pad = {"padx": 8, "pady": 4}

        # ── 路徑區 ──
        frame_path = ttk.LabelFrame(self.root, text="路徑設定")
        frame_path.pack(fill=tk.X, **pad)

        ttk.Label(frame_path, text="來源路徑:").grid(row=0, column=0, sticky=tk.W, **pad)
        ttk.Entry(frame_path, textvariable=self.source_path, width=60).grid(row=0, column=1, sticky=tk.EW, **pad)
        ttk.Button(frame_path, text="瀏覽", command=self._browse_source).grid(row=0, column=2, **pad)

        ttk.Label(frame_path, text="輸出路徑:").grid(row=1, column=0, sticky=tk.W, **pad)
        ttk.Entry(frame_path, textvariable=self.output_path, width=60).grid(row=1, column=1, sticky=tk.EW, **pad)
        ttk.Button(frame_path, text="瀏覽", command=self._browse_output).grid(row=1, column=2, **pad)

        frame_path.columnconfigure(1, weight=1)

        # ── 執行緒設定 ──
        frame_thread = ttk.LabelFrame(self.root, text="執行緒設定")
        frame_thread.pack(fill=tk.X, **pad)

        ttk.Label(frame_thread, text="執行緒數:").pack(side=tk.LEFT, **pad)
        max_threads = max(os.cpu_count() or 4, 1)
        thread_scale = ttk.Scale(
            frame_thread, from_=1, to=max_threads,
            variable=self.thread_count, orient=tk.HORIZONTAL,
            command=lambda v: self.thread_count.set(int(float(v))),
        )
        thread_scale.pack(side=tk.LEFT, fill=tk.X, expand=True, **pad)
        self._thread_label = ttk.Label(frame_thread, text=f"{self.thread_count.get()} threads")
        self._thread_label.pack(side=tk.LEFT, **pad)
        self.thread_count.trace_add("write", self._on_thread_count_changed)

        # ── 進度區 ──
        frame_progress = ttk.LabelFrame(self.root, text="解析進度")
        frame_progress.pack(fill=tk.X, **pad)

        self._progress_bar = ttk.Progressbar(
            frame_progress, variable=self.progress_var, maximum=100,
        )
        self._progress_bar.pack(fill=tk.X, **pad)

        info_frame = ttk.Frame(frame_progress)
        info_frame.pack(fill=tk.X, **pad)
        ttk.Label(info_frame, text="目前處理:").pack(side=tk.LEFT)
        ttk.Label(info_frame, textvariable=self.current_file_var).pack(side=tk.LEFT, padx=(4, 20))
        ttk.Label(info_frame, text="已用時間:").pack(side=tk.LEFT)
        ttk.Label(info_frame, textvariable=self.elapsed_var).pack(side=tk.LEFT, padx=4)

        # ── 日誌面板 ──
        frame_log = ttk.LabelFrame(self.root, text="解析日誌")
        frame_log.pack(fill=tk.BOTH, expand=True, **pad)

        self.log_text = tk.Text(frame_log, height=12, state=tk.DISABLED, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(frame_log, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(fill=tk.BOTH, expand=True, **pad)

        # ── 控制按鈕 ──
        frame_btn = ttk.Frame(self.root)
        frame_btn.pack(fill=tk.X, **pad)

        self.btn_start = ttk.Button(frame_btn, text="▶ 開始解析", command=self._on_start)
        self.btn_start.pack(side=tk.LEFT, padx=20, pady=8)

        self.btn_stop = ttk.Button(frame_btn, text="⏹ 停止", command=self._on_stop, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT, padx=20, pady=8)

    # ================================================================
    # 事件處理
    # ================================================================
    def _browse_source(self):
        path = filedialog.askdirectory(title="選擇 DWG 來源資料夾")
        if path:
            self.source_path.set(path)
            self.log(f"來源路徑設定為: {path}")

    def _browse_output(self):
        path = filedialog.askdirectory(title="選擇輸出資料夾")
        if path:
            self.output_path.set(path)
            self.log(f"輸出路徑設定為: {path}")

    def _on_thread_count_changed(self, *_args):
        self._thread_label.config(text=f"{self.thread_count.get()} threads")

    def _on_start(self):
        """驗證輸入後啟動解析流程。"""
        src = self.source_path.get().strip()
        out = self.output_path.get().strip()

        if not src or not Path(src).is_dir():
            messagebox.showwarning("提示", "請選擇有效的來源路徑。")
            return
        if not out:
            messagebox.showwarning("提示", "請選擇輸出路徑。")
            return

        # 建立輸出目錄
        Path(out).mkdir(parents=True, exist_ok=True)

        # 搜集 DWG 檔案
        dwg_files = sorted(Path(src).glob("*.dwg"))
        if not dwg_files:
            messagebox.showinfo("提示", "來源資料夾中未找到任何 .dwg 檔案。")
            return

        self._running = True
        self._stop_event.clear()
        self.btn_start.config(state=tk.DISABLED)
        self.btn_stop.config(state=tk.NORMAL)
        self.progress_var.set(0)
        self.current_file_var.set("準備中...")
        self._start_time = time.time()

        self.log(f"找到 {len(dwg_files)} 個 DWG 檔案，使用 {self.thread_count.get()} 執行緒開始解析")

        # 啟動計時器更新
        self._update_elapsed()

        # 在背景執行緒執行解析
        worker = threading.Thread(
            target=self._run_parsing,
            args=(dwg_files, out),
            daemon=True,
        )
        worker.start()

    def _on_stop(self):
        """使用者按下停止按鈕。"""
        if self._running:
            self._stop_event.set()
            self.log("使用者要求停止解析...")

    # ================================================================
    # 解析流程（背景執行緒）
    # ================================================================
    def _run_parsing(self, dwg_files: list[Path], output_dir: str):
        """
        背景執行緒：逐一解析 DWG 檔案。
        目前為框架預留，待 3_core 模組實作後替換。
        """
        total = len(dwg_files)

        for idx, dwg_path in enumerate(dwg_files, start=1):
            if self._stop_event.is_set():
                self._ui_call(self.log, "解析已被使用者中止。")
                break

            self._ui_call(self.current_file_var.set, dwg_path.name)
            self._ui_call(self.log, f"[{idx}/{total}] 讀取 {dwg_path.name} ...")

            try:
                # TODO: 呼叫 3_core.dwg_reader 讀取 DWG
                # TODO: 呼叫 3_core.layer_detector 偵測圖層
                # TODO: 呼叫 3_core.entity_parser 解析實體
                # TODO: 呼叫 3_core.system_classifier 分類系統
                # TODO: 呼叫 2_output.excel_writer 寫入 Excel
                self._ui_call(self.log, f"  ✓ {dwg_path.name} 解析完成")
            except Exception as e:
                self._ui_call(self.log, f"  ✗ {dwg_path.name} 解析失敗: {e}")

            # 更新進度
            progress = (idx / total) * 100
            self._ui_call(self.progress_var.set, progress)

        # 解析結束
        self._ui_call(self._finish_parsing)

    def _finish_parsing(self):
        """解析流程結束後的 UI 更新（主執行緒）。"""
        self._running = False
        self.btn_start.config(state=tk.NORMAL)
        self.btn_stop.config(state=tk.DISABLED)
        self.current_file_var.set("完成" if not self._stop_event.is_set() else "已中止")

        elapsed = self.elapsed_var.get()
        self.log(f"解析流程結束，總耗時: {elapsed}")

        # TODO: 呼叫 2_output.log_writer 將日誌寫入 log.txt
        output_dir = self.output_path.get().strip()
        if output_dir:
            log_file = Path(output_dir) / "log.txt"
            try:
                log_content = self._get_log_content()
                log_file.write_text(log_content, encoding="utf-8")
                self.log(f"日誌已儲存至: {log_file}")
            except OSError as e:
                self.log(f"日誌儲存失敗: {e}")

    # ================================================================
    # 日誌與工具方法
    # ================================================================
    def log(self, message: str):
        """將訊息寫入日誌面板（須在主執行緒呼叫）。"""
        timestamp = time.strftime("%H:%M:%S")
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"{timestamp} {message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _get_log_content(self) -> str:
        """取得日誌面板的完整文字內容。"""
        return self.log_text.get("1.0", tk.END).strip()

    def _ui_call(self, func, *args):
        """安全地從背景執行緒呼叫 UI 操作。"""
        self.root.after(0, func, *args)

    def _update_elapsed(self):
        """每秒更新已用時間顯示。"""
        if self._running and self._start_time is not None:
            elapsed = int(time.time() - self._start_time)
            h, remainder = divmod(elapsed, 3600)
            m, s = divmod(remainder, 60)
            self.elapsed_var.set(f"{h:02d}:{m:02d}:{s:02d}")
            self.root.after(1000, self._update_elapsed)


def main():
    root = tk.Tk()
    DwgParserApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
