import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from converter_core.deps import configure_environment, ensure_runtime_packages

configure_environment()

from converter_core import OcrEngine, run_batch_task  # noqa: E402


class UniversalConverterApp:
    """全方位檔案格式批量轉換系統 (家用 EPUB + OCR 旗艦版 - 15 合 1)"""

    def __init__(self, root):
        self.root = root
        self.root.title("全方位檔案格式批量轉換系統 (家用 EPUB + OCR 旗艦版)")
        self.root.geometry("670x610")
        self.root.resizable(False, False)

        self.input_dir = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.task_type = tk.StringVar()
        self.quality = tk.IntVar(value=95)
        self.enable_ocr = tk.BooleanVar(value=True)
        self.ocr_engine = OcrEngine()

        self.tasks = [
            "1. [圖片轉圖片] HEIC / PNG / WEBP / BMP  -->  JPG",
            "2. [圖片轉圖片] HEIC / JPG / WEBP / BMP  -->  PNG",
            "3. [圖片轉PDF]  各種圖片 (HEIC/JPG/PNG)  -->  獨立 PDF (每張一檔)",
            "4. [圖片轉PDF]  各種圖片 (HEIC/JPG/PNG)  -->  合併為單一 PDF",
            "5. [PDF轉圖片]  PDF 檔案 (拆頁轉出)      -->  JPG 高清圖片",
            "6. [PDF轉圖片]  PDF 檔案 (拆頁轉出)      -->  PNG 高清圖片",
            "7. [PDF轉文書]  PDF 檔案                 -->  Word (.docx)",
            "8. [PDF轉表格]  PDF 檔案 (擷取表格/名冊) -->  Excel (.xlsx)",
            "9. [PDF轉文字]  PDF 檔案 (擷取內文)      -->  純文字 (.txt)",
            "10.[文書轉PDF]  Word / Excel / PPT       -->  標準 PDF (需安裝Office)",
            "11.[PDF大合併]  多個 PDF 檔案            -->  合併為單一 PDF",
            "12.[電子書轉PDF] EPUB 電子書              -->  標準 PDF",
            "13.[PDF轉電子書] PDF 檔案                 -->  EPUB 電子書",
            "14.[小說轉電子書] TXT 小說文字檔          -->  EPUB 電子書",
            "15.[漫畫轉電子書] 多張圖片/漫畫資料夾     -->  EPUB 電子書",
        ]
        self.task_type.set(self.tasks[0])
        self.create_widgets()

    def create_widgets(self):
        padding = {"padx": 15, "pady": 5}

        frame_in = tk.Frame(self.root)
        frame_in.pack(fill="x", **padding)
        tk.Label(frame_in, text="來源資料夾:", width=14, anchor="w", font=("Arial", 10, "bold")).pack(side="left")
        tk.Entry(frame_in, textvariable=self.input_dir, width=44).pack(side="left", padx=5)
        tk.Button(frame_in, text="瀏覽...", width=8, command=self.select_input_dir).pack(side="left")

        frame_out = tk.Frame(self.root)
        frame_out.pack(fill="x", **padding)
        tk.Label(frame_out, text="輸出資料夾:", width=14, anchor="w", font=("Arial", 10, "bold")).pack(side="left")
        tk.Entry(frame_out, textvariable=self.output_dir, width=44).pack(side="left", padx=5)
        tk.Button(frame_out, text="瀏覽...", width=8, command=self.select_output_dir).pack(side="left")

        frame_mode = tk.LabelFrame(
            self.root,
            text=" 選擇轉換任務 (自動篩選資料夾內對應格式) ",
            padx=12,
            pady=8,
            font=("Arial", 10, "bold"),
        )
        frame_mode.pack(fill="x", padx=15, pady=6)

        tk.Label(frame_mode, text="轉換類型:", width=12, anchor="w").pack(side="left")
        self.combo_task = ttk.Combobox(
            frame_mode,
            textvariable=self.task_type,
            values=self.tasks,
            state="readonly",
            width=55,
            font=("Consolas", 10),
        )
        self.combo_task.pack(side="left", padx=5, pady=4)

        frame_opt = tk.Frame(self.root)
        frame_opt.pack(fill="x", padx=15, pady=4)

        tk.Label(frame_opt, text="圖片畫質 (50-100):", anchor="w").pack(side="left")
        tk.Scale(frame_opt, from_=50, to=100, orient="horizontal", variable=self.quality, length=150).pack(
            side="left", padx=8
        )

        self.ocr_checkbox = tk.Checkbutton(
            frame_opt,
            text="啟用繁中 OCR 辨識 (四向自動轉正 ＋ 掃描表格自動還原)",
            variable=self.enable_ocr,
            font=("Arial", 9, "bold"),
            fg="#B22222",
        )
        self.ocr_checkbox.pack(side="left", padx=10)

        frame_prog = tk.Frame(self.root)
        frame_prog.pack(fill="x", **padding)
        self.progress = ttk.Progressbar(frame_prog, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", pady=4)
        self.status_label = tk.Label(frame_prog, text="準備就緒，請選擇資料夾與轉換任務", anchor="w", fg="#555555")
        self.status_label.pack(fill="x")

        frame_log = tk.Frame(self.root)
        frame_log.pack(fill="both", expand=True, padx=15, pady=5)
        self.log_text = tk.Text(
            frame_log, height=11, state="disabled", bg="#1e1e1e", fg="#d4d4d4", font=("Consolas", 9)
        )
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar = tk.Scrollbar(frame_log, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=scrollbar.set)

        self.start_btn = tk.Button(
            self.root,
            text="開始批量轉換",
            command=self.start_conversion_thread,
            bg="#0078D7",
            fg="white",
            font=("Arial", 11, "bold"),
            height=2,
        )
        self.start_btn.pack(fill="x", padx=15, pady=8)

    def select_input_dir(self):
        folder = filedialog.askdirectory(title="選擇來源資料夾")
        if folder:
            self.input_dir.set(folder)
            if not self.output_dir.get():
                self.output_dir.set(str(Path(folder) / "converted_output"))

    def select_output_dir(self):
        folder = filedialog.askdirectory(title="選擇輸出資料夾")
        if folder:
            self.output_dir.set(folder)

    def log(self, message):
        self.log_text.config(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def start_conversion_thread(self):
        in_dir = self.input_dir.get().strip()
        out_dir = self.output_dir.get().strip()
        if not in_dir or not out_dir:
            messagebox.showwarning("提示", "請先選擇來源與輸出資料夾！")
            return
        self.start_btn.config(state="disabled", text="轉換處理中，請稍候...")
        self.log_text.config(state="normal")
        self.log_text.delete(1.0, "end")
        self.log_text.config(state="disabled")
        threading.Thread(
            target=self.run_task,
            args=(in_dir, out_dir, self.task_type.get(), self.quality.get(), self.enable_ocr.get()),
            daemon=True,
        ).start()

    def run_task(self, in_dir, out_dir, task, quality, use_ocr):
        task_id = int(task.split(".")[0])

        def _log(msg):
            self.root.after(0, self.log, msg)

        def _prog(current, total, filename):
            if current == 1:
                self.root.after(0, lambda t=total: self.progress.config(maximum=t, value=0))
            self.root.after(0, self.update_progress, current, total, filename)

        try:
            ok, total = run_batch_task(
                task_id=task_id,
                in_dir=in_dir,
                out_dir=out_dir,
                quality=quality,
                use_ocr=use_ocr,
                ocr_engine=self.ocr_engine,
                log_cb=_log,
                progress_cb=_prog,
            )
            if total == 0:
                self.root.after(0, lambda: messagebox.showinfo("提示", "資料夾中找不到符合該轉換任務的來源檔案！"))
            else:
                self.finish_msg(ok, total)
        except Exception as e:
            self.root.after(0, lambda err=e: messagebox.showerror("錯誤", f"執行轉換時發生錯誤: {err}"))
        finally:
            self.reset_ui()

    def update_progress(self, current, total, filename):
        self.progress["value"] = current
        self.status_label.config(text=f"正在處理 ({current}/{total}): {filename}", fg="#0078D7")

    def finish_msg(self, ok, total):
        self.root.after(0, lambda: self.status_label.config(text=f"任務完成！成功: {ok} / {total}", fg="green"))
        self.root.after(0, lambda: messagebox.showinfo("完成", f"批量轉換完成！\n成功處理: {ok} / {total} 個檔案。"))

    def reset_ui(self):
        self.root.after(0, lambda: self.start_btn.config(state="normal", text="開始批量轉換"))


if __name__ == "__main__":
    ensure_runtime_packages()
    root = tk.Tk()
    app = UniversalConverterApp(root)
    root.mainloop()
