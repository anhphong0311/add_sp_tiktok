import argparse
import hashlib
import msvcrt
import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import main
import updater

DATA = Path(os.environ["LOCALAPPDATA"]) / "TikTokLiveProducts"
LIST_URL = "https://shop.tiktok.com/streamer/live/product/set"
TEMPLATE = Path(__file__).resolve().with_name("products-template.xlsx")


def save_template(destination):
    # Exclusive creation protects a filled workbook even if the dialog allows replacement.
    data = TEMPLATE.read_bytes()
    with destination.open("xb") as stream:
        stream.write(data)


def options(path, name, full, browser="Edge"):
    key = hashlib.sha256(name.encode()).hexdigest()[:16]
    folder = DATA / "Reports" / key
    return argparse.Namespace(
        input=path, set_name=name, all=full, limit=3, retry_failed=False,
        dry_run=False, no_prompt=True, profile=DATA / browser, browser=browser, editor_url=LIST_URL,
        output=folder / "results.csv", progress=folder / "progress.json",
        report=folder / "report.csv",
    )


def summary(args, urls):
    rows = main.latest_by_url(main.read_results(args.output))
    done = [rows[url] for url in urls if url in rows]
    success = [row for row in done if row["status"] == "SUCCESS"]
    existing = sum("đã có sẵn" in row["reason"] for row in success)
    return (f"Đã thêm {len(success)-existing}     Có sẵn {existing}     "
            f"Lỗi {len(done)-len(success)}     Còn chờ {len(urls)-len(done)}")


def login(stop, browser):
    with main.sync_playwright() as playwright:
        context = main.launch_browser(playwright, DATA / browser, browser)
        try:
            page = context.pages[0] if context.pages else context.new_page()
            page.goto(LIST_URL, wait_until="domcontentloaded")
            while context.pages and not stop.wait(0.3):
                pass
        finally:
            context.close()


class App:
    def __init__(self, root):
        self.root = root
        root.title(f"TikTok LIVE • Thêm sản phẩm   v{updater.VERSION}")
        root.configure(bg="#F4F7FA")
        root.option_add("*Font", "SegoeUI 10")
        root.minsize(720, 480)
        self.events = queue.Queue()
        self.stop = threading.Event()
        self.busy = False
        self.closing = False
        self.checking = False
        self.available = None
        self.updating = False
        self.report = None
        self.path = tk.StringVar()
        self.name = tk.StringVar()
        self.browser = tk.StringVar(value="Edge")
        self.status = tk.StringVar(value="Chọn Edge hoặc Chrome rồi đăng nhập TikTok lần đầu.")
        self.counts = tk.StringVar(value="Chọn file Excel chứa URL sản phẩm.")
        header = tk.Frame(root, bg="#182C42")
        header.pack(fill="x")
        tk.Label(header, text="TikTok LIVE     /     Thêm sản phẩm", fg="white",
                 bg="#182C42", font=("Segoe UI", 15, "bold")).pack(side="left", padx=22, pady=16)
        self.login_btn = ttk.Button(header, text="Đăng nhập", command=self.start_login)
        self.login_btn.pack(side="right", padx=20)
        self.selector = ttk.Combobox(header, values=list(main.BROWSERS), textvariable=self.browser,
                                     state="readonly", width=9)
        self.selector.pack(side="right", padx=(10, 0))
        self.update_btn = ttk.Button(header, text="Kiểm tra cập nhật", command=self.check)
        self.update_btn.pack(side="right")
        panel = ttk.Frame(root, padding=20)
        panel.pack(fill="both", expand=True)
        panel.columnconfigure(1, weight=1)
        panel.rowconfigure(5, weight=1)
        ttk.Label(panel, text="File Excel").grid(row=0, column=0, sticky="w")
        self.file = ttk.Entry(panel, textvariable=self.path, state="readonly")
        self.file.grid(row=0, column=1, sticky="ew", padx=12)
        file_actions = ttk.Frame(panel)
        file_actions.grid(row=0, column=2)
        self.sample = ttk.Button(file_actions, text="Lấy file mẫu", command=self.get_template)
        self.sample.pack(side="left", padx=(0, 8))
        self.pick = ttk.Button(file_actions, text="Chọn file…", command=self.choose)
        self.pick.pack(side="left")
        ttk.Label(panel, text="Tên bộ sản phẩm").grid(row=1, column=0, sticky="w")
        self.entry = ttk.Entry(panel, textvariable=self.name)
        self.entry.grid(row=1, column=1, columnspan=2, sticky="ew", padx=(12, 0), pady=12)
        actions = ttk.Frame(panel)
        actions.grid(row=2, columnspan=3, sticky="ew", pady=(4, 14))
        self.trial = ttk.Button(actions, text="Chạy thử 3 sản phẩm", command=lambda: self.start(False))
        self.full = ttk.Button(actions, text="Thêm toàn bộ", command=lambda: self.start(True))
        self.cancel = ttk.Button(actions, text="Dừng", command=self.request_stop, state="disabled")
        self.open = ttk.Button(actions, text="Mở báo cáo", command=self.open_report, state="disabled")
        for button in (self.trial, self.full, self.cancel):
            button.pack(side="left", padx=(0, 8))
        self.open.pack(side="right")
        ttk.Label(panel, textvariable=self.counts, foreground="#00685C",
                  font=("Segoe UI", 11, "bold")).grid(row=3, columnspan=3, sticky="w")
        self.bar = ttk.Progressbar(panel)
        self.bar.grid(row=4, columnspan=3, sticky="ew", pady=8)
        self.log = tk.Text(panel, height=8, width=60, wrap="word", state="disabled",
                           bg="#FFFFFF", fg="#182C42", relief="flat", padx=10, pady=8)
        self.log.grid(row=5, columnspan=3, sticky="nsew")
        ttk.Label(panel, textvariable=self.status, wraplength=660).grid(
            row=6, columnspan=3, sticky="w", pady=(10, 0))
        self.name.trace_add("write", self.reset)
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(100, self.poll)
        if updater.REPOSITORY and getattr(sys, "frozen", False):
            root.after(500, lambda: self.check(automatic=True))

    def check(self, automatic=False):
        if self.checking or self.busy:
            return
        if not getattr(sys, "frozen", False):
            self.status.set("Cập nhật chỉ dành cho bản .exe.")
            return
        self.checking = True
        self.update_btn.config(state="disabled", text="Đang kiểm tra…")

        def worker():
            try:
                self.events.put(("update", updater.latest(), automatic))
            except Exception as exc:
                self.events.put(("update_error", str(exc), automatic))

        threading.Thread(target=worker, daemon=True).start()

    def offer_update(self):
        update = self.available
        self.available = None
        if not messagebox.askyesno("Cập nhật TikTok LIVE",
                f"Đã có bản {update[0]} trên GitHub. Tải và cài ngay? "
                "Ứng dụng sẽ đóng sau khi tải xong."):
            return
        self.updating = True
        self.status.set("Đang tải và kiểm tra bản cập nhật…")

        def task():
            path = updater.download(update, Path(sys.executable).resolve().parent)
            updater.schedule_install(path)

        self.launch(task)

    def reset(self, *_):
        self.report = None
        self.open.config(state="disabled")
        self.bar["value"] = 0
        self.counts.set("Chọn file Excel và nhập chính xác tên bộ sản phẩm.")
        self.status.set("Sẵn sàng")
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")

    def get_template(self):
        path = filedialog.asksaveasfilename(
            title="Lưu mẫu Excel", initialfile="products.xlsx", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")], confirmoverwrite=False,
        )
        if not path:
            return
        try:
            save_template(Path(path))
        except FileExistsError:
            messagebox.showwarning("File đã tồn tại", "Hãy chọn tên khác để giữ dữ liệu cũ.")
            return
        except OSError as exc:
            messagebox.showerror("Lưu file mẫu", str(exc))
            return
        self.status.set("Đã lưu mẫu. Dán mỗi URL vào một dòng ở cột A từ ô A2, lưu rồi chọn file.")
        if messagebox.askyesno("Đã lưu file mẫu", "Mở file để nhập URL sản phẩm ngay?"):
            try:
                os.startfile(path)
            except OSError:
                messagebox.showinfo("Mở file mẫu", f"Hãy mở file bằng Excel tại {path}")

    def choose(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if path:
            self.path.set(path)
            self.reset()
            self.entry.focus_set()

    def start_login(self):
        browser = self.browser.get()
        self.status.set(f"Đăng nhập TikTok trong {browser} rồi đóng cửa sổ đó để tiếp tục.")
        self.launch(lambda: login(self.stop, browser))

    def start(self, full):
        name = self.name.get().strip()
        if not name or not self.path.get():
            messagebox.showinfo("Thông tin cần nhập", "Chọn file Excel và nhập tên bộ sản phẩm.")
            return
        args = options(Path(self.path.get()), name, full, self.browser.get())
        try:
            urls = main.urls_from_excel(args.input)
            if not urls:
                raise ValueError("File Excel chưa có URL sản phẩm.")
            latest = main.latest_by_url(main.read_results(args.output))
            pending = sum(url not in latest for url in urls)
            count = pending if full else min(pending, 3)
            self.counts.set(summary(args, urls))
        except Exception as exc:
            messagebox.showerror("Kiểm tra file", str(exc))
            return
        if full and count and not messagebox.askyesno(
                "Xác nhận thêm toàn bộ", f"Thêm {count} URL còn chờ vào bộ “{name}”?"):
            return
        self.report = args.report
        self.bar.configure(maximum=max(1, count), value=0)
        self.status.set(f"Đang kiểm tra bộ {name} trong {args.browser}…")
        def progress(index, total, url, state, reason):
            label = "Lỗi" if state == "FAILED" else ("Có sẵn" if reason else "Đã thêm")
            self.events.put(("progress", index, summary(args, urls),
                             f"{index}/{total}   {label}   {url}   {reason}"))
        self.launch(lambda: main.run(args, urls=urls, stop=self.stop, on_progress=progress))

    def launch(self, task):
        self.busy = True
        self.stop.clear()
        self.controls()
        def worker():
            try:
                task()
                result = "Đã dừng." if self.stop.is_set() else "Hoàn tất."
            except Exception as exc:
                result = str(exc)[:350]
                if "Không tìm thấy Product Set" in result:
                    result += "\nKiểm tra tên bộ và đăng nhập trên trình duyệt đã chọn."
                self.events.put(("done", result, False))
                return
            self.events.put(("done", result, True))
        threading.Thread(target=worker).start()

    def controls(self):
        self.selector.config(state="disabled" if self.busy else "readonly")
        for widget in (self.login_btn, self.sample, self.pick, self.entry, self.trial, self.full):
            widget.config(state="disabled" if self.busy else "normal")
        self.cancel.config(state="normal" if self.busy and not self.updating else "disabled")
        self.update_btn.config(state="disabled" if self.busy or self.checking else "normal")
        ready = not self.busy and self.report and self.report.is_file()
        self.open.config(state="normal" if ready else "disabled")

    def poll(self):
        while not self.events.empty():
            event = self.events.get()
            if event[0] in ("update", "update_error"):
                self.checking = False
                self.update_btn.config(text="Kiểm tra cập nhật")
                self.controls()
                if event[0] == "update" and event[1]:
                    self.available = event[1]
                elif not event[2]:
                    self.status.set(event[1] or "Bạn đang dùng phiên bản mới nhất.")
            elif event[0] == "progress":
                self.bar["value"] = event[1]
                self.counts.set(event[2])
                self.status.set(f"Đang xử lý bộ {self.name.get()}")
                self.log.config(state="normal")
                self.log.insert("end", event[3] + "\n")
                self.log.see("end")
                self.log.config(state="disabled")
            else:
                self.busy = False
                self.status.set(event[1])
                self.controls()
                if self.closing or (self.updating and event[2]):
                    self.root.destroy()
                    return
                self.updating = False
        if self.available and not self.busy:
            self.offer_update()
        self.root.after(100, self.poll)

    def open_report(self):
        try:
            os.startfile(self.report)
        except OSError as exc:
            messagebox.showerror("Báo cáo", str(exc))

    def request_stop(self):
        self.stop.set()
        self.status.set("Đang dừng sau thao tác hiện tại…")

    def close(self):
        if self.busy:
            self.closing = True
            if not self.updating:
                self.request_stop()
        else:
            self.root.destroy()


if __name__ == "__main__":
    if getattr(sys, "frozen", False) and sys.argv[1:2] == ["--install-update"]:
        try:
            updater.install(*sys.argv[2:])
            messagebox.showinfo("TikTok LIVE", "Đã cập nhật. Hãy mở lại TikTokLIVE.exe.")
        except Exception as exc:
            messagebox.showerror("Cập nhật thất bại", str(exc))
        sys.exit()
    root = tk.Tk()
    DATA.mkdir(parents=True, exist_ok=True)
    with (DATA / "app.lock").open("a+b") as lock:
        try:
            msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
        except OSError:
            messagebox.showinfo("TikTok LIVE", "Ứng dụng đang mở. Hãy dùng cửa sổ hiện tại.")
            sys.exit(0)
        App(root)
        root.mainloop()
