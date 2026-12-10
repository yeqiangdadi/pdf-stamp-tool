# -*- coding: utf-8 -*-
"""Tkinter workflow for selecting, reviewing, and replacing Excel signatures."""

import os
import queue
import threading
import tkinter as tk
from collections import defaultdict
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageOps, ImageTk

import authorization_stamp as stamps
import excel_stamp as xl


class AuthorizationDialog:
    def __init__(self, app, paths, current):
        self.app = app
        self.paths = paths
        self.sample = None
        self.replacement = None
        self.busy = False
        self.matches = []
        self.checked = set()
        self.recorded = set()
        self.drag_start = None
        self.selection_box = None

        self.window = tk.Toplevel(app.root)
        self.window.title("批量替换授权签章")
        width = min(1100, self.window.winfo_screenwidth() - 60)
        height = min(740, self.window.winfo_screenheight() - 100)
        self.window.geometry("%dx%d" % (width, height))
        self.window.minsize(760, 520)
        self.window.transient(app.root)
        self.window.protocol("WM_DELETE_WINDOW", self._close)
        self.window.bind("<Escape>", self._close)

        self.setup = ttk.Frame(self.window, padding=12)
        self.review = ttk.Frame(self.window, padding=12)
        self._build_setup()
        self._build_review()
        self.setup.pack(fill="both", expand=True)
        self.file_box.current(paths.index(current) if current in paths else 0)
        self.window.grab_set()
        self._load_workbook()

    def _close(self, _event=None):
        if not self.busy:
            self.window.destroy()

    def _build_setup(self):
        line = ttk.Frame(self.setup)
        line.pack(fill="x", pady=(0, 8))
        ttk.Label(line, text="样本工作簿").pack(side="left")
        self.file_box = ttk.Combobox(line, state="readonly", width=42,
                                    values=["%d. %s" % (i, os.path.basename(path))
                                            for i, path in enumerate(self.paths, 1)])
        self.file_box.pack(side="left", padx=(8, 16))
        self.file_box.bind("<<ComboboxSelected>>", self._load_workbook)
        ttk.Label(line, text="工作表").pack(side="left")
        self.sheet_box = ttk.Combobox(line, state="readonly", width=24)
        self.sheet_box.pack(side="left", padx=(8, 0))
        self.sheet_box.bind("<<ComboboxSelected>>", self._load_view)

        ttk.Label(self.setup, text="在下方拖框选中一枚完整的授权签章。将查找已添加的 Excel 工作簿；"
                                   "不选新签章图片时，查找结果记为删除。记录后点主窗口「开始处理」，"
                                   "签章与抬头 / LOGO / 印章合成一个文件输出。").pack(
            anchor="w", pady=(0, 8))
        area = ttk.Frame(self.setup)
        area.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(area, bg="#e6ebf2", highlightthickness=0, cursor="crosshair")
        vertical = ttk.Scrollbar(area, orient="vertical", command=self.canvas.yview)
        horizontal = ttk.Scrollbar(area, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        area.grid_rowconfigure(0, weight=1)
        area.grid_columnconfigure(0, weight=1)
        self.canvas.bind("<ButtonPress-1>", self._start_drag)
        self.canvas.bind("<B1-Motion>", self._update_drag)
        self.canvas.bind("<ButtonRelease-1>", self._finish_drag)
        self.canvas.bind("<MouseWheel>", self._scroll_sample)
        self.canvas.bind("<Button-4>", lambda _event: self.canvas.yview_scroll(-3, "units"))
        self.canvas.bind("<Button-5>", lambda _event: self.canvas.yview_scroll(3, "units"))

        self.sample_status = ttk.Label(self.setup, text="", wraplength=740)
        self.sample_status.pack(fill="x", pady=(8, 4))
        footer = ttk.Frame(self.setup)
        footer.pack(fill="x")
        self.replacement_button = ttk.Button(footer, text="选择新签章图片", command=self._pick_new)
        self.replacement_button.pack(side="left")
        self.clear_replacement_button = ttk.Button(footer, text="清除", command=self._clear_new)
        self.clear_replacement_button.pack(side="left", padx=(6, 0))
        self.replacement_name = ttk.Label(footer, text="未选择（查到后直接删除）")
        self.replacement_name.pack(side="left", padx=8)
        self.scan_button = ttk.Button(footer, text="查找并预览", command=self._scan, state="disabled")
        self.scan_button.pack(side="right")

    def _load_workbook(self, _event=None):
        self.sample_path = self.paths[self.file_box.current()]
        self.sheets = []
        try:
            self.sheets = xl.inspect(self.sample_path)["sheets"]
        except Exception as exc:
            self._clear_view()
            self.sample_status.configure(text="无法读取该工作簿：%s" % exc)
        self.sheet_box.configure(values=[sheet["name"] for sheet in self.sheets])
        if not self.sheets:
            self.sheet_box.set("")
            return
        first = next((index for index, sheet in enumerate(self.sheets)
                      if any(pic["standalone"] for pic in sheet["pics"])), 0)
        self.sheet_box.current(first)
        self._load_view()

    def _clear_view(self):
        self.canvas.delete("all")
        self.sample = None
        self.pictures = []
        self.selection_box = None
        self.drag_start = None
        self.scan_button.configure(state="disabled")

    def _load_view(self, _event=None):
        self._clear_view()
        index = self.sheet_box.current()
        if index < 0:
            return
        try:
            self.view_revision = stamps.file_revision(self.sample_path)
            image, self.pictures = stamps.sheet_view(self.sample_path, self.sheets[index]["part"])
        except Exception as exc:
            self.sample_status.configure(text="无法预览工作表：%s" % exc)
            return
        width = min(image.width, 940)
        height = max(1, round(image.height * width / image.width))
        self.image_scale = width / image.width, height / image.height
        self.sheet_photo = ImageTk.PhotoImage(image.resize((width, height), Image.Resampling.LANCZOS))
        self.canvas.create_image(0, 0, anchor="nw", image=self.sheet_photo)
        self.canvas.configure(scrollregion=(0, 0, width, height))
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self.sample_status.configure(text="拖框选样本" if self.pictures else "当前工作表没有可替换的独立图片。")

    def _scroll_sample(self, event):
        if event.delta:
            self.canvas.yview_scroll(-3 if event.delta > 0 else 3, "units")

    def _start_drag(self, event):
        if self.busy or not self.pictures:
            return
        self.canvas.delete("sample")
        self.sample = None
        self._update_scan_button()
        self.drag_start = (self.canvas.canvasx(event.x), self.canvas.canvasy(event.y))
        self.selection_box = self.canvas.create_rectangle(
            *self.drag_start, *self.drag_start, outline="#127597", width=2, tags="sample")

    def _update_drag(self, event):
        if self.drag_start is not None:
            self.canvas.coords(self.selection_box, *self.drag_start,
                               self.canvas.canvasx(event.x), self.canvas.canvasy(event.y))

    def _finish_drag(self, event):
        if self.drag_start is None:
            return
        self._update_drag(event)
        self.drag_start = None
        x0, y0, x1, y1 = self.canvas.coords(self.selection_box)
        sx, sy = self.image_scale
        bounds = (min(x0, x1) / sx, min(y0, y1) / sy, max(x0, x1) / sx, max(y0, y1) / sy)
        try:
            if stamps.file_revision(self.sample_path) != self.view_revision:
                self._load_view()
                raise ValueError("样本文件已更新，已重新载入，请再框选一次。")
            self.sample, (left, top, right, bottom) = stamps.pick_sample(
                self.sample_path, self.pictures, bounds)
        except Exception as exc:
            self.canvas.delete("sample")
            self.selection_box = None
            self.sample_status.configure(text=str(exc))
        else:
            self.canvas.coords(self.selection_box, left * sx, top * sy, right * sx, bottom * sy)
            self.sample_status.configure(text="已选中一枚独立签章。")
        self._update_scan_button()

    def _pick_new(self):
        path = filedialog.askopenfilename(
            parent=self.window, title="选择用于替换的签章图片",
            filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.webp")])
        if not path:
            return
        try:
            self.replacement = stamps.load_replacement(path)
        except Exception as exc:
            messagebox.showerror("无法读取新签章", str(exc), parent=self.window)
            return
        self.replacement_name.configure(text=os.path.basename(path))
        self._update_scan_button()

    def _clear_new(self):
        self.replacement = None
        self.replacement_name.configure(text="未选择（查到后直接删除）")
        self._update_scan_button()

    def _update_scan_button(self):
        ready = self.sample is not None and not self.busy
        self.scan_button.configure(state="normal" if ready else "disabled")

    def _scan(self):
        sample = self.sample
        if sample is None or self.busy:
            return
        self.file_box.configure(state="disabled")
        self.sheet_box.configure(state="disabled")
        self.replacement_button.configure(state="disabled")
        self.scan_button.configure(state="disabled")

        def work(progress):
            matches, errors = [], []
            for i, path in enumerate(self.paths, 1):
                progress("正在查找 %d / %d · %s" % (i, len(self.paths), os.path.basename(path)))
                try:
                    matches.extend(stamps.find_matches(path, sample))
                except Exception as exc:
                    errors.append((path, str(exc)))
            return matches, errors

        self._run(work, self.sample_status, self._show_matches)

    def _build_review(self):
        self.review_status = ttk.Label(self.review, text="", wraplength=740)
        self.review_status.pack(fill="x", pady=(0, 8))
        table = ttk.Frame(self.review)
        table.pack(fill="both", expand=True)
        self.results = ttk.Treeview(table, columns=("use", "file", "sheet", "score", "remove"),
                                    show="headings", height=7, selectmode="browse")
        for key, title, width in (("use", "替换", 64), ("file", "文件", 450),
                                  ("sheet", "工作表", 165), ("score", "相似度", 80),
                                  ("remove", "移除", 64)):
            self.results.heading(key, text=title)
            self.results.column(key, width=width, stretch=key == "file",
                                anchor="w" if key in ("file", "sheet") else "center")
        scrollbar = ttk.Scrollbar(table, orient="vertical", command=self.results.yview)
        self.results.configure(yscrollcommand=scrollbar.set)
        self.results.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.results.bind("<<TreeviewSelect>>", self._preview_match)
        self.results.bind("<ButtonRelease-1>", self._click_checked)
        self.results.bind("<space>", lambda _event: self._toggle(self.results.selection()))
        self.results.bind("<Delete>", self._delete_selected)

        controls = ttk.Frame(self.review)
        controls.pack(fill="x", pady=6)
        ttk.Button(controls, text="全选", command=lambda: self._set_all(True)).pack(side="left")
        ttk.Button(controls, text="全不选", command=lambda: self._set_all(False)).pack(side="left", padx=6)
        ttk.Button(controls, text="删除未勾选", command=self._delete_unchosen).pack(side="left")
        self.preview_status = ttk.Label(controls, text="")
        self.preview_status.pack(side="left", padx=8)

        compare = ttk.Frame(self.review)
        compare.pack(fill="x", pady=(2, 10))
        self.previews = []
        self.compare_frames = []
        for caption in ("替换前", "替换后"):
            box = ttk.LabelFrame(compare, text=caption, padding=6)
            box.pack(side="left", fill="both", expand=True, padx=3)
            preview = ttk.Label(box, anchor="center")
            preview.pack(fill="both", expand=True)
            self.previews.append(preview)
            self.compare_frames.append(box)

        footer = ttk.Frame(self.review)
        footer.pack(fill="x", side="bottom")
        self.back_button = ttk.Button(footer, text="返回重选", command=self._back)
        self.back_button.pack(side="left")
        self.apply_button = ttk.Button(footer, text="确认替换", command=self._apply)
        self.apply_button.pack(side="right")

    def _show_matches(self, result):
        self.file_box.configure(state="readonly")
        self.sheet_box.configure(state="readonly")
        self.replacement_button.configure(state="normal")
        self._update_scan_button()
        if result is None:
            return
        self.matches, errors = result
        self._show_errors("部分工作簿无法扫描", errors)
        self.checked = set(range(len(self.matches)))
        self.recorded.clear()
        self.results.delete(*self.results.get_children())
        for index, match in enumerate(self.matches):
            self.results.insert("", "end", iid=str(index), values=(
                "✓", os.path.basename(match.path), match.sheet,
                "%d%%" % round(100 * match.score), "✕"))
        if not self.matches:
            self.sample_status.configure(text="没有找到与样本相符的独立签章，未生成文件。")
            return
        remove = self.replacement is None
        self.results.heading("use", text="删除" if remove else "替换")
        self.compare_frames[0].configure(text="删除前" if remove else "替换前")
        self.compare_frames[1].configure(text="删除后" if remove else "替换后")
        self.setup.pack_forget()
        self.review.pack(fill="both", expand=True)
        action = "删除" if remove else "替换"
        self.review_status.configure(text="找到 %d 处匹配。点击每行查看%s前后；勾选列可取消勾选；"
                                         "「移除」列或 Delete 键可从本次结果中移除该行。"
                                         "「记录」后关掉本窗口，在主界面点「开始处理」输出文件。"
                                         % (len(self.matches), action))
        self._update_apply_button()
        self.results.selection_set("0")
        self.results.focus("0")

    def _back(self):
        if not self.busy:
            self.review.pack_forget()
            self.setup.pack(fill="both", expand=True)
            self.sample_status.configure(text="已选中一枚独立签章，可重新框选或更换图片。")

    def _click_checked(self, event):
        column = self.results.identify_column(event.x)
        row = self.results.identify_row(event.y)
        if not row:
            return
        if column == "#1":
            self._toggle((row,))
        elif column == "#5":
            self._remove_matches({int(row)})

    def _delete_selected(self, _event=None):
        selection = self.results.selection()
        if selection and not self.busy:
            self._remove_matches({int(item) for item in selection})
        return "break"

    def _delete_unchosen(self):
        if self.busy:
            return
        self._remove_matches(set(range(len(self.matches))) - self.checked)

    def _remove_matches(self, indices):
        if self.busy or not indices:
            return
        kept = [(i, match) for i, match in enumerate(self.matches)
                if i not in indices or match.path in self.recorded]
        if len(kept) == len(self.matches):
            return
        self.matches = [match for _, match in kept]
        self.checked = {new for new, (old, _) in enumerate(kept) if old in self.checked}
        self.results.delete(*self.results.get_children())
        for index, match in enumerate(self.matches):
            use = ("已记录" if match.path in self.recorded
                   else "✓" if index in self.checked else "")
            self.results.insert("", "end", iid=str(index), values=(
                use, os.path.basename(match.path), match.sheet,
                "%d%%" % round(100 * match.score), "✕"))
        self.preview_status.configure(text="")
        for label in self.previews:
            label.configure(image="")
            label.photo = None
        if self.matches:
            self.review_status.configure(text="保留 %d 处匹配，勾选的仍会替换。"
                                              % len(self.matches))
            self.results.selection_set("0")
        else:
            self.review_status.configure(text="已删除全部匹配，可「返回重选」重新查找。")
        self._update_apply_button()

    def _toggle(self, selection):
        if self.busy or not selection:
            return
        index = int(selection[0])
        if self.matches[index].path in self.recorded:
            return
        self.checked.symmetric_difference_update({index})
        self.results.set(str(index), "use", "✓" if index in self.checked else "")
        self._update_apply_button()

    def _set_all(self, checked):
        if self.busy:
            return
        self.checked = ({i for i, match in enumerate(self.matches) if match.path not in self.recorded}
                        if checked else set())
        for i, match in enumerate(self.matches):
            if match.path not in self.recorded:
                self.results.set(str(i), "use", "✓" if i in self.checked else "")
        self._update_apply_button()

    def _update_apply_button(self):
        action = "删除" if self.replacement is None else "替换"
        self.apply_button.configure(text="记录%s（%d 处）" % (action, len(self.checked)),
                                    state="normal" if self.checked and not self.busy else "disabled")

    def _preview_match(self, _event=None):
        selected = self.results.selection()
        if not selected:
            return
        match = self.matches[int(selected[0])]
        try:
            images = stamps.sheet_view(match.path, match.part, match, self.replacement)
        except Exception as exc:
            self.preview_status.configure(text="无法预览：%s" % exc)
            for label in self.previews:
                label.configure(image="")
                label.photo = None
            return
        self.preview_status.configure(text="表「%s」 · 签章周围的版式预览" % match.sheet)
        max_width = max(260, (self.window.winfo_width() - 70) // 2)
        for label, image in zip(self.previews, images):
            view = ImageOps.contain(image, (max_width, 210), Image.Resampling.LANCZOS)
            label.photo = ImageTk.PhotoImage(view)
            label.configure(image=label.photo)

    def _apply(self):
        if self.busy or not self.checked:
            return
        jobs = defaultdict(list)
        for i in sorted(self.checked):
            jobs[self.matches[i].path].append(self.matches[i])
        replacement = self.replacement
        self.apply_button.configure(state="disabled")
        self.back_button.configure(state="disabled")

        def work(progress):
            recorded, errors = {}, []
            for i, (path, matches) in enumerate(jobs.items(), 1):
                progress("正在记录 %d / %d · %s" % (i, len(jobs), os.path.basename(path)))
                try:
                    revision = stamps.file_revision(path)
                except OSError as exc:
                    errors.append((path, str(exc)))
                    continue
                if any(match.revision != revision for match in matches):
                    errors.append((path, "文件已变动，请返回重新查找"))
                    continue
                recorded[path] = (matches, replacement)
            return recorded, errors

        self._run(work, self.review_status, self._show_outputs)

    def _show_outputs(self, result):
        self.back_button.configure(state="normal")
        if result is None:
            self._update_apply_button()
            return
        recorded, errors = result
        count = sum(len(matches) for matches, _ in recorded.values())
        if recorded:
            self.app.record_authorization(recorded)
            self.recorded.update(recorded)
        for i, match in enumerate(self.matches):
            if match.path in recorded:
                self.results.set(str(i), "use", "已记录" if i in self.checked else "")
                self.checked.discard(i)
        if recorded:
            verb = "删除" if self.replacement is None else "替换"
            self.review_status.configure(
                text="已记录 %d 个工作簿、共%s %d 处签章。关掉本窗口后点「开始处理」，"
                     "签章会和抬头 / LOGO / 印章写进同一个「-已处理」文件。"
                     % (len(recorded), verb, count))
        else:
            self.review_status.configure(text="没有记录签章。")
        self._update_apply_button()
        self._show_errors("部分工作簿未记录", errors)

    def _show_errors(self, title, errors):
        if errors:
            messagebox.showwarning(title, "\n".join("%s：%s" % (os.path.basename(path), error)
                                                   for path, error in errors), parent=self.window)

    def _run(self, work, label, finish):
        self.busy = True
        messages = queue.Queue()

        def runner():
            try:
                result = work(lambda text: messages.put(("status", text)))
                messages.put(("done", result))
            except Exception as exc:
                messages.put(("error", str(exc)))

        def poll():
            try:
                while True:
                    kind, data = messages.get_nowait()
                    if kind == "status":
                        label.configure(text=data)
                        continue
                    self.busy = False
                    if kind == "error":
                        messagebox.showerror("处理失败", data, parent=self.window)
                        finish(None)
                    else:
                        finish(data)
                    return
            except queue.Empty:
                self.window.after(80, poll)

        threading.Thread(target=runner, daemon=True).start()
        self.window.after(80, poll)
