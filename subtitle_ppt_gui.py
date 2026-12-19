import os
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

from subtitle_ppt_core import (
    DEFAULT_FONT_NAME,
    DEFAULT_FONT_PT,
    MAX_FONT_PT,
    MAX_HEIGHT_PADDING_LINES,
    MAX_SUBTITLE_LINES,
    MIN_FONT_PT,
    create_ppt_from_template_per_slide,
    get_slide_count,
    get_subtitle_line_count,
    normalize_subtitle_line_breaks,
    validate_output_path,
    validate_subtitle_numeric_options,
)

FONT_SIZE_OPTIONS = [
    str(MIN_FONT_PT), "22", "24", "26", "28", "30", "32", "34", "36",
    "38", "40", "44", "48", "52", "56", "60", str(MAX_FONT_PT)
]


class GenerationCompleteDialog(simpledialog.Dialog):
    def __init__(self, parent, output_path):
        self.output_folder = os.path.dirname(os.path.abspath(output_path))
        super().__init__(parent, title="완료")

    def body(self, master):
        ttk.Label(master, text="PPT 생성이 완료되었습니다.", padding=(16, 14)).pack()

    def buttonbox(self):
        buttons = ttk.Frame(self, padding=(16, 0, 16, 14))
        buttons.pack()
        ttk.Button(buttons, text="저장 폴더 열기", command=self.open_folder).pack(side="left", padx=(0, 8))
        self.initial_focus = ttk.Button(buttons, text="확인", command=self.cancel, default="active")
        self.initial_focus.pack(side="left")
        self.bind("<Return>", self.cancel)
        self.bind("<Escape>", self.cancel)

    def open_folder(self):
        try:
            if sys.platform == "win32":
                os.startfile(self.output_folder)
            else:
                opener = "open" if sys.platform == "darwin" else "xdg-open"
                subprocess.Popen([opener, self.output_folder])
        except OSError:
            messagebox.showerror("폴더 열기 실패", "PPT는 저장됐지만 저장 폴더를 열 수 없습니다.", parent=self)
            return
        self.cancel()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("방송 자막 PPT 생성기 - 슬라이드별 자막 입력형")
        self.geometry("820x540")
        self.resizable(True, True)

        self.var_template = tk.StringVar(value="")
        self.var_auto_height = tk.BooleanVar(value=True)
        self.var_height_padding_lines = tk.StringVar(value="0")
        self.var_font_size = tk.StringVar(value=f"{DEFAULT_FONT_PT:g}")
        self.var_subtitle_position = tk.StringVar(value="left")
        self.var_current_slide = tk.StringVar(value="1")
        self.var_slide_status = tk.StringVar(value="슬라이드 1 / 1")
        self.var_created_status = tk.StringVar(value="입력된 자막 슬라이드 수: 0")

        self.subtitles_by_slide = {1: ""}
        self.previous_slide_no = 1
        self.is_loading_text = False

        self._build_ui()

    @property
    def slide_count(self):
        return len(self.subtitles_by_slide)

    def _build_ui(self):
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        template_title_row = ttk.Frame(root)
        template_title_row.pack(fill="x")
        ttk.Label(template_title_row, text="템플릿 PPT").pack(side="left")
        tk.Label(
            template_title_row,
            text=">>> ※ 주의: 템플릿 ppt는 슬라이드가 1개뿐인 파일이어야 합니다",
            fg="red",
        ).pack(side="left", padx=(10, 0))

        row1 = ttk.Frame(root)
        row1.pack(fill="x", pady=(4, 12))
        ttk.Entry(row1, textvariable=self.var_template).pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(row1, text="찾아보기", command=self.browse_template).pack(side="left")

        title_row = ttk.Frame(root)
        title_row.pack(fill="x")

        ttk.Label(title_row, text="자막 문구").pack(side="left")
        ttk.Label(title_row, text=f"(1~{MAX_SUBTITLE_LINES}줄)").pack(side="left", padx=(6, 0))
        ttk.Label(title_row, text="|").pack(side="left", padx=8)

        ttk.Label(title_row, text="현재 슬라이드").pack(side="left", padx=(0, 6))
        self.slide_selector = ttk.Combobox(
            title_row,
            textvariable=self.var_current_slide,
            values=["1"],
            width=8,
            state="readonly",
        )
        self.slide_selector.pack(side="left")
        self.slide_selector.bind("<<ComboboxSelected>>", self.on_slide_changed)

        ttk.Button(title_row, text="슬라이드 추가", command=self.add_slide_slot).pack(side="left", padx=(10, 0))
        ttk.Button(title_row, text="슬라이드 삭제", command=self.delete_slide_slot).pack(side="left", padx=(6, 0))

        ttk.Label(title_row, textvariable=self.var_slide_status).pack(side="left", padx=(12, 0))
        ttk.Label(title_row, text="|").pack(side="left", padx=8)
        ttk.Label(title_row, textvariable=self.var_created_status).pack(side="left")

        self.text_input = tk.Text(root, height=8, font=(DEFAULT_FONT_NAME, 12))
        self.text_input.pack(fill="both", expand=True, pady=(6, 12))
        self.text_input.bind("<<Modified>>", self.on_text_changed)

        row_font = ttk.Frame(root)
        row_font.pack(fill="x", pady=(0, 10))
        ttk.Label(row_font, text="폰트 종류").pack(side="left")
        ttk.Label(row_font, text=DEFAULT_FONT_NAME).pack(side="left", padx=(8, 16))

        ttk.Label(row_font, text=f"폰트 크기 ({MIN_FONT_PT}~{MAX_FONT_PT}pt)").pack(side="left")
        self.font_size_combo = ttk.Combobox(
            row_font,
            textvariable=self.var_font_size,
            values=FONT_SIZE_OPTIONS,
            width=10,
            state="normal",
        )
        self.font_size_combo.pack(side="left", padx=(8, 0))

        position_group = ttk.Frame(row_font)
        position_group.pack(side="right", padx=(12, 4))
        ttk.Label(position_group, text="자막 위치").pack(side="left")
        for label, value in (("좌측", "left"), ("중앙", "center")):
            ttk.Radiobutton(
                position_group, text=label, value=value, variable=self.var_subtitle_position,
            ).pack(side="left", padx=(12, 0))

        row2 = ttk.Frame(root)
        row2.pack(fill="x", pady=(0, 12))
        ttk.Checkbutton(
            row2,
            text="줄 수에 따라 높이 자동 조절",
            variable=self.var_auto_height,
        ).pack(side="left")
        ttk.Label(row2, text=f"자막 하단 여백 (0~{MAX_HEIGHT_PADDING_LINES}줄)").pack(side="left", padx=(16, 6))
        self.height_padding_entry = ttk.Entry(row2, textvariable=self.var_height_padding_lines, width=10)
        self.height_padding_entry.pack(side="left")
        self.var_auto_height.trace_add("write", self._update_height_padding_state)
        self._update_height_padding_state()

        btns = ttk.Frame(root)
        btns.pack(fill="x", pady=(12, 8))
        ttk.Button(btns, text="PPT 생성", command=self.generate).pack(side="left")

        help_text = (
            "선택한 자막 위치는 모든 슬라이드에 적용됩니다.\n"
            f"- 한 슬라이드에 자막을 1~{MAX_SUBTITLE_LINES}줄까지 입력할 수 있습니다.\n"
            "- 현재 슬라이드 번호를 바꾸면 그 슬라이드에 저장된 자막이 다시 표시됩니다.\n"
            "- 슬라이드 추가 버튼으로 자막 입력 슬롯을 더 만들 수 있고, 저장 시 실제 PPT에도 새 슬라이드가 추가됩니다.\n"
            "- 슬라이드 삭제 버튼으로 현재 선택한 슬라이드를 제거할 수 있습니다.\n"
            "- 상단의 '입력된 자막 슬라이드 수'는 실제로 자막 문구가 들어간 슬라이드 개수를 보여줍니다.\n"
        )
        ttk.Label(root, text=help_text, justify="left").pack(anchor="w", pady=(10, 0))

        self.load_slide_text(1)
        self.refresh_slide_ui()

    def _update_height_padding_state(self, *_):
        state = "normal" if self.var_auto_height.get() else "disabled"
        self.height_padding_entry.configure(state=state)

    def browse_template(self):
        path = filedialog.askopenfilename(
            filetypes=[("PowerPoint 파일", "*.pptx")],
            title="템플릿 PPT 선택",
        )
        if not path:
            return

        try:
            slide_count = get_slide_count(path)
        except Exception as e:
            messagebox.showerror("오류", f"템플릿을 읽을 수 없습니다.\n{e}")
            return

        if slide_count <= 0:
            messagebox.showerror("오류", "템플릿 PPT에 슬라이드가 없습니다.")
            return

        if slide_count != 1:
            messagebox.showerror(
                "오류",
                f"템플릿 PPT는 슬라이드가 1개인 파일만 사용할 수 있습니다.\n선택한 파일의 슬라이드 수: {slide_count}개"
            )
            return

        self.save_slide_text(self.previous_slide_no)
        self.var_template.set(path)
        self.refresh_slide_ui()

    def refresh_slide_ui(self) -> int:
        if len(self.slide_selector["values"]) != self.slide_count:
            self.slide_selector["values"] = [str(i) for i in range(1, self.slide_count + 1)]
        current = self.get_current_slide_number()
        self.var_slide_status.set(f"슬라이드 {current} / {self.slide_count}")

        return self.refresh_created_status()

    def refresh_created_status(self) -> int:
        created_count = sum(1 for v in self.subtitles_by_slide.values() if str(v).strip())
        self.var_created_status.set(f"입력된 자막 슬라이드 수: {created_count}")
        return created_count

    def get_current_slide_number(self):
        value = self.var_current_slide.get()
        try:
            slide_no = int(value)
        except ValueError:
            return 1
        return min(max(slide_no, 1), self.slide_count)

    def save_slide_text(self, slide_no):
        if slide_no < 1 or slide_no > self.slide_count:
            return
        text = self.text_input.get("1.0", "end-1c")
        self.subtitles_by_slide[slide_no] = normalize_subtitle_line_breaks(text).strip("\n")

    def load_slide_text(self, slide_no):
        if slide_no < 1 or slide_no > self.slide_count:
            return
        text = self.subtitles_by_slide.get(slide_no, "")
        self.is_loading_text = True
        try:
            self.text_input.delete("1.0", "end")
            self.text_input.insert("1.0", text)
        finally:
            self.text_input.edit_modified(False)
            self.is_loading_text = False

    def on_slide_changed(self, event=None):
        new_slide_no = self.get_current_slide_number()
        old_slide_no = self.previous_slide_no

        self.save_slide_text(old_slide_no)
        self.load_slide_text(new_slide_no)
        self.previous_slide_no = new_slide_no
        self.refresh_slide_ui()

    def on_text_changed(self, event=None):
        if self.is_loading_text or not self.text_input.edit_modified():
            return
        self.text_input.edit_modified(False)

        current_slide_no = self.previous_slide_no
        text = self.text_input.get("1.0", "end-1c")
        previous_text = self.subtitles_by_slide.get(current_slide_no, "")
        if text == previous_text:
            return

        if get_subtitle_line_count(text) > MAX_SUBTITLE_LINES:
            self.load_slide_text(current_slide_no)
            self.text_input.mark_set("insert", "end-1c")
            self.bell()
            return

        self.subtitles_by_slide[current_slide_no] = text
        if bool(previous_text.strip()) != bool(text.strip()):
            self.refresh_created_status()

    def add_slide_slot(self):
        self.save_slide_text(self.previous_slide_no)
        new_slide_no = self.slide_count + 1
        self.subtitles_by_slide[new_slide_no] = ""
        self.var_current_slide.set(str(new_slide_no))
        self.load_slide_text(new_slide_no)
        self.previous_slide_no = new_slide_no
        self.refresh_slide_ui()

    def delete_slide_slot(self):
        current_slide_no = self.get_current_slide_number()
        self.save_slide_text(self.previous_slide_no)

        if self.slide_count <= 1:
            self.refresh_slide_ui()
            messagebox.showwarning("안내", "마지막 슬라이드는 삭제할 수 없습니다.")
            return

        confirmed = messagebox.askyesno(
            "슬라이드 삭제",
            f"슬라이드 {current_slide_no}를 삭제하시겠습니까?"
        )
        if not confirmed:
            self.refresh_slide_ui()
            return

        last_slide_no = self.slide_count
        for slide_no in range(current_slide_no, last_slide_no):
            self.subtitles_by_slide[slide_no] = self.subtitles_by_slide[slide_no + 1]
        del self.subtitles_by_slide[last_slide_no]

        next_slide_no = min(current_slide_no, self.slide_count)
        self.var_current_slide.set(str(next_slide_no))
        self.load_slide_text(next_slide_no)
        self.previous_slide_no = next_slide_no
        self.refresh_slide_ui()

    def generate(self):
        template_path = self.var_template.get().strip()
        if not template_path:
            messagebox.showerror("오류", "템플릿 PPT를 선택하세요.")
            return

        self.save_slide_text(self.previous_slide_no)
        filled_slide_count = self.refresh_slide_ui()
        if filled_slide_count == 0:
            messagebox.showerror("입력 오류", "자막이 입력되지 않았습니다.")
            return

        for slide_no, subtitle in self.subtitles_by_slide.items():
            if get_subtitle_line_count(subtitle) > MAX_SUBTITLE_LINES:
                messagebox.showerror(
                    "오류",
                    f"슬라이드 {slide_no}의 자막은 최대 {MAX_SUBTITLE_LINES}줄까지만 입력할 수 있습니다.",
                )
                return

        font_size_text = self.var_font_size.get().strip()
        if not font_size_text:
            messagebox.showerror("오류", "폰트 크기를 입력하세요.")
            return

        try:
            font_size_value = float(font_size_text)
        except ValueError:
            messagebox.showerror("오류", "폰트 크기는 숫자로 입력하세요.")
            return

        auto_height = self.var_auto_height.get()
        height_padding_lines_value = 0.0
        if auto_height:
            try:
                height_padding_lines_value = float(self.var_height_padding_lines.get())
            except ValueError:
                messagebox.showerror("오류", "자막 하단 여백은 숫자로 입력하세요.")
                return

        try:
            validate_subtitle_numeric_options(font_size_value, height_padding_lines_value)
        except ValueError as e:
            messagebox.showerror("오류", str(e))
            return

        output_path = filedialog.asksaveasfilename(
            title="다른 이름으로 저장",
            defaultextension=".pptx",
            filetypes=[("PowerPoint 파일", "*.pptx")],
            initialfile="subtitle_from_template.pptx",
        )
        if not output_path:
            return

        try:
            validate_output_path(template_path, output_path)
        except (ValueError, OSError) as e:
            messagebox.showerror("저장 오류", str(e))
            return

        try:
            result = create_ppt_from_template_per_slide(
                template_path=template_path,
                output_path=output_path,
                subtitles_by_slide=self.subtitles_by_slide,
                font_size_pt=font_size_value,
                auto_height=auto_height,
                height_padding_lines=height_padding_lines_value,
                subtitle_position=self.var_subtitle_position.get(),
            )
        except Exception as e:
            messagebox.showerror("생성 실패", str(e))
            return

        GenerationCompleteDialog(self, result["output_path"])

if __name__ == "__main__":
    app = App()
    app.mainloop()
