import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from subtitle_ppt_core import (
    MAX_SUBTITLE_LINES,
    create_ppt_from_template_per_slide,
    get_slide_count,
    get_subtitle_line_count,
)

FONT_SIZE_OPTIONS = [
    "20", "22", "24", "26", "28", "30", "32", "34", "36",
    "38", "40", "44", "48", "52", "56", "60", "64", "72"
]

DEFAULT_FONT_NAME = "KoPub돋움체 Bold" # 폰트 기본값

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("방송 자막 PPT 생성기 - 슬라이드별 자막 입력형")
        self.geometry("820x540")
        self.resizable(True, True)

        self.var_template = tk.StringVar(value="")
        self.var_auto_height = tk.BooleanVar(value=True)
        self.var_height_padding_lines = tk.StringVar(value="0")
        self.var_font_name = tk.StringVar(value=DEFAULT_FONT_NAME)
        self.var_font_size = tk.StringVar(value="28")
        self.var_current_slide = tk.StringVar(value="1")
        self.var_slide_status = tk.StringVar(value="슬라이드 1 / 1")
        self.var_created_status = tk.StringVar(value="입력된 자막 슬라이드 수: 0")

        self.slide_count = 1
        self.template_slide_count = 1
        self.subtitles_by_slide = {1: ""}
        self.previous_slide_no = 1
        self.is_loading_text = False

        self._build_ui()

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
        ttk.Label(title_row, text=f"(최대 {MAX_SUBTITLE_LINES}줄)").pack(side="left", padx=(6, 0))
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
        self.text_input.bind("<KeyRelease>", self.on_text_changed)

        row_font = ttk.Frame(root)
        row_font.pack(fill="x", pady=(0, 10))
        ttk.Label(row_font, text="폰트 종류").pack(side="left")
        self.font_name_combo = ttk.Combobox(
            row_font,
            textvariable=self.var_font_name,
            values=(DEFAULT_FONT_NAME,),
            width=24,
            state="readonly",
        )
        self.font_name_combo.pack(side="left", padx=(8, 16))

        ttk.Label(row_font, text="폰트 크기").pack(side="left")
        self.font_size_combo = ttk.Combobox(
            row_font,
            textvariable=self.var_font_size,
            values=FONT_SIZE_OPTIONS,
            width=10,
            state="normal",
        )
        self.font_size_combo.pack(side="left", padx=(8, 0))

        row2 = ttk.Frame(root)
        row2.pack(fill="x", pady=(0, 12))
        ttk.Checkbutton(
            row2,
            text="줄 수에 따라 높이 자동 조절",
            variable=self.var_auto_height,
        ).pack(side="left")
        ttk.Label(row2, text="자막 하단 여백").pack(side="left", padx=(16, 6))
        ttk.Entry(row2, textvariable=self.var_height_padding_lines, width=10).pack(side="left")

        btns = ttk.Frame(root)
        btns.pack(fill="x", pady=(12, 8))
        ttk.Button(btns, text="PPT 생성", command=self.generate).pack(side="left")

        help_text = (
            "이 버전은 슬라이드 1개짜리 템플릿만 사용할 수 있습니다.\n"
            "- 현재 슬라이드 번호를 바꾸면 그 슬라이드에 저장된 자막이 다시 표시됩니다.\n"
            "- 슬라이드 추가 버튼으로 자막 입력 슬롯을 더 만들 수 있고, 저장 시 실제 PPT에도 새 슬라이드가 추가됩니다.\n"
            "- 슬라이드 삭제 버튼으로 현재 선택한 슬라이드를 제거할 수 있습니다.\n"
            "- 상단의 '입력된 자막 슬라이드 수'는 실제로 자막 문구가 들어간 슬라이드 개수를 보여줍니다.\n"
        )
        ttk.Label(root, text=help_text, justify="left").pack(anchor="w", pady=(10, 0))

        self.refresh_slide_ui()
        self.load_slide_text(1)
        self.apply_editor_font_preview()

    def apply_editor_font_preview(self):
        font_name = self.var_font_name.get().strip() or DEFAULT_FONT_NAME
        try:
            self.text_input.configure(font=(font_name, 12))
        except Exception:
            self.text_input.configure(font=(DEFAULT_FONT_NAME, 12))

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

        old_data = dict(self.subtitles_by_slide)
        self.template_slide_count = 1
        self.slide_count = 1
        self.subtitles_by_slide = {1: old_data.get(1, "")}

        self.previous_slide_no = 1
        self.var_current_slide.set("1")
        self.refresh_slide_ui()
        self.load_slide_text(1)

    def refresh_slide_ui(self):
        self.slide_selector["values"] = [str(i) for i in range(1, self.slide_count + 1)]
        current = self.get_current_slide_number()
        self.var_slide_status.set(f"슬라이드 {current} / {self.slide_count}")

        created_count = sum(1 for v in self.subtitles_by_slide.values() if str(v).strip())
        self.var_created_status.set(f"입력된 자막 슬라이드 수: {created_count}")

    def get_current_slide_number(self):
        try:
            slide_no = int(self.var_current_slide.get())
        except Exception:
            slide_no = 1

        if slide_no < 1:
            slide_no = 1
        if slide_no > self.slide_count:
            slide_no = self.slide_count
        return slide_no

    def save_slide_text(self, slide_no):
        if slide_no < 1 or slide_no > self.slide_count:
            return
        text = self.text_input.get("1.0", "end").strip("\n")
        self.subtitles_by_slide[slide_no] = text
        self.refresh_slide_ui()

    def load_slide_text(self, slide_no):
        if slide_no < 1 or slide_no > self.slide_count:
            return
        text = self.subtitles_by_slide.get(slide_no, "")
        self.is_loading_text = True
        self.text_input.delete("1.0", "end")
        self.text_input.insert("1.0", text)
        self.is_loading_text = False
        self.refresh_slide_ui()

    def on_slide_changed(self, event=None):
        new_slide_no = self.get_current_slide_number()
        old_slide_no = self.previous_slide_no

        self.save_slide_text(old_slide_no)
        self.load_slide_text(new_slide_no)
        self.previous_slide_no = new_slide_no

    def on_text_changed(self, event=None):
        if self.is_loading_text:
            return

        current_slide_no = self.get_current_slide_number()
        text = self.text_input.get("1.0", "end-1c")
        if get_subtitle_line_count(text) > MAX_SUBTITLE_LINES:
            previous_text = self.subtitles_by_slide.get(current_slide_no, "")
            self.is_loading_text = True
            self.text_input.delete("1.0", "end")
            self.text_input.insert("1.0", previous_text)
            self.text_input.mark_set("insert", "end-1c")
            self.is_loading_text = False
            self.bell()
            return

        self.subtitles_by_slide[current_slide_no] = text
        self.refresh_slide_ui()

    def add_slide_slot(self):
        self.save_slide_text(self.previous_slide_no)
        self.slide_count += 1
        self.subtitles_by_slide[self.slide_count] = ""
        self.var_current_slide.set(str(self.slide_count))
        self.refresh_slide_ui()
        self.load_slide_text(self.slide_count)
        self.previous_slide_no = self.slide_count

    def delete_slide_slot(self):
        current_slide_no = self.get_current_slide_number()
        self.save_slide_text(self.previous_slide_no)

        if self.slide_count <= 1:
            messagebox.showwarning("안내", "마지막 슬라이드는 삭제할 수 없습니다.")
            return

        confirmed = messagebox.askyesno(
            "슬라이드 삭제",
            f"슬라이드 {current_slide_no}를 삭제하시겠습니까?"
        )
        if not confirmed:
            return

        new_subtitles = {}
        new_index = 1
        for old_index in range(1, self.slide_count + 1):
            if old_index == current_slide_no:
                continue
            new_subtitles[new_index] = self.subtitles_by_slide.get(old_index, "")
            new_index += 1

        self.subtitles_by_slide = new_subtitles
        self.slide_count -= 1

        next_slide_no = min(current_slide_no, self.slide_count)
        self.var_current_slide.set(str(next_slide_no))
        self.refresh_slide_ui()
        self.load_slide_text(next_slide_no)
        self.previous_slide_no = next_slide_no

    def generate(self):
        template_path = self.var_template.get().strip()
        if not template_path:
            messagebox.showerror("오류", "템플릿 PPT를 선택하세요.")
            return

        self.save_slide_text(self.previous_slide_no)

        invalid_slide_numbers = [
            slide_no
            for slide_no, subtitle in self.subtitles_by_slide.items()
            if get_subtitle_line_count(subtitle) > MAX_SUBTITLE_LINES
        ]
        if invalid_slide_numbers:
            messagebox.showerror(
                "오류",
                f"슬라이드 {invalid_slide_numbers[0]}의 자막은 "
                f"최대 {MAX_SUBTITLE_LINES}줄까지만 입력할 수 있습니다.",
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

        if font_size_value <= 0:
            messagebox.showerror("오류", "폰트 크기는 0보다 커야 합니다.")
            return

        try:
            height_padding_lines_value = float(self.var_height_padding_lines.get())
        except ValueError:
            messagebox.showerror("오류", "자막 하단 여백은 숫자로 입력하세요.")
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
            result = create_ppt_from_template_per_slide(
                template_path=template_path,
                output_path=output_path,
                subtitles_by_slide=self.subtitles_by_slide,
                font_size_pt=font_size_value,
                auto_height=bool(self.var_auto_height.get()),
                height_padding_lines=height_padding_lines_value,
            )
        except Exception as e:
            messagebox.showerror("생성 실패", str(e))
            return

        messagebox.showinfo(
            "완료",
            "PPT 생성 완료:\n"
            f"{result['output_path']}"
        )

if __name__ == "__main__":
    app = App()
    app.mainloop()
