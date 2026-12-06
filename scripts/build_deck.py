# /// script
# requires-python = ">=3.11"
# dependencies = ["python-pptx==1.0.2", "pillow>=11"]
# ///
"""ピッチ用の pptx を、スライドの中身を書いた JSON(spec)から組み立てる。

使い方: uv run build_deck.py <spec.json> [--check]
  --check を付けると pptx は書かず、点検結果と所要時間だけ出す。

Google スライドへ取り込む前提なので、文字はすべて編集できるテキストボックスで置く。
spec の書き方は SKILL.md の「spec の書き方」を見る。
"""

import argparse
import json
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN = 0.9
CONTENT_W = SLIDE_W - 2 * MARGIN
POINTS_PER_INCH = 72
LINE_SPACING = 1.15

SIZE_STATEMENT = 66
SIZE_STATEMENT_LARGE = 80
SIZE_SIDE = 44
SIZE_SIDE_LARGE = 54
SIZE_TITLE = 36
SIZE_NUMBER = 150
SIZE_STEP = 24
SIZE_STEP_WIDE = 28
SIZE_STEP_SMALL = 18
SIZE_QUESTION = 28
MAX_WIDE_STEPS = 4
# この幅(全角の文字数)までの行なら、大きい字でも折り返さない
LARGE_STATEMENT_MAX_WIDTH = 10
LARGE_SIDE_MAX_WIDTH = 7
SIDE_TEXT_W = 5.4
TITLE_W = CONTENT_W - 1.6
HALF_WIDTH_RATIO = 0.55

# 台本の所要時間は文字数から出す(日本語の発表は 1 分 300 字前後)。1 枚ごとに間を足す
SPEECH_CHARS_PER_SECOND = 5.0
PAUSE_SECONDS = 2
# 本編 1 枚に載せる文字数の目安。超えたら「文字が多い」と知らせる
BODY_TEXT_LIMIT = 30

HEADER_LOGO_HEIGHT = 0.5
BIG_LOGO_HEIGHT = 1.0
# ロゴの高さ 1 in あたりの、続ける文字(wordmark)の大きさと位置
WORDMARK_FONT_PT = 43
WORDMARK_GAP = 0.1
WORDMARK_TOP = 0.37
WORDMARK_CHAR_W = 0.6
BAR_SIZE = (1.6, 0.14)
# Drive への取り込みで扱える大きさに収めるため、貼る画像の長辺を抑える
MAX_IMAGE_EDGE = 1400
DARK_PIXEL_LUMINANCE = 128

DEFAULT_THEME = {
    "font": "Noto Sans JP",
    "ink": "#1F2A44",
    "accent": "#F2A900",
    "muted": "#4A5568",
    "panel": "#EEF1F5",
    "on_dark_muted": "#C3CAD6",
}
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


class SpecError(Exception):
    """spec の書き方が間違っていて、組み立てを続けられない。"""


def rgb(value):
    return RGBColor.from_string(value.lstrip("#").upper())


def text_width(line):
    """行の幅を全角の文字数で返す。半角の英数字は細いので割り引く。"""
    return sum(HALF_WIDTH_RATIO if character.isascii() else 1 for character in line)


def longest_line(text):
    return max(text_width(line) for line in text.split("\n"))


def fits(text, size, box_width):
    return longest_line(text) * size / POINTS_PER_INCH <= box_width


def text_height(text, size):
    """改行を数えて、その文字の大きさで必要な高さ(in)を返す。"""
    return (text.count("\n") + 1) * size * LINE_SPACING / POINTS_PER_INCH


def speech_seconds(script):
    spoken = script.replace(" ", "").replace("\n", "")
    return round(len(spoken) / SPEECH_CHARS_PER_SECOND) + PAUSE_SECONDS


class Builder:
    def __init__(self, spec_path):
        if not spec_path.is_file():
            raise SpecError(f"spec が見つかりません: {spec_path}")
        self.base = spec_path.parent
        try:
            spec = json.loads(spec_path.read_text())
        except json.JSONDecodeError as error:
            raise SpecError(
                f"{spec_path.name} を JSON として読めません: {error}"
            ) from error
        self.slides_spec = spec.get("slides") or []
        if not self.slides_spec:
            raise SpecError("slides が空です")
        theme = {**DEFAULT_THEME, **spec.get("theme", {})}
        self.font = theme["font"]
        self.ink = rgb(theme["ink"])
        self.accent = rgb(theme["accent"])
        self.muted = rgb(theme["muted"])
        self.panel = rgb(theme["panel"])
        self.on_dark_muted = rgb(theme["on_dark_muted"])
        self.wordmark = theme.get("wordmark", "")
        self.cache = self.base / ".deck-cache"
        self.logo = self.path(theme.get("logo"))
        self.logo_on_dark = self.path(theme.get("logo_on_dark"))
        if self.logo and not self.logo_on_dark:
            self.logo_on_dark = self.make_on_dark_logo()
        self.corner_logo = self.path(theme.get("corner_logo"))
        self.output = self.base / spec.get("output", "out/deck.pptx")

        self.prs = Presentation()
        self.prs.slide_width = Inches(SLIDE_W)
        self.prs.slide_height = Inches(SLIDE_H)
        self.blank = self.prs.slide_layouts[6]
        self.warnings = []
        self.rows = []
        self.body_seconds = 0
        self.current = 0

    # --- ファイル ---

    def path(self, value):
        if not value:
            return None
        resolved = (self.base / value).expanduser()
        if not resolved.is_file():
            raise SpecError(f"画像が見つかりません: {value}")
        return resolved

    def slim(self, path):
        """貼る前に画像を縮めて保存し、その保存先を返す。透過のない絵は減色して軽くする。"""
        self.cache.mkdir(parents=True, exist_ok=True)
        target = self.cache / f"{path.parent.name}_{path.stem}.png"
        with Image.open(path) as image:
            image.thumbnail((MAX_IMAGE_EDGE, MAX_IMAGE_EDGE), Image.LANCZOS)
            has_alpha = image.mode == "RGBA" and image.getextrema()[3][0] < 255
            if not has_alpha:
                image = image.convert("RGB").quantize(
                    colors=256, dither=Image.Dither.NONE
                )
            image.save(target, optimize=True)
        return target

    def make_on_dark_logo(self):
        """濃い背景に置くため、ロゴの暗い色だけ白にした版を作る(明るい差し色はそのまま)。"""
        self.cache.mkdir(parents=True, exist_ok=True)
        target = self.cache / f"{self.logo.stem}_on_dark.png"
        logo = Image.open(self.logo).convert("RGBA")
        is_dark = logo.convert("L").point(
            lambda value: 255 if value < DARK_PIXEL_LUMINANCE else 0
        )
        white = Image.new("RGBA", logo.size, (255, 255, 255, 255))
        white.putalpha(logo.getchannel("A"))
        Image.composite(white, logo, is_dark).save(target)
        return target

    # --- 部品 ---

    def warn(self, message):
        self.warnings.append(f"{self.current:02d}枚目: {message}")

    def check_fit(self, text, size, box_width, what):
        if not fits(text, size, box_width):
            limit = int(box_width * POINTS_PER_INCH / size)
            self.warn(
                f"{what}「{text.replace(chr(10), '/')}」が枠からはみ出します(1 行 全角{limit}字まで)"
            )

    def text(
        self,
        slide,
        box,
        text,
        size,
        color,
        bold=True,
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP,
        spacing=LINE_SPACING,
    ):
        left, top, width, height = box
        shape = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        frame = shape.text_frame
        frame.word_wrap = True
        frame.vertical_anchor = anchor
        for margin in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(frame, margin, 0)
        for index, line in enumerate(text.split("\n")):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = align
            paragraph.line_spacing = spacing
            run = paragraph.add_run()
            run.text = line
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = color
            run.font.name = self.font
            # python-pptx は欧文フォントしか設定しないので、和文側も同じ書体にそろえる
            run_properties = run._r.get_or_add_rPr()
            for tag in ("a:ea", "a:cs"):
                element = run_properties.find(qn(tag))
                if element is None:
                    element = run_properties.makeelement(qn(tag), {})
                    run_properties.append(element)
                element.set("typeface", self.font)
        return shape

    def box(self, slide, box, fill, line=None, shape_type=MSO_SHAPE.ROUNDED_RECTANGLE):
        left, top, width, height = box
        shape = slide.shapes.add_shape(
            shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
        )
        shape.shadow.inherit = False
        if fill is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = fill
        if line is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = line
            shape.line.width = Pt(2)
        if shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
            shape.adjustments[0] = 0.12
        return shape

    def bar(self, slide, left, top):
        self.box(
            slide, (left, top, *BAR_SIZE), self.accent, shape_type=MSO_SHAPE.RECTANGLE
        )

    def picture(self, slide, path, box):
        """box (left, top, width, height) に収まる最大の大きさで、中央に置く。"""
        left, top, width, height = box
        slimmed = self.slim(path)
        with Image.open(slimmed) as image:
            ratio = image.width / image.height
        if width / height > ratio:
            picture_h, picture_w = height, height * ratio
        else:
            picture_w, picture_h = width, width / ratio
        slide.shapes.add_picture(
            str(slimmed),
            Inches(left + (width - picture_w) / 2),
            Inches(top + (height - picture_h) / 2),
            Inches(picture_w),
            Inches(picture_h),
        )

    def lockup_width(self, height):
        if not self.logo:
            return 0
        with Image.open(self.logo) as image:
            logo_w = height * image.width / image.height
        if not self.wordmark:
            return logo_w
        text_w = text_width(self.wordmark) / HALF_WIDTH_RATIO * WORDMARK_CHAR_W
        return (
            logo_w
            + (WORDMARK_GAP + text_w * WORDMARK_FONT_PT / POINTS_PER_INCH) * height
        )

    def lockup(self, slide, left, top, height, dark=False):
        """ロゴを置く。wordmark があれば、ロゴのすぐ右に続けて書く。"""
        if not self.logo:
            return
        logo = self.slim(self.logo_on_dark if dark else self.logo)
        picture = slide.shapes.add_picture(
            str(logo), Inches(left), Inches(top), height=Inches(height)
        )
        if self.wordmark:
            text_left = left + picture.width / 914400 + WORDMARK_GAP * height
            self.text(
                slide,
                (text_left, top + WORDMARK_TOP * height, 6 * height, 0.7 * height),
                self.wordmark,
                WORDMARK_FONT_PT * height,
                WHITE if dark else self.ink,
                spacing=1.0,
            )

    def title(self, slide, text, size=SIZE_TITLE, color=None):
        self.check_fit(text, size, TITLE_W, "見出し")
        self.text(slide, (MARGIN, 1.05, TITLE_W, 0.9), text, size, color or self.ink)

    # --- スライド ---

    def new_slide(self, item, label, visible_text, dark=False, header=True):
        slide = self.prs.slides.add_slide(self.blank)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = self.ink if dark else WHITE
        is_appendix = bool(item.get("appendix"))
        is_hidden = is_appendix or bool(item.get("hidden"))
        self.add_logos(slide, dark, header, is_appendix)
        if is_hidden:
            slide._element.set("show", "0")
            seconds = None
        else:
            seconds = self.count_body_slide(item.get("script", ""), visible_text)
        self.write_notes(slide, item, seconds)
        self.rows.append((self.current, is_hidden, seconds, label.replace("\n", "")))
        return slide

    def add_logos(self, slide, dark, header, is_appendix):
        if self.corner_logo and not dark:
            slide.shapes.add_picture(
                str(self.slim(self.corner_logo)),
                Inches(SLIDE_W - 2.0),
                Inches(0.3),
                Inches(1.5),
            )
        if header:
            self.lockup(slide, MARGIN, 0.3, HEADER_LOGO_HEIGHT, dark=dark)
        if is_appendix:
            tag_left = MARGIN + self.lockup_width(HEADER_LOGO_HEIGHT) + 0.3
            self.text(slide, (tag_left, 0.44, 3, 0.4), "APPENDIX", 14, self.muted)

    def count_body_slide(self, script, visible_text):
        """表示するスライドの台本と文字数を点検し、所要時間(秒)を合計に足して返す。"""
        if not script:
            self.warn("台本(script)がありません")
        amount = len(visible_text.replace("\n", "").replace(" ", ""))
        if amount > BODY_TEXT_LIMIT:
            self.warn(
                f"スライドの文字が {amount} 字あります(目安 {BODY_TEXT_LIMIT} 字)。説明は台本に回す"
            )
        seconds = speech_seconds(script)
        self.body_seconds += seconds
        return seconds

    def write_notes(self, slide, item, seconds):
        notes = []
        if item.get("script"):
            notes.append(f"【台本】{item['script']}")
        if seconds is not None:
            notes.append(f"【目安】{seconds}秒")
        if item.get("source"):
            notes.append(f"【出典】{item['source']}")
        slide.notes_slide.notes_text_frame.text = "\n".join(notes)

    def slide_cover(self, item):
        title = item["title"]
        slide = self.new_slide(
            item, title, title + item.get("subtitle", ""), header=False
        )
        self.lockup(slide, MARGIN, 1.15, 1.3)
        has_image = bool(item.get("image"))
        text_w = 5.6 if has_image else CONTENT_W
        self.check_fit(title, SIZE_SIDE_LARGE, text_w, "表紙の題")
        self.text(
            slide,
            (MARGIN, 3.0, text_w, 2.2),
            title,
            SIZE_SIDE_LARGE,
            self.ink,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        self.bar(slide, MARGIN, 5.45)
        if item.get("subtitle"):
            self.text(
                slide,
                (MARGIN, 5.8, text_w, 0.6),
                item["subtitle"],
                24,
                self.muted,
                bold=False,
            )
        if has_image:
            self.picture(slide, self.path(item["image"]), (6.6, 1.3, 6.0, 5.2))

    def slide_statement(self, item):
        text = item["text"]
        dark = bool(item.get("dark"))
        big_logo = bool(item.get("big_logo"))
        slide = self.new_slide(item, text, text, dark=dark, header=not big_logo)
        side_image = self.path(item.get("side_image"))
        width = 8.4 if side_image else CONTENT_W
        is_short = longest_line(text) <= LARGE_STATEMENT_MAX_WIDTH and not side_image
        size = SIZE_STATEMENT_LARGE if is_short else SIZE_STATEMENT
        self.check_fit(text, size, width, "一言")
        height = text_height(text, size) + 0.2
        top = (SLIDE_H - height) / 2
        self.text(
            slide, (MARGIN, top, width, height), text, size, WHITE if dark else self.ink
        )
        if dark:
            self.bar(slide, MARGIN, top - 0.45)
        if side_image:
            self.picture(slide, side_image, (9.6, 2.0, 3.0, 3.0))
        if big_logo:
            left = SLIDE_W - MARGIN - self.lockup_width(BIG_LOGO_HEIGHT)
            self.lockup(slide, left, 5.7, BIG_LOGO_HEIGHT, dark=dark)

    def slide_image(self, item):
        text = item["text"]
        slide = self.new_slide(item, text, text)
        is_short = longest_line(text) <= LARGE_SIDE_MAX_WIDTH
        size = SIZE_SIDE_LARGE if is_short else SIZE_SIDE
        self.check_fit(text, size, SIDE_TEXT_W, "絵の横の一言")
        self.text(
            slide,
            (MARGIN, 1.2, SIDE_TEXT_W, 4.6),
            text,
            size,
            self.ink,
            anchor=MSO_ANCHOR.MIDDLE,
        )
        self.picture(slide, self.path(item["image"]), (6.5, 1.1, 6.0, 5.4))
        if item.get("caption"):
            self.text(
                slide,
                (6.5, 6.6, 6.0, 0.4),
                item["caption"],
                16,
                self.muted,
                bold=False,
                align=PP_ALIGN.RIGHT,
            )

    def slide_figure(self, item):
        slide = self.new_slide(item, item["title"], item["title"])
        self.title(slide, item["title"])
        self.picture(slide, self.path(item["image"]), (MARGIN, 1.95, CONTENT_W, 5.05))

    def slide_number(self, item):
        number, caption = item["number"], item["caption"]
        slide = self.new_slide(item, f"{number} {caption}", number + caption)
        self.check_fit(number, SIZE_NUMBER, CONTENT_W, "大きい数字")
        self.check_fit(caption, SIZE_SIDE, CONTENT_W, "数字の下の一言")
        self.bar(slide, MARGIN, 1.45)
        self.text(
            slide,
            (MARGIN, 1.1, CONTENT_W, 2.9),
            number,
            SIZE_NUMBER,
            self.ink,
            anchor=MSO_ANCHOR.BOTTOM,
            spacing=1.0,
        )
        self.text(slide, (MARGIN, 4.2, CONTENT_W, 0.9), caption, SIZE_SIDE, self.ink)

    def slide_steps(self, item):
        steps = [
            (entry[0], entry[1] if len(entry) > 1 else None) for entry in item["items"]
        ]
        visible = item["title"] + "".join(main + (small or "") for main, small in steps)
        slide = self.new_slide(item, item["title"], visible)
        self.title(slide, item["title"])
        gap = 0.35
        count = len(steps)
        width = (CONTENT_W - gap * (count - 1)) / count
        inner = width - 0.16
        top, height = 2.9, 2.0
        # 5 段以上は箱が狭く、大きい字だと折り返す
        main_size = SIZE_STEP_WIDE if count <= MAX_WIDE_STEPS else SIZE_STEP
        for index, (main, small) in enumerate(steps):
            left = MARGIN + index * (width + gap)
            is_highlight = index == item.get("highlight")
            self.box(
                slide,
                (left, top, width, height),
                self.accent if is_highlight else self.panel,
            )
            self.check_fit(main, main_size, inner, "段の文字")
            self.text(
                slide,
                (left + 0.08, top + 0.2, inner, 1.1 if small else 1.6),
                main,
                main_size,
                self.ink,
                align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE,
                spacing=1.05,
            )
            if small:
                self.check_fit(small, SIZE_STEP_SMALL, inner, "段の小さい文字")
                self.text(
                    slide,
                    (left + 0.08, top + 1.3, inner, 0.6),
                    small,
                    SIZE_STEP_SMALL,
                    self.ink if is_highlight else self.muted,
                    bold=False,
                    align=PP_ALIGN.CENTER,
                )
            if index < count - 1:
                self.text(
                    slide,
                    (left + width, top + 0.65, gap, 0.7),
                    "›",
                    32,
                    self.muted,
                    align=PP_ALIGN.CENTER,
                )

    def slide_points(self, item):
        """question が true のときは 1 行目が答えで、大きく太く見せる。"""
        question = bool(item.get("question"))
        lines = item["lines"]
        slide = self.new_slide(item, item["title"], item["title"] + "".join(lines))
        if question:
            self.title(slide, item["title"], SIZE_QUESTION, self.muted)
        else:
            self.title(slide, item["title"])
        top = 2.3
        for index, line in enumerate(lines):
            is_answer = question and index == 0
            size = SIZE_QUESTION if question else SIZE_SIDE
            if is_answer:
                size = SIZE_SIDE_LARGE
            self.check_fit(line, size, CONTENT_W, "答え" if is_answer else "箇条書き")
            height = text_height(line, size) + 0.25
            self.text(
                slide,
                (MARGIN, top, CONTENT_W, height),
                line,
                size,
                self.ink,
                bold=is_answer or not question,
            )
            top += height + (0.35 if is_answer else 0.15)

    def slide_team(self, item):
        names = item.get("names", [])
        slide = self.new_slide(item, item["title"], item["title"], header=False)
        self.check_fit(item["title"], SIZE_STATEMENT, CONTENT_W, "チームの一言")
        self.text(
            slide,
            (MARGIN, 1.7, CONTENT_W, 1.4),
            item["title"],
            SIZE_STATEMENT,
            self.ink,
        )
        if names:
            name_w = CONTENT_W / len(names)
            for index, name in enumerate(names):
                # 氏名は姓と名の間で 2 行に折れてよいので、はみ出しの点検はしない
                self.text(
                    slide,
                    (MARGIN + index * name_w, 3.7, name_w - 0.2, 0.9),
                    name,
                    22,
                    self.ink,
                )
        self.lockup(slide, MARGIN, 5.2, 0.9)

    def build(self):
        for index, item in enumerate(self.slides_spec, 1):
            self.current = index
            kind = item.get("type")
            handler = getattr(self, f"slide_{kind}", None)
            if handler is None:
                raise SpecError(f"{index}枚目: type「{kind}」は使えません")
            try:
                handler(item)
            except KeyError as error:
                raise SpecError(
                    f"{index}枚目({kind}): {error.args[0]} がありません"
                ) from error

    def save(self):
        self.output.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(self.output)

    def report(self, saved):
        for number, hidden, seconds, label in self.rows:
            mark = "(非表示)" if hidden else f"{seconds:>3}秒"
            print(f"{number:02d} {mark} {label}")
        visible = sum(1 for row in self.rows if not row[1])
        minutes, seconds = divmod(self.body_seconds, 60)
        print(
            f"\n表示 {visible} 枚 / 非表示 {len(self.rows) - visible} 枚 / "
            f"台本の合計 {minutes}分{seconds}秒"
        )
        if self.warnings:
            print(f"\n直したほうがよい所 {len(self.warnings)} 件:")
            for warning in self.warnings:
                print(f"  - {warning}")
        else:
            print("\nはみ出し・文字の多さ・台本の抜けは見つかりませんでした。")
        if saved:
            print(f"\n→ {self.output}")


def main():
    parser = argparse.ArgumentParser(
        description="spec(JSON)からピッチの pptx を組み立てる"
    )
    parser.add_argument("spec", type=Path)
    parser.add_argument(
        "--check", action="store_true", help="pptx を書かず、点検だけする"
    )
    arguments = parser.parse_args()
    try:
        builder = Builder(arguments.spec.resolve())
        builder.build()
    except SpecError as error:
        print(f"spec の誤り: {error}", file=sys.stderr)
        return 1
    if not arguments.check:
        builder.save()
    builder.report(saved=not arguments.check)
    return 0


if __name__ == "__main__":
    sys.exit(main())
