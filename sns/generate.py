"""投稿管理.xlsx から、Instagram用の画像・縦動画・投稿文をまとめて作る。

python generate.py            状態が「確認済み」の行をすべて作る
python generate.py --no 1 3   状態に関係なく No を指定して作る(試し作り用)
python generate.py --no-video 動画を作らず画像だけにする
"""
import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import budoux
from openpyxl import load_workbook
from PIL import Image, ImageColor, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
FONTS = [
    "C:/Windows/Fonts/YuGothB.ttc", "C:/Windows/Fonts/meiryob.ttc",
    "/System/Library/Fonts/ヒラギノ角ゴシック W7.ttc", "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
]
INK, PAPER = "#17211B", "#F7F8F4"
NO_HEAD = "、。，．！？」』）)ー…・:;,.!?っゃゅょッャュョ"  # 行頭に置かない文字
NO_TAIL = "「『（("  # 行末に置かない文字
REQUIRED = ["表紙タイトル", "手順1", "まとめ"]
FPS, FADE = 30, 0.35
PHRASES = budoux.load_default_japanese_parser()


def find_font():
    for f in FONTS:
        if Path(f).exists():
            return f
    sys.exit("日本語の太字フォントが見つかりません。generate.py の FONTS にフォントの場所を足してください。")


def tokens(para, font, width):
    """文節ごとに区切る。1行に入らない文節だけ、文字単位(英数字はまとめて)に分ける。"""
    for phrase in PHRASES.parse(para):
        if font.getlength(phrase.rstrip()) <= width:
            yield phrase
        else:
            yield from re.findall(r"[!-~]+|.", phrase)


def wrap(text, font, width):
    lines = []
    for para in text.split("\n"):
        line = ""
        for tok in tokens(para, font, width):
            if line and font.getlength((line + tok).rstrip()) > width and tok[0] not in NO_HEAD:
                carry = ""
                while len(line) > 1 and line[-1] in NO_TAIL:
                    carry, line = line[-1] + carry, line[:-1]
                lines.append(line.rstrip())
                line = carry + tok.lstrip()
            else:
                line += tok
        lines.append(line.rstrip())
    return lines


class Slide:
    """1枚分の描画。動画では画面の右端と下部がアプリのボタンに隠れるので余白を広く取る。"""

    def __init__(self, size, bg, font_path):
        self.w, self.h = size
        self.vertical = self.h > 1500
        self.left, self.right = 90, self.w - (170 if self.vertical else 90)
        self.top, self.bottom = (260, 1480) if self.vertical else (110, self.h - 110)
        self.width = self.right - self.left
        self.img = Image.new("RGB", size, bg)
        self.d = ImageDraw.Draw(self.img)
        self.font_path = font_path

    def font(self, size):
        return ImageFont.truetype(self.font_path, size)

    def fit(self, text, size, max_h, min_size=36, keep_lines=False):
        """枠に収まる最大の文字サイズと折り返しを返す。"""
        while True:
            f = self.font(size)
            lines = wrap(text, f, self.width)
            fits = len(lines) * size * 1.4 <= max_h and all(f.getlength(x) <= self.width for x in lines)
            if keep_lines and size > 88 and len(lines) > text.count("\n") + 1:
                fits = False  # 入力どおりの改行に収まるまで、少しずつ縮める
            if fits or size <= min_size:
                return f, lines, fits
            size -= 4

    def text(self, y, text, size, color, max_h, keep_lines=False):
        f, lines, fits = self.fit(text, size, max_h, keep_lines=keep_lines)
        if not fits:
            raise ValueError(f"文章が長すぎて入りません: {text[:20]}…")
        for line in lines:
            self.d.text((self.left, y), line, font=f, fill=color)
            y += int(f.size * 1.4)
        return y

    def keys(self, y, text, size, fg, bg):
        """「Ctrl + E」をキーボードのキー風に描く。"""
        parts = [p for p in re.split(r"\s+\+\s+", text.strip()) if p]
        while True:
            f = self.font(size)
            pad, gap = int(size * .5), int(size * .95)
            boxes = [max(f.getlength(p) + pad * 2, size * 1.7) for p in parts]
            if sum(boxes) + gap * (len(parts) - 1) <= self.width or size <= 30:
                break
            size -= 4
        x, h = self.left, int(size * 1.75)
        for i, (p, bw) in enumerate(zip(parts, boxes)):
            if i:
                self.d.text((x - gap / 2, y + h / 2), "+", font=f, fill=bg, anchor="mm")
            self.d.rounded_rectangle((x, y, x + bw, y + h), int(size * .3), fill=bg)
            self.d.text((x + bw / 2, y + h / 2), p, font=f, fill=fg, anchor="mm")
            x += bw + gap
        return y + h

    def footer(self, left, right, color):
        f = self.font(34)
        self.d.text((self.left, self.bottom), left, font=f, fill=color, anchor="ls")
        self.d.text((self.right, self.bottom), right, font=f, fill=color, anchor="rs")


def make_slides(post, conf, size, font_path):
    main, accent, name = conf["メインカラー"], conf["アクセントカラー"], conf["アカウント名"]
    steps = [post[k] for k in ("手順1", "手順2", "手順3") if post[k]]
    total, slides = len(steps) + 2, []

    def new(bg, fg, page):
        s = Slide(size, bg, font_path)
        s.footer(name, "" if s.vertical else f"{page} / {total}", fg)
        return s

    s = new(main, "#FFFFFF", 1)
    y = s.top + (s.bottom - s.top) * .2
    y = s.text(y, post["表紙タイトル"], 124, "#FFFFFF", 540, keep_lines=True)
    if post["キー・関数"]:
        s.keys(y + 70, post["キー・関数"], 92, INK, accent)
    slides.append(s.img)

    for i, step in enumerate(steps, 1):
        s = new(PAPER, main, i + 1)
        s.d.text((s.left, s.top), str(i), font=s.font(240), fill=main, anchor="lt")
        s.text(s.top + 330, step, 84, INK, 480)
        if i == len(steps) and post["キー・関数"]:
            s.keys(s.bottom - 230, post["キー・関数"], 60, "#FFFFFF", main)
        slides.append(s.img)

    s = new(accent, INK, total)
    y = s.top + (s.bottom - s.top) * .2
    y = s.text(y, post["まとめ"], 88, INK, 540)
    s.text(y + 60, conf["最後の一言"], 48, INK, 150)
    slides.append(s.img)
    return slides


def seconds(texts):
    """読み終わる長さ。1秒に約8文字、最短2.2秒。"""
    return [max(2.2, 1.0 + len(t) / 8) for t in texts]


def find_ffmpeg():
    exe = shutil.which("ffmpeg")
    if exe:
        return exe
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception:
        sys.exit("ffmpeg がありません。pip install -r requirements.txt を実行するか、--no-video を付けてください。")


def make_video(ffmpeg, images, durations, out):
    cmd = [ffmpeg, "-y", "-loglevel", "error"]
    for img, sec in zip(images, durations):
        cmd += ["-loop", "1", "-framerate", str(FPS), "-t", f"{sec + FADE:.3f}", "-i", str(img)]
    cmd += ["-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo"]
    chain, prev, at = [], "0:v", 0.0
    for i in range(1, len(images)):
        at += durations[i - 1]
        chain.append(f"[{prev}][{i}:v]xfade=transition=slideleft:duration={FADE}:offset={at:.3f}[v{i}]")
        prev = f"v{i}"
    chain.append(f"[{prev}]format=yuv420p[out]")
    cmd += ["-filter_complex", ";".join(chain), "-map", "[out]", "-map", f"{len(images)}:a",
            "-t", f"{sum(durations):.3f}", "-c:v", "libx264", "-preset", "veryfast", "-crf", "20", "-c:a", "aac",
            "-movflags", "+faststart", str(out)]
    subprocess.run(cmd, check=True)


def read_book(path):
    wb = load_workbook(path, read_only=True)
    conf = {r[0]: str(r[1]) for r in wb["設定"].iter_rows(min_row=2, max_col=2, values_only=True) if r[0]}
    for k in ("アカウント名", "メインカラー", "アクセントカラー", "最後の一言"):
        if k not in conf or conf[k] == "None":
            sys.exit(f"「設定」シートの {k} が空です。")
    for k in ("メインカラー", "アクセントカラー"):
        try:
            ImageColor.getrgb(conf[k])
        except ValueError:
            sys.exit(f"「設定」シートの {k} が正しくありません: {conf[k]}(例: #14532D)")
    rows = wb["投稿管理"].iter_rows(values_only=True)
    head = next(rows)
    posts = []
    for r in rows:
        p = {h: ("" if v is None else str(v).strip()) for h, v in zip(head, r) if h}
        if p["No"]:
            posts.append(p)
    wb.close()
    return conf, posts


def main():
    ap = argparse.ArgumentParser(description="投稿管理.xlsx から画像・動画・投稿文を作る")
    ap.add_argument("--book", type=Path, default=HERE / "投稿管理.xlsx")
    ap.add_argument("--out", type=Path, default=HERE / "output")
    ap.add_argument("--no", nargs="+", metavar="番号", help="No を指定して作る(状態は無視)")
    ap.add_argument("--no-video", action="store_true", help="動画を作らない")
    a = ap.parse_args()
    if not a.book.exists():
        sys.exit(f"{a.book} がありません。先に python make_workbook.py を実行してください。")

    conf, posts = read_book(a.book)
    if a.no:
        missing = set(a.no) - {p["No"] for p in posts}
        if missing:
            sys.exit("見つからない No: " + ", ".join(sorted(missing)))
        targets = [p for p in posts if p["No"] in a.no]
    else:
        targets = [p for p in posts if p["状態"] == "確認済み"]
    if not targets:
        sys.exit("状態が「確認済み」の行がありません。内容を確認して状態を変え、保存してから実行してください。")

    font, ffmpeg = find_font(), None if a.no_video else find_ffmpeg()
    failed = 0
    for p in targets:
        try:
            lack = [k for k in REQUIRED if not p[k]]
            if lack:
                raise ValueError("空欄です: " + "、".join(lack))
            feed = make_slides(p, conf, (1080, 1350), font)
            tall = make_slides(p, conf, (1080, 1920), font)
        except ValueError as e:
            print(f"No.{p['No']} は作れませんでした: {e}")
            failed += 1
            continue
        d = a.out / f"No{p['No'].zfill(3)}"
        d.mkdir(parents=True, exist_ok=True)
        # 前回このツールが作った画像だけ消す(手順を減らしたとき古い画像が残らないように)
        for old in d.glob("instagram_[0-9].png"):
            old.unlink()
        for i, im in enumerate(feed, 1):
            im.save(d / f"instagram_{i}.png")
        tall[0].save(d / "動画の表紙.png")
        if ffmpeg:
            texts = [p["表紙タイトル"]] + [p[k] for k in ("手順1", "手順2", "手順3") if p[k]]
            texts.append(p["まとめ"] + conf["最後の一言"])
            with tempfile.TemporaryDirectory() as tmp:
                paths = [Path(tmp) / f"{i}.png" for i in range(len(tall))]
                for im, path in zip(tall, paths):
                    im.save(path)
                make_video(ffmpeg, paths, seconds(texts), d / "縦動画.mp4")
        (d / "投稿文.txt").write_text(
            f"【Instagram】\n{p['投稿文']}\n\n{p['ハッシュタグ']}\n\n"
            f"【YouTube タイトル】\n{p['YouTubeタイトル']}\n\n【YouTube 説明】\n{p['投稿文']}\n\n{p['ハッシュタグ']}\n",
            encoding="utf-8-sig")
        print(f"No.{p['No']} を作りました: {d}")
    print(f"完了: {len(targets) - failed}件" + (f" / 失敗: {failed}件" if failed else ""))
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
