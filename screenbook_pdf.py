#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ScreenBook PDF — 電子書籍リーダーの画面を撮影して1冊のPDFにまとめるツール（私的利用向け）

・おまかせ：矢印キーでページをめくりながら撮影し、最終ページで自動終了
・自分でめくる：ページの切り替わりを検知して自動撮影
・文字認識（OCR）で、検索できるPDFとテキストファイルも作成
・Esc キー、またはマウスを画面左上すみへ移動で中断

対応: Windows / macOS（Python 3.9+）
"""
import os
import sys
import time
import queue
import shutil
import datetime
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import mss
    import pyautogui
    import img2pdf
    from PIL import Image, ImageChops, ImageStat
except ImportError:
    print("必要なライブラリがありません。次を実行してください:\n  pip install -r requirements.txt")
    raise

try:
    from pynput import keyboard as pynput_keyboard
except Exception:  # pynput が使えない環境でも「左上隅」で中断できる
    pynput_keyboard = None

pyautogui.FAILSAFE = False

APP_TITLE = "ScreenBook PDF"
OCR_CHOICES = ["しない", "する：横書きの本", "する：縦書きの本（要 Tesseract）"]
SAME_THRESHOLD = 1.0      # サムネイル差分の平均値がこれ未満なら「同じ画面」
STABLE_WAIT = 0.25        # 描画安定チェックの間隔（秒）
STABLE_TIMEOUT = 4.0      # 描画安定を待つ最大時間（秒）
CORNER_PX = 5             # マウスがこの範囲の左上隅に入ったら中断

BG = "#F4F6F5"
CARD = "#FFFFFF"
ACCENT = "#1F5F4F"     # 深緑
ACCENT2 = "#2E8B6E"
TEXT = "#1E2422"
SUB = "#6B7572"
FONT = "Yu Gothic UI" if os.name == "nt" else "Helvetica"


# ---------------------------------------------------------------- 画像ユーティリティ
def grab(sct, monitor):
    raw = sct.grab(monitor)
    return Image.frombytes("RGB", raw.size, raw.bgra, "raw", "BGRX")


def thumb(img):
    return img.convert("L").resize((200, 150))


def diff(a, b):
    return ImageStat.Stat(ImageChops.difference(a, b)).mean[0]


def content_bbox(img, tol=30):
    """背景色（四隅の色）と異なる領域の外接矩形"""
    g = img.convert("L")
    bg = g.getpixel((2, 2))
    d = ImageChops.difference(g, Image.new("L", g.size, bg))
    return d.point(lambda p: 255 if p > tol else 0).getbbox()


def open_file(path):
    try:
        if sys.platform == "darwin":
            subprocess.run(["open", path])
        elif os.name == "nt":
            os.startfile(path)
        else:
            subprocess.run(["xdg-open", path])
    except Exception:
        pass


# ---------------------------------------------------------------- 文字認識（OCR）
import re
import glob

_CJK = r"[\u3000-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uffef]"


def tidy(text):
    """日本語OCRで文字の間に入る余計な空白を取り除く"""
    text = re.sub(rf"(?<={_CJK})[ \t]+(?={_CJK})", "", text)
    text = re.sub(rf"(?<={_CJK})[ \t]+(?=[、。，．）」』】])", "", text)
    return re.sub(r"[ \t]+\n", "\n", text).strip()


def _line_box(text, boxes):
    """1行分の単語ボックスをまとめて (行テキスト, x, y, w, h) にする"""
    x0 = min(b[0] for b in boxes); y0 = min(b[1] for b in boxes)
    x1 = max(b[0] + b[2] for b in boxes); y1 = max(b[1] + b[3] for b in boxes)
    return (tidy(text), x0, y0, x1 - x0, y1 - y0)


def find_tesseract():
    exe = shutil.which("tesseract")
    if exe:
        return exe
    cands = [r"C:\Program Files\Tesseract-OCR\tesseract.exe",
             r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
             os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
             "/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract"]
    for c in cands:
        if os.path.isfile(c):
            return c
    return None


def tesseract_langs():
    exe = find_tesseract()
    if not exe:
        return set()
    try:
        out = subprocess.run([exe, "--list-langs"], capture_output=True, text=True,
                             timeout=20, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return {l.strip() for l in (out.stdout + out.stderr).splitlines()[1:] if l.strip()}
    except Exception:
        return set()


def _in_thread(fn):
    """WinRT は専用スレッドで扱う（画面側のスレッドと干渉させないため）"""
    box = {}
    t = threading.Thread(target=lambda: box.__setitem__("r", fn()), daemon=True)
    t.start()
    t.join()
    return box.get("r")


def windows_ocr_ok():
    if os.name != "nt":
        return False

    def check():
        try:
            from winrt.windows.media.ocr import OcrEngine
            from winrt.windows.globalization import Language
            return bool(OcrEngine.is_language_supported(Language("ja")))
        except Exception:
            return False
    return bool(_in_thread(check))


class WindowsOcr:
    name = "Windows標準OCR"

    def __call__(self, img):
        import asyncio
        import winocr
        res = asyncio.run(winocr.to_coroutine(winocr.recognize_pil(img.convert("RGBA"), "ja")))
        boxes, lines = [], []
        for line in res.lines:
            lines.append(line.text)
            rs = [(w.bounding_rect.x, w.bounding_rect.y, w.bounding_rect.width, w.bounding_rect.height)
                  for w in line.words]
            if rs:
                boxes.append(_line_box(line.text, rs))
        return boxes, tidy("\n".join(lines))


class TesseractOcr:
    def __init__(self, vertical):
        import pytesseract
        self.pt = pytesseract
        pytesseract.pytesseract.tesseract_cmd = find_tesseract()
        self.lang = "jpn_vert" if vertical else "jpn"
        self.cfg = "--psm 5" if vertical else "--psm 3"
        self.name = f"Tesseract（{'縦書き' if vertical else '横書き'}）"

    def __call__(self, img):
        scale = 2  # 拡大すると精度が上がる
        big = img.convert("L").resize((img.width * scale, img.height * scale), Image.LANCZOS)
        d = self.pt.image_to_data(big, lang=self.lang, config=self.cfg, output_type=self.pt.Output.DICT)
        groups = {}
        order = []
        for i, t in enumerate(d["text"]):
            t = (t or "").strip()
            if not t:
                continue
            k = (d["block_num"][i], d["par_num"][i], d["line_num"][i])
            if k not in groups:
                groups[k] = ([], [])
                order.append(k)
            groups[k][0].append(t)
            groups[k][1].append((d["left"][i] / scale, d["top"][i] / scale,
                                 d["width"][i] / scale, d["height"][i] / scale))
        lines = [" ".join(groups[k][0]) for k in order]
        words = [_line_box(" ".join(groups[k][0]), groups[k][1]) for k in order]
        return words, tidy("\n".join(lines))


def choose_ocr(kind):
    """kind: 'yoko' or 'tate'。(エンジン, 注意メッセージ) を返す。使えなければ (None, 理由)"""
    langs = tesseract_langs()
    win = windows_ocr_ok()
    if kind == "tate":
        if "jpn_vert" in langs:
            return TesseractOcr(True), None
        if win:
            return WindowsOcr(), ("縦書き用の Tesseract が見つからないため、Windows標準OCRで読み取ります。\n"
                                  "縦書きは精度が落ちます（Tesseract の入れ方は README を参照）。")
        return None, "縦書きの文字認識には Tesseract（日本語・縦書きデータ付き）が必要です。\nREADME の手順でインストールしてください。"
    if win:
        return WindowsOcr(), None
    if "jpn" in langs:
        return TesseractOcr(False), None
    return None, ("日本語の文字認識エンジンが見つかりません。\n"
                  "Windows：設定 → 時刻と言語 → 言語 で「日本語」が入っているか確認してください。\n"
                  "Mac：README の手順で Tesseract をインストールしてください。")


FONT_CANDIDATES = [  # 透明テキスト用に埋め込む日本語フォント（TrueType）
    (r"C:\Windows\Fonts\msgothic.ttc", 0),
    (r"C:\Windows\Fonts\meiryo.ttc", 0),
    (r"C:\Windows\Fonts\YuGothM.ttc", 0),
    ("/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc", 0),
    ("/Library/Fonts/Arial Unicode.ttf", 0),
    ("/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf", 0),
    ("/usr/share/fonts/truetype/fonts-japanese-gothic.ttf", 0),
]


def register_jp_font():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    for path, idx in FONT_CANDIDATES:
        if os.path.isfile(path):
            try:
                pdfmetrics.registerFont(TTFont("JPText", path, subfontIndex=idx))
                return "JPText"
            except Exception:
                continue
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
    return "HeiseiKakuGo-W5"


def _text_layer(c, words, page_h, s, font):
    """画像の上に透明な文字を重ねる（検索・コピー用）"""
    from reportlab.pdfbase.pdfmetrics import stringWidth
    for text, x, y, w, h in words:
        if not text or w <= 0 or h <= 0:
            continue
        vertical = h > w * 1.3 and len(text) > 1
        c.saveState()
        if vertical:  # 縦書きの行は90度回転させて1行として置く（検索でつながるように）
            c.translate(x * s + w * s * 0.1, page_h - y * s)
            c.rotate(-90)
            size, length = max(1.0, w * s * 0.8), h * s
        else:
            c.translate(x * s, page_h - (y + h) * s + h * s * 0.15)
            size, length = max(1.0, h * s * 0.85), w * s
        t = c.beginText(0, 0)
        t.setTextRenderMode(3)  # 透明
        t.setFont(font, size)
        sw = stringWidth(text, font, size) or 1
        t.setHorizScale(max(10, min(400, length / sw * 100)))
        t.textOut(text)
        c.drawText(t)
        c.restoreState()


def build_pdf(files, out_path, auto_crop=True, margin=12, progress=None, ocr=None):
    box = None
    if auto_crop:
        for f in files:
            with Image.open(f) as im:
                b = content_bbox(im)
                w, h = im.size
            if b:
                box = b if box is None else (min(box[0], b[0]), min(box[1], b[1]),
                                             max(box[2], b[2]), max(box[3], b[3]))
        if box:
            box = (max(0, box[0] - margin), max(0, box[1] - margin),
                   min(w, box[2] + margin), min(h, box[3] + margin))

    work = os.path.join(os.path.dirname(files[0]), "_pdf")
    os.makedirs(work, exist_ok=True)
    paths, texts = [], []
    canvas = None
    if ocr:
        from reportlab.pdfgen.canvas import Canvas
        font = register_jp_font()
        canvas = Canvas(out_path)
        canvas.setTitle(os.path.splitext(os.path.basename(out_path))[0])
    s = 72 / 150  # 150dpi 相当でページサイズを決める

    for i, f in enumerate(files, 1):
        with Image.open(f) as im:
            im = im.convert("RGB")
            if box:
                im = im.crop(box)
            p = os.path.join(work, f"p{i:05d}.jpg")
            im.save(p, "JPEG", quality=90)
            paths.append(p)
            if canvas:
                pw, ph = im.width * s, im.height * s
                canvas.setPageSize((pw, ph))
                canvas.drawImage(p, 0, 0, pw, ph)
                try:
                    words, text = ocr(im)
                except Exception as e:
                    words, text = [], f"（このページは読み取れませんでした: {e}）"
                _text_layer(canvas, words, ph, s, font)
                canvas.showPage()
                texts.append(f"===== p.{i} =====\n{text}\n")
        if progress:
            progress(i, len(files))

    if canvas:
        canvas.save()
        with open(os.path.splitext(out_path)[0] + ".txt", "w", encoding="utf-8-sig") as fp:
            fp.write("\n".join(texts))
    else:
        with open(out_path, "wb") as fp:
            fp.write(img2pdf.convert(paths))
    shutil.rmtree(work, ignore_errors=True)


# ---------------------------------------------------------------- 撮影スレッド
class Capturer(threading.Thread):
    def __init__(self, cfg, events):
        super().__init__(daemon=True)
        self.cfg = cfg
        self.events = events
        self.stop_flag = threading.Event()
        self.files = []

    def should_stop(self):
        if self.stop_flag.is_set():
            return True
        try:
            x, y = pyautogui.position()
            if x < CORNER_PX and y < CORNER_PX:
                self.stop_flag.set()
                return True
        except Exception:
            pass
        return False

    def sleep(self, sec):
        end = time.time() + sec
        while time.time() < end:
            if self.should_stop():
                return
            time.sleep(0.05)

    def wait_stable(self, sct, mon):
        """ページ送りアニメーションが終わり、画面が静止するまで待つ"""
        img = grab(sct, mon)
        t = thumb(img)
        start = time.time()
        while time.time() - start < STABLE_TIMEOUT and not self.should_stop():
            time.sleep(STABLE_WAIT)
            img2 = grab(sct, mon)
            t2 = thumb(img2)
            if diff(t, t2) < SAME_THRESHOLD:
                return img2, t2
            img, t = img2, t2
        return img, t

    def save(self, img):
        n = len(self.files) + 1
        p = os.path.join(self.cfg["workdir"], f"page_{n:05d}.png")
        img.save(p, "PNG")
        self.files.append(p)
        self.events.put(("page", n))

    def run(self):
        try:
            self._run()
            self.events.put(("done", self.files))
        except Exception as e:
            self.events.put(("error", str(e)))

    def _run(self):
        cfg = self.cfg
        os.makedirs(cfg["workdir"], exist_ok=True)
        # カウントダウン中にリーダーアプリを前面にしてもらう
        self.sleep(cfg["delay"])
        if self.should_stop():
            return

        with mss.mss() as sct:
            mon = sct.monitors[cfg["monitor"]]
            last = None

            if cfg["mode"] == "auto":
                same = 0
                while not self.should_stop() and len(self.files) < cfg["max_pages"]:
                    img, t = self.wait_stable(sct, mon)
                    if self.should_stop():
                        break
                    if last is not None and diff(t, last) < SAME_THRESHOLD:
                        same += 1
                        if same >= cfg["end_repeat"]:
                            break  # ページが変わらない＝最終ページ
                    else:
                        same = 0
                        self.save(img)
                        last = t
                    pyautogui.press(cfg["key"])
                    self.sleep(cfg["interval"])
            else:  # 手動：ページが変わるたびに自動で撮影
                while not self.should_stop() and len(self.files) < cfg["max_pages"]:
                    img, t = self.wait_stable(sct, mon)
                    if self.should_stop():
                        break
                    if last is None or diff(t, last) >= SAME_THRESHOLD:
                        self.save(img)
                        last = t
                    self.sleep(0.2)


# ---------------------------------------------------------------- GUI（1画面構成）
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.minsize(560, 0)
        self.configure(bg=BG)
        self.events = queue.Queue()
        self.capturer = None
        self.listener = None
        self._cleanup = None
        self.monitors = self._monitor_labels()

        self.mode_var = tk.StringVar(value="auto")
        self.key_var = tk.StringVar(value="left")
        self.out_var = tk.StringVar(value=self._default_out())
        self.interval_var = tk.DoubleVar(value=1.5)
        self.delay_var = tk.IntVar(value=5)
        self.max_var = tk.IntVar(value=2000)
        self.crop_var = tk.BooleanVar(value=True)
        self.ocr_var = tk.StringVar(value=OCR_CHOICES[0])
        self.ocr = None
        self.mon_var = tk.StringVar(value=self.monitors[0])

        self._style()
        self.body = None
        self.show_main()

    # ---- helpers
    def _style(self):
        s = ttk.Style(self)
        try:
            s.theme_use("clam")
        except tk.TclError:
            pass
        s.configure("TFrame", background=BG)
        s.configure("Card.TFrame", background=CARD)
        s.configure("TLabel", background=BG, foreground=TEXT, font=(FONT, 11))
        s.configure("Card.TLabel", background=CARD, foreground=TEXT, font=(FONT, 11))
        s.configure("Sub.TLabel", background=CARD, foreground=SUB, font=(FONT, 9))
        s.configure("Title.TLabel", background=ACCENT, foreground="white", font=(FONT, 16, "bold"))
        s.configure("Tag.TLabel", background=ACCENT, foreground="#CFE8DF", font=(FONT, 9))
        s.configure("Head.TLabel", background=CARD, foreground=ACCENT, font=(FONT, 11, "bold"))
        s.configure("Card.TRadiobutton", background=CARD, foreground=TEXT, font=(FONT, 11))
        s.map("Card.TRadiobutton", background=[("active", CARD)])
        s.configure("Card.TCheckbutton", background=CARD, foreground=TEXT, font=(FONT, 11))
        s.map("Card.TCheckbutton", background=[("active", CARD)])
        s.configure("Go.TButton", background=ACCENT2, foreground="white", font=(FONT, 14, "bold"),
                    padding=(10, 10), borderwidth=0)
        s.map("Go.TButton", background=[("active", ACCENT), ("pressed", ACCENT)])
        s.configure("Plain.TButton", font=(FONT, 11), padding=(8, 6))
        s.configure("Horizontal.TProgressbar", background=ACCENT2, troughcolor="#E3E7E5")

    def _monitor_labels(self):
        with mss.mss() as sct:
            return [f"{i}: {m['width']}x{m['height']}" for i, m in enumerate(sct.monitors) if i > 0]

    def _default_out(self):
        base = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
        if not os.access(base, os.W_OK):
            base = os.path.expanduser("~")
        return os.path.join(base, f"book_{datetime.datetime.now():%Y%m%d_%H%M}.pdf")

    def _new_body(self):
        if self.body:
            self.body.destroy()
        self.body = ttk.Frame(self)
        self.body.pack(fill="both", expand=True)
        self.geometry("")  # 中身に合わせてウィンドウの高さを調整
        head = tk.Frame(self.body, bg=ACCENT, height=64)
        head.pack(fill="x")
        ttk.Label(head, text=APP_TITLE, style="Title.TLabel").pack(anchor="w", padx=20, pady=(12, 0))
        ttk.Label(head, text="電子書籍リーダーの画面を撮影して、1冊のPDFにまとめます",
                  style="Tag.TLabel").pack(anchor="w", padx=20, pady=(0, 10))
        return self.body

    def _card(self, parent, title):
        c = ttk.Frame(parent, style="Card.TFrame", padding=(16, 10))
        c.pack(fill="x", padx=16, pady=(10, 0))
        ttk.Label(c, text=title, style="Head.TLabel").pack(anchor="w", pady=(0, 4))
        return c

    # ---- main screen
    def show_main(self):
        b = self._new_body()

        c1 = self._card(b, "準備")
        ttk.Label(c1, style="Card.TLabel", justify="left",
                  text="リーダーアプリで本を開き、読み始めたいページを表示して\n"
                       "全画面にしておきます（Windows: F11 ／ Mac: ⌃⌘F）").pack(anchor="w")

        c2 = self._card(b, "ページのめくり方")
        row = ttk.Frame(c2, style="Card.TFrame"); row.pack(anchor="w")
        ttk.Radiobutton(row, text="おまかせ（自動でめくる）", value="auto", variable=self.mode_var,
                        style="Card.TRadiobutton", command=self._refresh).pack(side="left", padx=(0, 16))
        ttk.Radiobutton(row, text="自分でめくる", value="manual", variable=self.mode_var,
                        style="Card.TRadiobutton", command=self._refresh).pack(side="left")
        self.dir_row = ttk.Frame(c2, style="Card.TFrame"); self.dir_row.pack(anchor="w", pady=(6, 0))
        ttk.Label(self.dir_row, text="めくる向き：", style="Card.TLabel").pack(side="left")
        ttk.Radiobutton(self.dir_row, text="縦書き（←キー）", value="left", variable=self.key_var,
                        style="Card.TRadiobutton").pack(side="left", padx=(0, 12))
        ttk.Radiobutton(self.dir_row, text="横書き（→キー）", value="right", variable=self.key_var,
                        style="Card.TRadiobutton").pack(side="left")
        self.hint = ttk.Label(c2, style="Sub.TLabel")
        self.hint.pack(anchor="w", pady=(4, 0))

        c3 = self._card(b, "設定")
        g = ttk.Frame(c3, style="Card.TFrame"); g.pack(fill="x")
        g.columnconfigure(1, weight=1)
        r = 0
        ttk.Label(g, text="保存先", style="Card.TLabel").grid(row=r, column=0, sticky="w", pady=3)
        of = ttk.Frame(g, style="Card.TFrame"); of.grid(row=r, column=1, sticky="ew", pady=3)
        ttk.Entry(of, textvariable=self.out_var).pack(side="left", fill="x", expand=True)
        ttk.Button(of, text="変更", style="Plain.TButton", command=self._choose_out).pack(side="left", padx=(6, 0))
        r += 1
        self.int_lbl = ttk.Label(g, text="めくる間隔（秒）", style="Card.TLabel")
        self.int_box = ttk.Spinbox(g, from_=0.5, to=10, increment=0.5, textvariable=self.interval_var, width=6)
        self.int_lbl.grid(row=r, column=0, sticky="w", pady=3); self.int_box.grid(row=r, column=1, sticky="w", pady=3)
        r += 1
        ttk.Label(g, text="開始までの秒数", style="Card.TLabel").grid(row=r, column=0, sticky="w", pady=3)
        ttk.Spinbox(g, from_=2, to=30, textvariable=self.delay_var, width=6).grid(row=r, column=1, sticky="w", pady=3)
        r += 1
        ttk.Label(g, text="最大ページ数", style="Card.TLabel").grid(row=r, column=0, sticky="w", pady=3)
        ttk.Spinbox(g, from_=1, to=20000, textvariable=self.max_var, width=8).grid(row=r, column=1, sticky="w", pady=3)
        r += 1
        if len(self.monitors) > 1:
            ttk.Label(g, text="撮影するモニター", style="Card.TLabel").grid(row=r, column=0, sticky="w", pady=3)
            ttk.Combobox(g, values=self.monitors, textvariable=self.mon_var, state="readonly",
                         width=14).grid(row=r, column=1, sticky="w", pady=3)
            r += 1
        ttk.Label(g, text="文字認識（OCR）", style="Card.TLabel").grid(row=r, column=0, sticky="w", pady=3)
        ttk.Combobox(g, values=OCR_CHOICES, textvariable=self.ocr_var, state="readonly",
                     width=26).grid(row=r, column=1, sticky="w", pady=3)
        r += 1
        ttk.Checkbutton(g, text="まわりの余白をカットする", variable=self.crop_var,
                        style="Card.TCheckbutton").grid(row=r, column=0, columnspan=2, sticky="w", pady=3)

        ttk.Button(b, text="▶  撮影をはじめる", style="Go.TButton", command=self.start).pack(
            fill="x", padx=16, pady=(14, 4))
        ttk.Label(b, text="止めるとき：Esc キー／マウスを画面の左上すみへ",
                  foreground=SUB, font=(FONT, 9)).pack(pady=(0, 14))
        self._refresh()

    def _refresh(self):
        auto = self.mode_var.get() == "auto"
        state = "normal" if auto else "disabled"
        for w in self.dir_row.winfo_children():
            if not isinstance(w, ttk.Radiobutton):
                continue
            try:
                w.configure(state=state)
            except tk.TclError:
                pass
        self.int_box.configure(state=state)
        self.hint.configure(text="最後のページまで進むと自動で終了します" if auto
                            else "ページが切り替わるたびに自動で撮影します")

    def _choose_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                                         initialdir=os.path.dirname(self.out_var.get()),
                                         initialfile=os.path.basename(self.out_var.get()))
        if p:
            self.out_var.set(p)

    # ---- capture
    def start(self):
        out = self.out_var.get().strip()
        if not out:
            messagebox.showwarning(APP_TITLE, "保存先を指定してください。")
            return
        if not out.lower().endswith(".pdf"):
            out += ".pdf"
            self.out_var.set(out)
        workdir = os.path.splitext(out)[0] + "_pages"
        if os.path.isdir(workdir):
            shutil.rmtree(workdir, ignore_errors=True)
        try:
            interval = max(0.3, float(self.interval_var.get()))
            delay = max(1, int(self.delay_var.get()))
            max_pages = max(1, int(self.max_var.get()))
        except (tk.TclError, ValueError):
            messagebox.showwarning(APP_TITLE, "設定の数値を確認してください。")
            return
        self.ocr = None
        choice = OCR_CHOICES.index(self.ocr_var.get())
        if choice:
            self.config(cursor="watch"); self.update()
            engine, note = choose_ocr("yoko" if choice == 1 else "tate")
            self.config(cursor="")
            if engine is None:
                messagebox.showwarning(APP_TITLE, note)
                return
            if note and not messagebox.askokcancel(APP_TITLE, note + "\n\nこのまま続けますか？"):
                return
            self.ocr = engine
        cfg = dict(mode=self.mode_var.get(), key=self.key_var.get(), interval=interval, delay=delay,
                   max_pages=max_pages, end_repeat=3, workdir=workdir,
                   monitor=int(self.mon_var.get().split(":")[0]))
        self.out_path = out
        self.capturer = Capturer(cfg, self.events)

        if pynput_keyboard:
            def on_press(k):
                if k == pynput_keyboard.Key.esc and self.capturer:
                    self.capturer.stop_flag.set()
            try:
                self.listener = pynput_keyboard.Listener(on_press=on_press)
                self.listener.start()
            except Exception:
                self.listener = None

        if not messagebox.askokcancel(APP_TITLE,
                                      f"OK のあと {delay} 秒で撮影が始まります。\n"
                                      "その間にリーダーアプリの画面をクリックしてください。"):
            self._stop_listener()
            return
        self.withdraw()  # このウィンドウが写り込まないように隠す
        self.capturer.start()
        self.after(200, self.poll)

    def poll(self):
        try:
            while True:
                ev, val = self.events.get_nowait()
                if ev == "done":
                    self._finish(val)
                    return
                if ev == "error":
                    self._stop_listener()
                    self.deiconify()
                    messagebox.showerror(APP_TITLE, f"エラーが発生しました:\n{val}")
                    return
        except queue.Empty:
            pass
        self.after(200, self.poll)

    def _stop_listener(self):
        if self.listener:
            try:
                self.listener.stop()
            except Exception:
                pass
            self.listener = None

    def _finish(self, files):
        self._stop_listener()
        self.deiconify()
        self.lift()
        if not files:
            messagebox.showinfo(APP_TITLE, "撮影できたページがありませんでした。")
            return
        b = self._new_body()
        c = self._card(b, "PDFを作成中")
        msg = f"{len(files)} ページを撮影しました"
        if self.ocr:
            msg += f"\n文字を読み取っています（{self.ocr.name}）…"
        ttk.Label(c, text=msg, style="Card.TLabel", justify="left").pack(anchor="w")
        self.pb = ttk.Progressbar(c, maximum=len(files))
        self.pb.pack(fill="x", pady=(8, 4))
        self.pb_lbl = ttk.Label(c, text="", style="Sub.TLabel")
        self.pb_lbl.pack(anchor="w")
        self.files = files
        q = self.events

        def work():
            try:
                build_pdf(files, self.out_path, auto_crop=self.crop_var.get(), ocr=self.ocr,
                          progress=lambda i, n: q.put(("prog", (i, n))))
                q.put(("built", None))
            except Exception as e:
                q.put(("buildfail", str(e)))
        threading.Thread(target=work, daemon=True).start()
        self.after(200, self.poll_build)

    def poll_build(self):
        try:
            while True:
                ev, val = self.events.get_nowait()
                if ev == "prog":
                    self.pb["value"] = val[0]
                    self.pb_lbl.configure(text=f"{val[0]} / {val[1]} ページ")
                elif ev == "built":
                    self._done(len(self.files), os.path.dirname(self.files[0]))
                    return
                elif ev == "buildfail":
                    messagebox.showerror(APP_TITLE, f"PDFを作れませんでした:\n{val}")
                    self.show_main()
                    return
        except queue.Empty:
            pass
        self.after(200, self.poll_build)

    def _done(self, n, workdir):
        b = self._new_body()
        c = self._card(b, "できあがり")
        ttk.Label(c, text=f"{n} ページのPDFを保存しました", style="Card.TLabel").pack(anchor="w")
        ttk.Label(c, text=self.out_path, style="Sub.TLabel", wraplength=480).pack(anchor="w", pady=(2, 8))
        txt = os.path.splitext(self.out_path)[0] + ".txt"
        if self.ocr and os.path.isfile(txt):
            ttk.Label(c, text="文字で検索できるPDFと、本文のテキストファイル（.txt）も作成しました",
                      style="Card.TLabel", wraplength=480).pack(anchor="w", pady=(0, 8))
        keep = tk.BooleanVar(value=False)
        ttk.Checkbutton(c, text="撮影した画像（PNG）も残す", variable=keep,
                        style="Card.TCheckbutton").pack(anchor="w")
        self._cleanup = lambda: (None if keep.get() else shutil.rmtree(workdir, ignore_errors=True))
        ttk.Button(b, text="PDFを開く", style="Go.TButton",
                   command=lambda: open_file(self.out_path)).pack(fill="x", padx=16, pady=(14, 6))
        if self.ocr and os.path.isfile(txt):
            ttk.Button(b, text="テキストを開く", style="Plain.TButton",
                       command=lambda: open_file(txt)).pack(fill="x", padx=16, pady=(0, 6))
        ttk.Button(b, text="別の本を撮影する", style="Plain.TButton", command=self._reset).pack(fill="x", padx=16, pady=(0, 16))
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _reset(self):
        if self._cleanup:
            self._cleanup()
            self._cleanup = None
        self.out_var.set(self._default_out())
        self.show_main()

    def _on_close(self):
        if self._cleanup:
            self._cleanup()
        self.destroy()


if __name__ == "__main__":
    if os.name == "nt":  # 高DPI画面でも座標とキャプチャがずれないように
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            pass
    App().mainloop()
