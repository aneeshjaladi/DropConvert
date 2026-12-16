"""DropConvert - a floating circle. Drag a file onto it, options fan out,
drop on a format and the converted copy appears next to the original."""
import math
import os
import subprocess
import threading
import tkinter as tk
import time
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageGrab, ImageTk
from tkinterdnd2 import DND_FILES, TkinterDnD

try:
    import imageio_ffmpeg
    FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()
except Exception:
    FFMPEG = "ffmpeg"

IMG_EXT = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif", ".tiff", ".tif", ".ico"}
VID_EXT = {".mp4", ".mkv", ".mov", ".avi", ".webm", ".flv", ".wmv", ".m4v"}
DOC_EXT = {".doc", ".docx", ".rtf", ".odt", ".txt"}
AUD_EXT = {".mp3", ".wav", ".flac", ".ogg", ".m4a", ".aac", ".wma"}

def unique_path(src: Path, ext: str) -> Path:
    out = src.with_suffix("." + ext)
    n = 1
    while out.exists():
        out = src.with_name(f"{src.stem} ({n}).{ext}")
        n += 1
    return out


def run_ffmpeg(args):
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    r = subprocess.run([FFMPEG, "-y", "-hide_banner", "-loglevel", "error", *args],
                       capture_output=True, text=True, creationflags=flags)
    if r.returncode != 0:
        raise RuntimeError(r.stderr.strip()[-300:] or "ffmpeg failed")


def word_convert(src: Path, out: Path, fmt: int):
    ps = (
        "$w=New-Object -ComObject Word.Application;$w.Visible=$false;$w.DisplayAlerts=0;"
        "try{$d=$w.Documents.Open($env:DC_SRC,$false,$true);"
        "$d.SaveAs2([ref]$env:DC_OUT,[ref]FMT);$d.Close([ref]0)}"
        "finally{$w.Quit()}"
    ).replace("FMT", str(fmt))
    env = dict(os.environ, DC_SRC=str(src.resolve()), DC_OUT=str(out.resolve()))
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], env=env,
                       capture_output=True, text=True, creationflags=flags)
    if r.returncode != 0 or not out.exists():
        raise RuntimeError(r.stderr.strip()[-300:] or "Word conversion failed")


def compress(src: Path) -> Path:
    s = src.suffix.lower()
    out = src.with_name(src.stem + " (compressed)" + src.suffix)
    n = 1
    while out.exists():
        out = src.with_name(f"{src.stem} (compressed {n}){src.suffix}")
        n += 1
    before = src.stat().st_size

    if s in (".png", ".jpg", ".jpeg"):
        with Image.open(src) as im:
            if max(im.size) > 2560:                        # shrink huge photos
                im.thumbnail((2560, 2560), Image.LANCZOS)
            if s in (".jpg", ".jpeg"):
                im.save(out, "JPEG", quality=72, optimize=True, progressive=True)
            elif s == ".png":
                q = im.convert("RGBA") if im.mode in ("RGBA", "LA", "P") else im.convert("RGB")
                q = q.quantize(256, method=Image.FASTOCTREE if q.mode == "RGBA" else Image.MEDIANCUT)
                q.save(out, "PNG", optimize=True)
    elif s == ".pdf":
        import pymupdf
        doc = pymupdf.open(src)
        try:
            doc.rewrite_images(dpi_threshold=150, dpi_target=110, quality=60)
        except Exception:
            pass
        doc.save(out, garbage=4, deflate=True, clean=True)
        doc.close()
    elif s == ".docx":
        import io
        import zipfile
        with zipfile.ZipFile(src) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zo:
            for item in zi.infolist():
                data = zi.read(item.filename)
                low = item.filename.lower()
                if low.startswith("word/media/") and low.endswith((".jpg", ".jpeg", ".png")):
                    try:
                        with Image.open(io.BytesIO(data)) as im:
                            if max(im.size) > 1600:
                                im.thumbnail((1600, 1600), Image.LANCZOS)
                            buf = io.BytesIO()
                            if low.endswith(".png"):
                                im.save(buf, "PNG", optimize=True)
                            else:
                                im.convert("RGB").save(buf, "JPEG", quality=70, optimize=True)
                            if buf.tell() < len(data):
                                data = buf.getvalue()
                    except Exception:
                        pass
                zo.writestr(item, data)
    else:
        raise RuntimeError("compress works on PNG, JPG, PDF and Word (.docx) only")

    if out.stat().st_size >= before:
        out.unlink()
        raise RuntimeError("already as small as it gets")
    return out


def convert(src: Path, ext: str) -> Path:
    if ext == "compress":
        return compress(src)
    s = src.suffix.lower()
    out = unique_path(src, ext)
    if s == "." + ext or (s == ".jpeg" and ext == "jpg"):
        raise RuntimeError("already that format")

    if s in DOC_EXT:
        if ext not in ("pdf", "docx"):
            raise RuntimeError("documents only convert to PDF or Word")
        word_convert(src, out, 17 if ext == "pdf" else 16)
        return out

    if s == ".pdf":
        if ext != "docx":
            raise RuntimeError("PDF only converts to Word here")
        from pdf2docx import Converter
        cv = Converter(str(src))
        try:
            cv.convert(str(out))
        finally:
            cv.close()
        return out

    if s in IMG_EXT:
        if ext in ("png", "jpg", "webp", "pdf", "gif"):
            with Image.open(src) as im:
                if ext in ("jpg", "pdf") and im.mode != "RGB":
                    im = im.convert("RGB")
                fmt = {"jpg": "JPEG", "pdf": "PDF", "png": "PNG",
                       "webp": "WEBP", "gif": "GIF"}[ext]
                im.save(out, fmt)
            return out
        raise RuntimeError("can't make that from an image")

    if s in VID_EXT:
        if ext == "mp4":
            run_ffmpeg(["-i", str(src), "-c:v", "libx264", "-c:a", "aac", str(out)])
        elif ext == "gif":
            run_ffmpeg(["-i", str(src), "-vf", "fps=12,scale=480:-1:flags=lanczos", str(out)])
        elif ext == "mp3":
            run_ffmpeg(["-i", str(src), "-vn", "-q:a", "2", str(out)])
        elif ext == "wav":
            run_ffmpeg(["-i", str(src), "-vn", str(out)])
        elif ext in ("png", "jpg", "webp"):
            run_ffmpeg(["-i", str(src), "-frames:v", "1", str(out)])  # first frame
        else:
            raise RuntimeError("can't make that from a video")
        return out

    if s in AUD_EXT:
        if ext in ("mp3", "wav"):
            args = ["-i", str(src)] + (["-q:a", "2"] if ext == "mp3" else []) + [str(out)]
            run_ffmpeg(args)
            return out
        raise RuntimeError("can't make that from audio")

    raise RuntimeError(f"unsupported file type {s or '(none)'}")



# ---------------------------------------------------------------- UI ----
IMG_G = ((90, 160, 255), (120, 90, 255))
DOC_G = ((70, 150, 255), (40, 100, 230))
PDF_G = ((255, 110, 130), (230, 70, 110))
CMP_G = ((60, 210, 150), (40, 170, 190))
# label, target ext, gradient, angle (degrees, 0 = right, clockwise)
TILES = [
    ("PNG", "png", IMG_G, 270),
    ("JPG", "jpg", IMG_G, 342),
    ("PDF", "pdf", PDF_G, 54),
    ("WORD", "docx", DOC_G, 126),
    ("COMPRESS", "compress", CMP_G, 198),
]
RING = 92
KEY = (1, 1, 1)
KEYHEX = "#010101"
SS = 2                     # supersampling
MAIN_R = 30
TILE_R = 30
SIZE_COLLAPSED = 84
SIZE_OPEN = 300
OPEN_MS = 180              # open/close animation duration
HOVER_MS = 120

MAIN_G = ((130, 100, 255), (70, 150, 255))

_fonts = {}
_grads = {}


def font(px):
    px = max(6, int(px))
    if px not in _fonts:
        for name in ("segoeuib.ttf", "arialbd.ttf"):
            try:
                _fonts[px] = ImageFont.truetype(name, px)
                break
            except OSError:
                continue
        else:
            _fonts[px] = ImageFont.load_default()
    return _fonts[px]


def grad_disc(d, g):
    d = max(4, (int(d) + 3) // 4 * 4)       # quantise so the cache stays small
    key = (d, g)
    if key not in _grads:
        strip = Image.linear_gradient("L").resize((d, d))
        top, bot = g
        base = Image.merge("RGB", [
            strip.point(lambda v, a=top[c], b=bot[c]: int(a + (b - a) * v / 255)) for c in range(3)])
        mask = Image.new("L", (d, d), 0)
        ImageDraw.Draw(mask).ellipse((0, 0, d - 1, d - 1), fill=255)
        base.putalpha(mask)
        _grads[key] = base
    return _grads[key]


def ease_out(t):
    return 1 - (1 - t) ** 3


def approach(cur, target, dt, ms):
    step = dt / ms
    if cur < target:
        return min(target, cur + step)
    return max(target, cur - step)


class App:
    def __init__(self):
        self.root = TkinterDnD.Tk()
        r = self.root
        r.overrideredirect(True)
        r.attributes("-topmost", True)
        r.attributes("-transparentcolor", KEYHEX)
        r.configure(bg=KEYHEX)
        sw, sh = r.winfo_screenwidth(), r.winfo_screenheight()
        self.cx, self.cy = sw - 90, sh - 170       # screen position of the circle's centre
        self.want_open = False
        self.t = 0.0                                # open progress 0..1 (linear, eased on draw)
        self.big = False
        self.hover = None
        self.hs = [0.0] * len(TILES)
        self.busy = 0
        self.status = None
        self.status_text = ""
        self.status_until = 0.0
        self.spin = 0.0
        self.collapse_job = None
        self.loop_job = None
        self.last = time.perf_counter()
        self.photo = None
        self.glass = None

        self.cv = tk.Canvas(r, bg=KEYHEX, highlightthickness=0, bd=0)
        self.cv.pack(fill="both", expand=True)
        self.img_id = self.cv.create_image(0, 0, anchor="nw")
        self.cv.drop_target_register(DND_FILES)
        self.cv.dnd_bind("<<DropEnter>>", self.on_enter)
        self.cv.dnd_bind("<<DropPosition>>", self.on_position)
        self.cv.dnd_bind("<<DropLeave>>", self.on_leave)
        self.cv.dnd_bind("<<Drop>>", self.on_drop)
        self.cv.bind("<ButtonPress-1>", self.start_move)
        self.cv.bind("<B1-Motion>", self.do_move)
        menu = tk.Menu(r, tearoff=0)
        menu.add_command(label="Quit DropConvert", command=r.destroy)
        self.cv.bind("<Button-3>", lambda e: menu.tk_popup(e.x_root, e.y_root))

        self.apply_geometry()
        self.kick()

    # ---- geometry ----
    @property
    def size(self):
        return SIZE_OPEN if self.big else SIZE_COLLAPSED

    def apply_geometry(self):
        s = self.size
        self.root.geometry(f"{s}x{s}+{self.cx - s // 2}+{self.cy - s // 2}")
        self.cv.config(width=s, height=s)

    def tile_pos(self, i, p=1.0):
        c = self.size / 2
        ang = math.radians(TILES[i][3])
        return c + RING * p * math.cos(ang), c + RING * p * math.sin(ang)

    def tile_at(self, px, py):
        if not self.big:
            return None
        best, bd = None, (TILE_R + 12) ** 2
        for i in range(len(TILES)):
            x, y = self.tile_pos(i)
            d = (px - x) ** 2 + (py - y) ** 2
            if d <= bd:
                best, bd = i, d
        return best

    # ---- frosted-glass backdrop (snapshot of the screen behind the circles) ----
    def snapshot(self):
        S = SIZE_OPEN
        try:
            x0, y0 = self.cx - S // 2, self.cy - S // 2
            bg = ImageGrab.grab((x0, y0, x0 + S, y0 + S), all_screens=True).convert("RGB")
            h = SIZE_COLLAPSED // 2 + 8                       # hide our own small circle
            c = S // 2
            bg.paste(bg.crop((c - h - 2 * h, c - h, c - 2 * h + h, c + h)), (c - h, c - h))
            small = bg.resize((S // 3, S // 3), Image.BILINEAR).filter(ImageFilter.GaussianBlur(4))
            glass = small.resize((S, S), Image.BILINEAR)
            dark = Image.new("RGB", (S, S), (18, 20, 32))
            glass = Image.blend(glass, dark, 0.5)
        except Exception:
            glass = Image.new("RGB", (S, S), (30, 32, 46))
        self.glass = glass.resize((S * SS, S * SS), Image.BILINEAR)

    # ---- rendering ----
    def render(self):
        W = self.size
        N = W * SS
        im = Image.new("RGB", (N, N), KEY)
        dr = ImageDraw.Draw(im)
        c = N / 2
        p = ease_out(self.t)

        def disc(x, y, r, grad=None, alpha=1.0):
            d = int(2 * r)
            g = grad_disc(d, grad)
            g = g.resize((d, d), Image.BILINEAR) if g.width != d else g
            a = g.split()[3]
            if alpha < 1:
                a = a.point(lambda v: int(v * alpha))
            im.paste(g, (int(x - r), int(y - r)), a)

        if self.big and p > 0.02 and self.glass is not None:
            mask = Image.new("L", (N, N), 0)
            md = ImageDraw.Draw(mask)
            rr = RING * p * SS
            md.ellipse((c - rr, c - rr, c + rr, c + rr), outline=110, width=SS * 2)
            geo = []
            for i in range(len(TILES)):
                x, y = self.tile_pos(i, p)
                h = self.hs[i]
                r = TILE_R * (0.5 + 0.5 * p) * (1 + 0.2 * h) * SS
                geo.append((x * SS, y * SS, r))
                md.ellipse((x * SS - r, y * SS - r, x * SS + r, y * SS + r), fill=235)
            im.paste(self.glass, (0, 0), mask)
            order = sorted(range(len(TILES)), key=lambda i: self.hs[i])
            for i in order:
                x, y, r = geo[i]
                h = self.hs[i]
                if h > 0.02:
                    disc(x, y, r, TILES[i][2], alpha=0.85 * h)
                dr.ellipse((x - r, y - r, x + r, y + r), outline=(225, 232, 250),
                           width=max(1, int(SS * (1.6 + h))))
                base = 11.5 * SS * (0.6 + 0.4 * p) * (1 + 0.1 * h)
                fnt = font(base)
                wlab = fnt.getlength(TILES[i][0])
                if wlab > r * 1.65:
                    fnt = font(base * r * 1.65 / wlab)
                dr.text((x + 0.6 * SS, y + 0.9 * SS), TILES[i][0], font=fnt, fill=(0, 0, 0), anchor="mm")
                dr.text((x, y), TILES[i][0], font=fnt, fill=(255, 255, 255), anchor="mm")

        # main button
        mr = MAIN_R * (1 + 0.1 * p) * SS
        grad = MAIN_G
        if self.busy:
            grad = ((255, 190, 90), (255, 130, 80))
        elif self.status == "ok":
            grad = ((60, 210, 150), (40, 170, 120))
        elif self.status == "err":
            grad = ((255, 100, 110), (210, 60, 90))
        disc(c, c, mr + 2 * SS, ((255, 255, 255), (235, 235, 245)))
        disc(c, c, mr, grad)
        w = (255, 255, 255)
        s = SS
        if self.busy:
            rr = mr + 7 * s
            dr.arc((c - rr, c - rr, c + rr, c + rr), self.spin, self.spin + 100, fill=w, width=s * 3)
            for k in (-9, 0, 9):
                dr.ellipse((c + k * s - 2.2 * s, c - 2.2 * s, c + k * s + 2.2 * s, c + 2.2 * s), fill=w)
        elif self.status == "ok" and self.status_text:
            dr.text((c, c), self.status_text, font=font(13 * s), fill=w, anchor="mm")
        elif self.status == "ok":
            dr.line([(c - 9 * s, c), (c - 3 * s, c + 7 * s), (c + 10 * s, c - 7 * s)],
                    fill=w, width=s * 4, joint="curve")
        elif self.status == "err":
            dr.line([(c - 8 * s, c - 8 * s), (c + 8 * s, c + 8 * s)], fill=w, width=s * 4)
            dr.line([(c - 8 * s, c + 8 * s), (c + 8 * s, c - 8 * s)], fill=w, width=s * 4)
        else:
            ay = c - 3 * s + 2 * s * p
            dr.line([(c, ay - 10 * s), (c, ay + 5 * s)], fill=w, width=s * 3)
            dr.line([(c - 7 * s, ay - 2 * s), (c, ay + 6 * s), (c + 7 * s, ay - 2 * s)],
                    fill=w, width=s * 3, joint="curve")
            dr.line([(c - 10 * s, ay + 11 * s), (c + 10 * s, ay + 11 * s)], fill=w, width=s * 3)

        im = im.resize((W, W), Image.BOX if SS == 2 else Image.BILINEAR)
        self.photo = ImageTk.PhotoImage(im)
        self.cv.itemconfig(self.img_id, image=self.photo)

    # ---- animation loop (time based, so speed doesn't depend on frame rate) ----
    def kick(self):
        if self.loop_job is None:
            self.last = time.perf_counter()
            self.loop_job = self.root.after(1, self.step)

    def step(self):
        self.loop_job = None
        now = time.perf_counter()
        dt = min(60.0, (now - self.last) * 1000)
        self.last = now
        active = False

        if self.want_open and not self.big:
            self.snapshot()                       # grab the screen BEFORE growing the window
            self.big = True
            self.apply_geometry()
            self.last = time.perf_counter()
            dt = 0
        target = 1.0 if self.want_open else 0.0
        if self.t != target:
            self.t = approach(self.t, target, dt, OPEN_MS)
            active = True
        elif target == 0 and self.big:
            self.big = False
            self.apply_geometry()
        for i in range(len(TILES)):
            tt = 1.0 if (self.hover == i and self.want_open) else 0.0
            if self.hs[i] != tt:
                self.hs[i] = approach(self.hs[i], tt, dt, HOVER_MS)
                active = True
        if self.busy:
            self.spin = (self.spin + dt * 0.4) % 360
            active = True
        if self.status and time.time() > self.status_until:
            self.status = None
        if self.status:
            active = True
        self.render()
        if active:
            self.loop_job = self.root.after(8, self.step)

    # ---- window moving ----
    def start_move(self, e):
        self._mx, self._my = e.x_root, e.y_root

    def do_move(self, e):
        if self.big:
            return
        self.cx += e.x_root - self._mx
        self.cy += e.y_root - self._my
        self._mx, self._my = e.x_root, e.y_root
        self.apply_geometry()

    # ---- drag & drop ----
    def cancel_collapse(self):
        if self.collapse_job:
            self.root.after_cancel(self.collapse_job)
            self.collapse_job = None

    def set_open(self, v):
        self.want_open = v
        if not v:
            self.hover = None
        self.kick()

    def on_enter(self, e):
        self.cancel_collapse()
        self.set_open(True)
        return e.action

    def on_position(self, e):
        self.cancel_collapse()
        if not self.want_open:
            self.set_open(True)
        i = self.tile_at(e.x_root - self.root.winfo_rootx(), e.y_root - self.root.winfo_rooty())
        if i != self.hover:
            self.hover = i
            self.kick()
        return e.action

    def on_leave(self, e):
        self.cancel_collapse()
        self.collapse_job = self.root.after(450, lambda: self.set_open(False))
        return e.action

    def on_drop(self, e):
        self.cancel_collapse()
        i = self.tile_at(e.x_root - self.root.winfo_rootx(), e.y_root - self.root.winfo_rooty())
        files = [Path(p) for p in self.root.tk.splitlist(e.data)]
        self.set_open(False)
        if i is not None and files:
            ext = TILES[i][1]
            self.busy += len(files)
            self.status = None
            self.kick()
            threading.Thread(target=self.work, args=(files, ext), daemon=True).start()
        return e.action

    # ---- conversion ----
    def work(self, files, ext):
        fail = 0
        before = after = 0
        for f in files:
            try:
                out = convert(f, ext)
                before += f.stat().st_size
                after += out.stat().st_size
            except Exception as ex:
                fail += 1
                print("DropConvert error:", ex)
            self.root.after(0, self.dec_busy)
        text = ""
        if ext == "compress" and not fail and before:
            text = "-%d%%" % round(100 * (1 - after / before))
        self.root.after(0, lambda: self.flash("err" if fail else "ok", text))

    def dec_busy(self):
        self.busy = max(0, self.busy - 1)
        self.kick()

    def flash(self, state, text=""):
        self.status = state
        self.status_text = text
        self.status_until = time.time() + 2.2
        self.kick()


if __name__ == "__main__":
    App().root.mainloop()
